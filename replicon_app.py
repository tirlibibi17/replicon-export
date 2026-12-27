"""
Replicon Export: graphical app with an embedded Edge (WebView2) window.

One window:
  - left: the export options (period, user, output file, Run) and the log;
  - right: the real Replicon site inside WebView2, with a browser toolbar
    (back, forward, reload/stop, address, loading bar). You log in there once,
    the session is kept in %LOCALAPPDATA%\\RepliconExport\\webview;
  - bottom: a status bar with the current step and its elapsed time.

The options, panel width and window position are saved in
%LOCALAPPDATA%\\RepliconExport\\settings.json when you run an export and
when you close the window, and reloaded at the next launch.

When you click "Lancer l'export", Playwright attaches to the embedded WebView2
over CDP (Chrome DevTools Protocol) and runs the same steps as report.py.
The Excel export is captured two ways, whichever fires first:
  1. WebView2's own DownloadStarting event (pywebview's "Save as" dialog is
     bypassed for downloads started by the automation);
  2. Playwright's download event.

Requirements (Windows):  pip install pywebview playwright
No "playwright install" is needed: Playwright does not launch a browser here.
"""

import os
import sys
import signal
import threading
import time
import traceback
import json
import urllib.request
from datetime import date, datetime, timedelta
import re

import webview
from playwright.sync_api import sync_playwright


# ------------------------------------------------------------------
# Configuration
# ------------------------------------------------------------------

APP_NAME = "Replicon Export"

# replicon_version.py is written by the release build (GitHub Actions)
try:
    from replicon_version import __version__
except ImportError:
    __version__ = "dev"
DEBUG_PORT = 9222
GITHUB_REPO = "tirlibibi17/replicon-export"
INSTALLER_NAME = "RepliconExport-Setup-{version}.exe"   # release file name

# Company-specific values come from site.json (see replicon_site.py and
# site.example.json), so that none of them is in the code. apply_site()
# fills the globals below; it runs again after the configuration is imported.
import replicon_site

SITE = SITE_PATH = SITE_ERROR = None
SSO_URL = HOME_PATTERN = REPORT_URL = DEFAULT_USER = ""
# Client certificate: picked automatically when only one fits (any host).
# For the hosts in site.json's certificate_hosts (optional), a valid one whose
# issuer contains CERT_ISSUER_HINT is picked when several fit.
CERT_AUTO_HOSTS, CERT_ISSUER_HINT = set(), ""
# Team list: the PC's Windows domain, unless site.json names a server
AD_SERVER = AD_BASE_DN = ""


def apply_site(reload=False):
    global SITE, SITE_PATH, SITE_ERROR, SSO_URL, HOME_PATTERN, REPORT_URL, DEFAULT_USER
    global CERT_AUTO_HOSTS, CERT_ISSUER_HINT, AD_SERVER, AD_BASE_DN
    if reload:
        replicon_site.reload()
    SITE, SITE_PATH, SITE_ERROR = replicon_site.SETTINGS, replicon_site.PATH, replicon_site.ERROR
    SSO_URL, HOME_PATTERN = SITE["sso_url"], SITE["home_url_pattern"]
    if SITE.get("home_derived") and SITE["company"]:
        # Derived from the company name: match it whatever Replicon's capitals
        HOME_PATTERN = re.compile(rf"/{re.escape(SITE['company'])}/home(/|$|\?)", re.I)
    REPORT_URL, DEFAULT_USER = SITE["report_url"], SITE["default_user"]
    CERT_AUTO_HOSTS = {h.lower() for h in SITE["certificate_hosts"]}
    CERT_ISSUER_HINT = SITE["certificate_issuer_hint"]
    AD_SERVER, AD_BASE_DN = SITE["directory_server"], SITE["directory_base_dn"]


apply_site()

# Single sign-on with the Windows work account (like a signed-in Edge profile)
USE_WINDOWS_ACCOUNT_SSO = True

LOGIN_TIMEOUT_MS = 10 * 60 * 1000      # time left to log in by hand
PAGE_TIMEOUT_MS = 5 * 60 * 1000
DOWNLOAD_START_TIMEOUT_S = 5 * 60      # report generation before download
DOWNLOAD_TOTAL_TIMEOUT_S = 15 * 60

MONTHS_FR = [
    "janvier", "février", "mars", "avril", "mai", "juin",
    "juillet", "août", "septembre", "octobre", "novembre", "décembre",
]


def date_to_fr(d):
    return f"{d.day} {MONTHS_FR[d.month - 1]} {d.year}"


def current_month_bounds():
    today = date.today()
    first = date(today.year, today.month, 1)
    if today.month == 12:
        nxt = date(today.year + 1, 1, 1)
    else:
        nxt = date(today.year, today.month + 1, 1)
    return first, nxt - timedelta(days=1)


def app_dir():
    """Folder of the .py file, or of the .exe once packaged."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def documents_dir():
    """The user's Documents folder, following a OneDrive redirection."""
    try:
        import winreg
        key = r"Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders"
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key) as k:
            path = os.path.expandvars(winreg.QueryValueEx(k, "Personal")[0])
        if os.path.isdir(path):
            return path
    except (ImportError, OSError):
        pass
    return os.path.join(os.path.expanduser("~"), "Documents")


def default_output_dir():
    """Where the CSV and Excel files go by default.

    From source: next to the script, as before. Installed exe: the program
    folder is not the place for data, so Documents\\Replicon Export.
    """
    if not getattr(sys, "frozen", False):
        return app_dir()
    path = os.path.join(documents_dir(), "Replicon Export")
    try:
        os.makedirs(path, exist_ok=True)
    except OSError:
        return documents_dir()
    return path


def data_dir():
    base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    path = os.path.join(base, "RepliconExport")
    os.makedirs(path, exist_ok=True)
    return path


def storage_dir():
    path = os.path.join(data_dir(), "webview")
    os.makedirs(path, exist_ok=True)
    return path


# ------------------------------------------------------------------
# Settings (saved in %LOCALAPPDATA%\RepliconExport\settings.json)
# ------------------------------------------------------------------

def settings_path():
    return os.path.join(data_dir(), "settings.json")


def load_settings():
    try:
        with open(settings_path(), encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def save_settings(data):
    path = settings_path()
    tmp = path + ".tmp"
    try:
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        os.replace(tmp, path)
    except OSError as exc:
        print(f"Paramètres non enregistrés : {exc}")


# ------------------------------------------------------------------
# Team from the corporate directory (Active Directory)
# ------------------------------------------------------------------

ACCOUNT_DISABLED = 0x2  # userAccountControl flag


def replicon_name(last_name, first_name):
    """Replicon's user format: 'LASTNAME, Firstname'."""
    return f"{last_name.strip().upper()}, {first_name.strip()}"


def file_type_icon(extension):
    """Small icon that Explorer shows for a file type (e.g. ".xlsx": Excel's,
    as installed on this PC), as a .NET Bitmap; None if not available.
    The file does not need to exist (SHGFI_USEFILEATTRIBUTES)."""
    try:
        import ctypes
        from ctypes import wintypes
        from System import IntPtr
        from System.Drawing import Icon

        class SHFILEINFOW(ctypes.Structure):
            _fields_ = [("hIcon", wintypes.HANDLE), ("iIcon", ctypes.c_int),
                        ("dwAttributes", wintypes.DWORD),
                        ("szDisplayName", ctypes.c_wchar * 260),
                        ("szTypeName", ctypes.c_wchar * 80)]

        SHGFI_ICON, SHGFI_SMALLICON, SHGFI_USEFILEATTRIBUTES = 0x100, 0x1, 0x10
        FILE_ATTRIBUTE_NORMAL = 0x80
        info = SHFILEINFOW()
        shell32 = ctypes.windll.shell32
        shell32.SHGetFileInfoW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD,
                                           ctypes.POINTER(SHFILEINFOW), wintypes.UINT,
                                           wintypes.UINT]
        shell32.SHGetFileInfoW.restype = ctypes.c_void_p
        if not shell32.SHGetFileInfoW("file" + extension, FILE_ATTRIBUTE_NORMAL,
                                      ctypes.byref(info), ctypes.sizeof(info),
                                      SHGFI_ICON | SHGFI_SMALLICON | SHGFI_USEFILEATTRIBUTES):
            return None
        if not info.hIcon:
            return None
        try:
            # ToBitmap copies the picture, so the Windows icon can be freed
            return Icon.FromHandle(IntPtr(info.hIcon)).ToBitmap()
        finally:
            ctypes.windll.user32.DestroyIcon(info.hIcon)
    except Exception:
        traceback.print_exc()
        return None


# Glyphs of Windows' icon font (Segoe Fluent Icons on Windows 11, Segoe MDL2
# Assets on Windows 10): the icons of the Settings app
GLYPH_DOWNLOAD, GLYPH_SETTINGS, GLYPH_SYNC, GLYPH_COPY = 0xE896, 0xE713, 0xE895, 0xE8C8
GLYPH_ADD, GLYPH_STOP = 0xE710, 0xE71A


def glyph_icon(code, size, color):
    """Bitmap of one glyph of Windows' icon font, `size` pixels square, in
    `color` (a System.Drawing.Color); None when neither font is installed."""
    try:
        from System.Drawing import (Bitmap, Font, Graphics, GraphicsUnit, RectangleF,
                                    SolidBrush, StringAlignment, StringFormat)
        from System.Drawing.Text import TextRenderingHint

        for family in ("Segoe Fluent Icons", "Segoe MDL2 Assets"):
            font = Font(family, float(size) * 0.8, GraphicsUnit.Pixel)
            if font.Name != family:          # Windows substituted another font
                font.Dispose()
                continue
            bitmap = Bitmap(size, size)
            graphics = Graphics.FromImage(bitmap)
            graphics.TextRenderingHint = TextRenderingHint.AntiAliasGridFit
            layout = StringFormat()
            layout.Alignment = StringAlignment.Center
            layout.LineAlignment = StringAlignment.Center
            brush = SolidBrush(color)
            graphics.DrawString(chr(code), font, brush,
                                RectangleF(0.0, 0.0, float(size), float(size)), layout)
            for item in (brush, layout, graphics, font):
                item.Dispose()
            return bitmap
    except Exception:
        traceback.print_exc()
    return None


def _ldap_escape(value):
    """Escapes a value for an LDAP search filter (RFC 4515)."""
    for char, code in (("\\", r"\5c"), ("*", r"\2a"), ("(", r"\28"),
                       (")", r"\29"), ("\0", r"\00")):
        value = value.replace(char, code)
    return value


def directory_servers():
    """Directory servers to try, in order (None: the domain Windows reports).

    The PC may be joined to Microsoft Entra rather than to the Windows domain:
    Windows then knows no domain ("Le domaine spécifié n'existe pas"), although
    the directory is reachable over the company network or VPN. So, unless
    site.json names the server: the Windows domain (USERDNSDOMAIN) if any,
    then corp.<domain> and <domain> from the Windows sign-in address
    (jane.doe@example.com: corp.example.com, example.com), then the PC's own
    domain."""
    if AD_SERVER:
        return [AD_SERVER]
    servers = []
    domain = os.environ.get("USERDNSDOMAIN", "").strip().lower()
    if domain:
        servers.append(domain)
    upn = replicon_site._windows_upn()
    if "@" in upn:
        mail_domain = upn.split("@", 1)[1].strip().lower()
        servers += [f"corp.{mail_domain}", mail_domain]
    servers.append(None)
    unique = []
    for server in servers:
        if server not in unique:
            unique.append(server)
    return unique


_directory_server_found = []   # the server that answered, reused for the session


def fetch_team_from_directory(account=None):
    """Returns (your name, [direct reports' names]) in Replicon's format.

    Reads Active Directory through .NET System.DirectoryServices (pythonnet,
    already loaded by pywebview), signed in as the current Windows user:
    no password and no extra package. One search finds your account (by
    Windows account name, or by sign-in address) and its directReports; each
    report is then read for its name. Disabled accounts (people who left) are
    skipped. Needs the company network or VPN. The server comes from
    site.json (directory_server) or is detected, see directory_servers().
    """
    import clr
    clr.AddReference("System.DirectoryServices")
    from System.DirectoryServices import DirectoryEntry, DirectorySearcher

    account = _ldap_escape(account or os.environ.get("USERNAME", ""))
    upn = _ldap_escape(replicon_site._windows_upn())
    if not account and not upn:
        raise RuntimeError("compte Windows inconnu")
    names = [f"(sAMAccountName={account})", f"(cn={account})"] if account else []
    if "@" in upn:
        names += [f"(userPrincipalName={upn})", f"(mail={upn})"]

    errors = []
    for server in (_directory_server_found or directory_servers()):
        prefix = f"LDAP://{server}/" if server else "LDAP://"
        if server:
            # Without a base DN, the server's own domain is searched
            root = DirectoryEntry(prefix + AD_BASE_DN if AD_BASE_DN else f"LDAP://{server}")
            searcher = DirectorySearcher(root)
        else:
            root = None
            searcher = DirectorySearcher()   # the domain Windows reports
        searcher.Filter = f"(&(objectCategory=person)(objectClass=user)(|{''.join(names)}))"
        for prop in ("sn", "givenName", "directReports"):
            searcher.PropertiesToLoad.Add(prop)
        try:
            me = searcher.FindOne()
        except Exception as exc:              # server unknown or unreachable: next one
            errors.append(f"{server or 'domaine du PC'} : {str(exc).splitlines()[0].strip()}")
            searcher.Dispose()
            if root is not None:
                root.Dispose()
            continue
        if me is None:
            errors.append(f"{server or 'domaine du PC'} : compte introuvable")
            searcher.Dispose()
            continue
        if not _directory_server_found:
            _directory_server_found.append(server)
        break
    else:
        raise RuntimeError("aucun annuaire joignable (réseau de l'entreprise ou VPN ?) — "
                           + " ; ".join(errors))

    def first(properties, name):
        values = properties[name]
        return str(values[0]) if values is not None and values.Count else ""

    my_name = replicon_name(first(me.Properties, "sn"), first(me.Properties, "givenName"))

    reports = []
    for dn in me.Properties["directReports"]:
        # "/" separates the parts of an LDAP path, so escape it inside the DN
        entry = DirectoryEntry(prefix + str(dn).replace('/', chr(92) + '/'))
        try:
            props = entry.Properties
            flags = props["userAccountControl"].Value
            if flags is not None and int(flags) & ACCOUNT_DISABLED:
                continue
            last, given = props["sn"].Value, props["givenName"].Value
            if last and given:
                reports.append(replicon_name(str(last), str(given)))
        finally:
            entry.Dispose()
    searcher.Dispose()
    if root is not None:
        root.Dispose()
    return my_name, sorted(reports, key=str.lower)


def parse_iso_date(value, default):
    try:
        return datetime.strptime(value, "%Y-%m-%d").date()
    except (TypeError, ValueError):
        return default


# ------------------------------------------------------------------
# Download capture through WebView2 (bypasses pywebview's Save dialog)
# ------------------------------------------------------------------

class DownloadTracker:
    """Shared state between the automation thread and the WebView2 UI thread."""

    def __init__(self):
        self._lock = threading.Lock()
        self._pending = None
        self.started = threading.Event()
        self.done = threading.Event()
        self.ok = False
        self.uri = ""
        self.error = ""

    def arm(self, target_path):
        with self._lock:
            self._pending = target_path
            self.started.clear()
            self.done.clear()
            self.ok = False
            self.uri = ""
            self.error = ""

    def disarm(self):
        with self._lock:
            self._pending = None

    def claim(self):
        """Called on the UI thread: returns the target path once, or None."""
        with self._lock:
            target, self._pending = self._pending, None
            return target

    def mark_started(self, uri):
        self.uri = uri
        self.started.set()

    def finish(self, ok, error=""):
        self.ok = ok
        self.error = error
        self.done.set()


TRACKER = DownloadTracker()
_keep_alive = []  # keeps .NET event handlers from being garbage collected


def patch_webview2_downloads():
    """Replace pywebview's DownloadStarting handler.

    Downloads started by the automation go silently to TRACKER's target path.
    Any other download keeps pywebview's normal behaviour (Save as dialog).
    Must run before the windows are created.
    """
    try:
        from webview.platforms import edgechromium
    except Exception as exc:  # not on Windows, or pythonnet missing
        print(f"WebView2 download patch not applied: {exc}")
        return False

    cls = edgechromium.EdgeChrome
    original = cls.on_download_starting

    def on_download_starting(self, sender, args):
        target = TRACKER.claim()
        if target is None:
            return original(self, sender, args)
        try:
            args.ResultFilePath = target
            args.Handled = True  # hide the Edge download flyout
            operation = args.DownloadOperation

            def on_state_changed(op, _event):
                try:
                    state = str(op.State)
                    if state == "Completed":
                        TRACKER.finish(True)
                    elif state == "Interrupted":
                        TRACKER.finish(False, f"interrompu ({op.InterruptReason})")
                except Exception as exc:
                    TRACKER.finish(False, repr(exc))

            operation.StateChanged += on_state_changed
            _keep_alive.append(on_state_changed)
            TRACKER.mark_started(str(operation.Uri))
        except Exception as exc:
            TRACKER.finish(False, f"DownloadStarting: {exc!r}")

    cls.on_download_starting = on_download_starting

    # Automatic client certificate selection, hooked when WebView2 is ready
    original_ready = cls.on_webview_ready

    def on_webview_ready(self, sender, args):
        original_ready(self, sender, args)
        try:
            sender.CoreWebView2.ClientCertificateRequested += on_certificate_requested
        except Exception as exc:
            print(f"Sélection automatique du certificat indisponible : {exc!r}")

    cls.on_webview_ready = on_webview_ready
    return True


def _pick_certificate(certificates):
    candidates = [certificates[i] for i in range(certificates.Count)]
    if len(candidates) == 1:
        return candidates[0]
    now = datetime.now().timestamp()
    for cert in candidates:
        try:
            # ValidFrom and ValidTo are seconds since 1970 in WebView2
            valid = cert.ValidFrom <= now <= cert.ValidTo
        except Exception:
            valid = True
        if valid and CERT_ISSUER_HINT and CERT_ISSUER_HINT.lower() in str(cert.Issuer).lower():
            return cert
    return None


def on_certificate_requested(_sender, args):
    """Runs on the UI thread. Leaves the dialog in place if unsure."""
    try:
        certificates = args.MutuallyTrustedCertificates
        if certificates.Count == 1:
            cert = certificates[0]           # what Edge's automatic selection does
        elif str(args.Host).lower() in CERT_AUTO_HOSTS:
            cert = _pick_certificate(certificates)
        else:
            return
        if cert is None:
            return
        args.SelectedCertificate = cert
        args.Handled = True
        print(f"Certificat choisi automatiquement : {cert.Subject} ({cert.Issuer})")
    except Exception as exc:
        print(f"Sélection automatique du certificat échouée : {exc!r}")


_keep_alive.append(on_certificate_requested)


# ------------------------------------------------------------------
# Replicon automation (runs in a worker thread)
# ------------------------------------------------------------------

def wait_for_debug_port(timeout_s=30):
    url = f"http://127.0.0.1:{DEBUG_PORT}/json/version"
    deadline = time.time() + timeout_s
    while time.time() < deadline:
        try:
            with urllib.request.urlopen(url, timeout=2):
                return True
        except Exception:
            time.sleep(0.5)
    return False


def find_replicon_page(browser):
    """The app has a single WebView2, so a single page."""
    for context in browser.contexts:
        for page in context.pages:
            return page
    raise RuntimeError("Page Replicon introuvable via CDP")


def signed_in_user(page):
    """Name in Replicon's footer: "Session ouverte en tant que : LASTNAME, Firstname"."""
    text = page.evaluate("() => document.body ? document.body.innerText : ''")
    match = re.search(r"Session ouverte en tant que\s*:\s*([^\n]+)", text or "")
    return match.group(1).strip() if match else ""


def apply_filters(page, params, log):
    if not params["all_team_members"] and not params["users"]:
        # Nobody ticked: the person signed in to Replicon
        user = signed_in_user(page)
        if not user:
            raise RuntimeError("Utilisateur connecté introuvable dans la page Replicon : "
                               "cochez un utilisateur")
        log(f"Aucun utilisateur coché : utilisateur connecté, {user}")
        params["users"] = [user]
        params["signed_in_user"] = user

    if params["all_team_members"]:
        log("Filtre utilisateur désactivé : export de toute l'équipe")
    elif len(params["users"]) == 1:
        select_one_user(page, params["users"][0], log)
    else:
        select_specific_users(page, params["users"], log)

    set_dates(page, params["start_fr"], params["end_fr"])


def set_dates(page, start_fr, end_fr):
    """Opens the "Date d'entrée" filter and types the start and end dates.

    The filter link toggles its panel: it is clicked only when the date boxes
    are hidden (a click on an open panel would close it), and again if they
    do not show up, e.g. when the page was still reloading after an export."""
    link = page.get_by_role("link", name=re.compile(r"Date d'entrée combobox.*"))
    start_box = page.get_by_role("textbox", name="Date de début :")
    for _attempt in range(3):
        if start_box.is_visible():
            break
        link.click()
        try:
            start_box.wait_for(state="visible", timeout=10000)
            break
        except Exception:
            page.wait_for_timeout(1500)
    else:
        raise RuntimeError("le champ « Date de début » ne s'affiche pas")
    for label, value in (("Date de début :", start_fr), ("Date de fin :", end_fr)):
        box = page.get_by_role("textbox", name=label)
        box.fill(value)
        box.press("Enter")
        page.wait_for_timeout(500)


USER_FILTER_LINK = re.compile(r"Utilisateur combobox.*")
USER_LIST_TIMEOUT_MS = 10 * 60 * 1000  # Replicon loads the full user list slowly


def select_one_user(page, user, log):
    """Fast path: the "Nom d'utilisateur" criterion, searched by last name."""
    log(f"Filtre utilisateur : {user}")
    page.get_by_role("link", name=USER_FILTER_LINK).click()
    page.locator(".select2-selection__arrow").first.click()
    page.get_by_role("textbox", name="Filtrer Nom d'utilisateur(s)").fill(
        user.split(",")[0].strip()
    )
    item = page.get_by_role("treeitem", name=user, exact=True)
    item.wait_for(state="visible", timeout=120000)
    item.click()


def select_specific_users(page, users, log):
    """Several people: "Sélectionner des utilisateurs spécifiques", then tick
    each name in the list (slow to appear). Names must match Replicon's
    labels exactly; disabled people are shown with " (désactivé)"."""
    log(f"Filtre utilisateurs : {' ; '.join(users)}")
    link = page.get_by_role("link", name=USER_FILTER_LINK)
    link.click()
    page.get_by_role("checkbox", name=re.compile(r"^Sélectionner des utilisateurs")).check()

    log("Chargement de la liste des utilisateurs (peut être long)...")
    first = page.get_by_role("checkbox", name=users[0], exact=True)
    first.wait_for(state="attached", timeout=USER_LIST_TIMEOUT_MS)
    if not first.is_visible():  # the filter panel closed meanwhile: reopen it
        link.click()

    for user in users:
        box = page.get_by_role("checkbox", name=user, exact=True)
        try:
            box.wait_for(state="visible", timeout=60000)
        except Exception:
            raise RuntimeError(f"« {user} » introuvable dans la liste des utilisateurs Replicon")
        box.scroll_into_view_if_needed()
        box.check()
        log(f"  ✓ {user}")


def export_excel(browser, page, output_path, log):
    folder = os.path.dirname(output_path) or "."
    os.makedirs(folder, exist_ok=True)
    tmp_path = os.path.join(folder, f".~{os.path.basename(output_path)}.download")
    if os.path.exists(tmp_path):
        os.remove(tmp_path)

    # Route 2: Playwright download events (also on popups, if any)
    # Handlers must be real Python functions: Playwright sets an attribute
    # on them, which built-in methods such as list.append do not allow.
    pw_downloads = []

    def on_download(download):
        pw_downloads.append(download)

    def on_new_page(new_page):
        new_page.on("download", on_download)

    page.on("download", on_download)
    for context in browser.contexts:
        context.on("page", on_new_page)

    # Route 1: WebView2 DownloadStarting
    TRACKER.arm(tmp_path)
    try:
        log("Clic sur « Exporter vers Excel »...")
        # The button posts the page back (__doPostBack) while Replicon builds
        # the file, which can take minutes. By default click() waits for that
        # navigation and fails after 30 s; the loop below does the waiting,
        # with DOWNLOAD_START_TIMEOUT_S and DOWNLOAD_TOTAL_TIMEOUT_S.
        page.get_by_role("button", name="Exporter vers Excel").click(no_wait_after=True)

        t0 = time.time()
        announced = False
        while True:
            elapsed = time.time() - t0

            if TRACKER.started.is_set() and not announced:
                log("Téléchargement démarré (WebView2)")
                announced = True

            if TRACKER.done.is_set():
                if not TRACKER.ok:
                    raise RuntimeError(f"Téléchargement échoué : {TRACKER.error}")
                log("Téléchargement terminé (WebView2)")
                break

            if pw_downloads:
                download = pw_downloads[0]
                log(f"Téléchargement détecté (Playwright) : {download.suggested_filename}")
                failure = download.failure()  # waits for completion
                if failure:
                    raise RuntimeError(f"Téléchargement échoué : {failure}")
                if not TRACKER.done.is_set():
                    download.save_as(tmp_path)
                    log("Téléchargement terminé (Playwright)")
                break

            if not announced and not pw_downloads and elapsed > DOWNLOAD_START_TIMEOUT_S:
                raise TimeoutError("Aucun téléchargement n'a démarré après l'export")
            if elapsed > DOWNLOAD_TOTAL_TIMEOUT_S:
                raise TimeoutError("Le téléchargement n'est pas terminé")

            check_stop()
            # Must stay inside a Playwright call so its events are dispatched
            page.wait_for_timeout(500)
    finally:
        TRACKER.disarm()

    os.replace(tmp_path, output_path)
    size_kb = os.path.getsize(output_path) / 1024
    log(f"Fichier enregistré : {output_path} ({size_kb:.0f} Ko)")


class ExportStopped(Exception):
    """The user clicked "Arrêter l'export"."""


STOP = threading.Event()        # set by request_stop(), cleared when an export starts
_driver_pids = []               # Playwright's driver (Node.js) of the running export


def check_stop():
    if STOP.is_set():
        raise ExportStopped()


def request_stop():
    """Stops the running export, even while it waits inside Playwright (for a
    page, the user list or a download): shutting down Playwright's driver
    ends every wait at once. The embedded browser and the Replicon session
    are not affected; the next export starts a new driver."""
    STOP.set()
    TRACKER.disarm()
    for pid in list(_driver_pids):
        try:
            os.kill(pid, signal.SIGTERM)    # TerminateProcess on Windows
        except OSError:
            pass


def _child_processes(name):
    """Ids of this process's direct children named `name` (Windows), as a set."""
    try:
        import ctypes
        from ctypes import wintypes

        class PROCESSENTRY32W(ctypes.Structure):
            _fields_ = [("dwSize", wintypes.DWORD), ("cntUsage", wintypes.DWORD),
                        ("th32ProcessID", wintypes.DWORD), ("th32DefaultHeapID", ctypes.c_size_t),
                        ("th32ModuleID", wintypes.DWORD), ("cntThreads", wintypes.DWORD),
                        ("th32ParentProcessID", wintypes.DWORD), ("pcPriClassBase", ctypes.c_long),
                        ("dwFlags", wintypes.DWORD), ("szExeFile", ctypes.c_wchar * 260)]

        kernel32 = ctypes.windll.kernel32
        kernel32.CreateToolhelp32Snapshot.restype = wintypes.HANDLE
        kernel32.Process32FirstW.argtypes = [wintypes.HANDLE, ctypes.POINTER(PROCESSENTRY32W)]
        kernel32.Process32NextW.argtypes = [wintypes.HANDLE, ctypes.POINTER(PROCESSENTRY32W)]
        snapshot = kernel32.CreateToolhelp32Snapshot(0x2, 0)     # TH32CS_SNAPPROCESS
        if not snapshot or snapshot == wintypes.HANDLE(-1).value:
            return set()
        found, me = set(), os.getpid()
        try:
            entry = PROCESSENTRY32W()
            entry.dwSize = ctypes.sizeof(PROCESSENTRY32W)
            ok = kernel32.Process32FirstW(snapshot, ctypes.byref(entry))
            while ok:
                if entry.th32ParentProcessID == me and entry.szExeFile.lower() == name.lower():
                    found.add(entry.th32ProcessID)
                ok = kernel32.Process32NextW(snapshot, ctypes.byref(entry))
        finally:
            kernel32.CloseHandle(snapshot)
        return found
    except Exception:
        return set()


def _driver_pid(pw, node_before=frozenset()):
    """Process id of Playwright's driver, or None.

    First Playwright's internal attributes; then, since those change between
    versions, the node.exe child process that appeared when Playwright
    started (the WebView2 processes are msedgewebview2.exe, not node.exe)."""
    try:
        pid = pw._impl_obj._connection._transport._proc.pid
        if pid:
            return pid
    except Exception:
        pass
    new = _child_processes("node.exe") - set(node_before)
    return min(new) if len(new) == 1 else (sorted(new)[0] if new else None)


def run_export(params, log):
    log(f"Période Replicon : {params['start_fr']} -> {params['end_fr']}")

    if not wait_for_debug_port(timeout_s=5):
        raise RuntimeError(
            f"Le port de débogage {DEBUG_PORT} ne répond pas. "
            "Mettez pywebview à jour (pip install -U pywebview)."
        )

    check_stop()
    node_before = _child_processes("node.exe")
    with sync_playwright() as pw:
        pid = _driver_pid(pw, node_before)
        if pid:
            _driver_pids.append(pid)
        try:
            _run_in_replicon(pw, params, log)
        finally:
            if pid in _driver_pids:
                _driver_pids.remove(pid)
    check_stop()
    run_transform(params, log)


def _run_in_replicon(pw, params, log):
    # Do not call browser.close(): it could close the embedded browser.
    # Leaving the "with" block only disconnects Playwright.
    browser = pw.chromium.connect_over_cdp(f"http://127.0.0.1:{DEBUG_PORT}")
    page = find_replicon_page(browser)

    log("Connexion à Replicon (identifiez-vous dans la fenêtre si demandé)...")
    if SITE_ERROR:
        raise RuntimeError(f"Configuration : {SITE_ERROR}")
    page.goto(SSO_URL)
    page.wait_for_url(HOME_PATTERN, timeout=LOGIN_TIMEOUT_MS)

    slices = params.get("slices") or [(params["start_fr"], params["end_fr"])]
    if len(slices) == 1:
        log("Ouverture du rapport...")
        page.goto(REPORT_URL, wait_until="networkidle", timeout=PAGE_TIMEOUT_MS)
        apply_filters(page, params, log)
        export_excel(browser, page, params["output"], log)
    else:
        export_in_slices(browser, page, params, slices, log)


def keeps_user_filter(page, params):
    """After an export the page keeps its filters. Checks that the user
    filter still holds the ticked people (it reads "Tous" when it was reset)."""
    if params["all_team_members"]:
        return True
    name = page.get_by_role("link", name=USER_FILTER_LINK).first.inner_text(timeout=30000)
    # Visible text "Tous Utilisateur(s)", or the accessible name
    # "Utilisateur combobox Tous ...", when the filter was reset
    return not re.search(r"^\s*(Utilisateur\s+combobox\s+)?Tous\b", name or "")


def export_in_slices(browser, page, params, slices, log):
    """One report per slice, then the CSV files are joined into
    params["output"]; the slice files are removed afterwards.
    The first slice sets every filter. After an export the page keeps its
    filters, so the next slices only change the dates; if the user filter
    was reset, or the dates cannot be set, the report is reloaded and every
    filter set again for that slice."""
    from replicon_transform import combine_exports

    log(f"Période découpée en {len(slices)} tranches")
    output = params["output"]
    base, ext = os.path.splitext(output)
    parts = []
    try:
        for number, (start_fr, end_fr) in enumerate(slices, start=1):
            check_stop()
            log(f"Tranche {number}/{len(slices)} : {start_fr} -> {end_fr}")
            slice_params = dict(params, start_fr=start_fr, end_fr=end_fr)
            reuse = number > 1
            if reuse:
                try:
                    # The export posted the page back: wait until it is loaded again.
                    # Not "networkidle": Replicon keeps requesting in the
                    # background, so that wait can last until its timeout.
                    page.wait_for_load_state("load", timeout=PAGE_TIMEOUT_MS)
                    page.get_by_role("link", name=re.compile(r"Date d'entrée combobox.*")) \
                        .wait_for(state="visible", timeout=PAGE_TIMEOUT_MS)
                    page.wait_for_timeout(1000)
                    if not keeps_user_filter(page, params):
                        raise RuntimeError("filtre utilisateur réinitialisé")
                    set_dates(page, start_fr, end_fr)
                    log("  Filtres conservés, dates modifiées")
                except Exception as exc:
                    log(f"  Filtres non conservés ({exc}) : rechargement du rapport")
                    reuse = False
            if not reuse:
                page.goto(REPORT_URL, wait_until="networkidle", timeout=PAGE_TIMEOUT_MS)
                apply_filters(page, slice_params, log)
                # The signed-in user found in the first slice is reused for the next ones
                params["users"] = slice_params["users"]
                if slice_params.get("signed_in_user"):
                    params["signed_in_user"] = slice_params["signed_in_user"]
            part = f"{base}.tranche{number}{ext}"
            export_excel(browser, page, part, log)
            parts.append(part)
        rows = combine_exports(parts, output)
        log(f"{len(parts)} tranches réunies dans {output} ({rows} lignes)")
    finally:
        for part in parts:
            try:
                os.remove(part)
            except OSError:
                pass


# ------------------------------------------------------------------
# Parameters
# ------------------------------------------------------------------

def split_period(start, end, months):
    """[(start, end), ...] slices of at most `months` calendar months.

    Slices follow the calendar: 15 Jan - 31 Dec in 3-month slices gives
    15 Jan - 31 Mar, 1 Apr - 30 Jun, 1 Jul - 30 Sep, 1 Oct - 31 Dec.
    months <= 0: one slice, the whole period."""
    if months <= 0 or start > end:
        return [(start, end)]
    slices, current = [], start
    while current <= end:
        year, month = current.year, current.month + months
        year, month = year + (month - 1) // 12, (month - 1) % 12 + 1
        slice_end = min(end, date(year, month, 1) - timedelta(days=1))
        slices.append((current, slice_end))
        current = slice_end + timedelta(days=1)
    return slices


def build_params(start, end, users, all_team, output, xlsx_output="", max_months=0):
    """Checks the panel values and returns the parameters for run_export."""
    if start > end:
        raise ValueError("La date de début doit précéder la date de fin")
    users = [u.strip() for u in (users or []) if u and u.strip()]
    # No user ticked: the export uses the person signed in to Replicon
    output = (output or "").strip()
    if not output:
        raise ValueError("Indiquez un fichier de sortie")
    xlsx_output = (xlsx_output or "").strip()
    if xlsx_output and not xlsx_output.lower().endswith(".xlsx"):
        raise ValueError("Le fichier Excel transformé doit se terminer par .xlsx")
    return {
        "start_fr": date_to_fr(start),
        "end_fr": date_to_fr(end),
        # Replicon truncates large reports: long periods are exported in slices
        "slices": [(date_to_fr(a), date_to_fr(b))
                   for a, b in split_period(start, end, int(max_months or 0))],
        "users": users,
        "all_team_members": bool(all_team),
        "output": os.path.abspath(output),
        "xlsx_output": os.path.abspath(xlsx_output) if xlsx_output else "",
    }


def run_transform(params, log):
    """Builds the Excel workbook from the downloaded CSV (if requested)."""
    if not params.get("xlsx_output"):
        return
    from replicon_transform import transform_file

    log("Transformation en Excel...")
    try:
        summary = transform_file(params["output"], params["xlsx_output"])
    except PermissionError:
        raise RuntimeError(
            f"Impossible d'écrire {params['xlsx_output']} : "
            "le fichier est peut-être ouvert dans Excel."
        )
    log(f"Excel enregistré : {params['xlsx_output']} ({summary})")


# ------------------------------------------------------------------
# Single-window interface (native WinForms controls around WebView2)
# ------------------------------------------------------------------

class NativeUi:
    """Adds to pywebview's window:
      - a left panel with the export options and the log,
      - a browser toolbar (back, forward, reload that turns into ✕ while a
        page loads, address bar, loading bar),
      - a status bar showing the current step and its elapsed time.
    All WinForms calls run on the UI thread; worker threads go through post().
    """

    PANEL_WIDTH = 330

    def __init__(self, window):
        self.window = window
        self.form = None
        self.busy = False
        self.loading = False
        self.step = ""
        self.step_t0 = None
        self._handlers = []  # keeps .NET delegates alive

    # -- setup -------------------------------------------------------

    def install(self):
        """Called from pywebview's before_show event."""
        from System import Action

        form = self.window.native

        def build():
            try:
                self._build(form)
            except Exception as exc:
                traceback.print_exc()
                # Without this, the window would just lack its panel, silently
                try:
                    import ctypes
                    ctypes.windll.user32.MessageBoxW(
                        None, f"Le panneau de gauche n'a pas pu être construit :\n{exc!r}\n\n"
                              f"Détails dans le journal (replicon.log ou la console).",
                        APP_NAME, 0x10)
                except Exception:
                    pass

        if form.InvokeRequired:
            form.BeginInvoke(Action(build))
        else:
            build()

    def _build(self, form):
        import System.Windows.Forms as WF
        from System import DateTime
        from System.Drawing import Color, ContentAlignment, Font, FontStyle, Size

        self.WF = WF
        self.Color = Color
        self.form = form

        try:
            scale = form.DeviceDpi / 96.0
        except Exception:
            scale = 1.0
        self.scale = scale     # needed by _set_image while the panel is built

        def px(value):
            return int(value * scale)

        wv = getattr(form, "webview", None) or form.browser.webview
        self.wv = wv

        ui_font = Font("Segoe UI", 9.0)
        bold_font = Font("Segoe UI", 9.0, FontStyle.Bold)
        title_font = Font("Segoe UI", 12.0, FontStyle.Bold)
        symbol_font = Font("Segoe UI Symbol", 11.0)
        mono_font = Font("Consolas", 9.0)

        # ---- browser toolbar ------------------------------------------
        toolbar = WF.TableLayoutPanel()
        toolbar.Dock = WF.DockStyle.Top
        toolbar.Height = px(40)
        toolbar.Padding = WF.Padding(px(4))
        toolbar.ColumnCount = 5
        toolbar.RowCount = 1
        for kind, width in ((WF.SizeType.Absolute, px(36)),
                            (WF.SizeType.Absolute, px(36)),
                            (WF.SizeType.Absolute, px(36)),
                            (WF.SizeType.Percent, 100.0),
                            (WF.SizeType.Absolute, px(110))):
            toolbar.ColumnStyles.Add(WF.ColumnStyle(kind, float(width)))

        def tool_button(text, tip, handler):
            button = WF.Button()
            button.Text = text
            button.Font = symbol_font
            button.Dock = WF.DockStyle.Fill
            button.FlatStyle = WF.FlatStyle.Flat
            button.FlatAppearance.BorderSize = 0
            button.Margin = WF.Padding(px(1))
            self._tooltip.SetToolTip(button, tip)
            self._on(button, "Click", handler)
            return button

        self._tooltip = WF.ToolTip()
        self.back_btn = tool_button("←", "Précédent", lambda s, e: self._go_back())
        self.fwd_btn = tool_button("→", "Suivant", lambda s, e: self._go_forward())
        self.reload_btn = tool_button("↻", "Actualiser", lambda s, e: self._reload_or_stop())

        self.address = WF.TextBox()
        self.address.Font = ui_font
        self.address.Anchor = WF.AnchorStyles.Left | WF.AnchorStyles.Right
        self.address.Margin = WF.Padding(px(4), px(6), px(4), px(4))
        self._on(self.address, "KeyDown", self._address_key)

        self.page_progress = WF.ProgressBar()
        self.page_progress.Style = WF.ProgressBarStyle.Marquee
        self.page_progress.MarqueeAnimationSpeed = 25
        self.page_progress.Anchor = WF.AnchorStyles.Left | WF.AnchorStyles.Right
        self.page_progress.Height = px(8)
        self.page_progress.Margin = WF.Padding(px(6), px(12), px(6), px(4))
        self.page_progress.Visible = False

        for column, control in enumerate((self.back_btn, self.fwd_btn, self.reload_btn,
                                          self.address, self.page_progress)):
            toolbar.Controls.Add(control, column, 0)

        # ---- left panel -------------------------------------------------
        panel = WF.Panel()
        panel.Dock = WF.DockStyle.Left
        panel.Width = px(self.PANEL_WIDTH)
        panel.Padding = WF.Padding(px(12))

        layout = WF.TableLayoutPanel()
        layout.Dock = WF.DockStyle.Fill
        layout.ColumnCount = 1
        layout.ColumnStyles.Add(WF.ColumnStyle(WF.SizeType.Percent, 100.0))
        panel.Controls.Add(layout)

        def add(control, top=0, fill=False):
            control.Margin = WF.Padding(0, px(top), 0, px(2))
            if fill:
                control.Dock = WF.DockStyle.Fill
                layout.RowStyles.Add(WF.RowStyle(WF.SizeType.Percent, 100.0))
            else:
                control.Anchor = WF.AnchorStyles.Left | WF.AnchorStyles.Right
                layout.RowStyles.Add(WF.RowStyle(WF.SizeType.AutoSize))
            layout.RowCount += 1
            layout.Controls.Add(control, 0, layout.RowCount - 1)
            return control

        def label(text, top=10):
            lbl = WF.Label()
            lbl.Text = text
            lbl.Font = bold_font
            lbl.AutoSize = True
            return add(lbl, top)

        title = WF.Label()
        title.Text = "Export Replicon"
        title.Font = title_font
        title.AutoSize = True
        add(title)

        # Setup: shown only while site.json is missing or incomplete
        setup_title = WF.Label()
        setup_title.Text = "Configuration requise"
        setup_title.Font = bold_font
        setup_title.ForeColor = Color.FromArgb(192, 57, 43)
        setup_title.AutoSize = True
        setup_hint = WF.Label()
        setup_hint.Text = ("Collez le code de configuration (RX1-…) reçu de votre équipe, "
                           "ou importez un fichier site.json.")
        setup_hint.Font = ui_font
        setup_hint.AutoSize = True
        setup_hint.MaximumSize = Size(px(self.PANEL_WIDTH - 30), 0)
        self.code_box = WF.TextBox()
        self.code_box.Font = mono_font
        self.code_box.Multiline = True
        self.code_box.WordWrap = True
        self.code_box.Height = px(64)
        setup_row = WF.TableLayoutPanel()
        setup_row.ColumnCount = 2
        setup_row.RowCount = 1
        setup_row.AutoSize = True
        setup_row.ColumnStyles.Add(WF.ColumnStyle(WF.SizeType.Percent, 50.0))
        setup_row.ColumnStyles.Add(WF.ColumnStyle(WF.SizeType.Percent, 50.0))
        for column, (text, handler) in enumerate((
                ("Importer le code", lambda s, e: self._import_code()),
                ("Importer un fichier…", lambda s, e: self._import_file()))):
            button = WF.Button()
            button.Text = text
            button.Font = ui_font
            button.Height = px(30)
            button.Dock = WF.DockStyle.Fill
            button.Margin = WF.Padding(0, 0, px(2) if column == 0 else 0, 0)
            self._on(button, "Click", handler)
            setup_row.Controls.Add(button, column, 0)
        add(setup_title, top=10)
        add(setup_hint, top=2)
        add(self.code_box, top=4)
        add(setup_row, top=4)
        manual_btn = WF.Button()
        manual_btn.Text = "Saisir les valeurs…"
        manual_btn.Font = ui_font
        manual_btn.Height = px(28)
        self._on(manual_btn, "Click", lambda s, e: self._edit_configuration())
        add(manual_btn, top=2)
        self.setup_controls = [setup_title, setup_hint, self.code_box, setup_row, manual_btn]

        first, last = current_month_bounds()

        def date_picker(value):
            picker = WF.DateTimePicker()
            picker.Font = ui_font
            picker.Format = WF.DateTimePickerFormat.Custom
            picker.CustomFormat = "dd/MM/yyyy"
            picker.Value = DateTime(value.year, value.month, value.day)
            return picker

        label("Date de début")
        self.start_picker = add(date_picker(first))
        label("Date de fin")
        self.end_picker = add(date_picker(last))
        month_btn = WF.Button()
        month_btn.Text = "Mois en cours"
        month_btn.Font = ui_font
        month_btn.AutoSize = True
        self._on(month_btn, "Click", lambda s, e: self._set_current_month())
        add(month_btn, top=4).Anchor = WF.AnchorStyles.Left

        # Replicon truncates large reports (a year of a whole team, say):
        # longer periods are exported in slices, joined afterwards
        slice_row = WF.FlowLayoutPanel()
        slice_row.AutoSize = True
        slice_row.WrapContents = False
        slice_label = WF.Label()
        slice_label.Text = "Découper par tranches de"
        slice_label.Font = ui_font
        slice_label.AutoSize = True
        slice_label.Margin = WF.Padding(0, px(5), px(4), 0)
        self.slice_months = WF.NumericUpDown()
        self.slice_months.Font = ui_font
        # Minimum, Maximum and Value are .NET Decimals: pythonnet does not
        # convert Python ints to them, so build them explicitly
        from System import Decimal
        self.slice_months.Minimum = Decimal(0)
        self.slice_months.Maximum = Decimal(24)
        self.slice_months.Width = px(50)
        slice_unit = WF.Label()
        slice_unit.Text = "mois"
        slice_unit.Font = ui_font
        slice_unit.AutoSize = True
        slice_unit.Margin = WF.Padding(px(4), px(5), 0, 0)
        for control in (slice_label, self.slice_months, slice_unit):
            slice_row.Controls.Add(control)
        self._tooltip.SetToolTip(self.slice_months,
                                 "Replicon tronque les rapports trop longs : une période plus "
                                 "longue est exportée en plusieurs fois, puis réunie. 0 : jamais.")
        add(slice_row, top=6).Anchor = WF.AnchorStyles.Left
        slice_hint = WF.Label()
        slice_hint.Text = "0 : pas de découpage. Pour les longues périodes ou toute l'équipe."
        slice_hint.Font = ui_font
        slice_hint.ForeColor = Color.Gray
        slice_hint.AutoSize = True
        slice_hint.MaximumSize = Size(px(self.PANEL_WIDTH - 30), 0)
        add(slice_hint, top=0)

        label("Utilisateurs")
        # Checkbox list (multi-select): you and your direct reports from the
        # corporate directory, cached in settings.json. ↻ refreshes it.
        user_row = WF.TableLayoutPanel()
        user_row.ColumnCount = 2
        user_row.RowCount = 1
        user_row.AutoSize = True
        user_row.ColumnStyles.Add(WF.ColumnStyle(WF.SizeType.Percent, 100.0))
        user_row.ColumnStyles.Add(WF.ColumnStyle(WF.SizeType.AutoSize))
        self.user_list = WF.CheckedListBox()
        self.user_list.Font = ui_font
        self.user_list.CheckOnClick = True
        self.user_list.IntegralHeight = False
        self.user_list.Height = self.user_list.ItemHeight * 6 + px(6)
        self.user_list.Anchor = WF.AnchorStyles.Left | WF.AnchorStyles.Right
        self.user_list.Margin = WF.Padding(0, px(1), px(4), 0)
        self.team_btn = WF.Button()
        self.team_btn.Text = "↻"
        self.team_btn.Font = symbol_font
        self.team_btn.Size = Size(px(32), px(28))
        self.team_btn.Margin = WF.Padding(0)
        self.team_btn.Anchor = WF.AnchorStyles.Top
        self._tooltip.SetToolTip(self.team_btn, "Mettre à jour l'équipe depuis l'annuaire")
        self._on(self.team_btn, "Click", lambda s, e: self._refresh_team())
        user_row.Controls.Add(self.user_list, 0, 0)
        user_row.Controls.Add(self.team_btn, 1, 0)
        add(user_row)
        # Delete removes a name typed by hand (not a name from the directory)
        self._on(self.user_list, "KeyDown", self._user_list_key)
        # ItemCheck fires before the tick changes: recompute "Tout cocher" after it
        self._on(self.user_list, "ItemCheck", lambda s, e: self.post(self._update_check_all))

        # Tick or untick every name in the list (the active team, plus names
        # typed by hand); shows a partial state when only some are ticked
        self.check_all = WF.CheckBox()
        self.check_all.Text = "Tout cocher"
        self.check_all.Font = ui_font
        self.check_all.AutoSize = True
        self.check_all.AutoCheck = False      # the click handler decides
        self._on(self.check_all, "Click", lambda s, e: self._toggle_all())
        add(self.check_all, top=2)

        # A name typed by hand, for someone who is not in the list (former team
        # member, another team...), kept between sessions
        add_row = WF.TableLayoutPanel()
        add_row.ColumnCount = 2
        add_row.RowCount = 1
        add_row.AutoSize = True
        add_row.ColumnStyles.Add(WF.ColumnStyle(WF.SizeType.Percent, 100.0))
        add_row.ColumnStyles.Add(WF.ColumnStyle(WF.SizeType.AutoSize))
        self.add_user_box = WF.TextBox()
        self.add_user_box.Font = ui_font
        self.add_user_box.Anchor = WF.AnchorStyles.Left | WF.AnchorStyles.Right
        self.add_user_box.Margin = WF.Padding(0, px(1), px(4), 0)
        self._tooltip.SetToolTip(self.add_user_box,
                                 "Nom tel qu'il apparaît dans Replicon : NOM, Prénom")
        self._on(self.add_user_box, "KeyDown", self._add_user_key)
        self.add_user_btn = WF.Button()
        self.add_user_btn.Text = "Ajouter"
        self.add_user_btn.Font = ui_font
        self.add_user_btn.AutoSize = True
        self.add_user_btn.Margin = WF.Padding(0)
        self._icon(self.add_user_btn, GLYPH_ADD, px(14))
        self._on(self.add_user_btn, "Click", lambda s, e: self._add_typed_user())
        add_row.Controls.Add(self.add_user_box, 0, 0)
        add_row.Controls.Add(self.add_user_btn, 1, 0)
        add(add_row, top=2)
        users_hint = WF.Label()
        users_hint.Text = ("Autre personne : NOM, Prénom puis Ajouter (Suppr pour la retirer). "
                           "Aucune case cochée : l'utilisateur connecté à Replicon.")
        users_hint.Font = ui_font
        users_hint.ForeColor = Color.Gray
        users_hint.AutoSize = True
        users_hint.MaximumSize = Size(px(self.PANEL_WIDTH - 30), 0)
        add(users_hint, top=0)
        self.team = []
        self.extra_users = []     # names typed by hand
        self._set_team([DEFAULT_USER] if DEFAULT_USER else [],
                       checked=[DEFAULT_USER] if DEFAULT_USER else [])
        self.all_team = WF.CheckBox()
        self.all_team.Text = "Toute l'équipe"
        self.all_team.Font = ui_font
        self.all_team.AutoSize = True
        self._tooltip.SetToolTip(
            self.all_team,
            "Tous les utilisateurs Replicon visibles qui ont saisi du temps, actifs ou non "
            "(la liste ci-dessus ne contient que les actifs, plus les noms ajoutés)")
        self._on(self.all_team, "CheckedChanged", lambda s, e: self._update_users_enabled())
        add(self.all_team, top=2)

        def file_row(default_name, file_filter):
            """Text box + "…" button opening a Save dialog. Returns (box, button)."""
            row = WF.TableLayoutPanel()
            row.ColumnCount = 2
            row.RowCount = 1
            row.AutoSize = True
            row.ColumnStyles.Add(WF.ColumnStyle(WF.SizeType.Percent, 100.0))
            row.ColumnStyles.Add(WF.ColumnStyle(WF.SizeType.AutoSize))
            box = WF.TextBox()
            box.Font = ui_font
            box.Text = os.path.join(default_output_dir(), default_name)
            box.Anchor = WF.AnchorStyles.Left | WF.AnchorStyles.Right
            box.Margin = WF.Padding(0, px(1), px(4), 0)
            button = WF.Button()
            button.Text = "…"
            button.Font = ui_font
            button.Size = Size(px(32), box.Height + px(2))
            button.Margin = WF.Padding(0)
            self._on(button, "Click",
                     lambda s, e: self._browse_file(box, default_name, file_filter))
            row.Controls.Add(box, 0, 0)
            row.Controls.Add(button, 1, 0)
            add(row)
            return box, button

        label("Export Replicon (CSV)")
        self.output_box, browse = file_row("replicon.csv", "Fichiers CSV (*.csv)|*.csv|Tous les fichiers (*.*)|*.*")

        label("Fichier Excel transformé")
        self.xlsx_box, browse_xlsx = file_row("replicon.xlsx", "Classeurs Excel (*.xlsx)|*.xlsx")
        hint = WF.Label()
        hint.Text = "Laisser vide pour ne pas transformer."
        hint.Font = ui_font
        hint.ForeColor = Color.Gray
        hint.AutoSize = True
        add(hint, top=0)

        self.run_btn = WF.Button()
        self.run_btn.Text = "Lancer l'export"
        self.run_btn.Font = bold_font
        self.run_btn.Height = px(36)
        self._icon(self.run_btn, GLYPH_DOWNLOAD, px(18), Color.FromArgb(0, 95, 184))
        self._on(self.run_btn, "Click", lambda s, e: self._start_export())
        add(self.run_btn, top=14)

        # Open the exported files in their default program (Excel)
        open_row = WF.TableLayoutPanel()
        open_row.ColumnCount = 2
        open_row.RowCount = 1
        open_row.AutoSize = True
        open_row.ColumnStyles.Add(WF.ColumnStyle(WF.SizeType.Percent, 50.0))
        open_row.ColumnStyles.Add(WF.ColumnStyle(WF.SizeType.Percent, 50.0))
        open_buttons = []
        for column, (text, box, extension) in enumerate((
                ("Ouvrir le CSV", self.output_box, ".csv"),
                ("Ouvrir l'Excel", self.xlsx_box, ".xlsx"))):
            button = WF.Button()
            button.Text = text
            button.Font = ui_font
            icon = file_type_icon(extension)
            if icon is not None:
                self._set_image(button, icon)
            button.Height = px(30)
            button.Dock = WF.DockStyle.Fill
            button.Margin = WF.Padding(0, 0, px(2) if column == 0 else 0, 0)
            self._on(button, "Click", lambda s, e, b=box: self._open_file(b.Text))
            open_row.Controls.Add(button, column, 0)
            open_buttons.append(button)
        add(open_row, top=4)

        tools_row = WF.TableLayoutPanel()
        tools_row.ColumnCount = 2
        tools_row.RowCount = 1
        tools_row.AutoSize = True
        for _ in range(2):
            tools_row.ColumnStyles.Add(WF.ColumnStyle(WF.SizeType.Percent, 50.0))
        self.config_btn = WF.Button()
        self.config_btn.Text = "Configurer…"
        self._tooltip.SetToolTip(self.config_btn, "Voir ou modifier les adresses Replicon")
        self.update_btn = WF.Button()
        self.update_btn.Text = "Mises à jour"
        self._tooltip.SetToolTip(self.update_btn,
                                 f"Version {__version__} : vérifier s'il en existe une nouvelle")
        for column, (button, glyph) in enumerate(((self.config_btn, GLYPH_SETTINGS),
                                                  (self.update_btn, GLYPH_SYNC))):
            button.Font = ui_font
            button.Height = px(30)
            button.Dock = WF.DockStyle.Fill
            button.Margin = WF.Padding(0, 0, px(2) if column == 0 else 0, 0)
            self._icon(button, glyph, px(16))
            tools_row.Controls.Add(button, column, 0)
        self._on(self.config_btn, "Click", lambda s, e: self._edit_configuration())
        self._on(self.update_btn, "Click", lambda s, e: self.updater.check_in_background(manual=True))
        add(tools_row, top=4)

        self.result_label = WF.Label()
        self.result_label.Font = ui_font
        self.result_label.AutoSize = True
        self.result_label.MaximumSize = Size(px(self.PANEL_WIDTH - 30), 0)
        add(self.result_label, top=6)

        self.log_box = WF.TextBox()
        self.log_box.Multiline = True
        self.log_box.ReadOnly = True
        self.log_box.ScrollBars = WF.ScrollBars.Vertical
        self.log_box.Font = mono_font
        add(self.log_box, top=6, fill=True)

        self.inputs = [self.start_picker, self.end_picker, month_btn, self.slice_months,
                       self.user_list, self.team_btn, self.check_all,
                       self.add_user_box, self.add_user_btn,
                       self.all_team, self.output_box, browse, self.xlsx_box, browse_xlsx,
                       self.update_btn, self.config_btn] + open_buttons
        self.panel = panel
        self.scale = scale

        splitter = WF.Splitter()
        splitter.Dock = WF.DockStyle.Left
        splitter.Width = px(5)

        # ---- status bar -------------------------------------------------
        status = WF.StatusStrip()
        self.status_label = WF.ToolStripStatusLabel()
        self.status_label.Spring = True
        self.status_label.TextAlign = ContentAlignment.MiddleLeft
        self.status_label.Text = "Prêt"
        self.status_progress = WF.ToolStripProgressBar()
        self.status_progress.Style = WF.ProgressBarStyle.Marquee
        self.status_progress.MarqueeAnimationSpeed = 25
        self.status_progress.Visible = False
        status.Items.Add(self.status_label)
        status.Items.Add(self.status_progress)

        # ---- docking order ----------------------------------------------
        # WinForms docks from the highest index down to 0: status bar (full
        # width, bottom), left panel, splitter, toolbar (above the browser
        # only), then the browser fills what is left.
        for control in (status, panel, splitter, toolbar):
            form.Controls.Add(control)
        for index, control in enumerate((wv, toolbar, splitter, panel, status)):
            form.Controls.SetChildIndex(control, index)
        form.PerformLayout()

        # ---- browser events ---------------------------------------------
        self._on(wv, "NavigationStarting", lambda s, e: self._set_loading(True))
        self._on(wv, "NavigationCompleted", lambda s, e: self._set_loading(False))
        self._on(wv, "SourceChanged", lambda s, e: self._update_nav())

        # Ticks every second to show the elapsed time of the current step
        self.timer = WF.Timer()
        self.timer.Interval = 1000
        self._on(self.timer, "Tick", lambda s, e: self._refresh_status())
        self.timer.Start()

        # ---- icon and saved settings ------------------------------------
        try:
            form.Icon = load_icon()
        except Exception:
            traceback.print_exc()
        self._apply_settings(load_settings())
        self._show_setup(bool(SITE_ERROR))
        if SITE_ERROR:
            self.log(f"Configuration : {SITE_ERROR}")
        elif SITE_PATH:
            self.log(f"Configuration : {SITE_PATH}")

        from updater import Updater
        self.updater = Updater(
            APP_NAME, GITHUB_REPO, __version__, INSTALLER_NAME,
            os.path.join(data_dir(), "update.json"),
            quit_app=lambda: self.window.destroy(),   # safe from the updater's thread
            log=print, lang="fr", ask=self._ask_update)
        self.updater.start_daily_check(on_start=True)
        self._on(form, "FormClosing", lambda s, e: self._save_settings())

        self._update_nav()

    # -- settings ----------------------------------------------------

    def _set_current_month(self):
        from System import DateTime

        first, last = current_month_bounds()
        self.start_picker.Value = DateTime(first.year, first.month, first.day)
        self.end_picker.Value = DateTime(last.year, last.month, last.day)

    def _apply_settings(self, data):
        from System import DateTime
        from System.Drawing import Rectangle

        first, last = current_month_bounds()
        start = parse_iso_date(data.get("start"), first)
        end = parse_iso_date(data.get("end"), last)
        self.start_picker.Value = DateTime(start.year, start.month, start.day)
        self.end_picker.Value = DateTime(end.year, end.month, end.day)
        # "users" (list) replaces "user" (one name) saved by version 1.0.0
        checked = data.get("users")
        if checked is None:
            checked = [data["user"]] if data.get("user") else [u for u in [DEFAULT_USER] if u]
        team = data.get("team") or []
        self.extra_users = [n for n in (data.get("extra_users") or []) if isinstance(n, str) and n]
        self._set_team(team or [u for u in [DEFAULT_USER] if u], checked=checked)
        if not team and not SITE_ERROR:
            self._refresh_team()  # first launch: fill the list once, in the background
        self.all_team.Checked = bool(data.get("all_team_members", False))
        try:
            from System import Decimal
            self.slice_months.Value = Decimal(max(0, min(24, int(data.get("slice_months", 0)))))
        except (TypeError, ValueError):
            pass
        self._update_users_enabled()
        if data.get("output"):
            self.output_box.Text = data["output"]
        if "xlsx_output" in data:  # an empty value means "no transformation"
            self.xlsx_box.Text = data["xlsx_output"] or ""
        if data.get("panel_width"):
            self.panel.Width = int(data["panel_width"] * self.scale)

        win = data.get("window") or {}
        try:
            bounds = Rectangle(int(win["x"]), int(win["y"]), int(win["width"]), int(win["height"]))
            # Only restore a position that is still on a connected screen
            if any(screen.WorkingArea.IntersectsWith(bounds)
                   for screen in self.WF.Screen.AllScreens):
                self.form.StartPosition = self.WF.FormStartPosition.Manual
                self.form.Bounds = bounds
            if win.get("maximized"):
                self.form.WindowState = self.WF.FormWindowState.Maximized
        except (KeyError, TypeError, ValueError):
            pass

    # -- team (corporate directory) ---------------------------------

    def _slice_months(self):
        """NumericUpDown.Value is a .NET Decimal: convert it with .NET."""
        from System import Decimal
        return int(Decimal.ToInt32(self.slice_months.Value))

    def _checked_users(self):
        return [str(item) for item in self.user_list.CheckedItems]

    def _set_team(self, names, checked=None):
        """Fills the checkbox list: the team, then the names typed by hand,
        then any other ticked name. Keeps the current ticks unless `checked`
        is given."""
        self.team = [n for n in names if n]
        ticked = list(checked) if checked is not None else self._checked_users()
        entries = []
        for name in self.team + self.extra_users + ticked:
            if name and name not in entries:
                entries.append(name)
        self.user_list.Items.Clear()
        for name in entries:
            self.user_list.Items.Add(name, name in ticked)
        self._update_check_all()

    def _update_users_enabled(self):
        enabled = not self.all_team.Checked
        for control in (self.user_list, self.check_all, self.add_user_box, self.add_user_btn):
            control.Enabled = enabled

    def _update_check_all(self):
        total = self.user_list.Items.Count
        ticked = self.user_list.CheckedItems.Count
        CheckState = self.WF.CheckState
        self.check_all.CheckState = (CheckState.Unchecked if ticked == 0 else
                                     CheckState.Checked if ticked == total else
                                     CheckState.Indeterminate)

    def _toggle_all(self):
        tick = self.user_list.CheckedItems.Count < self.user_list.Items.Count
        for index in range(self.user_list.Items.Count):
            self.user_list.SetItemChecked(index, tick)
        self._update_check_all()

    @staticmethod
    def _normalize_user(text):
        """'doe,  jane' -> 'DOE, Jane'-style Replicon name ('LASTNAME, Firstname');
        None when there is no comma."""
        text = re.sub(r"\s+", " ", text or "").strip()
        if "," not in text:
            return None
        last, first = (part.strip() for part in text.split(",", 1))
        if not last or not first:
            return None
        return f"{last.upper()}, {first}"

    def _add_typed_user(self):
        name = self._normalize_user(self.add_user_box.Text)
        if not name:
            self._show_result("Nom attendu au format Replicon : NOM, Prénom", ok=False)
            return
        if name not in self.team and name not in self.extra_users:
            self.extra_users.append(name)
        self._set_team(self.team, checked=self._checked_users() + [name])
        self.add_user_box.Text = ""
        self._save_settings()

    def _add_user_key(self, _sender, args):
        if args.KeyCode == self.WF.Keys.Enter:
            args.SuppressKeyPress = True
            self._add_typed_user()

    def _user_list_key(self, _sender, args):
        if args.KeyCode != self.WF.Keys.Delete:
            return
        item = self.user_list.SelectedItem
        name = str(item) if item is not None else ""
        if name in self.extra_users:
            self.extra_users.remove(name)
            self._set_team(self.team, checked=[n for n in self._checked_users() if n != name])
            self._save_settings()
        elif name:
            self._show_result("Seuls les noms ajoutés à la main peuvent être retirés", ok=False)

    def _open_file(self, path):
        path = (path or "").strip()
        if not path:
            self._show_result("Aucun fichier indiqué", ok=False)
        elif not os.path.isfile(path):
            self._show_result(f"Fichier introuvable : {os.path.basename(path)}", ok=False)
        else:
            try:
                os.startfile(path)  # opens with the default program (Excel)
            except OSError as exc:
                self._show_result(f"Ouverture impossible : {exc}", ok=False)

    def _refresh_team(self):
        """Reads you and your direct reports from the directory, in a
        background thread (needs the company network or VPN)."""
        if getattr(self, "_team_loading", False):
            return
        self._team_loading = True
        self.team_btn.Enabled = False
        self.log("Mise à jour de l'équipe depuis l'annuaire...")

        def work():
            try:
                me, reports = fetch_team_from_directory()
                names = [me] + reports
                server = _directory_server_found[0] if _directory_server_found else None
                self.log(f"Équipe : {me} et {len(reports)} collaborateur(s) direct(s) "
                         f"(annuaire : {server or 'domaine du PC'})")

                def done():
                    self._set_team(names)
                    self._save_settings()
                self.post(done)
            except Exception as exc:
                self.log(f"Annuaire indisponible : {exc}")
                traceback.print_exc()
            finally:
                def unlock():
                    self._team_loading = False
                    self.team_btn.Enabled = not self.busy
                self.post(unlock)

        threading.Thread(target=work, daemon=True).start()

    def _save_settings(self):
        def iso(value):
            return date(value.Year, value.Month, value.Day).isoformat()

        form = self.form
        maximized = form.WindowState == self.WF.FormWindowState.Maximized
        bounds = form.RestoreBounds if form.WindowState != self.WF.FormWindowState.Normal \
            else form.Bounds
        save_settings({
            "start": iso(self.start_picker.Value),
            "end": iso(self.end_picker.Value),
            "users": self._checked_users(),
            "team": list(self.team),
            "extra_users": list(self.extra_users),
            "all_team_members": bool(self.all_team.Checked),
            "slice_months": self._slice_months(),
            "output": self.output_box.Text.strip(),
            "xlsx_output": self.xlsx_box.Text.strip(),
            "panel_width": round(self.panel.Width / self.scale),
            "window": {
                "x": bounds.X, "y": bounds.Y,
                "width": bounds.Width, "height": bounds.Height,
                "maximized": bool(maximized),
            },
        })

    def _on(self, target, event, handler):
        """Subscribes a Python function to a .NET event, never letting an
        exception escape into WinForms."""
        def safe(sender, args):
            try:
                handler(sender, args)
            except Exception:
                traceback.print_exc()
        binding = getattr(target, event)
        binding += safe  # pythonnet subscribes in the += operator
        self._handlers.append(safe)

    # -- thread helpers ----------------------------------------------

    def post(self, fn):
        """Runs fn on the UI thread (safe to call from any thread)."""
        from System import Action

        if self.form is None or self.form.IsDisposed:
            return

        def safe():
            try:
                fn()
            except Exception:
                traceback.print_exc()

        try:
            self.form.BeginInvoke(Action(safe))
        except Exception:
            pass

    # -- browser toolbar ---------------------------------------------

    def _core(self):
        return self.wv.CoreWebView2

    def _go_back(self):
        if self.wv.CanGoBack:
            self.wv.GoBack()

    def _go_forward(self):
        if self.wv.CanGoForward:
            self.wv.GoForward()

    def _reload_or_stop(self):
        if self.loading:
            self.wv.Stop()
            self._set_loading(False)
        else:
            self.wv.Reload()

    def _address_key(self, _sender, args):
        if args.KeyCode != self.WF.Keys.Enter:
            return
        args.SuppressKeyPress = True
        url = self.address.Text.strip()
        if not url:
            return
        if "://" not in url:
            url = "https://" + url
        if self._core() is not None:
            self._core().Navigate(url)

    def _set_loading(self, loading):
        self.loading = loading
        self.reload_btn.Text = "✕" if loading else "↻"
        self._tooltip.SetToolTip(self.reload_btn, "Arrêter" if loading else "Actualiser")
        self.page_progress.Visible = loading
        self._update_nav()
        self._refresh_status()

    def _update_nav(self):
        self.back_btn.Enabled = bool(self.wv.CanGoBack)
        self.fwd_btn.Enabled = bool(self.wv.CanGoForward)
        source = self.wv.Source
        if source is not None and not self.address.Focused:
            self.address.Text = str(source)

    # -- status ------------------------------------------------------

    def _refresh_status(self):
        if self.busy and self.step:
            elapsed = int(time.time() - self.step_t0)
            text = f"{self.step} ({elapsed} s)"
        elif self.loading:
            text = "Chargement de la page…"
        else:
            text = "Prêt"
        self.status_label.Text = text
        self.status_progress.Visible = self.busy or self.loading

    def log(self, message):
        """Thread-safe: appends to the log and shows it as the current step."""
        line = f"{datetime.now():%H:%M:%S}  {message}"
        print(line)

        def update():
            self.log_box.AppendText(line + "\r\n")
            self.step = message
            self.step_t0 = time.time()
            self._refresh_status()

        self.post(update)

    # -- export ------------------------------------------------------

    def _browse_file(self, box, default_name, file_filter):
        dialog = self.WF.SaveFileDialog()
        folder, name = os.path.split(box.Text.strip())
        dialog.InitialDirectory = folder or default_output_dir()
        dialog.FileName = name or default_name
        dialog.Filter = file_filter
        if dialog.ShowDialog(self.form) == self.WF.DialogResult.OK:
            box.Text = dialog.FileName

    def _show_result(self, text, ok):
        self.result_label.Text = text
        self.result_label.ForeColor = (
            self.Color.FromArgb(30, 132, 73) if ok else self.Color.FromArgb(192, 57, 43)
        )

    def _start_export(self):
        if self.busy:
            self._stop_export()
            return

        def to_date(value):
            return date(value.Year, value.Month, value.Day)

        try:
            params = build_params(
                to_date(self.start_picker.Value),
                to_date(self.end_picker.Value),
                self._checked_users(),
                self.all_team.Checked,
                self.output_box.Text,
                self.xlsx_box.Text,
                self._slice_months(),
            )
        except ValueError as exc:
            self._show_result(str(exc), ok=False)
            return

        self._save_settings()
        self._hook_download_panel()
        self.busy = True
        self.result_label.Text = ""
        for control in self.inputs:
            control.Enabled = False
        self.run_btn.Text = "Arrêter l'export"
        self._icon(self.run_btn, GLYPH_STOP, int(18 * self.scale), self.Color.FromArgb(192, 57, 43))
        STOP.clear()
        threading.Thread(target=self._worker, args=(params,), daemon=True).start()

    def _stop_export(self):
        if STOP.is_set():
            return
        self.log("Arrêt demandé...")
        self.run_btn.Enabled = False         # until the export has really stopped
        threading.Thread(target=request_stop, daemon=True).start()

    def _worker(self, params):
        ok = False
        try:
            run_export(params, self.log)
            ok = True
        except Exception as exc:
            if STOP.is_set():
                self.log("Export arrêté")
                ok = None
            else:
                self.log(f"ERREUR : {exc}")
                traceback.print_exc()
        user = params.get("signed_in_user")
        if user:
            self.post(lambda: self._remember_user(user))
        self.post(lambda: self._finish(ok))

    def _remember_user(self, user):
        """Adds the signed-in user found in Replicon to the list, ticked."""
        if user not in self.team:
            self._set_team(self.team + [user], checked=self._checked_users() + [user])
            self._save_settings()

    # -- configuration (site.json) ----------------------------------

    def _show_setup(self, visible):
        for control in self.setup_controls:
            control.Visible = visible
        if visible:
            self._show_result("Configuration requise : voir en haut du panneau", ok=False)

    def _apply_configuration(self, data, source):
        try:
            path = replicon_site.save(data)
        except (OSError, ValueError) as exc:
            self._show_result(f"Configuration refusée : {exc}", ok=False)
            return
        apply_site(reload=True)
        _directory_server_found.clear()
        if SITE_ERROR:
            self._show_result(f"Configuration incomplète : {SITE_ERROR}", ok=False)
            return
        self.code_box.Text = ""
        self._show_setup(False)
        self._show_result("Configuration importée", ok=True)
        self.log(f"Configuration importée ({source}) : {path}")
        if self._core() is not None:
            self._core().Navigate(SSO_URL)     # open Replicon right away
        if not self.team:
            self._refresh_team()

    def _edit_configuration(self):
        """Dialog to type the values one by one (pre-filled; the company name
        is guessed from the PC when there is none yet)."""
        WF = self.WF
        from System.Drawing import Color, Size

        current = {}
        if SITE_PATH:
            try:
                current = replicon_site.read_file(SITE_PATH)
            except (OSError, ValueError):
                current = {}
        values, _ = replicon_site.complete(current)
        guess, source = ("", "")
        if not values["company"]:
            guess, source = replicon_site.guess_company()
        detected_tenant = replicon_site.entra_tenant_id()
        width = int(380 * self.scale)

        dialog = WF.Form()
        dialog.Text = "Configuration Replicon"
        dialog.FormBorderStyle = WF.FormBorderStyle.FixedDialog
        dialog.MaximizeBox = dialog.MinimizeBox = False
        dialog.ShowInTaskbar = False
        dialog.StartPosition = WF.FormStartPosition.CenterParent
        dialog.AutoSize = True
        dialog.AutoSizeMode = WF.AutoSizeMode.GrowAndShrink
        dialog.Padding = WF.Padding(int(12 * self.scale))
        dialog.Font = self.result_label.Font

        layout = WF.TableLayoutPanel()
        layout.AutoSize = True
        layout.ColumnCount = 1
        dialog.Controls.Add(layout)

        def add(control, top=0):
            control.Margin = WF.Padding(0, int(top * self.scale), 0, int(2 * self.scale))
            layout.RowCount += 1
            layout.Controls.Add(control, 0, layout.RowCount - 1)
            return control

        def text(value, bold=False, gray=False):
            label = WF.Label()
            label.Text = value
            label.AutoSize = True
            label.MaximumSize = Size(width, 0)
            if bold:
                label.Font = self.run_btn.Font
            if gray:
                label.ForeColor = Color.Gray
            return label

        def box(value, lines=1):
            field = WF.TextBox()
            field.Text = value or ""
            field.Width = width
            if lines > 1:
                field.Multiline = True
                field.WordWrap = True
                field.Height = field.Height * lines
            return field

        add(text("Entreprise", bold=True))
        company = add(box(values["company"] or guess))
        add(text(f"Déduite de ce PC ({source}) : à vérifier." if guess else
                 "Telle qu'elle apparaît dans les adresses Replicon : "
                 "https://eu3.replicon.com/<entreprise>/…", gray=True))
        add(text("Adresse du rapport", bold=True), top=8)
        report = add(box(values["report_url"], lines=3))
        add(text("Copiée depuis la page du rapport : "
                 "https://<région>-reports.replicon.com/r/reports/RunReport.aspx?ReportUri=…",
                 gray=True))
        add(text("Étiquette de confidentialité (facultatif)", bold=True), top=8)
        label_id = add(box(current.get("sensitivity_label_id", "")))
        add(text("Identifiant de l'étiquette à poser sur le fichier Excel ; vide : aucune.",
                 gray=True))
        add(text("Tenant de l'étiquette (facultatif)", bold=True), top=8)
        tenant = add(box(current.get("sensitivity_tenant_id", "")))
        add(text(f"Vide : détecté sur ce PC ({detected_tenant or 'non trouvé'}).", gray=True))
        add(text("Serveur d'annuaire (facultatif)", bold=True), top=8)
        directory = add(box(current.get("directory_server", "")))
        tried = [server for server in directory_servers() if server] if not AD_SERVER else []
        add(text("Pour la liste d'équipe. Vide : détecté"
                 + (f" ({', '.join(tried)}, puis domaine du PC)." if tried else
                    " (domaine du PC).")
                 + " Exemple : corp.exemple.com", gray=True))
        preview = add(text("", gray=False), top=10)
        error = add(text(""))
        error.ForeColor = Color.FromArgb(192, 57, 43)

        def collect():
            data = {key: current[key] for key in ("sso_url", "home_url_pattern") if current.get(key)}
            data.update({
                "company": company.Text.strip(),
                "report_url": re.sub(r"\s+", "", report.Text),
                "sensitivity_label_id": label_id.Text.strip(),
                "sensitivity_tenant_id": tenant.Text.strip(),
                "directory_server": directory.Text.strip(),
            })
            return data

        def refresh(*_):
            settings, problem = replicon_site.complete(collect())
            preview.Text = (f"Connexion : {settings['sso_url']}" if settings["sso_url"]
                            else "Connexion : (entreprise et adresse du rapport nécessaires)")
            return problem

        buttons = WF.FlowLayoutPanel()
        buttons.AutoSize = True
        buttons.FlowDirection = WF.FlowDirection.RightToLeft
        buttons.Anchor = WF.AnchorStyles.Right
        cancel = WF.Button()
        cancel.Text = "Annuler"
        cancel.DialogResult = WF.DialogResult.Cancel
        save = WF.Button()
        save.Text = "Enregistrer"
        copy = WF.Button()
        copy.Text = "Copier le code"
        self._tooltip.SetToolTip(copy, "Copier le code de configuration de ces valeurs, "
                                       "à envoyer à vos collègues (canal interne)")
        self._icon(copy, GLYPH_COPY, int(16 * self.scale))
        for button in (cancel, save, copy):
            button.AutoSize = True
            buttons.Controls.Add(button)
        copy.Margin = WF.Padding(0, copy.Margin.Top, int(24 * self.scale), copy.Margin.Bottom)
        add(buttons, top=6)
        dialog.AcceptButton, dialog.CancelButton = save, cancel

        def on_copy(_sender, _args):
            """Copies the code of the values shown (shared values only, nothing personal)."""
            problem = refresh()
            if problem:
                error.ForeColor = Color.FromArgb(192, 57, 43)
                error.Text = f"Configuration incomplète : {problem}"
                return
            try:
                WF.Clipboard.SetText(replicon_site.encode_code(collect()))
            except Exception as exc:
                error.ForeColor = Color.FromArgb(192, 57, 43)
                error.Text = f"Copie impossible : {exc}"
                return
            error.ForeColor = Color.FromArgb(30, 132, 73)
            error.Text = "Code copié : collez-le dans un canal interne (Teams)."
            self.log("Code de configuration copié dans le presse-papiers")

        self._on(copy, "Click", on_copy)

        def on_save(_sender, _args):
            problem = refresh()
            if problem:
                error.ForeColor = Color.FromArgb(192, 57, 43)
                error.Text = f"Configuration incomplète : {problem}"
                return
            dialog.DialogResult = WF.DialogResult.OK

        self._on(save, "Click", on_save)
        for field in (company, report):
            self._on(field, "TextChanged", refresh)
        refresh()

        if dialog.ShowDialog(self.form) == WF.DialogResult.OK:
            self._apply_configuration(collect(), "saisie")
        dialog.Dispose()

    def _import_code(self):
        try:
            data = replicon_site.decode_code(self.code_box.Text)
        except ValueError as exc:
            self._show_result(f"Code refusé : {exc}", ok=False)
            return
        self._apply_configuration(data, "code")

    def _import_file(self):
        dialog = self.WF.OpenFileDialog()
        dialog.Filter = "Configuration (site.json)|*.json|Tous les fichiers (*.*)|*.*"
        if dialog.ShowDialog(self.form) != self.WF.DialogResult.OK:
            return
        try:
            data = replicon_site.read_file(dialog.FileName)
        except (OSError, ValueError) as exc:
            self._show_result(f"Fichier refusé : {exc}", ok=False)
            return
        self._apply_configuration(data, os.path.basename(dialog.FileName))

    # -- update offer -------------------------------------------------

    def _ask_update(self, latest, fetch_notes):
        """Called from the updater's thread: shows the dialog on the window's
        thread and waits for the answer ("install", "page" or "later")."""
        answer, done = ["later"], threading.Event()

        def show():
            try:
                answer[0] = self._update_dialog(latest, fetch_notes)
            finally:
                done.set()

        self.post(show)
        done.wait()
        return answer[0]

    def _update_dialog(self, latest, fetch_notes):
        WF = self.WF
        from System.Drawing import Color, Size

        width = int(460 * self.scale)
        dialog = WF.Form()
        dialog.Text = "Mise à jour disponible"
        dialog.FormBorderStyle = WF.FormBorderStyle.FixedDialog
        dialog.MaximizeBox = dialog.MinimizeBox = False
        dialog.ShowInTaskbar = False
        dialog.StartPosition = WF.FormStartPosition.CenterParent
        dialog.AutoSize = True
        dialog.AutoSizeMode = WF.AutoSizeMode.GrowAndShrink
        dialog.Padding = WF.Padding(int(12 * self.scale))
        dialog.Font = self.result_label.Font
        try:
            dialog.Icon = load_icon()
        except Exception:
            pass

        layout = WF.TableLayoutPanel()
        layout.AutoSize = True
        layout.ColumnCount = 1
        dialog.Controls.Add(layout)

        def add(control, top=0):
            control.Margin = WF.Padding(0, int(top * self.scale), 0, int(2 * self.scale))
            layout.RowCount += 1
            layout.Controls.Add(control, 0, layout.RowCount - 1)
            return control

        title = WF.Label()
        title.Text = f"{APP_NAME} {latest} est disponible."
        title.Font = self.run_btn.Font
        title.AutoSize = True
        add(title)
        detail = WF.Label()
        detail.Text = (f"Vous avez la version {__version__}. L'installation télécharge la "
                       f"nouvelle version, l'installe et redémarre l'application.")
        detail.AutoSize = True
        detail.MaximumSize = Size(width, 0)
        add(detail, top=4)

        notes_box = WF.TextBox()
        notes_box.Multiline = True
        notes_box.ReadOnly = True
        notes_box.ScrollBars = WF.ScrollBars.Vertical
        notes_box.Font = self.log_box.Font
        notes_box.Size = Size(width, int(240 * self.scale))
        notes_box.Visible = False
        add(notes_box, top=8)

        page_link = WF.LinkLabel()
        page_link.Text = "Ouvrir la version sur GitHub"
        page_link.AutoSize = True
        add(page_link, top=4)

        buttons = WF.FlowLayoutPanel()
        buttons.AutoSize = True
        buttons.FlowDirection = WF.FlowDirection.RightToLeft
        buttons.Anchor = WF.AnchorStyles.Right
        later = WF.Button()
        later.Text = "Plus tard"
        later.DialogResult = WF.DialogResult.Cancel
        install = WF.Button()
        install.Text = "Installer et redémarrer"
        install.DialogResult = WF.DialogResult.OK
        self._icon(install, GLYPH_DOWNLOAD, int(16 * self.scale), Color.FromArgb(0, 95, 184))
        notes_btn = WF.Button()
        notes_btn.Text = "Afficher les nouveautés"
        for button in (later, install, notes_btn):
            button.AutoSize = True
            buttons.Controls.Add(button)
        notes_btn.Margin = WF.Padding(0, notes_btn.Margin.Top, int(24 * self.scale),
                                      notes_btn.Margin.Bottom)
        add(buttons, top=8)
        dialog.AcceptButton, dialog.CancelButton = install, later

        choice = ["later"]
        loaded = [False]

        def show_notes(_sender, _args):
            if notes_box.Visible:                  # second click: hide them again
                notes_box.Visible = False
                notes_btn.Text = "Afficher les nouveautés"
                return
            notes_box.Visible = True
            notes_btn.Text = "Masquer les nouveautés"
            if loaded[0]:
                return
            loaded[0] = True
            notes_box.Text = "Chargement des nouveautés…"

            def fetch():
                try:
                    text = fetch_notes() or "(pas de notes pour cette version)"
                except Exception as exc:
                    loaded[0] = False              # allow another try
                    text = (f"Impossible de récupérer les nouveautés ({exc}).\r\n"
                            f"Utilisez « Ouvrir la version sur GitHub ».")
                text = text.replace("\r\n", "\n").replace("\n", "\r\n")

                def update():
                    if not dialog.IsDisposed:
                        notes_box.Text = text
                        notes_box.SelectionStart = 0
                self.post(update)

            threading.Thread(target=fetch, daemon=True).start()

        def open_page(_sender, _args):
            choice[0] = "page"
            dialog.DialogResult = WF.DialogResult.Abort   # closes the dialog

        self._on(notes_btn, "Click", show_notes)
        self._on(page_link, "LinkClicked", open_page)

        result = dialog.ShowDialog(self.form)
        dialog.Dispose()
        if result == WF.DialogResult.OK:
            return "install"
        return choice[0] if result == WF.DialogResult.Abort else "later"

    def _icon(self, button, glyph, size, color=None):
        """Icon from Windows' icon font before the button's text; nothing if
        the font is missing."""
        from System.Drawing import SystemColors
        image = glyph_icon(glyph, size, color if color is not None else SystemColors.ControlText)
        if image is not None:
            self._set_image(button, image)

    def _set_image(self, button, image):
        """Icon before the text, the pair centred as one block.

        With both alignments on MiddleCenter, WinForms centres the icon and
        the text each on its own, so the pair drifts sideways depending on
        the text's length. Both are aligned left instead, and a left padding
        that centres the measured block is recomputed whenever the button
        changes size or font. Buttons that size themselves to their content
        (AutoSize) need no padding."""
        WF = self.WF
        from System.Drawing import ContentAlignment, Size

        button.Image = image
        button.TextImageRelation = WF.TextImageRelation.ImageBeforeText
        if button.AutoSize:
            return
        centres = self.__dict__.setdefault("_centre_fns", {})
        key = button.GetHashCode()
        if key in centres:                   # image swapped (export / stop)
            centres[key]()
            return
        button.ImageAlign = ContentAlignment.MiddleLeft
        button.TextAlign = ContentAlignment.MiddleLeft
        gap = int(4 * self.scale)       # between the icon and the text

        def centre(*_):
            try:
                text = WF.TextRenderer.MeasureText(button.Text, button.Font, Size(10000, 1000),
                                                   WF.TextFormatFlags.NoPadding)
                block = button.Image.Width + gap + text.Width
                border = int(3 * self.scale)        # the button's own frame
                left = max(0, (button.ClientSize.Width - block) // 2 - border)
                if button.Padding.Left != left:
                    button.Padding = WF.Padding(left, 0, 0, 0)
            except Exception:
                traceback.print_exc()

        for event in ("SizeChanged", "FontChanged", "TextChanged"):
            self._on(button, event, centre)
        centres[key] = centre
        centre()

    def _hook_download_panel(self):
        """While an export runs, closes Edge's download panel as soon as it
        opens (between slices too), instead of only at the end."""
        if getattr(self, "_download_panel_hooked", False):
            return
        core = self.wv.CoreWebView2
        if core is None:
            return

        def on_changed(sender, _args):
            if self.busy and sender.IsDefaultDownloadDialogOpen:
                sender.CloseDefaultDownloadDialog()

        try:
            self._on(core, "IsDefaultDownloadDialogOpenChanged", on_changed)
            self._download_panel_hooked = True
        except Exception:  # older WebView2 without this event
            traceback.print_exc()

    def _close_download_panel(self):
        """Closes Edge's "Téléchargements" panel, which stays open in the
        corner when the file was captured through Playwright."""
        try:
            core = self.wv.CoreWebView2
            if core is not None and core.IsDefaultDownloadDialogOpen:
                core.CloseDefaultDownloadDialog()
        except Exception:  # older WebView2 without this API: leave it
            traceback.print_exc()

    def _finish(self, ok):
        self._close_download_panel()
        self.busy = False
        self.step = ""
        self.run_btn.Text = "Lancer l'export"
        self.run_btn.Enabled = True
        self._icon(self.run_btn, GLYPH_DOWNLOAD, int(18 * self.scale), self.Color.FromArgb(0, 95, 184))
        for control in self.inputs:
            control.Enabled = True
        self._update_users_enabled()
        if ok is None:
            self._show_result("Export arrêté", ok=False)
        else:
            self._show_result("Export terminé" if ok else "Échec, voir le journal", ok)
        self._refresh_status()


# ------------------------------------------------------------------
# Icon (embedded .ico, 16 to 64 px)
# ------------------------------------------------------------------

APP_USER_MODEL_ID = "tirlibibi17.RepliconExport"


def load_icon():
    import clr  # pythonnet; already loaded by pywebview in the app
    clr.AddReference("System.Drawing")
    from System import Convert
    from System.Drawing import Icon
    from System.IO import MemoryStream

    return Icon(MemoryStream(Convert.FromBase64String(ICON_ICO_B64)))


def set_taskbar_identity():
    """Without this, the taskbar groups the app under python.exe and shows
    the Python icon instead of the window's icon."""
    try:
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(APP_USER_MODEL_ID)
    except Exception:
        pass


ICON_ICO_B64 = (
    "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"
    "9fn/AcVl2pwfd6mwAAAAAElFTkSuQmCC"
)


# Shown instead of Replicon until the configuration is imported
SETUP_HTML = """<!DOCTYPE html><html lang="fr"><head><meta charset="utf-8">
<style>body{font:15px "Segoe UI",sans-serif;max-width:640px;margin:48px auto;line-height:1.5}
code{background:#8882;padding:1px 4px;border-radius:3px}</style></head><body>
<h2>Configuration requise</h2>
<p>Replicon Export a besoin des adresses Replicon de votre entreprise.</p>
<ol><li>Demandez le <b>code de configuration</b> (il commence par <code>RX1-</code>) à un
collègue qui utilise déjà l'application : <b>Configurer…</b>, puis <b>Copier le code</b>.</li>
<li>Collez-le dans la zone <b>Configuration requise</b>, en haut à gauche, puis cliquez sur
<b>Importer le code</b>. Ou importez un fichier <code>site.json</code>, ou saisissez les
valeurs une à une (<b>Saisir les valeurs…</b>).</li></ol>
<p>Replicon s'ouvre ensuite ici.</p></body></html>"""


# ------------------------------------------------------------------
# Main
# ------------------------------------------------------------------

def redirect_output_to_log():
    """The packaged exe has no console: sys.stdout and sys.stderr are None,
    and traceback.print_exc() would fail. Send both to a log file instead."""
    if sys.stdout is not None and sys.stderr is not None:
        return
    try:
        log = open(os.path.join(data_dir(), "replicon.log"), "a",
                   encoding="utf-8", buffering=1)
        log.write(f"\n===== {APP_NAME} {__version__} - {datetime.now():%Y-%m-%d %H:%M:%S}\n")
        sys.stdout = sys.stdout or log
        sys.stderr = sys.stderr or log
    except OSError:
        pass


SELFTEST_CSV = (
    "Nom d'utilisateur,Date d'entrée,Nom de l'activité,Type d'absence,Nom du projet,"
    "Code du projet,Heures travaillées,Heures d'absences,Commentaires\n"
    "\"TEST, Ressource\",5 janvier 2026,01 - Heures standard,,Projet test,P001,\"7,33\",,\n"
    "\"TEST, Ressource\",6 janvier 2026,,Congés,,,,\"3,67\",\n"
)


def self_test(report_path):
    """Checks that everything the app needs is present, without opening a
    window. Used by the release build on the source and on the packaged exe.
    Writes a report and returns the exit code (0 = all checks passed)."""
    import tempfile

    lines, failed = [], False

    def check(name, fn):
        nonlocal failed
        try:
            detail = fn()
            lines.append(f"OK    {name}" + (f" ({detail})" if detail else ""))
        except Exception as exc:
            failed = True
            lines.append(f"FAIL  {name}: {exc!r}")

    def transform():
        from replicon_transform import transform_file
        import openpyxl
        folder = tempfile.mkdtemp()
        csv_path = os.path.join(folder, "replicon.csv")
        xlsx_path = os.path.join(folder, "replicon.xlsx")
        with open(csv_path, "w", encoding="utf-8") as f:
            f.write(SELFTEST_CSV)
        summary = transform_file(csv_path, xlsx_path)
        sheets = openpyxl.load_workbook(xlsx_path).sheetnames
        assert sheets[:2] == ["Saisies", "Projets"], sheets
        return summary

    def playwright_driver():
        # Starts Playwright's bundled driver (no browser is needed)
        node_before = _child_processes("node.exe")
        with sync_playwright() as pw:
            # "Arrêter l'export" shuts this process down to end a stuck wait
            pid = _driver_pid(pw, node_before)
            assert pid, "driver process not found (Playwright internals changed?)"
            return f"chromium API {'ok' if pw.chromium else 'missing'}, driver pid {pid}"

    def webview2_backend():
        from webview.platforms import edgechromium
        for attr in ("on_download_starting", "on_webview_ready"):
            assert hasattr(edgechromium.EdgeChrome, attr), f"EdgeChrome.{attr} missing"
        return "pywebview EdgeChrome hooks present"

    def icon():
        load_icon()
        return "icon decoded"

    check("Transformation Excel", transform)
    check("Pilote Playwright", playwright_driver)
    check("WebView2 (pywebview)", webview2_backend)
    check("Icône (.NET)", icon)

    def updater_module():
        from updater import parse_version
        assert parse_version("v1.2.3") == (1, 2, 3)
        return "updater"

    check("Mises à jour", updater_module)

    def configuration_code():
        sample = {"company": "Exemple", "report_url":
                  "https://eu3-reports.replicon.com/r/reports/RunReport.aspx?ReportUri=x"}
        decoded = replicon_site.decode_code(replicon_site.encode_code(sample))
        assert replicon_site.complete(decoded)[0]["sso_url"].startswith("https://eu3.replicon.com/Exemple/")
        return "code RX1"

    check("Code de configuration", configuration_code)

    def directory_library():
        # Only loads the library: the build machine is not on the company network
        import clr
        clr.AddReference("System.DirectoryServices")
        from System.DirectoryServices import DirectorySearcher  # noqa: F401
        return "System.DirectoryServices"

    check("Annuaire (.NET)", directory_library)

    lines.insert(0, f"{APP_NAME} {__version__} self-test: {'FAILED' if failed else 'passed'}")
    with open(report_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")
    print("\n".join(lines))
    return 1 if failed else 0


def main():
    redirect_output_to_log()
    if len(sys.argv) >= 2 and sys.argv[1] == "--selftest":
        report = sys.argv[2] if len(sys.argv) >= 3 else "selftest.txt"
        sys.exit(self_test(report))

    webview.settings["ALLOW_DOWNLOADS"] = True
    if "REMOTE_DEBUGGING_PORT" in webview.settings:
        webview.settings["REMOTE_DEBUGGING_PORT"] = DEBUG_PORT

    # Extra WebView2 startup options, read by WebView2 from this variable.
    # The debugging port is repeated here in case the variable takes
    # precedence over pywebview's own arguments.
    #   msSingleSignOnOSForPrimaryAccountIsShared: sign in to Microsoft Entra
    #   with the Windows work account, as Edge does. This sends the device
    #   identity to the identity provider, which can then skip the MFA prompt.
    browser_args = [f"--remote-debugging-port={DEBUG_PORT}"]
    if USE_WINDOWS_ACCOUNT_SSO:
        browser_args.append("--enable-features=msSingleSignOnOSForPrimaryAccountIsShared")
    os.environ["WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS"] = " ".join(browser_args)

    patch_webview2_downloads()
    set_taskbar_identity()

    window = webview.create_window(
        f"{APP_NAME} {__version__}", SSO_URL or None, html=None if SSO_URL else SETUP_HTML,
        width=1650, height=950, min_size=(1000, 600),
    )
    ui = NativeUi(window)
    window.events.before_show += lambda *_: ui.install()

    webview.start(gui="edgechromium", private_mode=False, storage_path=storage_dir())


if __name__ == "__main__":
    main()

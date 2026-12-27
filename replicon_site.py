"""
Company-specific settings for Replicon Export, kept out of the code.

site.json holds only what is the same for everyone in a company:

    {
      "company": "YourCompany",                  required
      "report_url": "https://eu3-reports...",     required
      "sensitivity_label_id": "",                 optional
      "sensitivity_tenant_id": "",                optional (detected when empty)
      "directory_server": ""                      optional (detected when empty)
    }

Everything else is derived or detected:
  * sign-in address and home page: from the company name, and the region
    (eu3, na2...) taken from the report address;
  * the signed-in user: read in Replicon's footer during the export;
  * the team list: Active Directory, found from the Windows domain or the
    sign-in address (corp.<domain>, <domain>) when directory_server is empty;
  * the client certificate: picked automatically when only one fits;
  * the label's tenant: the PC's Microsoft Entra registration.
Older keys (sso_url, home_url_pattern, default_user, certificate_hosts,
certificate_issuer_hint, directory_server, directory_base_dn,
sensitivity_tenant_id) are still read and win over what is derived.

The app reads site.json from the first of these places that has one:
  1. next to replicon_app.py (or RepliconExport.exe)
  2. %LOCALAPPDATA%\\RepliconExport\\site.json
The app's setup section writes it to the second place, from a configuration
code (one line of text, see encode_code) or from a file.

    py replicon_site.py --code     prints the configuration code of site.json
"""

import base64
import json
import os
import re
import sys
import zlib

FILE_NAME = "site.json"
CODE_PREFIX = "RX1-"     # configuration code format, version 1

# Keys kept in site.json (what is shared) and every key the app uses
SHARED_KEYS = ("company", "report_url", "sensitivity_label_id",
               "sensitivity_tenant_id",   # tenant: detected when absent, kept when given
               "directory_server")        # detected when absent, kept when given
DEFAULTS = {
    "company": "",
    "report_url": "",
    "sensitivity_label_id": "",
    # derived when empty, may be set explicitly
    "sso_url": "",
    "home_url_pattern": "",
    "default_user": "",
    "certificate_hosts": [],
    "certificate_issuer_hint": "",
    "directory_server": "",
    "directory_base_dn": "",
    "sensitivity_tenant_id": "",
}


# ------------------------------------------------------------------
# Locations
# ------------------------------------------------------------------

def _app_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def user_path():
    local = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    return os.path.join(local, "RepliconExport", FILE_NAME)


def candidate_paths():
    return [os.path.join(_app_dir(), FILE_NAME), user_path()]


# ------------------------------------------------------------------
# Derivation
# ------------------------------------------------------------------

def region_of(report_url):
    """'https://eu3-reports.replicon.com/...' -> 'eu3'."""
    match = re.match(r"https?://([a-z0-9]+)-reports\.replicon\.com/", report_url or "", re.I)
    return match.group(1).lower() if match else ""


def company_of(sso_url):
    """'https://eu3.replicon.com/Acme/saml2/...' -> 'Acme' (for older files)."""
    match = re.match(r"https?://[^/]+/([^/]+)/", sso_url or "")
    return match.group(1) if match else ""


def entra_tenant_id():
    """Microsoft Entra tenant of this PC (joined or registered), or ''."""
    try:
        import winreg
    except ImportError:
        return ""
    places = [
        (winreg.HKEY_LOCAL_MACHINE, r"SYSTEM\CurrentControlSet\Control\CloudDomainJoin\JoinInfo"),
        (winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows NT\CurrentVersion\WorkplaceJoin\JoinInfo"),
    ]
    for root, path in places:
        try:
            with winreg.OpenKey(root, path) as key:
                for i in range(winreg.QueryInfoKey(key)[0]):
                    with winreg.OpenKey(key, winreg.EnumKey(key, i)) as entry:
                        tenant = str(winreg.QueryValueEx(entry, "TenantId")[0]).strip("{} ")
                        if re.fullmatch(r"[0-9a-fA-F-]{36}", tenant):
                            return tenant.lower()
        except OSError:
            continue
    return ""


def _windows_upn():
    """Sign-in name of the Windows user, e.g. 'jane.doe@example.com', or ''."""
    try:
        import ctypes
        size = ctypes.c_ulong(512)
        buffer = ctypes.create_unicode_buffer(size.value)
        # 8 = NameUserPrincipal
        if ctypes.windll.secur32.GetUserNameExW(8, buffer, ctypes.byref(size)):
            return buffer.value
    except (AttributeError, OSError):
        pass
    return ""


def _entra_tenant_name():
    """Display name of the PC's Microsoft Entra tenant (joined PCs), or ''."""
    try:
        import winreg
        path = r"SYSTEM\CurrentControlSet\Control\CloudDomainJoin\TenantInfo"
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, path) as key:
            for i in range(winreg.QueryInfoKey(key)[0]):
                with winreg.OpenKey(key, winreg.EnumKey(key, i)) as entry:
                    name = str(winreg.QueryValueEx(entry, "DisplayName")[0]).strip()
                    if name:
                        return name
    except (ImportError, OSError):
        pass
    return ""


def _domain_label(domain):
    """'corp.example.com' -> 'Example' (the part before the top-level domain)."""
    labels = [part for part in (domain or "").lower().split(".") if part]
    if len(labels) < 2:
        return ""
    label = labels[-2]
    return label[:1].upper() + label[1:]


def guess_company():
    """Best guess of the company name from this PC: (name, source) or ('', '').

    Replicon's company name is usually the company's short name, which the
    PC knows from its Microsoft Entra tenant, the user's sign-in address or
    the Windows domain. It is only a guess: Replicon may spell it otherwise,
    so the user confirms it in the configuration dialog."""
    tenant = _entra_tenant_name()
    if tenant:
        return re.sub(r"[^A-Za-z0-9-]", "", tenant.split()[0]), "tenant Microsoft Entra"
    upn = _windows_upn()
    if "@" in upn:
        name = _domain_label(upn.split("@", 1)[1])
        if name:
            return name, "adresse de connexion Windows"
    name = _domain_label(os.environ.get("USERDNSDOMAIN", ""))
    if name:
        return name, "domaine Windows"
    return "", ""


def complete(data):
    """All settings, derived values filled in. Returns (settings, error or None)."""
    settings = dict(DEFAULTS)
    for key, default in DEFAULTS.items():
        value = data.get(key, default)
        settings[key] = default if value is None else value
    if isinstance(settings["certificate_hosts"], str):
        settings["certificate_hosts"] = [settings["certificate_hosts"]]
    for key in ("company", "report_url", "sso_url", "home_url_pattern",
                "sensitivity_label_id", "sensitivity_tenant_id"):
        settings[key] = str(settings[key]).strip()

    if not settings["company"]:
        settings["company"] = company_of(settings["sso_url"])
    region = region_of(settings["report_url"])
    if not settings["sso_url"] and settings["company"] and region:
        settings["sso_url"] = (f"https://{region}.replicon.com/{settings['company']}"
                               f"/saml2/sp-sso/post?global=1")
    settings["home_derived"] = not settings["home_url_pattern"]
    if not settings["home_url_pattern"] and settings["company"]:
        settings["home_url_pattern"] = f"**/{settings['company']}/home/**"
    if settings["sensitivity_label_id"] and not settings["sensitivity_tenant_id"]:
        settings["sensitivity_tenant_id"] = entra_tenant_id()

    missing = []
    if not settings["report_url"]:
        missing.append("report_url")
    elif not region and not data.get("sso_url"):
        missing.append("report_url (adresse ...-reports.replicon.com attendue)")
    if not settings["company"] and not data.get("sso_url"):
        missing.append("company")
    error = f"valeurs manquantes : {', '.join(missing)}" if missing else None
    return settings, error


# ------------------------------------------------------------------
# Loading and saving
# ------------------------------------------------------------------

def load():
    """Returns (settings with every key, path used or None, error or None)."""
    for path in candidate_paths():
        if not os.path.isfile(path):
            continue
        try:
            with open(path, encoding="utf-8") as f:
                data = json.load(f)
        except (OSError, ValueError) as exc:
            return complete({})[0], path, f"{path} : {exc}"
        if not isinstance(data, dict):
            return complete({})[0], path, f"{path} : objet JSON attendu"
        settings, error = complete(data)
        return settings, path, (f"{path} : {error}" if error else None)
    return complete({})[0], None, "site.json introuvable : importez la configuration."


def shared_part(data):
    """What goes in site.json and in the configuration code: the shared keys,
    plus sso_url / home_url_pattern only when they differ from what the
    company and region give. Values the app detects by itself (user,
    certificate) are left out: they would only lengthen the code, and
    default_user is personal."""
    shared = {key: data[key] for key in SHARED_KEYS if data.get(key)}
    if not shared.get("company") and data.get("sso_url"):
        shared["company"] = company_of(data["sso_url"])
    derived, _ = complete(dict(shared))
    for key in ("sso_url", "home_url_pattern"):
        if data.get(key) and data[key] != derived.get(key):
            shared[key] = data[key]
    return shared


def save(data, path=None):
    """Validates data and writes site.json (default: %LOCALAPPDATA%). Returns the path."""
    _, error = complete(data)
    if error:
        raise ValueError(error)
    path = path or user_path()
    os.makedirs(os.path.dirname(path), exist_ok=True)
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(shared_part(data), f, ensure_ascii=False, indent=2)
        f.write("\n")
    os.replace(tmp, path)
    return path


def read_file(path):
    """Reads a site.json chosen by the user (any location)."""
    with open(path, encoding="utf-8-sig") as f:
        data = json.load(f)
    if not isinstance(data, dict):
        raise ValueError("objet JSON attendu")
    return data


# ------------------------------------------------------------------
# Configuration code: one line of text to paste
# ------------------------------------------------------------------

def encode_code(data):
    """site.json content -> 'RX1-...' (compressed JSON, URL-safe base64)."""
    raw = json.dumps(shared_part(data), ensure_ascii=False, separators=(",", ":"))
    packed = base64.urlsafe_b64encode(zlib.compress(raw.encode("utf-8"), 9))
    return CODE_PREFIX + packed.decode("ascii").rstrip("=")


def decode_code(code):
    """'RX1-...' -> dict. Raises ValueError with a readable message."""
    code = re.sub(r"\s+", "", code or "")
    if not code.startswith(CODE_PREFIX):
        raise ValueError(f"le code doit commencer par {CODE_PREFIX}")
    body = code[len(CODE_PREFIX):]
    try:
        raw = zlib.decompress(base64.urlsafe_b64decode(body + "=" * (-len(body) % 4)))
        data = json.loads(raw.decode("utf-8"))
    except (ValueError, zlib.error):
        raise ValueError("code illisible (incomplet ou mal copié ?)")
    if not isinstance(data, dict):
        raise ValueError("code illisible")
    return data


SETTINGS, PATH, ERROR = load()


def reload():
    """Re-reads site.json after an import; updates SETTINGS, PATH, ERROR."""
    global SETTINGS, PATH, ERROR
    SETTINGS, PATH, ERROR = load()
    return SETTINGS, PATH, ERROR


if __name__ == "__main__":
    if sys.argv[1:] == ["--code"]:
        if ERROR or not PATH:
            sys.exit(ERROR)
        print(encode_code(read_file(PATH)))
    else:
        print(__doc__)

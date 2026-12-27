# Replicon Export

Exports Replicon timesheet reports and turns them into an Excel workbook.

A Windows app with Replicon embedded in its window (Microsoft Edge WebView2).
You set the period and the users on the left, click **Lancer l'export**, and
the app runs the report, downloads the Excel export as CSV and builds a
workbook with Excel tables.

It drives Replicon's French interface and expects a timesheet report with
the columns listed under [Report](#report). Your company's Replicon
addresses go in a `site.json` file (see [Configuration](#configuration)):
none is in the code.

This is a personal tool, not affiliated with Deltek or Replicon.

## Download

Builds are on the [Releases](../../releases) page (no Python needed):

- **RepliconExport-Setup-x.y.z.exe**: installer. Installs for the current
  user without admin rights, adds a Start menu shortcut and an uninstaller
  (Settings > Apps).
- **RepliconExport-portable-x.y.z.zip**: portable version. Unzip it anywhere
  and run `RepliconExport.exe`.

The Microsoft Edge WebView2 runtime is required. It comes with Windows 10
and 11. The installer is not code-signed: Windows SmartScreen may warn on
first install (*More info* > *Run anyway*).

### Updates

The installed version checks for a new release at startup and then once a
day while it stays open, and **Mises à jour** checks at once (it shows the
running version). When a new version is out, a dialog offers to install it (**Installer et redémarrer**) or to
wait; **Afficher les nouveautés** shows the release notes in the dialog, and
a link opens the release on GitHub.
The button's tooltip shows the running version (also in the window title).
Installing downloads the installer, checks it against the `SHA256SUMS.txt`
file published with the release, installs it with your previous choices and
restarts the app. The portable version opens the release page instead.

## Configuration

The app needs your company's Replicon addresses. They are the same for
everyone in the company, so one person sets them up and shares them.

**Joining colleagues** (the usual case): ask a colleague who already uses
the app for the **configuration code**. They click **Configurer…**
then **Copier le code**, which copies a single line starting with `RX1-`, and post it in an internal
channel (Teams, not anywhere public). On first launch, paste it in the
**Configuration requise** box at the top of the left panel and click
**Importer le code**; Replicon opens. **Importer un fichier…** does the same
with a `site.json` file.

**First person in a company**: click **Saisir les valeurs…** (or
**Configurer…** later) and fill in the dialog. The company name is guessed
from the PC (its Microsoft Entra tenant, the Windows sign-in address or the
Windows domain) and the dialog shows the sign-in address it gives, to check
before saving; Replicon may spell the company otherwise, so the guess is
never used without that check. You can also write `site.json` by hand from
[`site.example.json`](site.example.json), next to `RepliconExport.exe` (or
`replicon_app.py`) or in `%LOCALAPPDATA%\RepliconExport\`:

| Key | Required | What |
|---|---|---|
| `company` | yes | Company name as it appears in Replicon addresses: `https://eu3.replicon.com/<company>/...` |
| `report_url` | yes | Address of the report page (`https://<region>-reports.replicon.com/r/reports/RunReport.aspx?ReportUri=...`), copied from the browser |
| `sensitivity_label_id` | no | Microsoft Purview label added to the Excel file (see [Excel workbook](#excel-workbook)) |
| `sensitivity_tenant_id` | no | Tenant of that label; detected from the PC's Microsoft Entra registration when empty |
| `directory_server` | no | Active Directory server for the team list, e.g. `corp.example.com`; detected when empty (see below) |

Everything else is derived or detected:

- sign-in and home addresses: from `company` and the region (`eu3`,
  `na2`...) in `report_url`;
- the signed-in user, when no user is ticked: read in Replicon's footer
  ("Session ouverte en tant que : ...");
- the team list: Active Directory. The app tries the Windows domain if the
  PC has one, then `corp.<domain>` and `<domain>` from the Windows sign-in
  address (`jane.doe@example.com`: `corp.example.com`, `example.com`). PCs
  joined to Microsoft Entra rather than to the Windows domain need this; if
  none answers, set `directory_server`;
- the client certificate: picked automatically when only one fits.

Older keys still work and win over what is derived: `sso_url`,
`home_url_pattern`, `default_user`, `certificate_hosts`,
`certificate_issuer_hint`, `directory_base_dn`.
`site.json` is in `.gitignore`: it is never committed. The configuration
code holds only the shared keys (nothing personal) and is just a compressed
copy of them, not encrypted: share it inside the company only.
`py replicon_site.py --code` prints it too.

## Report

The app opens the report at `report_url`, sets the **Utilisateur** and
**Date d'entrée** filters and clicks **Exporter vers Excel**. The export must
contain these columns: `Nom d'utilisateur`, `Date d'entrée`,
`Nom de l'activité`, `Type d'absence`, `Nom du projet`, `Code du projet`,
`Heures travaillées`, `Heures d'absences`, `Commentaires`; optionally
`Description du projet`, `Type d'entrée de tâche Time & Expense`,
`Chef de projet`.

## Using the app

- **Left panel**: start and end dates (**Mois en cours** sets the current
  month), user or **Toute l'équipe**, the CSV export file and the Excel file
  to build (leave it empty to skip the transformation).
- **Découper par tranches de N mois**: Replicon truncates reports with too
  many lines (a year of a whole team, say). With N > 0, a longer period is
  exported in calendar-month slices (1 Jan - 31 Dec in 3 months: one report
  per quarter), then the slices are joined into the CSV file before the
  Excel transformation. 0: no slicing. The filters are set once: Replicon
  keeps them after an export, so the next slices only change the dates (the
  report is reloaded for a slice only if the user filter was reset).
- **Users**: a checkbox list of you and your direct reports, read from
  Active Directory (as the signed-in Windows user) on first launch and saved
  in `settings.json`. Tick one or more people; one person uses Replicon's
  quick user search, several use "Sélectionner des utilisateurs
  spécifiques". With nobody ticked, the export is for the person signed in
  to Replicon. **↻** refreshes the list; it needs the company network or VPN.
  **Tout cocher** ticks or unticks every name in the list. The list holds
  your active team only: for anyone else (a former team member, another
  team), type the name as Replicon shows it, `LASTNAME, Firstname`, and
  click **Ajouter**; typed names stay in the list (select one and press
  **Delete** to remove it). **Toute l'équipe** is different: no user filter,
  so everyone visible in Replicon who entered time, active or not.
- **Arrêter l'export**: while an export runs, the export button stops it,
  even in the middle of a wait (page, user list, download). The embedded
  browser and the Replicon session stay as they are.
- **Ouvrir le CSV / Ouvrir l'Excel**: open the exported files in their
  default program.
- **Configurer…**: view or change the Replicon settings; **Copier le code**
  in that dialog copies the configuration code for colleagues. **Mises à
  jour**: checks for a new version (see [Updates](#updates)).
- **Right**: Replicon itself, with back, forward, reload or stop (✕ while a
  page loads) and an address bar. Log in there once; the session is kept.
- **Bottom**: the current step and how long it has been running. Replicon
  is slow, so the timer shows that the app is still working.

The client certificate is chosen automatically when only one fits, and the
app signs in with the Windows work account as Edge
does (Microsoft Entra), which usually skips the MFA prompt when the app is
installed or started with the system Python.

## Excel workbook

| Table        | Contents                                                        |
|--------------|-----------------------------------------------------------------|
| `Saisies`    | One row per time entry: Ressource, Date, Semaine, Type (Travail or Absence), Code, Nom, Heures, Jours, Commentaire. Total row on Jours. |
| `Projets`    | One row per project code: name, description, entry type, project manager, total hours and days. |
| `Conversion` | Hours to days. A full day is 7 h or 7.33 h depending on the contract (0, 3.5, 3.67, 7, 7.33). Add a row for any new value. |
| `Parametres` | Fallback hours per day, source file, generation time.           |

If your company requires a sensitivity label before editing Office files,
set `sensitivity_label_id` and `sensitivity_tenant_id` in `site.json`: the
workbook then carries that label and Excel does not ask. To find the IDs,
label any workbook in Excel, rename a copy to `.zip` and open
`docMetadata/LabelInfo.xml` (`id`, and `siteId` for the tenant). Only labels
that do not encrypt can be applied this way.

To run the transformation alone:

```
py replicon_transform.py replicon.csv replicon.xlsx
```

## Files

| Where                                   | What                                  |
|-----------------------------------------|---------------------------------------|
| `%LOCALAPPDATA%\RepliconExport\site.json`     | Company settings (or next to the exe)  |
| `%LOCALAPPDATA%\RepliconExport\settings.json` | Options, panel width, window position |
| `%LOCALAPPDATA%\RepliconExport\webview\`      | Embedded browser profile (Replicon session) |
| `%LOCALAPPDATA%\RepliconExport\replicon.log`  | Log of the packaged app               |
| `Documents\Replicon Export\`            | Default folder for the CSV and Excel files (packaged app) |

Uninstalling keeps these files.

## Run from source

Requirements: Windows 10 or 11, Python 3.10+.

```
pip install -r requirements.txt
py replicon_app.py
```

From source, the default output folder is the script's folder.

## Build

GitHub Actions builds the app on every push to `main` (artifact
`RepliconExport-...`, kept 7 days) and when a tag such as `v1.0.0` is pushed
or a release is published on GitHub; for a release it attaches the
installer and the portable zip. It runs a self-test on the built exe that
checks the Excel transformation, Playwright's driver, the WebView2 and
directory libraries and the icon. The installer script is
`installer/replicon.iss` ([Inno Setup](https://jrsoftware.org/isinfo.php) 6).

### Release notes

Each release lists its changes, taken from the commit history, then the
changes of every earlier release of the same major version
(`tools/release_notes.py`). There is no need to click *Generate release
notes* when publishing: the *Release notes* workflow fills the text in.
Anything written by hand on the release page is kept under *Notes*. To
refresh an existing release: *Actions* > *Release notes* > *Run workflow*,
with its tag.

### Publish a release from a PC

```
tools\release.bat            # next patch version: v1.0.3 -> v1.0.4
tools\release.bat -Minor     # v1.0.3 -> v1.1.0
tools\release.bat 2.0.0      # chosen version
```

The script checks that you are on `main` with everything committed and in
sync with GitHub, runs the self-test, shows the changes since the last
version and asks for confirmation. It then pushes the tag; GitHub Actions
builds and publishes the release. With [GitHub CLI](https://cli.github.com)
(`gh`) installed and signed in, it follows the build and prints the release
address. Options: `-SkipSelfTest`, `-NoWait`, `-Yes` (no confirmation).

To build it yourself:

```
pip install -r requirements.txt pyinstaller
pyinstaller --noconfirm --onedir --noconsole --icon replicon.ico --name RepliconExport --collect-data playwright --collect-data webview --collect-data pythonnet --collect-data clr_loader --hidden-import webview.platforms.edgechromium --hidden-import webview.platforms.winforms --hidden-import replicon_transform --hidden-import replicon_site replicon_app.py
dist\RepliconExport\RepliconExport.exe --selftest check.txt
```

`check.txt` lists each check as OK or FAIL.

## License

[MIT](LICENSE)

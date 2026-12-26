"""
Company-specific settings for Replicon Export, kept out of the code.

The app reads site.json from the first of these places that has one:
  1. next to replicon_app.py (or RepliconExport.exe)
  2. %LOCALAPPDATA%\\RepliconExport\\site.json

Copy site.example.json there as site.json and fill in your values. Only the
three Replicon addresses are required; every other feature turns itself off
when its value is empty.
"""

import json
import os
import sys

FILE_NAME = "site.json"

# key -> (default, description)
KEYS = {
    "sso_url": ("", "Replicon sign-in address (company SSO), opened first"),
    "home_url_pattern": ("", "Address of the Replicon home page once signed in (glob)"),
    "report_url": ("", "Address of the timesheet report (RunReport.aspx?ReportUri=...)"),
    "default_user": ("", "User ticked on first launch, Replicon format 'LASTNAME, Firstname'"),
    "certificate_hosts": ([], "Hosts whose client certificate is chosen automatically"),
    "certificate_issuer_hint": ("", "Text of the certificate issuer to pick when several fit"),
    "directory_server": ("", "Active Directory server for the team list (empty: off)"),
    "directory_base_dn": ("", "Where to search for users in the directory"),
    "sensitivity_label_id": ("", "Microsoft Purview label added to the Excel file (empty: off)"),
    "sensitivity_tenant_id": ("", "Microsoft Entra tenant of that label"),
}
REQUIRED = ("sso_url", "home_url_pattern", "report_url")


def _app_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def candidate_paths():
    local = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    return [os.path.join(_app_dir(), FILE_NAME),
            os.path.join(local, "RepliconExport", FILE_NAME)]


def load():
    """Returns (settings dict with every key, path used or None, error or None)."""
    settings = {key: default for key, (default, _) in KEYS.items()}
    for path in candidate_paths():
        if not os.path.isfile(path):
            continue
        try:
            with open(path, encoding="utf-8") as f:
                data = json.load(f)
        except (OSError, ValueError) as exc:
            return settings, path, f"{path} : {exc}"
        if not isinstance(data, dict):
            return settings, path, f"{path} : objet JSON attendu"
        for key, (default, _) in KEYS.items():
            value = data.get(key, default)
            settings[key] = value if value is not None else default
        if isinstance(settings["certificate_hosts"], str):
            settings["certificate_hosts"] = [settings["certificate_hosts"]]
        missing = [key for key in REQUIRED if not settings[key]]
        error = f"{path} : valeurs manquantes : {', '.join(missing)}" if missing else None
        return settings, path, error
    return settings, None, ("site.json introuvable. Copiez site.example.json dans "
                            + " ou ".join(candidate_paths()) + " et complétez-le.")


SETTINGS, PATH, ERROR = load()

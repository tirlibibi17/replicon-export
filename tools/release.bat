@echo off
rem Publishes a Replicon Export release. See tools\release.ps1.
rem The .bat wrapper avoids PowerShell's script execution policy on locked-down PCs.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0release.ps1" %*

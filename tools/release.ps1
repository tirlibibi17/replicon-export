<#
.SYNOPSIS
  Publie une version de Replicon Export depuis ce PC.

.DESCRIPTION
  Crée le tag vX.Y.Z sur le commit courant de main et le pousse sur GitHub.
  GitHub Actions construit alors l'installeur et la version portable, puis
  publie la release avec les deux fichiers. Le script suit ce build et
  affiche l'adresse de la release.

  Vérifications avant de publier : branche main, aucune modification non
  commitée, à jour avec GitHub, tag inexistant, self-test réussi.

.EXAMPLE
  tools\release.bat              # version suivante : v1.0.3 -> v1.0.4
.EXAMPLE
  tools\release.bat -Minor       # v1.0.3 -> v1.1.0
.EXAMPLE
  tools\release.bat 2.0.0        # version choisie
#>
param(
    [string]$Version,
    [switch]$Minor,
    [switch]$Major,
    [switch]$SkipSelfTest,
    [switch]$NoWait,
    [switch]$Yes
)

# "Continue" : avec "Stop", Windows PowerShell 5.1 traite comme une erreur
# fatale tout message que git ou gh écrit sur stderr (progression d'un push,
# par exemple). Chaque commande est vérifiée par son code de sortie.
$ErrorActionPreference = "Continue"
Set-Location (Split-Path $PSScriptRoot -Parent)   # racine du dépôt

function Fail([string]$message) {
    Write-Host "ERREUR : $message" -ForegroundColor Red
    exit 1
}

function Step([string]$message) {
    Write-Host ""
    Write-Host "== $message" -ForegroundColor Cyan
}

# Lance git et arrête le script si la commande échoue
function Invoke-Git {
    $output = & git @args 2>&1 | ForEach-Object { "$_" }
    if ($LASTEXITCODE -ne 0) { Fail "git $($args -join ' ') : $($output -join ' ')" }
    return $output
}

# ------------------------------------------------------------------
# 1. État du dépôt
# ------------------------------------------------------------------
Step "Vérification du dépôt"

if (-not (Get-Command git -ErrorAction SilentlyContinue)) { Fail "git est introuvable." }

$branch = (Invoke-Git rev-parse --abbrev-ref HEAD).Trim()
if ($branch -ne "main") { Fail "branche courante '$branch' : passez sur main (git checkout main)." }

$dirty = Invoke-Git status --porcelain
if ($dirty) {
    Write-Host ($dirty -join "`n")
    Fail "des modifications ne sont pas commitées."
}

Invoke-Git fetch --tags origin | Out-Null
$behind = [int](Invoke-Git rev-list --count HEAD..origin/main)
$ahead = [int](Invoke-Git rev-list --count origin/main..HEAD)
if ($behind -gt 0) { Fail "GitHub a $behind commit(s) de plus que ce PC : faites un git pull d'abord." }

# ------------------------------------------------------------------
# 2. Numéro de version
# ------------------------------------------------------------------
$last = Invoke-Git tag --list "v*" --sort=-v:refname | Select-Object -First 1

if (-not $Version) {
    if (-not $last) {
        $Version = "1.0.0"
    } else {
        $parts = $last.TrimStart("v").Split(".") | ForEach-Object { [int]$_ }
        if ($Major)     { $Version = "$($parts[0] + 1).0.0" }
        elseif ($Minor) { $Version = "$($parts[0]).$($parts[1] + 1).0" }
        else            { $Version = "$($parts[0]).$($parts[1]).$($parts[2] + 1)" }
    }
}
$Version = $Version.TrimStart("v")
if ($Version -notmatch '^\d+\.\d+\.\d+$') { Fail "version '$Version' invalide (format attendu : 1.2.3)." }
$tag = "v$Version"
if (Invoke-Git tag --list $tag) { Fail "le tag $tag existe déjà." }

# ------------------------------------------------------------------
# 3. Self-test local (mêmes vérifications que le build GitHub)
# ------------------------------------------------------------------
if (-not $SkipSelfTest) {
    Step "Self-test"
    $python = if (Get-Command py -ErrorAction SilentlyContinue) { "py" } else { "python" }
    $report = Join-Path $env:TEMP "replicon-selftest.txt"
    & $python replicon_app.py --selftest $report | Out-Null
    $code = $LASTEXITCODE
    if (Test-Path $report) { Get-Content $report | Write-Host }
    if ($code -ne 0) { Fail "le self-test a échoué (relancez avec -SkipSelfTest pour passer outre)." }
}

# ------------------------------------------------------------------
# 4. Récapitulatif et confirmation
# ------------------------------------------------------------------
Step "Release $tag"
$commit = (Invoke-Git log -1 --format="%h %s").Trim()
Write-Host "Version précédente : $(if ($last) { $last } else { 'aucune' })"
Write-Host "Nouvelle version   : $tag"
Write-Host "Commit             : $commit"
if ($ahead -gt 0) { Write-Host "Commits à pousser  : $ahead (main sera poussé avant le tag)" }
if ($last) {
    Write-Host "Changements depuis $last :"
    Invoke-Git log --format="  - %s" "$last..HEAD" | Write-Host
}

if (-not $Yes) {
    $answer = Read-Host "Publier $tag sur GitHub ? (o/N)"
    if ($answer -notmatch '^(o|oui|y|yes)$') { Write-Host "Annulé."; exit 0 }
}

# ------------------------------------------------------------------
# 5. Tag et push
# ------------------------------------------------------------------
Step "Publication"
if ($ahead -gt 0) { Invoke-Git push origin main | Out-Null }
Invoke-Git tag -a $tag -m "Replicon Export $tag" | Out-Null
$pushOutput = & git push origin $tag 2>&1 | ForEach-Object { "$_" }
if ($LASTEXITCODE -ne 0) {
    & git tag -d $tag 2>&1 | Out-Null   # pas de tag local orphelin si le push échoue
    Fail "push du tag impossible : $($pushOutput -join ' ')"
}
Write-Host "Tag $tag poussé : GitHub Actions construit et publie la release."

$repoUrl = ((Invoke-Git remote get-url origin).Trim() -replace '\.git$', '')
$actionsUrl = "$repoUrl/actions"
$releaseUrl = "$repoUrl/releases/tag/$tag"

# ------------------------------------------------------------------
# 6. Suivi du build (si GitHub CLI est installé et connecté)
# ------------------------------------------------------------------
$gh = Get-Command gh -ErrorAction SilentlyContinue
if ($NoWait -or -not $gh) {
    if (-not $gh) { Write-Host "GitHub CLI (gh) absent : suivez le build sur $actionsUrl" }
    Write-Host "La release sera ici une fois le build terminé : $releaseUrl"
    exit 0
}

Step "Build GitHub Actions"
$runId = $null
for ($i = 0; $i -lt 20 -and -not $runId; $i++) {
    Start-Sleep -Seconds 3
    $runId = & gh run list --workflow build.yml --branch $tag --limit 1 --json databaseId --jq ".[0].databaseId" 2>$null
}
if (-not $runId) {
    Write-Host "Build introuvable pour l'instant : suivez-le sur $actionsUrl"
    Write-Host "Release : $releaseUrl"
    exit 0
}

& gh run watch $runId --exit-status --interval 10
if ($LASTEXITCODE -ne 0) {
    Fail "le build a échoué. Détails : $repoUrl/actions/runs/$runId (le tag $tag reste en place ; supprimez-le avec : git push --delete origin $tag ; git tag -d $tag)"
}

Write-Host ""
Write-Host "Release publiée : $releaseUrl" -ForegroundColor Green
& gh release view $tag --json assets --jq ".assets[].name" 2>$null | ForEach-Object { Write-Host "  - $_" }

<#
  Verify-Catalog.ps1 - proves every entry in catalog/apps.json is real.

  Structural checks (ids unique, bundles resolve, licences consistent) run
  anywhere. The winget existence check needs Windows with winget installed;
  it is skipped elsewhere unless a shim is supplied via COSA_WINGET_PATH.

  Usage:
    pwsh -NoProfile -File tools/Verify-Catalog.ps1
    pwsh -NoProfile -File tools/Verify-Catalog.ps1 -StructureOnly
#>

[CmdletBinding()]
param(
  [switch]$StructureOnly,
  [string]$CatalogPath
)

$ErrorActionPreference = "Stop"
Set-StrictMode -Version Latest

$Root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
. (Join-Path $Root "lib/Cosa.Common.ps1")
. (Join-Path $Root "lib/Cosa.Winget.ps1")
. (Join-Path $Root "lib/Cosa.Catalog.ps1")
. (Join-Path $Root "lib/Cosa.Ui.ps1")

if (-not $CatalogPath) { $CatalogPath = Join-Path $Root "catalog/apps.json" }

$tempLogs = Join-Path ([System.IO.Path]::GetTempPath()) "cosa_verify_logs"
Initialize-CosaLog -LogsDir $tempLogs -QuietConsole | Out-Null

$problems = @()
$warnings = @()

Write-Host ""
Write-Host "Verifying $CatalogPath" -ForegroundColor Cyan
Write-Host ""

$catalog = Import-CosaCatalog -Path $CatalogPath
Write-Host ("  {0} apps, {1} bundles" -f $catalog.Apps.Count, $catalog.Bundles.Count)

# ----------------------------
# Structure
# ----------------------------
Write-Host ""
Write-Host "Structure" -ForegroundColor Cyan

$byId = @{}
$byWingetId = @{}
foreach ($a in $catalog.Apps) {
  if ($byId.ContainsKey($a.id)) { $problems += "duplicate catalog id $($a.id): $($a.name)" }
  $byId[$a.id] = $a
  $key = $a.wingetId.ToLowerInvariant()
  if ($byWingetId.ContainsKey($key)) { $problems += "duplicate wingetId $($a.wingetId)" }
  $byWingetId[$key] = $a

  if ([string]::IsNullOrWhiteSpace($a.name))     { $problems += "app $($a.id) has no name" }
  if ([string]::IsNullOrWhiteSpace($a.category)) { $problems += "$($a.name) has no category" }
  if ([string]::IsNullOrWhiteSpace($a.license))  { $problems += "$($a.name) has no licence" }
  if ([string]::IsNullOrWhiteSpace($a.description)) { $warnings += "$($a.name) has no description" }

  $isProprietary = ($a.license -eq "Proprietary")
  if ($isProprietary -and $a.openSource) { $problems += "$($a.name): licence Proprietary but openSource=true" }
  if (-not $isProprietary -and -not $a.openSource) { $problems += "$($a.name): openSource=false but licence '$($a.license)'" }
}
Write-Host "  ids unique, fields present" -ForegroundColor DarkGray

foreach ($b in $catalog.Bundles) {
  if ($b.apps.Count -eq 0) { $problems += "bundle '$($b.id)' is empty" }
  foreach ($id in $b.apps) {
    if (-not $byWingetId.ContainsKey($id.ToLowerInvariant())) {
      $problems += "bundle '$($b.id)' references '$id', which is not in the catalog"
    }
  }
}
Write-Host "  bundle references resolve" -ForegroundColor DarkGray

# ----------------------------
# winget existence
# ----------------------------
$checked = 0
$dead = @()

if ($StructureOnly) {
  Write-Host ""
  Write-Host "Skipping winget checks (-StructureOnly)." -ForegroundColor DarkYellow
}
elseif (-not (Test-CosaWinget)) {
  Write-Host ""
  Write-Host "Skipping winget checks: winget is not available on this machine." -ForegroundColor DarkYellow
  Write-Host "Run this on Windows to confirm every id still resolves." -ForegroundColor DarkGray
}
else {
  Write-Host ""
  Write-Host ("Resolving {0} ids against the winget source" -f $catalog.Apps.Count) -ForegroundColor Cyan
  Write-Host ""
  foreach ($a in $catalog.Apps) {
    $checked++
    Write-Host ("  [{0,3}/{1}] {2}" -f $checked, $catalog.Apps.Count, (Format-CosaCell $a.name 34)) -NoNewline
    $exists = $false
    try { $exists = Test-CosaPackageExists -WingetId $a.wingetId } catch { $exists = $false }
    if ($exists) {
      Write-Host "ok" -ForegroundColor Green
    } else {
      Write-Host "NOT FOUND" -ForegroundColor Red
      $dead += $a
      $problems += "wingetId does not resolve: $($a.wingetId) ($($a.name))"
    }
  }
}

# ----------------------------
# Report
# ----------------------------
Write-Host ""
Write-Host ("─" * 70) -ForegroundColor DarkGray

if ($warnings.Count -gt 0) {
  Write-Host ""
  Write-Host ("{0} warning(s):" -f $warnings.Count) -ForegroundColor DarkYellow
  foreach ($w in $warnings) { Write-Host ("  - " + $w) -ForegroundColor DarkYellow }
}

if ($problems.Count -eq 0) {
  Write-Host ""
  Write-Host "Catalog is valid." -ForegroundColor Green
  if ($checked -gt 0) { Write-Host ("All {0} winget ids resolve." -f $checked) -ForegroundColor Green }
  Write-Host ""
  exit 0
}

Write-Host ""
Write-Host ("{0} problem(s):" -f $problems.Count) -ForegroundColor Red
foreach ($p in $problems) { Write-Host ("  - " + $p) -ForegroundColor Red }

if ($dead.Count -gt 0) {
  Write-Host ""
  Write-Host "Fix these by searching for the current id:" -ForegroundColor Yellow
  foreach ($d in $dead) {
    Write-Host ("  winget search """ + $d.name + """") -ForegroundColor DarkGray
  }
}
Write-Host ""
exit 1

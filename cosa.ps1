<#
  COSA - Curated Open Source Apps
  A winget front end that installs a curated set of Windows apps.

  Interactive:   powershell -ExecutionPolicy Bypass -File .\cosa.ps1
  Scripted:      .\cosa.ps1 -Install "VideoLAN.VLC,GIMP.GIMP" -Yes
                 .\cosa.ps1 -Bundle basics -Yes
                 .\cosa.ps1 -List
#>

[CmdletBinding()]
param(
  # Comma-separated winget ids or catalog numbers to install, then exit.
  [string]$Install,
  # Comma-separated winget ids or catalog numbers to uninstall, then exit.
  [string]$Uninstall,
  # Update everything COSA installed, then exit.
  [switch]$Update,
  # Install a bundle by id (basics, dev, media, privacy), then exit.
  [string]$Bundle,
  # Print the catalog with live status and exit.
  [switch]$List,
  # Skip confirmation prompts in scripted mode.
  [switch]$Yes,
  # Use the plain numbered menu instead of the full-screen UI.
  [switch]$Simple,
  # Do not attempt to relaunch elevated.
  [switch]$NoElevate,
  # Set internally when relaunching through UAC; stops an elevation loop.
  [switch]$Elevated,
  # Print the version and exit.
  [switch]$ShowVersion
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$CosaVersion = "1.0.0"

# ----------------------------
# Paths
# ----------------------------
$Root = $PSScriptRoot
if (-not $Root) { $Root = Split-Path -Parent $MyInvocation.MyCommand.Path }
if (-not $Root) { $Root = (Get-Location).Path }

$LibDir      = Join-Path $Root "lib"
$CatalogPath = Join-Path $Root "catalog/apps.json"
$DataDir     = Join-Path $Root "data"
$LogsDir     = Join-Path $Root "logs"
$StatePath   = Join-Path $DataDir "state.json"

foreach ($f in @("Cosa.Common.ps1", "Cosa.Winget.ps1", "Cosa.Catalog.ps1", "Cosa.State.ps1", "Cosa.Ui.ps1")) {
  $p = Join-Path $LibDir $f
  if (-not (Test-Path $p)) {
    Write-Host "COSA is missing $f. Re-extract the release folder, keeping lib\ next to cosa.ps1." -ForegroundColor Red
    exit 2
  }
  . $p
}

if ($ShowVersion) { Write-Host $CosaVersion; exit 0 }

# Windows PowerShell 5.1 defaults the console to the OEM code page, which
# renders the box-drawing and ellipsis characters in the UI as garbage.
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch { }

New-Item -ItemType Directory -Force -Path $DataDir | Out-Null
$scripted = $Install -or $Uninstall -or $Update -or $Bundle -or $List
Initialize-CosaLog -LogsDir $LogsDir -QuietConsole:(-not $scripted) | Out-Null

# ----------------------------
# Elevation
# ----------------------------
function Request-CosaElevation {
  <#
    Relaunches this script through UAC once. Most winget packages install
    machine-wide, so without this the majority of installs fail with
    COMMAND_REQUIRES_ADMIN - the single biggest reason 0.3.x appeared to do
    nothing.
  #>
  param([string]$ScriptPath)

  # Rebuild the original invocation for the elevated process.
  $argList = @("-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ('"' + $ScriptPath + '"'), "-Elevated")
  if ($Install)   { $argList += @("-Install", ('"' + $Install + '"')) }
  if ($Uninstall) { $argList += @("-Uninstall", ('"' + $Uninstall + '"')) }
  if ($Bundle)    { $argList += @("-Bundle", ('"' + $Bundle + '"')) }
  if ($Update)    { $argList += "-Update" }
  if ($List)      { $argList += "-List" }
  if ($Yes)       { $argList += "-Yes" }
  if ($Simple)    { $argList += "-Simple" }

  # PowerShell 7 relaunches itself; Windows PowerShell uses powershell.exe.
  $host_exe = "powershell.exe"
  if ($PSVersionTable.PSVersion.Major -ge 6) {
    $host_exe = (Get-Process -Id $PID).Path
    if (-not $host_exe) { $host_exe = "pwsh.exe" }
  }

  try {
    $p = Start-Process -FilePath $host_exe -ArgumentList $argList -Verb RunAs -PassThru -ErrorAction Stop
    $p.WaitForExit()
    return $p.ExitCode
  } catch {
    # The user dismissed the UAC prompt, or policy blocks elevation.
    return $null
  }
}

$isAdmin = Test-CosaAdmin

if ((Test-CosaWindows) -and -not $isAdmin -and -not $Elevated -and -not $NoElevate) {
  Write-Host ""
  Write-Host "  COSA needs administrator rights to install apps for all users." -ForegroundColor Cyan
  Write-Host "  Approve the Windows prompt to continue." -ForegroundColor DarkGray
  Write-Host ""

  $scriptPath = $MyInvocation.MyCommand.Path
  if (-not $scriptPath) { $scriptPath = Join-Path $Root "cosa.ps1" }
  $rc = Request-CosaElevation -ScriptPath $scriptPath

  if ($null -ne $rc) { exit $rc }

  Write-Host "  Continuing without administrator rights." -ForegroundColor Yellow
  Write-Host "  Apps that install for all users will fail; COSA will say which." -ForegroundColor DarkGray
  Write-Host ""
}

Write-CosaLog ("COSA {0} starting (admin={1}, ps={2})" -f $CosaVersion, $isAdmin, $PSVersionTable.PSVersion)
Write-CosaLog ("Log: " + (Get-CosaLogPath))

# ----------------------------
# winget bootstrap
# ----------------------------
. (Join-Path $LibDir "Cosa.Bootstrap.ps1")

if (-not (Test-CosaWinget)) {
  Write-Host ""
  Write-Host "  winget was not found. Installing App Installer..." -ForegroundColor Yellow
  $ok = Install-CosaWinget
  if (-not $ok) {
    Write-Host ""
    Write-Host "  COSA could not install winget automatically." -ForegroundColor Red
    Write-Host "  Install 'App Installer' from the Microsoft Store, then run COSA again." -ForegroundColor Yellow
    Write-Host ("  Details: " + (Get-CosaLogPath)) -ForegroundColor DarkGray
    Write-Host ""
    exit 3
  }
}

$wingetVersion = Get-CosaWingetVersion
Write-CosaLog ("winget version: " + $wingetVersion)

# ----------------------------
# Load catalog + state
# ----------------------------
$catalog = Import-CosaCatalog -Path $CatalogPath
$state = Get-CosaState -Path $StatePath -CosaVersion $CosaVersion
Write-CosaLog ("Catalog: {0} apps, {1} bundles" -f $catalog.Apps.Count, $catalog.Bundles.Count)

function Update-CosaStatusMaps {
  Write-Host "  Checking what is already installed..." -ForegroundColor DarkGray
  $script:InstalledMap = Get-CosaInstalledMap
  $script:UpgradeMap = Get-CosaUpgradeMap
}

$script:InstalledMap = New-CosaStatusMap
$script:UpgradeMap = New-CosaStatusMap

# ----------------------------
# Action runners
# ----------------------------
function Invoke-CosaInstallSet {
  param($Apps, [switch]$AssumeYes)

  $apps = ConvertTo-CosaArray $Apps
  if ($apps.Count -eq 0) { return @() }

  Show-CosaPlan -Apps $apps -Verb "Install"
  if (-not $AssumeYes) {
    if (-not (Read-CosaConfirm "Proceed?")) {
      Write-Host "  Cancelled." -ForegroundColor DarkGray
      return @()
    }
  }

  Show-CosaProgressHeader -Title ("Installing {0} app(s)" -f $apps.Count) -Total $apps.Count
  $results = @()
  $i = 0
  foreach ($app in $apps) {
    $i++
    Write-CosaProgressLine -Index $i -Total $apps.Count -Name $app.name -Phase "installing..."
    $r = Install-CosaPackage -WingetId $app.wingetId -DisplayName $app.name -AllowInteractiveFallback
    # Overwrite the "installing..." placeholder with the outcome.
    Reset-CosaProgressLine
    Write-CosaResultLine -Index $i -Total $apps.Count -Result $r
    $results += $r

    if ($r.Succeeded) {
      Add-CosaManagedApp -State $state -WingetId $app.wingetId -Name $app.name -Status $r.Status
    }
  }
  Save-CosaState -State $state -Path $StatePath -CosaVersion $CosaVersion
  return $results
}

function Invoke-CosaUninstallSet {
  param($Apps, [switch]$AssumeYes)

  $apps = ConvertTo-CosaArray $Apps
  if ($apps.Count -eq 0) { return @() }

  Show-CosaPlan -Apps $apps -Verb "Uninstall"
  if (-not $AssumeYes) {
    if (-not (Read-CosaConfirm "Remove these?")) {
      Write-Host "  Cancelled." -ForegroundColor DarkGray
      return @()
    }
  }

  Show-CosaProgressHeader -Title ("Removing {0} app(s)" -f $apps.Count) -Total $apps.Count
  $results = @()
  $i = 0
  foreach ($app in $apps) {
    $i++
    Write-CosaProgressLine -Index $i -Total $apps.Count -Name $app.name -Phase "removing..."
    $r = Uninstall-CosaPackage -WingetId $app.wingetId -DisplayName $app.name
    Reset-CosaProgressLine
    Write-CosaResultLine -Index $i -Total $apps.Count -Result $r
    $results += $r
    if ($r.Succeeded) { Remove-CosaManagedApp -State $state -WingetId $app.wingetId }
  }
  Save-CosaState -State $state -Path $StatePath -CosaVersion $CosaVersion
  return $results
}

function Invoke-CosaUpdateSet {
  param($Apps, [switch]$AssumeYes)

  $apps = ConvertTo-CosaArray $Apps
  if ($apps.Count -eq 0) { return @() }

  # Only bother with apps winget actually reports an update for.
  $pending = @()
  foreach ($a in $apps) {
    if (Test-CosaStatusMapHas -Map $script:UpgradeMap -WingetId $a.wingetId) { $pending += $a }
  }

  if ($pending.Count -eq 0) {
    Write-Host ""
    Write-Host "  Everything selected is already up to date." -ForegroundColor Green
    Write-Host ""
    return @()
  }

  Show-CosaPlan -Apps $pending -Verb "Update"
  if (-not $AssumeYes) {
    if (-not (Read-CosaConfirm "Update these?")) {
      Write-Host "  Cancelled." -ForegroundColor DarkGray
      return @()
    }
  }

  Show-CosaProgressHeader -Title ("Updating {0} app(s)" -f $pending.Count) -Total $pending.Count
  $results = @()
  $i = 0
  foreach ($app in $pending) {
    $i++
    Write-CosaProgressLine -Index $i -Total $pending.Count -Name $app.name -Phase "updating..."
    $r = Update-CosaPackage -WingetId $app.wingetId -DisplayName $app.name
    Reset-CosaProgressLine
    Write-CosaResultLine -Index $i -Total $pending.Count -Result $r
    $results += $r
    if ($r.Succeeded) {
      Add-CosaManagedApp -State $state -WingetId $app.wingetId -Name $app.name -Status $r.Status
    }
  }
  Save-CosaState -State $state -Path $StatePath -CosaVersion $CosaVersion
  return $results
}

function Resolve-CosaAppArgument {
  # Accepts winget ids and catalog numbers, mixed, comma separated.
  param([string]$Text)

  $out = @()
  $unknown = @()
  foreach ($tok in ($Text -split "," | ForEach-Object { $_.Trim() } | Where-Object { $_ })) {
    $app = $null
    if ($tok -match "^\d+$") { $app = Find-CosaApp -Catalog $catalog -Id ([int]$tok) }
    if (-not $app) { $app = Find-CosaApp -Catalog $catalog -WingetId $tok }
    if ($app) { $out += $app } else { $unknown += $tok }
  }
  foreach ($u in $unknown) { Write-CosaLog ("Not in the catalog: " + $u) "WARN" }
  return ConvertTo-CosaArray $out
}

function Get-CosaManagedApps {
  $out = @()
  foreach ($m in (ConvertTo-CosaArray $state.managedApps)) {
    if ($m.pinned) { continue }
    $app = Find-CosaApp -Catalog $catalog -WingetId $m.wingetId
    if ($app) { $out += $app }
    else {
      # Managed but no longer in the catalog: synthesise enough to act on.
      $out += [pscustomobject]@{
        id = 0; name = $m.name; wingetId = $m.wingetId; category = "Other"
        description = ""; license = ""; homepage = ""; recommended = $false; openSource = $true
      }
    }
  }
  return ConvertTo-CosaArray $out
}

# ----------------------------
# Scripted modes
# ----------------------------
try {
  if ($List) {
    Update-CosaStatusMaps
    Write-Host ""
    Write-Host ("  {0,-5} {1,-32} {2,-14} {3,-12} {4}" -f "ID", "Name", "Category", "Licence", "Status") -ForegroundColor DarkGray
    foreach ($a in $catalog.Apps) {
      $st = Get-CosaStatusText (Get-CosaAppStatus -App $a -InstalledMap $script:InstalledMap -UpgradeMap $script:UpgradeMap)
      Write-Host ("  {0,-5} {1,-32} {2,-14} {3,-12} {4}" -f $a.id, $a.name, $a.category, $a.license, $st)
    }
    Write-Host ""
    exit 0
  }

  if ($Bundle) {
    $b = Get-CosaBundle -Catalog $catalog -BundleId $Bundle
    if (-not $b) {
      $names = ($catalog.Bundles | ForEach-Object { $_.id }) -join ", "
      Write-Host ("  No bundle called '{0}'. Available: {1}" -f $Bundle, $names) -ForegroundColor Red
      exit 4
    }
    $apps = @()
    foreach ($id in $b.apps) {
      $a = Find-CosaApp -Catalog $catalog -WingetId $id
      if ($a) { $apps += $a }
    }
    $res = Invoke-CosaInstallSet -Apps $apps -AssumeYes:$Yes
    Show-CosaSummary -Results $res -LogPath (Get-CosaLogPath)
    $failed = @($res | Where-Object { -not $_.Succeeded })
    exit $(if ($failed.Count -gt 0) { 1 } else { 0 })
  }

  if ($Install) {
    $apps = Resolve-CosaAppArgument -Text $Install
    if ($apps.Count -eq 0) { Write-Host "  Nothing matched." -ForegroundColor Yellow; exit 4 }
    $res = Invoke-CosaInstallSet -Apps $apps -AssumeYes:$Yes
    Show-CosaSummary -Results $res -LogPath (Get-CosaLogPath)
    $failed = @($res | Where-Object { -not $_.Succeeded })
    exit $(if ($failed.Count -gt 0) { 1 } else { 0 })
  }

  if ($Uninstall) {
    $apps = Resolve-CosaAppArgument -Text $Uninstall
    if ($apps.Count -eq 0) { Write-Host "  Nothing matched." -ForegroundColor Yellow; exit 4 }
    $res = Invoke-CosaUninstallSet -Apps $apps -AssumeYes:$Yes
    Show-CosaSummary -Results $res -LogPath (Get-CosaLogPath)
    $failed = @($res | Where-Object { -not $_.Succeeded })
    exit $(if ($failed.Count -gt 0) { 1 } else { 0 })
  }

  if ($Update) {
    Update-CosaStatusMaps
    $res = Invoke-CosaUpdateSet -Apps (Get-CosaManagedApps) -AssumeYes:$Yes
    Show-CosaSummary -Results $res -LogPath (Get-CosaLogPath)
    exit 0
  }

  # ----------------------------
  # Interactive
  # ----------------------------
  Set-CosaQuietConsole $true
  Update-CosaStatusMaps

  $useSimple = $Simple -or (-not (Test-CosaInteractiveConsole))
  if ($useSimple -and -not $Simple) {
    Write-Host "  This console cannot do the full-screen UI; using simple mode." -ForegroundColor DarkGray
  }

  $running = $true
  while ($running) {

    if ($useSimple) {
      $action = Show-CosaSimpleMenu -Catalog $catalog -State $state `
        -InstalledMap $script:InstalledMap -UpgradeMap $script:UpgradeMap -Version $CosaVersion
    } else {
      $action = Show-CosaBrowser -Catalog $catalog -State $state `
        -InstalledMap $script:InstalledMap -UpgradeMap $script:UpgradeMap `
        -Version $CosaVersion -WingetVersion $wingetVersion -IsAdmin $isAdmin
    }

    # A plain if/elseif chain: `break` and `continue` inside a switch bind to
    # the switch, not to this loop. That is what stopped 0.3.x from exiting.
    if ($action.Action -eq "quit") {
      $running = $false
    }
    elseif ($action.Action -eq "refresh") {
      Clear-Host
      Update-CosaStatusMaps
    }
    elseif ($action.Action -eq "install") {
      Clear-Host
      Set-CosaQuietConsole $false
      $res = Invoke-CosaInstallSet -Apps $action.Apps
      Show-CosaSummary -Results $res -LogPath (Get-CosaLogPath)
      Set-CosaQuietConsole $true
      Read-Host "  Press Enter to go back" | Out-Null
      Update-CosaStatusMaps
    }
    elseif ($action.Action -eq "uninstall") {
      Clear-Host
      Set-CosaQuietConsole $false
      $res = Invoke-CosaUninstallSet -Apps $action.Apps
      Show-CosaSummary -Results $res -LogPath (Get-CosaLogPath)
      Set-CosaQuietConsole $true
      Read-Host "  Press Enter to go back" | Out-Null
      Update-CosaStatusMaps
    }
    elseif ($action.Action -eq "update" -or $action.Action -eq "update-managed") {
      Clear-Host
      Set-CosaQuietConsole $false
      $targets = $action.Apps
      if ($action.Action -eq "update-managed") { $targets = Get-CosaManagedApps }
      $res = Invoke-CosaUpdateSet -Apps $targets
      Show-CosaSummary -Results $res -LogPath (Get-CosaLogPath)
      Set-CosaQuietConsole $true
      Read-Host "  Press Enter to go back" | Out-Null
      Update-CosaStatusMaps
    }
  }

  Set-CosaQuietConsole $false
  Restore-CosaScreen
  Clear-Host
  Save-CosaState -State $state -Path $StatePath -CosaVersion $CosaVersion
  Write-Host ""
  Write-Host ("  COSA {0} - done. {1} app(s) tracked." -f $CosaVersion, (ConvertTo-CosaArray $state.managedApps).Count) -ForegroundColor Cyan
  Write-Host ("  Log: " + (Get-CosaLogPath)) -ForegroundColor DarkGray
  Write-Host ""
  exit 0
}
catch {
  Restore-CosaScreen
  Set-CosaQuietConsole $false
  Write-CosaLog ("Fatal: " + $_.Exception.Message) "ERROR"
  if ($_.InvocationInfo) {
    Write-CosaLog ("  at " + $_.InvocationInfo.ScriptName + ":" + $_.InvocationInfo.ScriptLineNumber) "ERROR"
  }
  if ($_.ScriptStackTrace) { Write-CosaLog ("  " + $_.ScriptStackTrace) "ERROR" }
  Write-Host ""
  Write-Host ("  Something went wrong: " + $_.Exception.Message) -ForegroundColor Red
  Write-Host ("  Full details: " + (Get-CosaLogPath)) -ForegroundColor DarkGray
  Write-Host ""
  exit 1
}

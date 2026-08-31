<#
  Test-Cosa.ps1 - COSA's test suite.

  Runs on Linux/macOS/Windows under PowerShell 7, and on Windows PowerShell 5.1.
  Pure-function tests cover the exit-code classifier, winget table parser,
  selection parser, catalog loader and state migration. Process tests use the
  shim in tools/mock/winget to prove the runner drains both pipes concurrently
  and honours its timeout.

  Usage:  pwsh -NoProfile -File tools/Test-Cosa.ps1
#>

$ErrorActionPreference = "Stop"
Set-StrictMode -Version Latest

$Root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
. (Join-Path $Root "lib/Cosa.Common.ps1")
. (Join-Path $Root "lib/Cosa.Winget.ps1")
. (Join-Path $Root "lib/Cosa.Catalog.ps1")
. (Join-Path $Root "lib/Cosa.State.ps1")
. (Join-Path $Root "lib/Cosa.Ui.ps1")

$script:Pass = 0
$script:Fail = 0
$script:Failures = @()

function It {
  param([string]$Name, [scriptblock]$Body)
  try {
    & $Body
    $script:Pass++
    Write-Host ("  PASS  " + $Name) -ForegroundColor Green
  } catch {
    $script:Fail++
    $script:Failures += ("{0}: {1}" -f $Name, $_.Exception.Message)
    Write-Host ("  FAIL  " + $Name) -ForegroundColor Red
    Write-Host ("        " + $_.Exception.Message) -ForegroundColor DarkRed
  }
}

function Assert-Equal {
  param($Expected, $Actual, [string]$Because = "")
  $e = if ($null -eq $Expected) { "<null>" } else { $Expected.ToString() }
  $a = if ($null -eq $Actual) { "<null>" } else { $Actual.ToString() }
  if ($e -ne $a) { throw ("expected '{0}' but got '{1}' {2}" -f $e, $a, $Because) }
}
function Assert-True { param($Value, [string]$Because = "") if (-not $Value) { throw ("expected true. " + $Because) } }
function Assert-False { param($Value, [string]$Because = "") if ($Value) { throw ("expected false. " + $Because) } }

function New-FakeResult {
  param([int]$ExitCode, [string]$Text = "")
  return [pscustomobject]@{
    ExitCode = $ExitCode
    StdOut   = $Text
    StdErr   = ""
    Combined = $Text
    TimedOut = $false
    Command  = "test"
  }
}

$MockDir  = Join-Path $Root "tools/mock"
$FixDir   = Join-Path $Root "tools/fixtures"
$MockExe  = Join-Path $MockDir "winget"
$TempDir  = Join-Path ([System.IO.Path]::GetTempPath()) ("cosa_test_" + [Guid]::NewGuid().ToString("N").Substring(0,8))
New-Item -ItemType Directory -Force -Path $TempDir | Out-Null
Initialize-CosaLog -LogsDir (Join-Path $TempDir "logs") -QuietConsole | Out-Null

Write-Host ""
Write-Host "COSA test suite" -ForegroundColor Cyan
Write-Host ("PowerShell {0} on {1}" -f $PSVersionTable.PSVersion, $PSVersionTable.Platform)
Write-Host ""

# =====================================================================
Write-Host "Exit-code classification" -ForegroundColor Cyan
# =====================================================================
# These are the codes that made 0.3.x report working installs as failures.

It "an upgrade says Updated, not Installed" {
  $o = Get-CosaInstallOutcome -Result (New-FakeResult 0) -Operation "upgrade"
  Assert-Equal "Updated." $o.Message
}

It "exit 0 is a success" {
  $o = Get-CosaInstallOutcome -Result (New-FakeResult 0 "Successfully installed")
  Assert-Equal "Installed" $o.Status
  Assert-True $o.Succeeded
}

It "INSTALL_ALREADY_INSTALLED (0x8A15010D) counts as installed" {
  # PowerShell parses this hex literal as the signed Int32 winget returns.
  $o = Get-CosaInstallOutcome -Result (New-FakeResult 0x8A15010D)
  Assert-Equal "AlreadyInstalled" $o.Status
  Assert-True $o.Succeeded "0.3.x reported this as FAIL"
}

It "UPDATE_NOT_APPLICABLE (0x8A15002B) counts as up to date" {
  # PowerShell parses this hex literal as the signed Int32 winget returns.
  $o = Get-CosaInstallOutcome -Result (New-FakeResult 0x8A15002B)
  Assert-Equal "NoUpgrade" $o.Status
  Assert-True $o.Succeeded
}

It "reboot-required (0x8A150109) counts as installed" {
  # PowerShell parses this hex literal as the signed Int32 winget returns.
  $o = Get-CosaInstallOutcome -Result (New-FakeResult 0x8A150109)
  Assert-Equal "RebootRequired" $o.Status
  Assert-True $o.Succeeded
}

It "MSI 3010 is treated as reboot-required, not failure" {
  $o = Get-CosaInstallOutcome -Result (New-FakeResult 3010)
  Assert-Equal "RebootRequired" $o.Status
  Assert-True $o.Succeeded
}

It "COMMAND_REQUIRES_ADMIN is reported as an elevation problem" {
  # PowerShell parses this hex literal as the signed Int32 winget returns.
  $o = Get-CosaInstallOutcome -Result (New-FakeResult 0x8A150019)
  Assert-Equal "NeedsElevation" $o.Status
  Assert-False $o.Succeeded
}

It "user cancellation is distinguished from failure" {
  # PowerShell parses this hex literal as the signed Int32 winget returns.
  $o = Get-CosaInstallOutcome -Result (New-FakeResult 0x8A15010C)
  Assert-Equal "Cancelled" $o.Status
}

It "an unknown code fails and reports the hex value" {
  $o = Get-CosaInstallOutcome -Result (New-FakeResult 12345)
  Assert-Equal "Failed" $o.Status
  Assert-True ($o.CodeName -like "UNKNOWN_0x*") "got $($o.CodeName)"
}

It "text fallback rescues an undocumented code that clearly succeeded" {
  $o = Get-CosaInstallOutcome -Result (New-FakeResult 99999 "Successfully installed")
  Assert-True $o.Succeeded
}

It "text fallback does not rescue a timeout, whatever was printed" {
  $r = New-FakeResult -1 "Successfully installed"
  $r.TimedOut = $true
  $o = Get-CosaInstallOutcome -Result $r
  Assert-False $o.Succeeded "a killed install must never count as installed"
}

It "text fallback does not rescue output that also reports a failure" {
  $o = Get-CosaInstallOutcome -Result (New-FakeResult 55555 "Successfully installed dependency`nInstaller failed with exit code 1603")
  Assert-False $o.Succeeded
}

It "text fallback does not override a documented failure code" {
  # 0x8A150019 is COMMAND_REQUIRES_ADMIN; stray success wording must not win.
  $o = Get-CosaInstallOutcome -Result (New-FakeResult 0x8A150019 "Successfully installed")
  Assert-Equal "NeedsElevation" $o.Status
  Assert-False $o.Succeeded
}

It "text fallback never downgrades a real success" {
  $o = Get-CosaInstallOutcome -Result (New-FakeResult 0 "some scary word: failed")
  Assert-True $o.Succeeded
}

It "uninstalling something absent counts as success" {
  # 0x8A150014 is NO_APPLICATIONS_FOUND. The user wanted it gone; it is gone.
  $o = Get-CosaUninstallOutcome -Result (New-FakeResult 0x8A150014)
  Assert-Equal "Uninstalled" $o.Status
  Assert-True $o.Succeeded
}

It "uninstall recognises a package with no uninstall info" {
  $o = Get-CosaUninstallOutcome -Result (New-FakeResult 0x8A15002F)
  Assert-True $o.Succeeded
}

It "uninstall reports a running app in plain language" {
  $o = Get-CosaUninstallOutcome -Result (New-FakeResult 0x8A150101)
  Assert-False $o.Succeeded
  Assert-True ($o.Message -match "running")
}

It "uninstall exit 0 succeeds" {
  $o = Get-CosaUninstallOutcome -Result (New-FakeResult 0 "Successfully uninstalled")
  Assert-True $o.Succeeded
}

It "uninstall falls back to winget's wording for an unknown code" {
  $o = Get-CosaUninstallOutcome -Result (New-FakeResult 1 "No installed package found matching input criteria.")
  Assert-True $o.Succeeded "an already-absent package is not a failure"
}

# =====================================================================
Write-Host ""
Write-Host "winget table parsing" -ForegroundColor Cyan
# =====================================================================
# The 0.3.x verifier did a substring match on the full id, which silently
# failed for every id longer than the truncated column width.

$listText = Get-Content -Raw (Join-Path $FixDir "list.txt")

It "parses every real package row from winget list" {
  $rows = Read-CosaWingetTable -Text $listText
  Assert-True ($rows.Count -ge 6) "got $($rows.Count) rows"
}

It "reads a short id exactly" {
  $rows = Read-CosaWingetTable -Text $listText
  $vlc = $rows | Where-Object { $_.Id -eq "VideoLAN.VLC" }
  Assert-True ($null -ne $vlc)
  Assert-Equal "3.0.21" $vlc.Version
}

It "flags a truncated id instead of dropping the row" {
  $rows = Read-CosaWingetTable -Text $listText
  $lo = $rows | Where-Object { $_.Id -like "TheDocumentFoundation*" }
  Assert-True ($null -ne $lo) "LibreOffice row missing entirely"
  Assert-True $lo.Truncated "row should be marked truncated"
}

It "matches a full catalog id against a truncated table id" {
  # This is the exact case that made 0.3.x discard a good LibreOffice install.
  $rows = Read-CosaWingetTable -Text $listText
  $lo = $rows | Where-Object { $_.Id -like "TheDocumentFoundation*" }
  Assert-True (Test-CosaIdMatch -CatalogId "TheDocumentFoundation.LibreOffice" -TableId $lo.Id -Truncated $lo.Truncated)
}

It "matches the truncated Temurin id too" {
  $rows = Read-CosaWingetTable -Text $listText
  $t = $rows | Where-Object { $_.Id -like "EclipseAdoptium*" }
  Assert-True (Test-CosaIdMatch -CatalogId "EclipseAdoptium.Temurin.17.JDK" -TableId $t.Id -Truncated $t.Truncated)
}

It "does not match an unrelated id that shares a prefix boundary" {
  Assert-False (Test-CosaIdMatch -CatalogId "Mozilla.Firefox" -TableId "Mozilla.Thunderbird" -Truncated $true)
}

It "skips the trailing summary line" {
  $rows = Read-CosaWingetTable -Text $listText
  Assert-False ($rows | Where-Object { $_.Id -like "*packages have*" })
}

It "upgrade table returns only rows with an available version" {
  $up = Get-Content -Raw (Join-Path $FixDir "upgrade.txt")
  $rows = Read-CosaWingetTable -Text $up -RequireAvailable
  Assert-Equal 2 $rows.Count
}

It "an empty table yields no rows rather than throwing" {
  $rows = Read-CosaWingetTable -Text ""
  Assert-Equal 0 $rows.Count
}

# =====================================================================
Write-Host ""
Write-Host "Process runner" -ForegroundColor Cyan
# =====================================================================

$isPosix = -not (Test-CosaWindows)
if ($isPosix -and (Test-Path $MockExe)) {
  $env:COSA_WINGET_PATH = $MockExe
  $env:COSA_MOCK_DIR = $FixDir
  Resolve-CosaWingetPath -Force | Out-Null

  It "resolves the shim through COSA_WINGET_PATH" {
    Assert-True (Test-CosaWinget)
  }

  It "captures stdout" {
    $r = Invoke-CosaWinget -Arguments @("--version") -TimeoutSeconds 30
    Assert-Equal 0 $r.ExitCode
    Assert-True ($r.StdOut -match "1\.11\.400")
  }

  It "does not deadlock when the child floods both pipes (the 0.3.x hang)" {
    $env:COSA_MOCK_FLOOD = "1"
    try {
      $sw = [Diagnostics.Stopwatch]::StartNew()
      $r = Invoke-CosaWinget -Arguments @("install", "--id", "Test.App") -TimeoutSeconds 60
      $sw.Stop()
      Assert-False $r.TimedOut "runner deadlocked on a full pipe buffer"
      Assert-True ($r.StdErr.Length -gt 100000) "stderr truncated: $($r.StdErr.Length) bytes"
      Assert-True ($r.StdOut -match "Successfully installed")
      Assert-True ($sw.Elapsed.TotalSeconds -lt 55)
    } finally { Remove-Item Env:COSA_MOCK_FLOOD -ErrorAction SilentlyContinue }
  }

  It "kills a hung child at the timeout instead of blocking forever" {
    $env:COSA_MOCK_HANG = "1"
    try {
      $sw = [Diagnostics.Stopwatch]::StartNew()
      $r = Invoke-CosaWinget -Arguments @("list") -TimeoutSeconds 3
      $sw.Stop()
      Assert-True $r.TimedOut
      Assert-True ($sw.Elapsed.TotalSeconds -lt 25) "took $($sw.Elapsed.TotalSeconds)s"
    } finally { Remove-Item Env:COSA_MOCK_HANG -ErrorAction SilentlyContinue }
  }

  It "refuses to run with no arguments" {
    $threw = $false
    try { Invoke-CosaWinget -Arguments @() } catch { $threw = $true }
    Assert-True $threw "bare 'winget' prints help and exits 0, which looks like success"
  }

  It "passes arguments through verbatim, including ones containing spaces" {
    $logFile = Join-Path $TempDir "argv.log"
    $env:COSA_MOCK_LOG = $logFile
    try {
      Invoke-CosaWinget -Arguments @("install", "--id", "Some.App", "--custom", "a b") | Out-Null
      $argv = Get-Content -Raw $logFile
      Assert-True ($argv -match "install --id Some\.App") "arguments were reordered or mangled: $argv"
      Assert-True ($argv -match "a b") "an argument containing a space was split"
    } finally { Remove-Item Env:COSA_MOCK_LOG -ErrorAction SilentlyContinue }
  }

  It "install pins to the winget source and disables interactivity" {
    $logFile = Join-Path $TempDir "argv2.log"
    $env:COSA_MOCK_LOG = $logFile
    try {
      Install-CosaPackage -WingetId "Test.App" -DisplayName "Test App" | Out-Null
      $argv = Get-Content -Raw $logFile
      Assert-True ($argv -match "--source winget") "msstore prompts would hang a redirected process"
      Assert-True ($argv -match "--accept-package-agreements")
      Assert-True ($argv -match "--exact")
    } finally { Remove-Item Env:COSA_MOCK_LOG -ErrorAction SilentlyContinue }
  }

  It "bulk list builds a map keyed by id" {
    $map = Get-CosaInstalledMap
    Assert-True (Test-CosaStatusMapHas -Map $map -WingetId "VideoLAN.VLC") "VLC missing from installed map"
    Assert-True (Test-CosaStatusMapHas -Map $map -WingetId "Git.Git")
  }

  It "an app whose id winget truncated still reads as installed" {
    # The end-to-end regression: winget printed "TheDocumentFoundation.Libre…",
    # so an exact key lookup reported LibreOffice as not installed.
    $map = Get-CosaInstalledMap
    Assert-True (Test-CosaStatusMapHas -Map $map -WingetId "TheDocumentFoundation.LibreOffice") "truncated id not matched"
  }

  It "a truncated id does not match an unrelated package" {
    $map = Get-CosaInstalledMap
    Assert-False (Test-CosaStatusMapHas -Map $map -WingetId "SomeOther.Package")
  }

  It "bulk upgrade map only contains upgradable packages" {
    $map = Get-CosaUpgradeMap
    Assert-True (Test-CosaStatusMapHas -Map $map -WingetId "Mozilla.Firefox")
    Assert-True (Test-CosaStatusMapHas -Map $map -WingetId "TheDocumentFoundation.LibreOffice") "truncated upgrade row missed"
    Assert-False (Test-CosaStatusMapHas -Map $map -WingetId "VideoLAN.VLC") "VLC has no pending upgrade"
  }

  Remove-Item Env:COSA_WINGET_PATH -ErrorAction SilentlyContinue
  Remove-Item Env:COSA_MOCK_DIR -ErrorAction SilentlyContinue
  $script:CosaWingetChecked = $false
} else {
  Write-Host "  SKIP  process tests (need the POSIX shim)" -ForegroundColor DarkYellow
}

# =====================================================================
Write-Host ""
Write-Host "Selection parsing" -ForegroundColor Cyan
# =====================================================================

It "parses a comma list" { Assert-Equal "1 3 7" ((Get-CosaSelection "1,3,7") -join " ") }
It "parses a range" { Assert-Equal "7 8 9 10" ((Get-CosaSelection "7-10") -join " ") }
It "parses a mixed list" { Assert-Equal "1 3 7 8 9" ((Get-CosaSelection "1,3,7-9") -join " ") }
It "normalises a reversed range" { Assert-Equal "3 4 5" ((Get-CosaSelection "5-3") -join " ") }
It "de-duplicates overlapping entries" { Assert-Equal "1 2 3" ((Get-CosaSelection "1,2,2,3,1") -join " ") }
It "returns nothing for empty input" { Assert-Equal 0 (Get-CosaSelection "").Count }
It "rejects a malformed token" {
  $threw = $false
  try { Get-CosaSelection "1,abc" } catch { $threw = $true }
  Assert-True $threw
}

# =====================================================================
Write-Host ""
Write-Host "Catalog" -ForegroundColor Cyan
# =====================================================================

$realCatalog = Join-Path $Root "catalog/apps.json"

It "the shipped catalog loads" {
  $c = Import-CosaCatalog -Path $realCatalog
  Assert-True ($c.Apps.Count -gt 30) "only $($c.Apps.Count) apps"
}

It "every app has a name, id and category" {
  $c = Import-CosaCatalog -Path $realCatalog
  foreach ($a in $c.Apps) {
    if ([string]::IsNullOrWhiteSpace($a.name)) { throw "app id $($a.id) has no name" }
    if ([string]::IsNullOrWhiteSpace($a.wingetId)) { throw "$($a.name) has no wingetId" }
    if ([string]::IsNullOrWhiteSpace($a.category)) { throw "$($a.name) has no category" }
  }
}

It "catalog ids are unique" {
  $c = Import-CosaCatalog -Path $realCatalog
  $dupes = $c.Apps | Group-Object id | Where-Object { $_.Count -gt 1 }
  if ($dupes) { throw ("duplicate ids: " + (($dupes | ForEach-Object { $_.Name }) -join ", ")) }
}

It "winget ids are unique" {
  $c = Import-CosaCatalog -Path $realCatalog
  $dupes = $c.Apps | Group-Object wingetId | Where-Object { $_.Count -gt 1 }
  if ($dupes) { throw ("duplicate wingetIds: " + (($dupes | ForEach-Object { $_.Name }) -join ", ")) }
}

It "licence and openSource agree with each other" {
  # The catalog is deliberately mixed. What matters is that every proprietary
  # entry is labelled as such, so the UI can badge it and the FOSS filter works.
  $c = Import-CosaCatalog -Path $realCatalog
  foreach ($a in $c.Apps) {
    $isProprietary = ($a.license -eq "Proprietary")
    if ($isProprietary -and $a.openSource) { throw "$($a.name) is Proprietary but openSource=true" }
    if (-not $isProprietary -and -not $a.openSource) { throw "$($a.name) has openSource=false but licence '$($a.license)'" }
  }
}

It "the FOSS-only filter excludes proprietary apps" {
  $c = Import-CosaCatalog -Path $realCatalog
  $all = Select-CosaApps -Apps $c.Apps
  $foss = Select-CosaApps -Apps $c.Apps -FossOnly
  Assert-True ($foss.Count -lt $all.Count) "catalog should contain at least one proprietary app"
  foreach ($a in $foss) { Assert-True $a.openSource "$($a.name) leaked through the FOSS filter" }
}

It "every app declares a licence" {
  $c = Import-CosaCatalog -Path $realCatalog
  $bad = $c.Apps | Where-Object { [string]::IsNullOrWhiteSpace($_.license) }
  if ($bad) { throw ("missing licence: " + (($bad | ForEach-Object { $_.name }) -join ", ")) }
}

It "every bundle references apps that exist in the catalog" {
  # 0.3.x listed Notepad++.Notepad++ in the Basics bundle but not the catalog.
  $c = Import-CosaCatalog -Path $realCatalog
  $known = @{}
  foreach ($a in $c.Apps) { $known[$a.wingetId] = $true }
  foreach ($b in $c.Bundles) {
    foreach ($id in $b.apps) {
      if (-not $known.ContainsKey($id)) { throw ("bundle '$($b.name)' references unknown id '$id'") }
    }
  }
}

It "bundles are non-empty" {
  $c = Import-CosaCatalog -Path $realCatalog
  Assert-True ($c.Bundles.Count -ge 2)
  foreach ($b in $c.Bundles) { Assert-True ($b.apps.Count -gt 0) "bundle $($b.name) is empty" }
}

It "reads a legacy bare-array catalog" {
  $legacy = Join-Path $TempDir "legacy.json"
  '[{"id":1,"name":"VLC","wingetId":"VideoLAN.VLC","category":"Media","recommended":true,"openSource":true}]' |
    Set-Content -Path $legacy -Encoding UTF8
  $c = Import-CosaCatalog -Path $legacy
  Assert-Equal 1 $c.Apps.Count
  Assert-Equal "VLC" $c.Apps[0].name
}

It "finds an app by winget id" {
  $c = Import-CosaCatalog -Path $realCatalog
  $a = Find-CosaApp -Catalog $c -WingetId "VideoLAN.VLC"
  Assert-Equal "VLC media player" $a.name
}

It "categories come back sorted and de-duplicated" {
  $c = Import-CosaCatalog -Path $realCatalog
  $cats = Get-CosaCategories -Catalog $c
  Assert-True ($cats.Count -gt 5)
  Assert-Equal $cats.Count ($cats | Select-Object -Unique).Count
}

# =====================================================================
Write-Host ""
Write-Host "State" -ForegroundColor Cyan
# =====================================================================

It "creates a fresh state file" {
  $p = Join-Path $TempDir "state1.json"
  $s = Get-CosaState -Path $p
  Assert-Equal 0 $s.managedApps.Count
  Assert-True (Test-Path $p)
}

It "migrates a 0.3.x state file with missing fields" {
  # 0.3.x + StrictMode threw a fatal error reading its own older files.
  $p = Join-Path $TempDir "state2.json"
  '{"cosaVersion":"0.3.0","managedApps":[{"wingetId":"VideoLAN.VLC"}]}' | Set-Content -Path $p -Encoding UTF8
  $s = Get-CosaState -Path $p
  Assert-Equal 1 $s.managedApps.Count
  Assert-Equal "VideoLAN.VLC" $s.managedApps[0].wingetId
  Assert-False $s.managedApps[0].pinned "pinned should default to false, not throw"
}

It "survives a corrupt state file by starting over" {
  $p = Join-Path $TempDir "state3.json"
  "this is not json {{{" | Set-Content -Path $p -Encoding UTF8
  $s = Get-CosaState -Path $p
  Assert-Equal 0 $s.managedApps.Count
}

It "handles a single-object managedApps that JSON did not keep as an array" {
  $p = Join-Path $TempDir "state4.json"
  '{"schemaVersion":2,"managedApps":{"wingetId":"Git.Git","pinned":false}}' | Set-Content -Path $p -Encoding UTF8
  $s = Get-CosaState -Path $p
  Assert-Equal 1 $s.managedApps.Count
}

It "tracks and removes managed apps" {
  $p = Join-Path $TempDir "state5.json"
  $s = Get-CosaState -Path $p
  Add-CosaManagedApp -State $s -WingetId "VideoLAN.VLC" -Name "VLC" -Status "installed"
  Add-CosaManagedApp -State $s -WingetId "Git.Git" -Name "Git" -Status "installed"
  Assert-Equal 2 $s.managedApps.Count
  Add-CosaManagedApp -State $s -WingetId "VideoLAN.VLC" -Name "VLC" -Status "installed"
  Assert-Equal 2 $s.managedApps.Count "re-adding must not duplicate"
  Remove-CosaManagedApp -State $s -WingetId "Git.Git"
  Assert-Equal 1 $s.managedApps.Count
}

It "round-trips through disk" {
  $p = Join-Path $TempDir "state6.json"
  $s = Get-CosaState -Path $p
  Add-CosaManagedApp -State $s -WingetId "GIMP.GIMP" -Name "GIMP" -Status "installed"
  Save-CosaState -State $s -Path $p
  $s2 = Get-CosaState -Path $p
  Assert-Equal 1 $s2.managedApps.Count
  Assert-Equal "GIMP.GIMP" $s2.managedApps[0].wingetId
}

It "a saved single-app state still reads back as an array" {
  # ConvertTo-Json unwraps one-element arrays; this used to corrupt state.
  $p = Join-Path $TempDir "state7.json"
  $s = Get-CosaState -Path $p
  Add-CosaManagedApp -State $s -WingetId "KDE.Krita" -Name "Krita" -Status "installed"
  Save-CosaState -State $s -Path $p
  $s2 = Get-CosaState -Path $p
  Assert-Equal 1 $s2.managedApps.Count
  Assert-Equal "KDE.Krita" $s2.managedApps[0].wingetId
}

# =====================================================================
Write-Host ""
Write-Host "UI helpers" -ForegroundColor Cyan
# =====================================================================

It "console-capability probe works under StrictMode" {
  # Reading an undeclared $script: variable is fatal under StrictMode.
  $a = Test-CosaCanRewriteLine
  $b = Test-CosaCanRewriteLine
  Assert-Equal $a $b "the probe should cache a stable answer"
  Reset-CosaProgressLine
}

It "truncates a long string with an ellipsis" {
  Assert-Equal "abcde…" (Format-CosaCell -Text "abcdefghij" -Width 6)
}
It "pads a short string to width" {
  Assert-Equal "ab    " (Format-CosaCell -Text "ab" -Width 6)
}
It "handles null text" {
  Assert-Equal "      " (Format-CosaCell -Text $null -Width 6)
}
It "filters apps by a search term, case-insensitively" {
  # Search covers descriptions too, so "firefox" also finds LibreWolf
  # ("Firefox fork"). That is intended; what matters is Firefox is in there.
  $c = Import-CosaCatalog -Path $realCatalog
  $r = Select-CosaApps -Apps $c.Apps -Search "FiReFoX"
  Assert-True ($r.Count -ge 1)
  Assert-True ($null -ne ($r | Where-Object { $_.wingetId -eq "Mozilla.Firefox" }))
}
It "search matches the category as well as the name" {
  $c = Import-CosaCatalog -Path $realCatalog
  $r = Select-CosaApps -Apps $c.Apps -Search "browser"
  Assert-True ($r.Count -ge 3)
}
It "filters by category" {
  $c = Import-CosaCatalog -Path $realCatalog
  $r = Select-CosaApps -Apps $c.Apps -Category "Media"
  Assert-True ($r.Count -ge 3)
  foreach ($a in $r) { Assert-Equal "Media" $a.category }
}
It "an unmatched search returns an empty set, not everything" {
  $c = Import-CosaCatalog -Path $realCatalog
  $r = Select-CosaApps -Apps $c.Apps -Search "zzzzznotathing"
  Assert-Equal 0 $r.Count
}

# =====================================================================
Remove-Item -Recurse -Force $TempDir -ErrorAction SilentlyContinue

Write-Host ""
Write-Host ("{0} passed, {1} failed" -f $script:Pass, $script:Fail) -ForegroundColor $(if ($script:Fail -eq 0) { "Green" } else { "Red" })
if ($script:Fail -gt 0) {
  Write-Host ""
  foreach ($f in $script:Failures) { Write-Host ("  - " + $f) -ForegroundColor Red }
  exit 1
}
exit 0

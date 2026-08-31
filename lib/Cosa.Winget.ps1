# Cosa.Winget.ps1 - locating, running and interpreting winget.
#
# Fixes carried over from the 0.3.x engine:
#   1. winget.exe is resolved by full path, not by PATH lookup, so it survives
#      elevation into a different admin profile (the alias is per-user).
#   2. stdout/stderr are drained asynchronously. The old sequential
#      ReadToEnd() pair deadlocked whenever winget filled the 4 KB stderr pipe.
#   3. Non-zero exit codes are classified, not blindly treated as failure.
#      "already installed", "no applicable update" and "reboot required" are
#      all non-zero and all mean the app is on the machine.
#   4. Verification never discards a successful install. winget list truncates
#      its Id column to the console width, so a substring match on the full id
#      produces false negatives for long ids.

$script:CosaWingetPath = $null
$script:CosaWingetChecked = $false
$script:CosaWingetVersion = $null

# ----------------------------
# Locating winget
# ----------------------------
function Resolve-CosaWingetPath {
  param([switch]$Force)

  if ($script:CosaWingetChecked -and -not $Force) { return $script:CosaWingetPath }
  $script:CosaWingetChecked = $true
  $script:CosaWingetPath = $null

  # Test hook: the mock harness points this at a shim.
  if ($env:COSA_WINGET_PATH) {
    if (Test-Path $env:COSA_WINGET_PATH) {
      $script:CosaWingetPath = (Resolve-Path $env:COSA_WINGET_PATH).Path
      Write-CosaLog ("winget overridden by COSA_WINGET_PATH: {0}" -f $script:CosaWingetPath) "DEBUG"
      return $script:CosaWingetPath
    }
    Write-CosaLog ("COSA_WINGET_PATH set but not found: {0}" -f $env:COSA_WINGET_PATH) "WARN"
  }

  if (-not (Test-CosaWindows)) { return $null }

  # 1) The App Execution Alias on PATH. Works for the current user.
  $cmd = Get-Command winget.exe -ErrorAction SilentlyContinue
  if ($cmd -and $cmd.Source -and (Test-Path $cmd.Source)) {
    $script:CosaWingetPath = $cmd.Source
    return $script:CosaWingetPath
  }

  # 2) The real executable inside the App Installer package. This is what
  #    survives `runas` into another account, where the alias is absent.
  $candidates = @()
  try {
    $pkg = Get-AppxPackage -Name "Microsoft.DesktopAppInstaller" -ErrorAction SilentlyContinue |
      Sort-Object -Property Version -Descending | Select-Object -First 1
    if ($pkg -and $pkg.InstallLocation) {
      $candidates += (Join-Path $pkg.InstallLocation "winget.exe")
    }
  } catch { }

  # 3) Provisioned copy under Program Files (present on servers / sandboxes).
  $wapp = Join-Path $env:ProgramW6432 "WindowsApps"
  if (-not (Test-Path $wapp)) { $wapp = Join-Path $env:ProgramFiles "WindowsApps" }
  if (Test-Path $wapp) {
    try {
      $dirs = Get-ChildItem -Path $wapp -Directory -Filter "Microsoft.DesktopAppInstaller_*" -ErrorAction SilentlyContinue |
        Sort-Object Name -Descending
      foreach ($d in $dirs) { $candidates += (Join-Path $d.FullName "winget.exe") }
    } catch { }
  }

  # 4) The per-user alias location, addressed directly.
  $candidates += (Join-Path $env:LOCALAPPDATA "Microsoft\WindowsApps\winget.exe")

  foreach ($c in $candidates) {
    if ($c -and (Test-Path $c)) {
      $script:CosaWingetPath = $c
      Write-CosaLog ("Resolved winget at: {0}" -f $c) "DEBUG"
      return $script:CosaWingetPath
    }
  }

  return $null
}

function Test-CosaWinget {
  return ($null -ne (Resolve-CosaWingetPath))
}

function Get-CosaWingetVersion {
  if ($script:CosaWingetVersion) { return $script:CosaWingetVersion }
  if (-not (Test-CosaWinget)) { return $null }
  $res = Invoke-CosaWinget -Arguments @("--version") -TimeoutSeconds 30
  if ($res.ExitCode -ne 0) { return $null }
  $v = ($res.StdOut).Trim()
  $script:CosaWingetVersion = $v
  return $v
}

# ----------------------------
# Process runner (async, deadlock-free)
# ----------------------------
function Invoke-CosaWinget {
  param(
    [Parameter(Mandatory = $true)][string[]]$Arguments,
    [int]$TimeoutSeconds = 900
  )

  if ($null -eq $Arguments -or $Arguments.Count -eq 0) {
    throw "Invoke-CosaWinget called with no arguments; that would run winget's help text and look like success."
  }

  $exe = Resolve-CosaWingetPath
  if (-not $exe) { throw "winget was not found on this system." }

  $psi = New-Object System.Diagnostics.ProcessStartInfo
  $psi.FileName = $exe
  $psi.UseShellExecute = $false
  $psi.RedirectStandardOutput = $true
  $psi.RedirectStandardError = $true
  $psi.CreateNoWindow = $true
  # winget emits VT progress spinners that turn into megabytes of escape
  # noise when captured. Asking for plain output keeps logs readable.
  $psi.StandardOutputEncoding = [System.Text.Encoding]::UTF8
  $psi.StandardErrorEncoding = [System.Text.Encoding]::UTF8

  # ArgumentList keeps quoting correct without hand-rolled escaping.
  if ($psi.PSObject.Properties['ArgumentList'] -and $PSVersionTable.PSVersion.Major -ge 6) {
    foreach ($a in $Arguments) { $psi.ArgumentList.Add($a) }
  } else {
    $psi.Arguments = ($Arguments | ForEach-Object {
      if ($_ -match '[\s"]') { '"' + ($_ -replace '"', '\"') + '"' } else { $_ }
    }) -join " "
  }

  Write-CosaLog ("RUN: winget " + ($Arguments -join " ")) "DEBUG"

  $proc = New-Object System.Diagnostics.Process
  $proc.StartInfo = $psi

  $timedOut = $false
  $stdout = ""
  $stderr = ""

  try {
    [void]$proc.Start()

    # Both reads are started before we block on exit, so the two pipes drain
    # concurrently. Reading one to completion first (the 0.3.x behaviour) hangs
    # forever as soon as winget fills the other pipe's 4 KB buffer.
    $outTask = $proc.StandardOutput.ReadToEndAsync()
    $errTask = $proc.StandardError.ReadToEndAsync()

    if (-not $proc.WaitForExit($TimeoutSeconds * 1000)) {
      $timedOut = $true
      Write-CosaLog ("winget exceeded {0}s; terminating." -f $TimeoutSeconds) "ERROR"
      try { $proc.Kill() } catch { }
      try { [void]$proc.WaitForExit(10000) } catch { }
    }

    # Killing the process closes the pipes, so both tasks complete either way.
    try { [void][System.Threading.Tasks.Task]::WaitAll(@($outTask, $errTask), 15000) } catch { }
    if ($outTask.IsCompleted) { $stdout = $outTask.Result }
    if ($errTask.IsCompleted) { $stderr = $errTask.Result }
  }
  finally {
    if (-not $proc.HasExited) { try { $proc.Kill() } catch { } }
  }

  $exitCode = -1
  if (-not $timedOut) { try { $exitCode = $proc.ExitCode } catch { $exitCode = -1 } }
  try { $proc.Dispose() } catch { }

  return [pscustomobject]@{
    ExitCode = $exitCode
    StdOut   = $stdout
    StdErr   = $stderr
    Combined = ($stdout + "`n" + $stderr)
    TimedOut = $timedOut
    Command  = ($Arguments -join " ")
  }
}

# ----------------------------
# Exit code classification
# ----------------------------
# winget's documented return codes. Written as hex literals, which PowerShell
# parses directly into the signed Int32 values winget reports as its exit code,
# so these keys can be looked up with ExitCode as-is.
$script:CosaWingetCodes = @{
  0x8A150010 = "NO_APPLICABLE_INSTALLER"
  0x8A150011 = "INSTALLER_HASH_MISMATCH"
  0x8A150014 = "NO_APPLICATIONS_FOUND"
  0x8A150016 = "MULTIPLE_APPLICATIONS_FOUND"
  0x8A150019 = "COMMAND_REQUIRES_ADMIN"
  0x8A15001B = "MSSTORE_BLOCKED_BY_POLICY"
  0x8A15001C = "MSSTORE_APP_BLOCKED_BY_POLICY"
  0x8A15002B = "UPDATE_NOT_APPLICABLE"
  0x8A15002F = "NO_UNINSTALL_INFO_FOUND"
  0x8A150030 = "EXEC_UNINSTALL_COMMAND_FAILED"
  0x8A150101 = "INSTALL_PACKAGE_IN_USE"
  0x8A150102 = "INSTALL_INSTALL_IN_PROGRESS"
  0x8A150103 = "INSTALL_FILE_IN_USE"
  0x8A150104 = "INSTALL_MISSING_DEPENDENCY"
  0x8A150105 = "INSTALL_DISK_FULL"
  0x8A150106 = "INSTALL_INSUFFICIENT_MEMORY"
  0x8A150107 = "INSTALL_NO_NETWORK"
  0x8A150108 = "INSTALL_CONTACT_SUPPORT"
  0x8A150109 = "INSTALL_REBOOT_REQUIRED_TO_FINISH"
  0x8A15010A = "INSTALL_REBOOT_REQUIRED_FOR_INSTALL"
  0x8A15010B = "INSTALL_REBOOT_INITIATED"
  0x8A15010C = "INSTALL_CANCELLED_BY_USER"
  0x8A15010D = "INSTALL_ALREADY_INSTALLED"
  0x8A15010E = "INSTALL_DOWNGRADE"
  0x8A15010F = "INSTALL_BLOCKED_BY_POLICY"
  0x8A150110 = "INSTALL_DEPENDENCIES"
  0x8A150111 = "INSTALL_PACKAGE_IN_USE_BY_APPLICATION"
  0x8A150112 = "INSTALL_INVALID_PARAMETER"
  0x8A150113 = "INSTALL_SYSTEM_NOT_SUPPORTED"
  0x8A150114 = "INSTALL_UPGRADE_NOT_SUPPORTED"
}

function Get-CosaWingetCodeName {
  param([int]$ExitCode)
  # Raw MSI / installer codes that winget passes straight through.
  switch ($ExitCode) {
    0     { return "OK" }
    3010  { return "INSTALL_REBOOT_REQUIRED_TO_FINISH" }
    1641  { return "INSTALL_REBOOT_INITIATED" }
    1618  { return "INSTALL_INSTALL_IN_PROGRESS" }
    1602  { return "INSTALL_CANCELLED_BY_USER" }
    -1    { return "TIMED_OUT" }
  }
  # PowerShell parses a literal like 0x8A15010D straight into the negative
  # Int32 that winget actually returns, so the table keys already match
  # ExitCode exactly. Round-tripping through UInt32 breaks every lookup.
  if ($script:CosaWingetCodes.ContainsKey([int]$ExitCode)) {
    return $script:CosaWingetCodes[[int]$ExitCode]
  }
  $unsigned = [System.BitConverter]::ToUInt32([System.BitConverter]::GetBytes([int]$ExitCode), 0)
  return ("UNKNOWN_0x{0:X8}" -f $unsigned)
}

function Get-CosaInstallOutcome {
  <#
    Classifies an install/upgrade attempt into an outcome the UI can act on.
    Status is one of:
      Installed | AlreadyInstalled | RebootRequired | NoUpgrade |
      NeedsElevation | Cancelled | NotFound | Failed
    Succeeded means "the app is on the machine now", which is the only thing
    the caller actually cares about when deciding to track it.
  #>
  param(
    [Parameter(Mandatory = $true)]$Result,
    [string]$Operation = "install"
  )

  $code = [int]$Result.ExitCode
  $name = Get-CosaWingetCodeName -ExitCode $code
  $text = [string]$Result.Combined

  $status = "Failed"
  $succeeded = $false
  $message = ""

  # Same classification for install and upgrade; only the wording differs.
  $doneWord = "Installed."
  if ($Operation -eq "upgrade") { $doneWord = "Updated." }

  if ($code -eq 0) {
    $status = "Installed"; $succeeded = $true; $message = $doneWord
  }
  elseif ($name -eq "INSTALL_ALREADY_INSTALLED") {
    $status = "AlreadyInstalled"; $succeeded = $true; $message = "Already installed."
  }
  elseif ($name -eq "UPDATE_NOT_APPLICABLE") {
    $status = "NoUpgrade"; $succeeded = $true; $message = "Already at the latest version."
  }
  elseif ($name -eq "INSTALL_REBOOT_REQUIRED_TO_FINISH" -or
          $name -eq "INSTALL_REBOOT_REQUIRED_FOR_INSTALL" -or
          $name -eq "INSTALL_REBOOT_INITIATED") {
    $status = "RebootRequired"; $succeeded = $true
    $message = ($doneWord.TrimEnd(".") + " - restart required to finish.")
  }
  elseif ($name -eq "COMMAND_REQUIRES_ADMIN") {
    $status = "NeedsElevation"; $message = "This package needs administrator rights."
  }
  elseif ($name -eq "INSTALL_CANCELLED_BY_USER") {
    $status = "Cancelled"; $message = "Cancelled."
  }
  elseif ($name -eq "NO_APPLICATIONS_FOUND" -or $name -eq "NO_APPLICABLE_INSTALLER") {
    $status = "NotFound"; $message = "No installer available for this machine."
  }
  elseif ($name -eq "TIMED_OUT") {
    $status = "Failed"; $message = "Timed out."
  }
  else {
    $status = "Failed"
    $message = ("winget error {0} (0x{1:X8})." -f $name, $code)
  }

  # Text is a secondary signal for codes we do not recognise. It can only ever
  # upgrade a Failed verdict, never downgrade a success. Three guards keep it
  # honest: a documented failure code is authoritative and is not second
  # guessed, a timeout is never a success no matter what got printed, and any
  # explicit failure wording in the output vetoes the rescue.
  $mayRescue = (-not $succeeded) -and
               ($status -eq "Failed") -and
               (-not $Result.TimedOut) -and
               ($name -like "UNKNOWN_*") -and
               ($text -notmatch "(?im)^\s*(install(er)? failed|failed to install|error:)")

  if ($mayRescue) {
    if ($text -match "already installed" -and $text -notmatch "failed") {
      $status = "AlreadyInstalled"; $succeeded = $true; $message = "Already installed."
    }
    elseif ($text -match "No applicable (update|upgrade) found") {
      $status = "NoUpgrade"; $succeeded = $true; $message = "Already at the latest version."
    }
    elseif ($text -match "restart|reboot") {
      if ($text -match "Successfully installed") {
        $status = "RebootRequired"; $succeeded = $true
        $message = ($doneWord.TrimEnd(".") + " - restart required to finish.")
      }
    }
    elseif ($text -match "Successfully installed") {
      $status = "Installed"; $succeeded = $true; $message = $doneWord
    }
  }

  return [pscustomobject]@{
    Status    = $status
    Succeeded = $succeeded
    Message   = $message
    CodeName  = $name
    ExitCode  = $code
    Operation = $Operation
  }
}

# ----------------------------
# Shared argument sets
# ----------------------------
function Get-CosaBaseInstallArgs {
  # --source winget pins us to the community repo, so msstore never triggers
  # an interactive prompt that would hang a redirected process.
  # --disable-interactivity is the belt to that braces.
  return @(
    "--exact",
    "--source", "winget",
    "--accept-package-agreements",
    "--accept-source-agreements",
    "--disable-interactivity"
  )
}

# ----------------------------
# Bulk status queries
# ----------------------------
# A status map holds two things: exact id -> value, and the ids winget printed
# truncated. Looking a package up must consider both, because winget clips its
# Id column to the console width. Matching only the exact key is precisely what
# made 0.3.x lose track of LibreOffice, Temurin and every other long id.
function New-CosaStatusMap {
  return [pscustomobject]@{
    Exact     = @{}
    Truncated = @{}   # prefix -> value
  }
}

function Add-CosaStatusMapEntry {
  param($Map, [string]$Id, [string]$Value, [bool]$Truncated = $false)
  if ([string]::IsNullOrWhiteSpace($Id)) { return }
  $key = $Id.ToLowerInvariant()
  if ($Truncated) { $Map.Truncated[$key] = $Value } else { $Map.Exact[$key] = $Value }
}

function Get-CosaStatusMapCount {
  param($Map)
  if ($null -eq $Map) { return 0 }
  return ($Map.Exact.Count + $Map.Truncated.Count)
}

function Test-CosaStatusMapHas {
  param($Map, [string]$WingetId)
  if ($null -eq $Map -or [string]::IsNullOrWhiteSpace($WingetId)) { return $false }
  $key = $WingetId.ToLowerInvariant()
  if ($Map.Exact.ContainsKey($key)) { return $true }
  foreach ($prefix in $Map.Truncated.Keys) {
    if ($key.StartsWith($prefix)) { return $true }
  }
  return $false
}

function Get-CosaStatusMapValue {
  param($Map, [string]$WingetId)
  if ($null -eq $Map -or [string]::IsNullOrWhiteSpace($WingetId)) { return "" }
  $key = $WingetId.ToLowerInvariant()
  if ($Map.Exact.ContainsKey($key)) { return $Map.Exact[$key] }
  foreach ($prefix in $Map.Truncated.Keys) {
    if ($key.StartsWith($prefix)) { return $Map.Truncated[$prefix] }
  }
  return ""
}

function Get-CosaInstalledMap {
  <#
    One `winget list` call for the whole machine instead of one per app.
    Returns a hashtable keyed by lower-cased winget id -> installed version.
    Parsing is column-position based off the header row, which survives the
    ellipsis truncation that broke the old substring match.
  #>
  param([int]$TimeoutSeconds = 240)

  $map = New-CosaStatusMap
  if (-not (Test-CosaWinget)) { return $map }

  $res = Invoke-CosaWinget -Arguments @("list", "--accept-source-agreements", "--disable-interactivity") -TimeoutSeconds $TimeoutSeconds
  if ($res.TimedOut) {
    Write-CosaLog "winget list timed out; treating all apps as not installed." "WARN"
    return $map
  }

  foreach ($row in (Read-CosaWingetTable -Text $res.StdOut)) {
    Add-CosaStatusMapEntry -Map $map -Id $row.Id -Value $row.Version -Truncated $row.Truncated
  }
  Write-CosaLog ("winget list reported {0} installed package(s)." -f (Get-CosaStatusMapCount $map)) "DEBUG"
  return $map
}

function Get-CosaUpgradeMap {
  # Returns lower-cased id -> available version, for apps with a pending update.
  param([int]$TimeoutSeconds = 240)

  $map = New-CosaStatusMap
  if (-not (Test-CosaWinget)) { return $map }

  $res = Invoke-CosaWinget -Arguments @("upgrade", "--include-unknown", "--accept-source-agreements", "--disable-interactivity") -TimeoutSeconds $TimeoutSeconds
  if ($res.TimedOut) { return $map }

  foreach ($row in (Read-CosaWingetTable -Text $res.StdOut -RequireAvailable)) {
    Add-CosaStatusMapEntry -Map $map -Id $row.Id -Value $row.Available -Truncated $row.Truncated
  }
  Write-CosaLog ("winget upgrade reported {0} package(s) with updates." -f (Get-CosaStatusMapCount $map)) "DEBUG"
  return $map
}

function Read-CosaWingetTable {
  <#
    Parses winget's fixed-width table output.

    winget aligns columns and pads with spaces, so we locate each column by the
    character offset of its header. Ids longer than the column are truncated
    with a Unicode ellipsis; we strip it and mark the row as a prefix match.
    That is why callers must compare with Test-CosaIdMatch rather than -eq.
  #>
  param(
    [Parameter(Mandatory = $true)][AllowEmptyString()][string]$Text,
    [switch]$RequireAvailable
  )

  $rows = @()
  if ([string]::IsNullOrWhiteSpace($Text)) { return , $rows }

  $lines = $Text -split "`r?`n"
  $headerIdx = -1
  for ($i = 0; $i -lt $lines.Count; $i++) {
    # The header is the line containing both Name and Id as separate columns.
    if ($lines[$i] -match '(^|\s)Name\s+' -and $lines[$i] -match '\sId\s+') {
      $headerIdx = $i
      break
    }
  }
  if ($headerIdx -lt 0) { return , $rows }

  $header = $lines[$headerIdx]
  $idStart = $header.IndexOf("Id")
  $versionStart = $header.IndexOf("Version")
  $availableStart = $header.IndexOf("Available")
  $sourceStart = $header.IndexOf("Source")
  if ($idStart -lt 0) { return , $rows }

  # Column ends are the start of the next present column.
  $idEnd = @($versionStart, $availableStart, $sourceStart, $header.Length) |
    Where-Object { $_ -gt $idStart } | Sort-Object | Select-Object -First 1
  if (-not $idEnd) { $idEnd = $header.Length }

  for ($i = $headerIdx + 1; $i -lt $lines.Count; $i++) {
    $line = $lines[$i]
    if ([string]::IsNullOrWhiteSpace($line)) { continue }
    # The dashed separator row under the header.
    if ($line -match '^\s*-{3,}') { continue }
    # Trailing summary lines such as "12 upgrades available."
    if ($line -match '^\s*\d+\s+(upgrades?|package)') { continue }
    if ($line.Length -le $idStart) { continue }

    $idField = ""
    if ($line.Length -ge $idEnd) {
      $idField = $line.Substring($idStart, $idEnd - $idStart)
    } else {
      $idField = $line.Substring($idStart)
    }
    $idField = $idField.Trim()
    if ([string]::IsNullOrWhiteSpace($idField)) { continue }

    $truncated = $false
    if ($idField -match '[…]$') { $truncated = $true; $idField = $idField -replace '[…]$', '' }
    if ($idField.EndsWith("...")) { $truncated = $true; $idField = $idField.Substring(0, $idField.Length - 3) }

    $name = $line.Substring(0, [Math]::Min($idStart, $line.Length)).Trim()

    $version = ""
    if ($versionStart -ge 0 -and $line.Length -gt $versionStart) {
      $vEnd = @($availableStart, $sourceStart, $header.Length) |
        Where-Object { $_ -gt $versionStart } | Sort-Object | Select-Object -First 1
      if (-not $vEnd -or $vEnd -gt $line.Length) { $vEnd = $line.Length }
      $version = $line.Substring($versionStart, $vEnd - $versionStart).Trim()
    }

    $available = ""
    if ($availableStart -ge 0 -and $line.Length -gt $availableStart) {
      $aEnd = @($sourceStart, $header.Length) |
        Where-Object { $_ -gt $availableStart } | Sort-Object | Select-Object -First 1
      if (-not $aEnd -or $aEnd -gt $line.Length) { $aEnd = $line.Length }
      $available = $line.Substring($availableStart, $aEnd - $availableStart).Trim()
    }

    if ($RequireAvailable -and [string]::IsNullOrWhiteSpace($available)) { continue }

    $rows += [pscustomobject]@{
      Name      = $name
      Id        = $idField
      Version   = $version
      Available = $available
      Truncated = $truncated
    }
  }

  return , $rows
}

function Test-CosaIdMatch {
  # Compares a catalog id against a (possibly truncated) id from winget output.
  param([string]$CatalogId, [string]$TableId, [bool]$Truncated = $false)
  if (-not $CatalogId -or -not $TableId) { return $false }
  $a = $CatalogId.ToLowerInvariant()
  $b = $TableId.ToLowerInvariant()
  if ($a -eq $b) { return $true }
  if ($Truncated -and $a.StartsWith($b)) { return $true }
  return $false
}

function Test-CosaPackageInstalled {
  <#
    Per-app check, used only as a secondary signal after an install.
    Relies on the exit code of `winget list --exact`, which is 0 when the
    package is present and NO_APPLICATIONS_FOUND when it is not. It does NOT
    require the id to appear in the text, because winget truncates it.
  #>
  param([Parameter(Mandatory = $true)][string]$WingetId)

  $res = Invoke-CosaWinget -Arguments @(
    "list", "--id", $WingetId, "--exact",
    "--accept-source-agreements", "--disable-interactivity"
  ) -TimeoutSeconds 120

  if ($res.TimedOut) { return $null }   # unknown, not "absent"
  if ($res.ExitCode -eq 0) { return $true }
  $name = Get-CosaWingetCodeName -ExitCode $res.ExitCode
  if ($name -eq "NO_APPLICATIONS_FOUND") { return $false }
  return $null                          # any other error means "cannot tell"
}

# ----------------------------
# Install / uninstall / upgrade
# ----------------------------
function Install-CosaPackage {
  param(
    [Parameter(Mandatory = $true)][string]$WingetId,
    [string]$DisplayName = $null,
    [switch]$AllowInteractiveFallback,
    [int]$TimeoutSeconds = 1800
  )

  if (-not $DisplayName) { $DisplayName = $WingetId }
  Write-CosaLog ("Installing {0} [{1}]" -f $DisplayName, $WingetId)

  $wgArgs = @("install", "--id", $WingetId) + (Get-CosaBaseInstallArgs) + @("--silent")
  $res = Invoke-CosaWinget -Arguments $wgArgs -TimeoutSeconds $TimeoutSeconds
  $outcome = Get-CosaInstallOutcome -Result $res -Operation "install"

  # Some installers reject silent mode outright. Retry once interactively
  # rather than reporting a failure the user cannot act on.
  if (-not $outcome.Succeeded -and $AllowInteractiveFallback) {
    $needsRetry = ($res.Combined -match "silent|/S\b|unattended|interactive") -or
                  ($outcome.CodeName -like "UNKNOWN_*") -or
                  ($outcome.CodeName -eq "NO_APPLICABLE_INSTALLER")
    if ($needsRetry) {
      Write-CosaLog ("Silent install failed for {0}; retrying without --silent." -f $WingetId) "WARN"
      $wgArgs2 = @("install", "--id", $WingetId) + (Get-CosaBaseInstallArgs)
      $res2 = Invoke-CosaWinget -Arguments $wgArgs2 -TimeoutSeconds $TimeoutSeconds
      $outcome2 = Get-CosaInstallOutcome -Result $res2 -Operation "install"
      if ($outcome2.Succeeded) { $res = $res2; $outcome = $outcome2 }
    }
  }

  Write-CosaLogBlock -Label "out" -Text $res.StdOut -Level "DEBUG"
  if ($res.StdErr) { Write-CosaLogBlock -Label "err" -Text $res.StdErr -Level "WARN" }

  if ($outcome.Succeeded) {
    Write-CosaLog ("{0}: {1}" -f $DisplayName, $outcome.Message)
  } else {
    Write-CosaLog ("{0}: {1}" -f $DisplayName, $outcome.Message) "ERROR"
  }

  return [pscustomobject]@{
    WingetId  = $WingetId
    Name      = $DisplayName
    Status    = $outcome.Status
    Succeeded = $outcome.Succeeded
    Message   = $outcome.Message
    CodeName  = $outcome.CodeName
    ExitCode  = $outcome.ExitCode
    StdOut    = $res.StdOut
    StdErr    = $res.StdErr
  }
}

function Uninstall-CosaPackage {
  param(
    [Parameter(Mandatory = $true)][string]$WingetId,
    [string]$DisplayName = $null,
    [int]$TimeoutSeconds = 1800
  )

  if (-not $DisplayName) { $DisplayName = $WingetId }
  Write-CosaLog ("Uninstalling {0} [{1}]" -f $DisplayName, $WingetId)

  $res = Invoke-CosaWinget -Arguments @(
    "uninstall", "--id", $WingetId, "--exact",
    "--accept-source-agreements", "--disable-interactivity", "--silent"
  ) -TimeoutSeconds $TimeoutSeconds

  $outcome = Get-CosaUninstallOutcome -Result $res

  Write-CosaLogBlock -Label "out" -Text $res.StdOut -Level "DEBUG"
  if (-not $outcome.Succeeded -and $res.StdErr) { Write-CosaLogBlock -Label "err" -Text $res.StdErr -Level "ERROR" }

  if ($outcome.Succeeded) {
    Write-CosaLog ("{0}: {1}" -f $DisplayName, $outcome.Message)
  } else {
    Write-CosaLog ("{0}: {1}" -f $DisplayName, $outcome.Message) "ERROR"
  }

  return [pscustomobject]@{
    WingetId  = $WingetId
    Name      = $DisplayName
    Status    = $outcome.Status
    Succeeded = $outcome.Succeeded
    Message   = $outcome.Message
    CodeName  = $outcome.CodeName
    ExitCode  = $outcome.ExitCode
    StdOut    = $res.StdOut
    StdErr    = $res.StdErr
  }
}

function Get-CosaUninstallOutcome {
  <#
    Classifies a removal. Like the install classifier, "succeeded" means the
    machine is now in the state the user asked for - which includes the package
    already being absent.
  #>
  param([Parameter(Mandatory = $true)]$Result)

  $code = [int]$Result.ExitCode
  $name = Get-CosaWingetCodeName -ExitCode $code
  $text = [string]$Result.Combined

  $status = "Failed"
  $succeeded = $false
  $message = ""

  if ($code -eq 0) {
    $status = "Uninstalled"; $succeeded = $true; $message = "Uninstalled."
  }
  elseif ($name -eq "NO_APPLICATIONS_FOUND" -or $name -eq "NO_UNINSTALL_INFO_FOUND") {
    # Nothing to remove is already the state the user wanted.
    $status = "Uninstalled"; $succeeded = $true; $message = "Was not installed."
  }
  elseif ($name -eq "INSTALL_REBOOT_REQUIRED_TO_FINISH" -or $name -eq "INSTALL_REBOOT_INITIATED") {
    $status = "RebootRequired"; $succeeded = $true; $message = "Uninstalled - restart required to finish."
  }
  elseif ($name -eq "COMMAND_REQUIRES_ADMIN") {
    $status = "NeedsElevation"; $message = "Needs administrator rights."
  }
  elseif ($name -eq "INSTALL_PACKAGE_IN_USE" -or $name -eq "INSTALL_FILE_IN_USE") {
    $status = "Failed"; $message = "The app is running. Close it and try again."
  }
  elseif ($name -eq "TIMED_OUT") {
    $status = "Failed"; $message = "Timed out."
  }
  else {
    $status = "Failed"; $message = ("winget error {0} (0x{1:X8})." -f $name, $code)
  }

  if (-not $succeeded -and $status -eq "Failed" -and -not $Result.TimedOut -and $name -like "UNKNOWN_*") {
    if ($text -match "No installed package found") {
      $status = "Uninstalled"; $succeeded = $true; $message = "Was not installed."
    }
  }

  return [pscustomobject]@{
    Status    = $status
    Succeeded = $succeeded
    Message   = $message
    CodeName  = $name
    ExitCode  = $code
    Operation = "uninstall"
  }
}

function Update-CosaPackage {
  param(
    [Parameter(Mandatory = $true)][string]$WingetId,
    [string]$DisplayName = $null,
    [int]$TimeoutSeconds = 1800
  )

  if (-not $DisplayName) { $DisplayName = $WingetId }
  Write-CosaLog ("Upgrading {0} [{1}]" -f $DisplayName, $WingetId)

  $wgArgs = @("upgrade", "--id", $WingetId) + (Get-CosaBaseInstallArgs) + @("--silent", "--include-unknown")
  $res = Invoke-CosaWinget -Arguments $wgArgs -TimeoutSeconds $TimeoutSeconds
  $outcome = Get-CosaInstallOutcome -Result $res -Operation "upgrade"

  Write-CosaLogBlock -Label "out" -Text $res.StdOut -Level "DEBUG"
  if (-not $outcome.Succeeded -and $res.StdErr) { Write-CosaLogBlock -Label "err" -Text $res.StdErr -Level "ERROR" }

  return [pscustomobject]@{
    WingetId  = $WingetId
    Name      = $DisplayName
    Status    = $outcome.Status
    Succeeded = $outcome.Succeeded
    Message   = $outcome.Message
    CodeName  = $outcome.CodeName
    ExitCode  = $outcome.ExitCode
    StdOut    = $res.StdOut
    StdErr    = $res.StdErr
  }
}

function Test-CosaPackageExists {
  # Used by Verify-Catalog to prove every id in the catalog is real.
  param([Parameter(Mandatory = $true)][string]$WingetId)
  $res = Invoke-CosaWinget -Arguments @(
    "show", "--id", $WingetId, "--exact",
    "--source", "winget", "--accept-source-agreements", "--disable-interactivity"
  ) -TimeoutSeconds 120
  return ($res.ExitCode -eq 0)
}

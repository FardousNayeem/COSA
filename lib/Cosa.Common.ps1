# Cosa.Common.ps1 - logging, array/property helpers, environment probes.
# Targets Windows PowerShell 5.1 and PowerShell 7+. Avoid PS7-only syntax here.

# ----------------------------
# Array normalisation
# ----------------------------
function ConvertTo-CosaArray {
  # The leading comma stops PowerShell from unrolling the array on return.
  param([Parameter(ValueFromPipeline = $true)]$Value)
  if ($null -eq $Value) { return , @() }
  return , @($Value)
}

function Get-CosaProp {
  # StrictMode-safe property read with a default. The old code read properties
  # straight off ConvertFrom-Json objects, which threw whenever an older
  # state.json lacked a field.
  param($Object, [string]$Name, $Default = $null)
  if ($null -eq $Object) { return $Default }
  $prop = $null
  try { $prop = $Object.PSObject.Properties[$Name] } catch { return $Default }
  if ($null -eq $prop) { return $Default }
  if ($null -eq $prop.Value) { return $Default }
  return $prop.Value
}

function Set-CosaProp {
  # Adds the property when missing, otherwise assigns. Works on PSCustomObject
  # from ConvertFrom-Json under StrictMode.
  param($Object, [string]$Name, $Value)
  if ($null -eq $Object) { return }
  if ($null -eq $Object.PSObject.Properties[$Name]) {
    Add-Member -InputObject $Object -MemberType NoteProperty -Name $Name -Value $Value -Force
  } else {
    $Object.$Name = $Value
  }
}

# ----------------------------
# Logging
# ----------------------------
$script:CosaLogPath = $null
$script:CosaQuietConsole = $false

function Initialize-CosaLog {
  param(
    [Parameter(Mandatory = $true)][string]$LogsDir,
    [switch]$QuietConsole
  )
  if (-not (Test-Path $LogsDir)) {
    New-Item -ItemType Directory -Force -Path $LogsDir | Out-Null
  }
  $stamp = Get-Date -Format "yyyyMMdd_HHmmss"
  $script:CosaLogPath = Join-Path $LogsDir ("cosa_{0}.log" -f $stamp)
  $script:CosaQuietConsole = [bool]$QuietConsole
  Set-Content -Path $script:CosaLogPath -Value "" -Encoding UTF8
  return $script:CosaLogPath
}

function Get-CosaLogPath { return $script:CosaLogPath }

function Set-CosaQuietConsole {
  param([bool]$Quiet)
  $script:CosaQuietConsole = $Quiet
}

function Write-CosaLog {
  param(
    [Parameter(Mandatory = $true)][AllowEmptyString()][string]$Message,
    [ValidateSet("DEBUG", "INFO", "WARN", "ERROR")][string]$Level = "INFO"
  )
  $line = "[{0}] [{1}] {2}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss"), $Level, $Message
  if ($script:CosaLogPath) {
    try { Add-Content -Path $script:CosaLogPath -Value $line -Encoding UTF8 } catch { }
  }
  if ($script:CosaQuietConsole) { return }
  switch ($Level) {
    "ERROR" { Write-Host $line -ForegroundColor Red }
    "WARN"  { Write-Host $line -ForegroundColor Yellow }
    "DEBUG" { }
    default { Write-Host $line }
  }
}

function Write-CosaLogBlock {
  # Records multi-line winget output into the log without spamming the console.
  param([string]$Label, [string]$Text, [string]$Level = "DEBUG")
  if ([string]::IsNullOrWhiteSpace($Text)) { return }
  $lines = $Text -split "`r?`n"
  foreach ($l in $lines) {
    if (-not [string]::IsNullOrWhiteSpace($l)) {
      Write-CosaLog ("{0}| {1}" -f $Label, $l.TrimEnd()) $Level
    }
  }
}

# ----------------------------
# JSON
# ----------------------------
function Read-CosaJson {
  param([Parameter(Mandatory = $true)][string]$Path)
  if (-not (Test-Path $Path)) { return $null }
  $raw = Get-Content -Raw -Path $Path -Encoding UTF8
  if ([string]::IsNullOrWhiteSpace($raw)) { return $null }
  # Strip a UTF-8 BOM; ConvertFrom-Json on PS 5.1 chokes on it.
  $raw = $raw -replace "^\xEF\xBB\xBF", ""
  $raw = $raw.TrimStart([char]0xFEFF)
  try {
    return ($raw | ConvertFrom-Json)
  } catch {
    throw ("Invalid JSON in {0}: {1}" -f $Path, $_.Exception.Message)
  }
}

function Write-CosaJson {
  param(
    [Parameter(Mandatory = $true)][string]$Path,
    [Parameter(Mandatory = $true)]$Object
  )
  $dir = Split-Path -Parent $Path
  if ($dir -and -not (Test-Path $dir)) {
    New-Item -ItemType Directory -Force -Path $dir | Out-Null
  }
  $json = $Object | ConvertTo-Json -Depth 12
  # Write atomically so a crash mid-write cannot corrupt state.json.
  $tmp = "$Path.tmp"
  Set-Content -Path $tmp -Value $json -Encoding UTF8
  Move-Item -Path $tmp -Destination $Path -Force
}

# ----------------------------
# Environment probes
# ----------------------------
function Test-CosaWindows {
  if ($null -ne (Get-Variable -Name IsWindows -Scope Global -ErrorAction SilentlyContinue)) {
    return [bool]$global:IsWindows
  }
  # Windows PowerShell 5.1 has no $IsWindows and only ever runs on Windows.
  return $true
}

function Test-CosaAdmin {
  if (-not (Test-CosaWindows)) { return $false }
  try {
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = New-Object Security.Principal.WindowsPrincipal($id)
    return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
  } catch {
    return $false
  }
}

function Get-CosaArchTag {
  $arch = $env:PROCESSOR_ARCHITECTURE
  if ($arch -eq "ARM64") { return "arm64" }
  if ($arch -eq "AMD64") { return "x64" }
  if ([Environment]::Is64BitOperatingSystem) { return "x64" }
  return "x86"
}

function Test-CosaInteractiveConsole {
  # The full-screen UI needs raw key reads and cursor control. ISE, remoting
  # sessions and redirected stdin cannot provide those, so we fall back.
  if ($env:COSA_FORCE_SIMPLE_UI -eq "1") { return $false }
  if ($Host.Name -eq "Windows PowerShell ISE Host") { return $false }
  try {
    if ([Console]::IsInputRedirected) { return $false }
  } catch { return $false }
  try {
    $null = $Host.UI.RawUI.KeyAvailable
  } catch { return $false }
  try {
    if ($Host.UI.RawUI.WindowSize.Width -lt 40) { return $false }
  } catch { return $false }
  return $true
}

function Format-CosaDuration {
  param([TimeSpan]$Span)
  if ($Span.TotalSeconds -lt 60) { return ("{0:n0}s" -f $Span.TotalSeconds) }
  return ("{0:n0}m {1:n0}s" -f [Math]::Floor($Span.TotalMinutes), $Span.Seconds)
}

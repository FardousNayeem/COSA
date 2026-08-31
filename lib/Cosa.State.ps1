# Cosa.State.ps1 - the record of what COSA installed.
#
# Every read is defensive: a state file written by an older COSA, or one that
# got truncated, must never take the app down. 0.3.x ran StrictMode over raw
# ConvertFrom-Json output and died on its own older files.

$script:CosaStateSchema = 2

function New-CosaState {
  param([string]$CosaVersion = "0.0.0")
  return [pscustomobject]@{
    schemaVersion = $script:CosaStateSchema
    cosaVersion   = $CosaVersion
    createdAt     = (Get-Date).ToString("o")
    lastRunAt     = $null
    managedApps   = @()
  }
}

function ConvertTo-CosaManagedApp {
  param($Raw)
  $wingetId = [string](Get-CosaProp $Raw "wingetId" "")
  if ([string]::IsNullOrWhiteSpace($wingetId)) { return $null }
  return [pscustomobject]@{
    wingetId        = $wingetId
    name            = [string](Get-CosaProp $Raw "name" $wingetId)
    pinned          = [bool](Get-CosaProp $Raw "pinned" $false)
    installedAt     = [string](Get-CosaProp $Raw "installedAt" "")
    lastSeenVersion = [string](Get-CosaProp $Raw "lastSeenVersion" "")
    lastStatus      = [string](Get-CosaProp $Raw "lastStatus" "managed")
  }
}

function Repair-CosaState {
  # Brings any shape of input up to the current schema.
  param($Raw, [string]$CosaVersion = "0.0.0")

  if ($null -eq $Raw) { return New-CosaState -CosaVersion $CosaVersion }

  $state = New-CosaState -CosaVersion $CosaVersion
  Set-CosaProp $state "createdAt" ([string](Get-CosaProp $Raw "createdAt" $state.createdAt))
  Set-CosaProp $state "lastRunAt" (Get-CosaProp $Raw "lastRunAt" $null)

  # ConvertTo-Json unwraps single-element arrays, so managedApps can come back
  # as one object rather than a list.
  $rawApps = ConvertTo-CosaArray (Get-CosaProp $Raw "managedApps" @())
  $apps = @()
  $seen = @{}
  foreach ($r in $rawApps) {
    $m = ConvertTo-CosaManagedApp -Raw $r
    if ($null -eq $m) { continue }
    $key = $m.wingetId.ToLowerInvariant()
    if ($seen.ContainsKey($key)) { continue }
    $seen[$key] = $true
    $apps += $m
  }
  Set-CosaProp $state "managedApps" (ConvertTo-CosaArray $apps)
  return $state
}

function Get-CosaState {
  param(
    [Parameter(Mandatory = $true)][string]$Path,
    [string]$CosaVersion = "0.0.0"
  )

  $raw = $null
  if (Test-Path $Path) {
    try {
      $raw = Read-CosaJson -Path $Path
    } catch {
      # A corrupt file is recoverable: keep a copy, start clean, carry on.
      Write-CosaLog ("state.json is unreadable ({0}); starting a fresh one." -f $_.Exception.Message) "WARN"
      try { Copy-Item -Path $Path -Destination ($Path + ".corrupt") -Force } catch { }
      $raw = $null
    }
  }

  $state = Repair-CosaState -Raw $raw -CosaVersion $CosaVersion
  if (-not (Test-Path $Path)) { Save-CosaState -State $state -Path $Path }
  return $state
}

function Save-CosaState {
  param(
    [Parameter(Mandatory = $true)]$State,
    [Parameter(Mandatory = $true)][string]$Path,
    [string]$CosaVersion = $null
  )
  Set-CosaProp $State "lastRunAt" ((Get-Date).ToString("o"))
  Set-CosaProp $State "schemaVersion" $script:CosaStateSchema
  if ($CosaVersion) { Set-CosaProp $State "cosaVersion" $CosaVersion }
  # Force an array so a one-app state round-trips correctly.
  Set-CosaProp $State "managedApps" (ConvertTo-CosaArray $State.managedApps)
  Write-CosaJson -Path $Path -Object $State
}

function Get-CosaManagedIndex {
  param($State, [string]$WingetId)
  $apps = ConvertTo-CosaArray $State.managedApps
  for ($i = 0; $i -lt $apps.Count; $i++) {
    if ($apps[$i].wingetId -eq $WingetId) { return $i }
  }
  return -1
}

function Add-CosaManagedApp {
  param(
    [Parameter(Mandatory = $true)]$State,
    [Parameter(Mandatory = $true)][string]$WingetId,
    [string]$Name = "",
    [string]$Status = "installed",
    [string]$Version = ""
  )

  if (-not $Name) { $Name = $WingetId }
  $apps = ConvertTo-CosaArray $State.managedApps
  $idx = Get-CosaManagedIndex -State $State -WingetId $WingetId

  if ($idx -ge 0) {
    Set-CosaProp $apps[$idx] "lastStatus" $Status
    Set-CosaProp $apps[$idx] "name" $Name
    if ($Version) { Set-CosaProp $apps[$idx] "lastSeenVersion" $Version }
    Set-CosaProp $State "managedApps" (ConvertTo-CosaArray $apps)
    return
  }

  $entry = [pscustomobject]@{
    wingetId        = $WingetId
    name            = $Name
    pinned          = $false
    installedAt     = (Get-Date).ToString("o")
    lastSeenVersion = $Version
    lastStatus      = $Status
  }
  Set-CosaProp $State "managedApps" (ConvertTo-CosaArray ($apps + $entry))
}

function Remove-CosaManagedApp {
  param(
    [Parameter(Mandatory = $true)]$State,
    [Parameter(Mandatory = $true)][string]$WingetId
  )
  $apps = ConvertTo-CosaArray $State.managedApps
  Set-CosaProp $State "managedApps" (ConvertTo-CosaArray ($apps | Where-Object { $_.wingetId -ne $WingetId }))
}

function Set-CosaManagedPin {
  param(
    [Parameter(Mandatory = $true)]$State,
    [Parameter(Mandatory = $true)][string]$WingetId,
    [bool]$Pinned
  )
  $idx = Get-CosaManagedIndex -State $State -WingetId $WingetId
  if ($idx -lt 0) { return $false }
  $apps = ConvertTo-CosaArray $State.managedApps
  Set-CosaProp $apps[$idx] "pinned" $Pinned
  Set-CosaProp $State "managedApps" (ConvertTo-CosaArray $apps)
  return $true
}

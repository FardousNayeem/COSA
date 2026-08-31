# Cosa.Catalog.ps1 - loading and querying the app catalog.
#
# Schema v2 is an object with `apps` and `bundles`. A bare JSON array (the
# 0.3.x format) is still accepted and wrapped, so an old catalog keeps working.

function Import-CosaCatalog {
  param([Parameter(Mandatory = $true)][string]$Path)

  if (-not (Test-Path $Path)) { throw "Catalog not found: $Path" }
  $raw = Read-CosaJson -Path $Path
  if ($null -eq $raw) { throw "Catalog is empty: $Path" }

  $apps = @()
  $bundles = @()

  # Detect the shape by looking for the v2 `apps` property rather than by type.
  # ConvertFrom-Json collapses a one-element JSON array to a bare object, so
  # `-is [Array]` is not a reliable test for the legacy format.
  $hasAppsProp = $false
  if ($null -ne $raw -and -not ($raw -is [Array])) {
    $hasAppsProp = ($null -ne $raw.PSObject.Properties['apps'])
  }

  if ($hasAppsProp) {
    $apps = ConvertTo-CosaArray (Get-CosaProp $raw "apps" @())
    $bundles = ConvertTo-CosaArray (Get-CosaProp $raw "bundles" @())
  } else {
    # Legacy 0.3.x format: a bare array of apps, no bundles.
    $apps = ConvertTo-CosaArray $raw
  }

  # Normalise every app so the UI can read fields without StrictMode guards.
  $normalised = @()
  $autoId = 1
  foreach ($a in $apps) {
    if ($null -eq $a) { continue }
    $wingetId = [string](Get-CosaProp $a "wingetId" "")
    if ([string]::IsNullOrWhiteSpace($wingetId)) { continue }

    $id = Get-CosaProp $a "id" $null
    if ($null -eq $id) { $id = $autoId }
    $autoId = [Math]::Max([int]$autoId, [int]$id) + 1

    $normalised += [pscustomobject]@{
      id          = [int]$id
      name        = [string](Get-CosaProp $a "name" $wingetId)
      wingetId    = $wingetId
      category    = [string](Get-CosaProp $a "category" "Other")
      description = [string](Get-CosaProp $a "description" "")
      license     = [string](Get-CosaProp $a "license" "")
      homepage    = [string](Get-CosaProp $a "homepage" "")
      recommended = [bool](Get-CosaProp $a "recommended" $false)
      openSource  = [bool](Get-CosaProp $a "openSource" $true)
    }
  }

  $normalisedBundles = @()
  foreach ($b in $bundles) {
    if ($null -eq $b) { continue }
    $normalisedBundles += [pscustomobject]@{
      id          = [string](Get-CosaProp $b "id" "")
      name        = [string](Get-CosaProp $b "name" "Bundle")
      description = [string](Get-CosaProp $b "description" "")
      apps        = ConvertTo-CosaArray (Get-CosaProp $b "apps" @())
    }
  }

  return [pscustomobject]@{
    SchemaVersion = [int](Get-CosaProp $raw "schemaVersion" 1)
    Updated       = [string](Get-CosaProp $raw "updated" "")
    Apps          = ConvertTo-CosaArray $normalised
    Bundles       = ConvertTo-CosaArray $normalisedBundles
    Path          = $Path
  }
}

function Find-CosaApp {
  param(
    [Parameter(Mandatory = $true)]$Catalog,
    [string]$WingetId,
    [int]$Id = 0
  )
  foreach ($a in $Catalog.Apps) {
    if ($WingetId -and $a.wingetId -eq $WingetId) { return $a }
    if ($Id -gt 0 -and $a.id -eq $Id) { return $a }
  }
  return $null
}

function Get-CosaAppName {
  param([Parameter(Mandatory = $true)]$Catalog, [string]$WingetId)
  $a = Find-CosaApp -Catalog $Catalog -WingetId $WingetId
  if ($a) { return $a.name }
  return $WingetId
}

function Get-CosaCategories {
  param([Parameter(Mandatory = $true)]$Catalog)
  $cats = $Catalog.Apps | ForEach-Object { $_.category } | Sort-Object -Unique
  return ConvertTo-CosaArray $cats
}

function Get-CosaBundle {
  param([Parameter(Mandatory = $true)]$Catalog, [string]$BundleId)
  foreach ($b in $Catalog.Bundles) {
    if ($b.id -eq $BundleId) { return $b }
  }
  return $null
}

function Select-CosaApps {
  <#
    Filters the app list for the browser view. Search covers name, category,
    winget id and description so "browser" or "pdf" find the right things.
  #>
  param(
    [Parameter(Mandatory = $true)]$Apps,
    [string]$Search = "",
    [string]$Category = "",
    [switch]$FossOnly
  )

  $result = ConvertTo-CosaArray $Apps

  if ($FossOnly) {
    $result = @($result | Where-Object { $_.openSource })
  }

  if (-not [string]::IsNullOrWhiteSpace($Category) -and $Category -ne "All") {
    $result = @($result | Where-Object { $_.category -eq $Category })
  }

  if (-not [string]::IsNullOrWhiteSpace($Search)) {
    $needle = $Search.Trim().ToLowerInvariant()
    $result = @($result | Where-Object {
      $_.name.ToLowerInvariant().Contains($needle) -or
      $_.category.ToLowerInvariant().Contains($needle) -or
      $_.wingetId.ToLowerInvariant().Contains($needle) -or
      $_.description.ToLowerInvariant().Contains($needle)
    })
  }

  return ConvertTo-CosaArray $result
}

function Get-CosaSelection {
  # Parses "1,3,7-10" into a sorted, de-duplicated int array.
  param([Parameter(Mandatory = $true)][AllowEmptyString()][string]$InputText)

  $text = $InputText.Trim()
  if ([string]::IsNullOrWhiteSpace($text)) { return , @() }

  $set = New-Object 'System.Collections.Generic.HashSet[int]'
  $parts = $text.Split(",") | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne "" }

  foreach ($part in $parts) {
    if ($part -match "^\d+$") { [void]$set.Add([int]$part); continue }
    if ($part -match "^(\d+)\s*-\s*(\d+)$") {
      $a = [int]$Matches[1]; $b = [int]$Matches[2]
      if ($b -lt $a) { $t = $a; $a = $b; $b = $t }
      if (($b - $a) -gt 5000) { throw "Range too large: '$part'" }
      for ($i = $a; $i -le $b; $i++) { [void]$set.Add($i) }
      continue
    }
    throw "Invalid selection: '$part'. Use numbers, commas and ranges, e.g. 1,3,7-10."
  }

  $arr = @()
  foreach ($v in $set) { $arr += [int]$v }
  return , @($arr | Sort-Object)
}

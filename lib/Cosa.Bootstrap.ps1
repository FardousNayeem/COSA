# Cosa.Bootstrap.ps1 - installing winget (App Installer) when it is absent.
#
# Windows 11 and current Windows 10 ship App Installer, so this only runs on
# stripped or very stale images. Each step is best-effort and logged; a failure
# returns $false rather than throwing, so the caller can print useful advice.

function Enable-CosaTls12 {
  try {
    [Net.ServicePointManager]::SecurityProtocol =
      [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
  } catch { }
}

function Get-CosaDownload {
  param(
    [Parameter(Mandatory = $true)][string]$Url,
    [Parameter(Mandatory = $true)][string]$OutFile
  )
  Enable-CosaTls12
  Write-CosaLog ("Downloading " + $Url)
  # A visible progress bar makes Invoke-WebRequest an order of magnitude slower.
  $prev = $ProgressPreference
  $ProgressPreference = "SilentlyContinue"
  try {
    Invoke-WebRequest -Uri $Url -OutFile $OutFile -UseBasicParsing
  } finally {
    $ProgressPreference = $prev
  }
  if (-not (Test-Path $OutFile)) { throw ("Download produced no file: " + $Url) }
  return $OutFile
}

function Add-CosaAppxPackage {
  param([Parameter(Mandatory = $true)][string]$Path)
  if (-not (Test-Path $Path)) {
    Write-CosaLog ("Package missing: " + $Path) "WARN"
    return $false
  }
  try {
    Write-CosaLog ("Installing package: " + (Split-Path -Leaf $Path))
    Add-AppxPackage -Path $Path -ErrorAction Stop | Out-Null
    return $true
  } catch {
    # Already-installed and higher-version-present are both fine.
    $msg = $_.Exception.Message
    if ($msg -match "already installed" -or $msg -match "0x80073D06") {
      Write-CosaLog "  (a newer version is already present)" "DEBUG"
      return $true
    }
    Write-CosaLog ("  failed: " + $msg) "WARN"
    return $false
  }
}

function Install-CosaVCLibs {
  param([string]$TempDir, [string]$ArchTag)
  $url = "https://aka.ms/Microsoft.VCLibs.$ArchTag.14.00.Desktop.appx"
  $out = Join-Path $TempDir ("Microsoft.VCLibs.{0}.14.00.Desktop.appx" -f $ArchTag)
  try {
    Get-CosaDownload -Url $url -OutFile $out | Out-Null
    return (Add-CosaAppxPackage -Path $out)
  } catch {
    Write-CosaLog ("VCLibs step failed: " + $_.Exception.Message) "WARN"
    return $false
  }
}

function Install-CosaUiXaml {
  param([string]$TempDir, [string]$ArchTag)
  try {
    Enable-CosaTls12
    $idx = Invoke-RestMethod -Uri "https://api.nuget.org/v3-flatcontainer/microsoft.ui.xaml/index.json" -UseBasicParsing
    $versions = @($idx.versions | Where-Object { $_ -match "^2\.8\." })
    if ($versions.Count -eq 0) {
      Write-CosaLog "No Microsoft.UI.Xaml 2.8.x on NuGet." "WARN"
      return $false
    }
    $ver = ($versions | Sort-Object { [version]$_ } -Descending)[0]
    Write-CosaLog ("Microsoft.UI.Xaml " + $ver)

    $nupkg = Join-Path $TempDir ("microsoft.ui.xaml.{0}.zip" -f $ver)
    Get-CosaDownload -Url ("https://api.nuget.org/v3-flatcontainer/microsoft.ui.xaml/{0}/microsoft.ui.xaml.{0}.nupkg" -f $ver) -OutFile $nupkg | Out-Null

    $extract = Join-Path $TempDir ("uixaml_" + $ver)
    if (Test-Path $extract) { Remove-Item -Recurse -Force $extract }
    Expand-Archive -Path $nupkg -DestinationPath $extract -Force

    $appxDir = Join-Path $extract ("tools\AppX\{0}\Release" -f $ArchTag)
    if (-not (Test-Path $appxDir)) {
      Write-CosaLog ("No WinUI payload at " + $appxDir) "WARN"
      return $false
    }
    $appx = Get-ChildItem -Path $appxDir -Filter "*.appx" | Select-Object -First 1
    if (-not $appx) { return $false }
    return (Add-CosaAppxPackage -Path $appx.FullName)
  } catch {
    Write-CosaLog ("WinUI step failed: " + $_.Exception.Message) "WARN"
    return $false
  }
}

function Install-CosaAppInstaller {
  param([string]$TempDir)
  try {
    $out = Join-Path $TempDir "Microsoft.DesktopAppInstaller.msixbundle"
    Get-CosaDownload -Url "https://aka.ms/getwinget" -OutFile $out | Out-Null
    return (Add-CosaAppxPackage -Path $out)
  } catch {
    Write-CosaLog ("App Installer step failed: " + $_.Exception.Message) "WARN"
    return $false
  }
}

function Install-CosaWinget {
  if (Test-CosaWinget) { return $true }
  if (-not (Test-CosaWindows)) { return $false }

  $arch = Get-CosaArchTag
  Write-CosaLog ("Bootstrapping winget for " + $arch)

  $tempDir = Join-Path $env:TEMP ("cosa_bootstrap_" + (Get-Date -Format "yyyyMMdd_HHmmss"))
  New-Item -ItemType Directory -Force -Path $tempDir | Out-Null

  try {
    # Dependencies first; App Installer will not register without them.
    [void](Install-CosaVCLibs -TempDir $tempDir -ArchTag $arch)
    [void](Install-CosaUiXaml -TempDir $tempDir -ArchTag $arch)
    [void](Install-CosaAppInstaller -TempDir $tempDir)

    # Registration is asynchronous; give it a moment before re-probing.
    for ($i = 0; $i -lt 10; $i++) {
      Start-Sleep -Seconds 1
      if (Resolve-CosaWingetPath -Force) {
        Write-CosaLog ("winget is now available: " + (Get-CosaWingetVersion))
        return $true
      }
    }

    Write-CosaLog "Bootstrap finished but winget is still not visible." "WARN"
    return $false
  }
  catch {
    Write-CosaLog ("Bootstrap failed: " + $_.Exception.Message) "ERROR"
    return $false
  }
  finally {
    try { Remove-Item -Recurse -Force $tempDir -ErrorAction SilentlyContinue } catch { }
  }
}

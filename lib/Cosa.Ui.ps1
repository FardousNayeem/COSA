# Cosa.Ui.ps1 - the full-screen checkbox browser and its plain-text fallback.
#
# Rendering deliberately uses Write-Host with -ForegroundColor rather than ANSI
# escapes, because legacy conhost on Windows 10 does not always have virtual
# terminal processing enabled. Frames are drawn by parking the cursor at the
# origin and overwriting padded lines, which avoids the flicker of Clear-Host.

# Script-scope state must be declared before first read: Set-StrictMode makes
# reading an undeclared variable a terminating error.
$script:CosaCanRewrite = $null

# ----------------------------
# Text helpers
# ----------------------------
function Format-CosaCell {
  # Pads or truncates to exactly $Width display columns.
  param([AllowNull()][string]$Text, [int]$Width)
  if ($Width -le 0) { return "" }
  if ($null -eq $Text) { $Text = "" }
  if ($Text.Length -eq $Width) { return $Text }
  if ($Text.Length -lt $Width) { return $Text.PadRight($Width) }
  if ($Width -eq 1) { return "…" }
  return ($Text.Substring(0, $Width - 1) + "…")
}

function Get-CosaConsoleSize {
  $w = 100; $h = 30
  try {
    $w = [Console]::WindowWidth
    $h = [Console]::WindowHeight
  } catch {
    try { $w = $Host.UI.RawUI.WindowSize.Width; $h = $Host.UI.RawUI.WindowSize.Height } catch { }
  }
  if ($w -lt 60) { $w = 60 }
  if ($h -lt 12) { $h = 12 }
  return [pscustomobject]@{ Width = $w; Height = $h }
}

# ----------------------------
# Frame buffer
# ----------------------------
# A frame is a list of lines; each line is a list of {Text, Fg, Bg} segments.
function New-CosaFrame { return New-Object System.Collections.ArrayList }

function Add-CosaLine {
  param(
    [Parameter(Mandatory = $true)]$Frame,
    [Parameter(Mandatory = $true)]$Segments
  )
  [void]$Frame.Add(@($Segments))
}

function New-CosaSegment {
  param([string]$Text, [string]$Fg = "Gray", [string]$Bg = $null)
  return [pscustomobject]@{ Text = $Text; Fg = $Fg; Bg = $Bg }
}

function Show-CosaFrame {
  param([Parameter(Mandatory = $true)]$Frame, [int]$Width)

  try { [Console]::SetCursorPosition(0, 0) } catch { Clear-Host }

  foreach ($line in $Frame) {
    $used = 0
    foreach ($seg in $line) {
      $text = [string]$seg.Text
      if ($used + $text.Length -gt $Width) {
        $text = $text.Substring(0, [Math]::Max(0, $Width - $used))
      }
      if ($text.Length -eq 0) { continue }
      $params = @{ Object = $text; NoNewline = $true }
      if ($seg.Fg) { $params['ForegroundColor'] = $seg.Fg }
      if ($seg.Bg) { $params['BackgroundColor'] = $seg.Bg }
      Write-Host @params
      $used += $text.Length
    }
    # Pad to the full width so leftovers from the previous frame are erased.
    if ($used -lt $Width) { Write-Host (" " * ($Width - $used)) -NoNewline }
    Write-Host ""
  }
}

function Clear-CosaScreen {
  try {
    [Console]::CursorVisible = $false
  } catch { }
  Clear-Host
}

function Restore-CosaScreen {
  try { [Console]::CursorVisible = $true } catch { }
}

# ----------------------------
# Status presentation
# ----------------------------
function Get-CosaAppStatus {
  <#
    Resolves one app's status from the bulk maps built at startup.
    Returns: Installed | UpdateAvailable | NotInstalled
  #>
  param(
    [Parameter(Mandatory = $true)]$App,
    $InstalledMap,
    $UpgradeMap
  )
  # Test-CosaStatusMapHas also matches ids winget printed truncated.
  if (-not (Test-CosaStatusMapHas -Map $InstalledMap -WingetId $App.wingetId)) { return "NotInstalled" }
  if (Test-CosaStatusMapHas -Map $UpgradeMap -WingetId $App.wingetId) { return "UpdateAvailable" }
  return "Installed"
}

function Get-CosaStatusText {
  param([string]$Status)
  switch ($Status) {
    "Installed"       { return "installed" }
    "UpdateAvailable" { return "update available" }
    default           { return "not installed" }
  }
}

function Get-CosaStatusColor {
  param([string]$Status)
  switch ($Status) {
    "Installed"       { return "Green" }
    "UpdateAvailable" { return "Yellow" }
    default           { return "DarkGray" }
  }
}

# ----------------------------
# Interactive browser
# ----------------------------
function Show-CosaBrowser {
  <#
    The main screen. Returns an action object the caller acts on:
      { Action = "install"|"uninstall"|"update"|"quit"|"refresh";
        Apps = <selected app objects> }
  #>
  param(
    [Parameter(Mandatory = $true)]$Catalog,
    [Parameter(Mandatory = $true)]$State,
    $InstalledMap,
    $UpgradeMap,
    [string]$Version = "",
    [string]$WingetVersion = "",
    [bool]$IsAdmin = $false,
    [hashtable]$PreSelected = $null
  )

  $selected = @{}
  if ($PreSelected) { foreach ($k in $PreSelected.Keys) { $selected[$k] = $true } }

  $search = ""
  $searchMode = $false
  $categoryIdx = 0
  $fossOnly = $false
  $cursor = 0
  $scroll = 0

  $categories = @("All") + (Get-CosaCategories -Catalog $Catalog)

  Clear-CosaScreen

  while ($true) {
    $size = Get-CosaConsoleSize
    $width = $size.Width
    $height = $size.Height

    $category = $categories[$categoryIdx]
    $view = Select-CosaApps -Apps $Catalog.Apps -Search $search -Category $category -FossOnly:$fossOnly

    if ($cursor -ge $view.Count) { $cursor = [Math]::Max(0, $view.Count - 1) }
    if ($cursor -lt 0) { $cursor = 0 }

    # Rows available for the list: total minus header (4) and footer (4).
    $listHeight = $height - 9
    if ($listHeight -lt 3) { $listHeight = 3 }

    if ($cursor -lt $scroll) { $scroll = $cursor }
    if ($cursor -ge $scroll + $listHeight) { $scroll = $cursor - $listHeight + 1 }
    if ($scroll -lt 0) { $scroll = 0 }

    # ---- column layout ----
    $wSel = 4
    $wStatus = 17
    $wCat = 13
    $wLicense = 12
    $wName = $width - $wSel - $wStatus - $wCat - $wLicense - 4
    if ($wName -lt 16) {
      $wName = [Math]::Max(16, $width - $wSel - $wStatus - 4)
      $wCat = 0; $wLicense = 0
    }

    $frame = New-CosaFrame

    # ---- header ----
    $adminTag = if ($IsAdmin) { "administrator" } else { "NOT elevated" }
    $adminColor = if ($IsAdmin) { "DarkGray" } else { "Red" }
    Add-CosaLine $frame @(
      (New-CosaSegment "  COSA " "Cyan"),
      (New-CosaSegment $Version "DarkCyan"),
      (New-CosaSegment ("  curated app installer") "DarkGray")
    )
    Add-CosaLine $frame @(
      (New-CosaSegment ("  winget " + $WingetVersion + "   ") "DarkGray"),
      (New-CosaSegment $adminTag $adminColor)
    )
    Add-CosaLine $frame @((New-CosaSegment ("  " + ("─" * [Math]::Max(1, $width - 4))) "DarkGray"))

    # ---- filter bar ----
    $searchLabel = if ($searchMode) { "Search: " } else { "Search: " }
    $searchShown = if ($searchMode) { $search + "_" } else { if ($search) { $search } else { "(press /)" } }
    $searchColor = if ($searchMode) { "White" } else { if ($search) { "Cyan" } else { "DarkGray" } }
    $fossText = if ($fossOnly) { "on" } else { "off" }
    $fossColor = if ($fossOnly) { "Cyan" } else { "DarkGray" }

    Add-CosaLine $frame @(
      (New-CosaSegment "  " "Gray"),
      (New-CosaSegment $searchLabel "DarkGray"),
      (New-CosaSegment (Format-CosaCell $searchShown 24) $searchColor),
      (New-CosaSegment "Category: " "DarkGray"),
      (New-CosaSegment (Format-CosaCell $category 14) "Cyan"),
      (New-CosaSegment "FOSS only: " "DarkGray"),
      (New-CosaSegment (Format-CosaCell $fossText 5) $fossColor),
      (New-CosaSegment ("{0} of {1}" -f $view.Count, $Catalog.Apps.Count) "DarkGray")
    )
    Add-CosaLine $frame @((New-CosaSegment "" "Gray"))

    # ---- column headings ----
    $hdr = @(
      (New-CosaSegment "     " "DarkGray"),
      (New-CosaSegment (Format-CosaCell "Name" $wName) "DarkGray")
    )
    if ($wCat -gt 0) { $hdr += (New-CosaSegment (Format-CosaCell "Category" $wCat) "DarkGray") }
    if ($wLicense -gt 0) { $hdr += (New-CosaSegment (Format-CosaCell "Licence" $wLicense) "DarkGray") }
    $hdr += (New-CosaSegment (Format-CosaCell "Status" $wStatus) "DarkGray")
    Add-CosaLine $frame $hdr

    # ---- rows ----
    if ($view.Count -eq 0) {
      Add-CosaLine $frame @((New-CosaSegment "     nothing matches that filter" "DarkYellow"))
      for ($i = 1; $i -lt $listHeight; $i++) { Add-CosaLine $frame @((New-CosaSegment "" "Gray")) }
    } else {
      for ($i = 0; $i -lt $listHeight; $i++) {
        $idx = $scroll + $i
        if ($idx -ge $view.Count) { Add-CosaLine $frame @((New-CosaSegment "" "Gray")); continue }

        $app = $view[$idx]
        $isCursor = ($idx -eq $cursor)
        $isSel = $selected.ContainsKey($app.wingetId)
        $status = Get-CosaAppStatus -App $app -InstalledMap $InstalledMap -UpgradeMap $UpgradeMap

        $bg = $null
        if ($isCursor) { $bg = "DarkBlue" }

        $pointer = if ($isCursor) { " > " } else { "   " }
        $box = if ($isSel) { "[x] " } else { "[ ] " }
        $boxColor = if ($isSel) { "Cyan" } else { "DarkGray" }
        $nameColor = if ($isCursor) { "White" } else { "Gray" }

        $row = @(
          (New-CosaSegment $pointer "Cyan" $bg),
          (New-CosaSegment $box $boxColor $bg),
          (New-CosaSegment (Format-CosaCell $app.name $wName) $nameColor $bg)
        )
        if ($wCat -gt 0) {
          $row += (New-CosaSegment (Format-CosaCell $app.category $wCat) "DarkCyan" $bg)
        }
        if ($wLicense -gt 0) {
          $licColor = if ($app.openSource) { "DarkGreen" } else { "DarkYellow" }
          $row += (New-CosaSegment (Format-CosaCell $app.license $wLicense) $licColor $bg)
        }
        $row += (New-CosaSegment (Format-CosaCell (Get-CosaStatusText $status) $wStatus) (Get-CosaStatusColor $status) $bg)
        Add-CosaLine $frame $row
      }
    }

    # ---- footer ----
    Add-CosaLine $frame @((New-CosaSegment ("  " + ("─" * [Math]::Max(1, $width - 4))) "DarkGray"))

    $selCount = $selected.Count
    $selColor = if ($selCount -gt 0) { "Cyan" } else { "DarkGray" }
    $desc = ""
    if ($view.Count -gt 0 -and $cursor -lt $view.Count) { $desc = $view[$cursor].description }
    Add-CosaLine $frame @(
      (New-CosaSegment "  " "Gray"),
      (New-CosaSegment ("{0} selected   " -f $selCount) $selColor),
      (New-CosaSegment (Format-CosaCell $desc ([Math]::Max(10, $width - 20))) "DarkGray")
    )

    if ($searchMode) {
      Add-CosaLine $frame @(
        (New-CosaSegment "  typing filters the list   " "DarkGray"),
        (New-CosaSegment "Enter" "White"), (New-CosaSegment " done   " "DarkGray"),
        (New-CosaSegment "Esc" "White"), (New-CosaSegment " clear" "DarkGray")
      )
    } else {
      Add-CosaLine $frame @(
        (New-CosaSegment "  " "Gray"),
        (New-CosaSegment "space" "White"), (New-CosaSegment " select  " "DarkGray"),
        (New-CosaSegment "enter" "White"), (New-CosaSegment " install  " "DarkGray"),
        (New-CosaSegment "u" "White"), (New-CosaSegment " update  " "DarkGray"),
        (New-CosaSegment "x" "White"), (New-CosaSegment " uninstall  " "DarkGray"),
        (New-CosaSegment "b" "White"), (New-CosaSegment " bundles" "DarkGray")
      )
      Add-CosaLine $frame @(
        (New-CosaSegment "  " "Gray"),
        (New-CosaSegment "/" "White"), (New-CosaSegment " search  " "DarkGray"),
        (New-CosaSegment "tab" "White"), (New-CosaSegment " category  " "DarkGray"),
        (New-CosaSegment "f" "White"), (New-CosaSegment " foss only  " "DarkGray"),
        (New-CosaSegment "a" "White"), (New-CosaSegment " all  " "DarkGray"),
        (New-CosaSegment "n" "White"), (New-CosaSegment " none  " "DarkGray"),
        (New-CosaSegment "r" "White"), (New-CosaSegment " refresh  " "DarkGray"),
        (New-CosaSegment "q" "White"), (New-CosaSegment " quit" "DarkGray")
      )
    }

    Show-CosaFrame -Frame $frame -Width $width

    # ---- input ----
    $key = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
    $vk = $key.VirtualKeyCode
    $ch = $key.Character

    if ($searchMode) {
      if ($vk -eq 13) { $searchMode = $false; continue }          # Enter
      if ($vk -eq 27) { $searchMode = $false; $search = ""; $cursor = 0; $scroll = 0; continue }  # Esc
      if ($vk -eq 8) {                                            # Backspace
        if ($search.Length -gt 0) { $search = $search.Substring(0, $search.Length - 1) }
        $cursor = 0; $scroll = 0; continue
      }
      if ($ch -and [int][char]$ch -ge 32) { $search += $ch; $cursor = 0; $scroll = 0 }
      continue
    }

    # Key dispatch is an if/elseif chain on purpose. `continue` inside a
    # PowerShell switch only leaves the switch, not the enclosing loop - the
    # same trap that kept 0.3.x's Exit option from ever exiting.
    $handled = $true
    if     ($vk -eq 38) { $cursor-- }                                # Up
    elseif ($vk -eq 40) { $cursor++ }                                # Down
    elseif ($vk -eq 33) { $cursor -= $listHeight }                   # PageUp
    elseif ($vk -eq 34) { $cursor += $listHeight }                   # PageDown
    elseif ($vk -eq 36) { $cursor = 0 }                              # Home
    elseif ($vk -eq 35) { $cursor = $view.Count - 1 }                # End
    elseif ($vk -eq 9) {                                             # Tab
      $categoryIdx = ($categoryIdx + 1) % $categories.Count
      $cursor = 0; $scroll = 0
    }
    elseif ($vk -eq 32) {                                            # Space
      if ($view.Count -gt 0) {
        $app = $view[$cursor]
        if ($selected.ContainsKey($app.wingetId)) { $selected.Remove($app.wingetId) }
        else { $selected[$app.wingetId] = $true }
        if ($cursor -lt $view.Count - 1) { $cursor++ }
      }
    }
    elseif ($vk -eq 13) {                                            # Enter
      if ($selected.Count -eq 0 -and $view.Count -gt 0) {
        # Nothing ticked: act on the row under the cursor.
        $selected[$view[$cursor].wingetId] = $true
      }
      if ($selected.Count -gt 0) {
        Restore-CosaScreen
        return [pscustomobject]@{ Action = "install"; Apps = (Resolve-CosaSelected $Catalog $selected) }
      }
    }
    elseif ($vk -eq 27) {                                            # Esc
      Restore-CosaScreen
      return [pscustomobject]@{ Action = "quit"; Apps = @() }
    }
    else { $handled = $false }

    if ($handled) { continue }

    $c = ""
    if ($ch) { $c = [string]$ch }

    if     ($c -ceq "/") { $searchMode = $true }
    elseif ($c -ceq "f") { $fossOnly = -not $fossOnly; $cursor = 0; $scroll = 0 }
    elseif ($c -ceq "a") { foreach ($a in $view) { $selected[$a.wingetId] = $true } }
    elseif ($c -ceq "n") { $selected = @{} }
    elseif ($c -ceq "r") { Restore-CosaScreen; return [pscustomobject]@{ Action = "refresh"; Apps = @() } }
    elseif ($c -ceq "q") { Restore-CosaScreen; return [pscustomobject]@{ Action = "quit"; Apps = @() } }
    elseif ($c -ceq "b") {
      $bundle = Show-CosaBundlePicker -Catalog $Catalog -Width $width
      if ($bundle) {
        foreach ($id in $bundle.apps) { $selected[$id] = $true }
        $search = ""; $categoryIdx = 0; $cursor = 0; $scroll = 0
      }
      Clear-CosaScreen
    }
    elseif ($c -ceq "u") {
      if ($selected.Count -eq 0 -and $view.Count -gt 0) { $selected[$view[$cursor].wingetId] = $true }
      if ($selected.Count -gt 0) {
        Restore-CosaScreen
        return [pscustomobject]@{ Action = "update"; Apps = (Resolve-CosaSelected $Catalog $selected) }
      }
    }
    elseif ($c -ceq "x") {
      if ($selected.Count -eq 0 -and $view.Count -gt 0) { $selected[$view[$cursor].wingetId] = $true }
      if ($selected.Count -gt 0) {
        Restore-CosaScreen
        return [pscustomobject]@{ Action = "uninstall"; Apps = (Resolve-CosaSelected $Catalog $selected) }
      }
    }
  }
}

function Resolve-CosaSelected {
  param($Catalog, [hashtable]$Selected)
  $out = @()
  foreach ($a in $Catalog.Apps) {
    if ($Selected.ContainsKey($a.wingetId)) { $out += $a }
  }
  return ConvertTo-CosaArray $out
}

function Show-CosaBundlePicker {
  param($Catalog, [int]$Width = 80)

  $bundles = ConvertTo-CosaArray $Catalog.Bundles
  if ($bundles.Count -eq 0) { return $null }

  $idx = 0
  Clear-CosaScreen
  while ($true) {
    $frame = New-CosaFrame
    Add-CosaLine $frame @((New-CosaSegment "  Bundles" "Cyan"))
    Add-CosaLine $frame @((New-CosaSegment ("  " + ("─" * [Math]::Max(1, $Width - 4))) "DarkGray"))
    Add-CosaLine $frame @((New-CosaSegment "  Pick a preset. It ticks those apps in the list; nothing installs yet." "DarkGray"))
    Add-CosaLine $frame @((New-CosaSegment "" "Gray"))

    for ($i = 0; $i -lt $bundles.Count; $i++) {
      $b = $bundles[$i]
      $isCur = ($i -eq $idx)
      $bg = $null
      $ptr = "   "
      $nameColor = "Gray"
      if ($isCur) { $bg = "DarkBlue"; $ptr = " > "; $nameColor = "White" }
      Add-CosaLine $frame @(
        (New-CosaSegment $ptr "Cyan" $bg),
        (New-CosaSegment (Format-CosaCell ("{0} ({1} apps)" -f $b.name, $b.apps.Count) 28) $nameColor $bg),
        (New-CosaSegment (Format-CosaCell $b.description ([Math]::Max(10, $Width - 36))) "DarkGray" $bg)
      )
    }

    Add-CosaLine $frame @((New-CosaSegment "" "Gray"))
    Add-CosaLine $frame @((New-CosaSegment ("  " + ("─" * [Math]::Max(1, $Width - 4))) "DarkGray"))
    Add-CosaLine $frame @(
      (New-CosaSegment "  " "Gray"),
      (New-CosaSegment "enter" "White"), (New-CosaSegment " choose   " "DarkGray"),
      (New-CosaSegment "esc" "White"), (New-CosaSegment " back" "DarkGray")
    )
    Show-CosaFrame -Frame $frame -Width $Width

    $key = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
    switch ($key.VirtualKeyCode) {
      38 { if ($idx -gt 0) { $idx-- } }
      40 { if ($idx -lt $bundles.Count - 1) { $idx++ } }
      13 { return $bundles[$idx] }
      27 { return $null }
    }
    if ($key.Character -eq "q") { return $null }
  }
}

# ----------------------------
# Progress + summary
# ----------------------------
function Show-CosaProgressHeader {
  param([string]$Title, [int]$Total)
  Clear-Host
  Write-Host ""
  Write-Host ("  " + $Title) -ForegroundColor Cyan
  Write-Host ("  " + ("─" * 68)) -ForegroundColor DarkGray
  Write-Host ""
}

function Test-CosaCanRewriteLine {
  # Overwriting the "working..." line needs a real console. When output is
  # piped or redirected, SetCursorPosition throws and we would leave two lines
  # per app, so callers skip the placeholder entirely.
  if ($null -ne $script:CosaCanRewrite) { return $script:CosaCanRewrite }
  $script:CosaCanRewrite = $false
  try {
    if (-not [Console]::IsOutputRedirected) {
      $null = [Console]::CursorTop
      $script:CosaCanRewrite = $true
    }
  } catch { $script:CosaCanRewrite = $false }
  return $script:CosaCanRewrite
}

function Write-CosaProgressLine {
  param([int]$Index, [int]$Total, [string]$Name, [string]$Phase = "working")
  if (-not (Test-CosaCanRewriteLine)) { return }
  $prefix = "  [{0}/{1}] " -f $Index, $Total
  Write-Host $prefix -NoNewline -ForegroundColor DarkGray
  Write-Host (Format-CosaCell $Name 34) -NoNewline
  Write-Host $Phase -ForegroundColor DarkGray
}

function Reset-CosaProgressLine {
  # Steps the cursor back over the placeholder written by Write-CosaProgressLine.
  if (-not (Test-CosaCanRewriteLine)) { return }
  try { [Console]::SetCursorPosition(0, [Console]::CursorTop - 1) } catch { }
}

function Write-CosaResultLine {
  param([int]$Index, [int]$Total, $Result)
  $prefix = "  [{0}/{1}] " -f $Index, $Total
  $color = "Red"
  $mark = "x"
  switch ($Result.Status) {
    "Installed"        { $color = "Green";      $mark = "+" }
    "AlreadyInstalled" { $color = "DarkGreen";  $mark = "=" }
    "NoUpgrade"        { $color = "DarkGreen";  $mark = "=" }
    "RebootRequired"   { $color = "Yellow";     $mark = "!" }
    "Uninstalled"      { $color = "Green";      $mark = "-" }
    "NeedsElevation"   { $color = "Red";        $mark = "x" }
    "Cancelled"        { $color = "DarkYellow"; $mark = "." }
  }
  Write-Host $prefix -NoNewline -ForegroundColor DarkGray
  Write-Host ("{0} " -f $mark) -NoNewline -ForegroundColor $color
  Write-Host (Format-CosaCell $Result.Name 32) -NoNewline
  Write-Host $Result.Message -ForegroundColor $color
}

function Show-CosaSummary {
  param($Results, [string]$LogPath)

  $results = ConvertTo-CosaArray $Results
  $ok = @($results | Where-Object { $_.Succeeded })
  $bad = @($results | Where-Object { -not $_.Succeeded })
  $reboot = @($results | Where-Object { $_.Status -eq "RebootRequired" })

  Write-Host ""
  Write-Host ("  " + ("─" * 68)) -ForegroundColor DarkGray
  Write-Host ("  {0} succeeded, {1} failed" -f $ok.Count, $bad.Count) -ForegroundColor $(if ($bad.Count -eq 0) { "Green" } else { "Yellow" })

  if ($reboot.Count -gt 0) {
    Write-Host ("  {0} app(s) need a restart to finish." -f $reboot.Count) -ForegroundColor Yellow
  }

  if ($bad.Count -gt 0) {
    Write-Host ""
    Write-Host "  Did not complete:" -ForegroundColor Yellow
    foreach ($f in $bad) {
      Write-Host ("    - {0}: {1}" -f $f.Name, $f.Message) -ForegroundColor DarkYellow
    }
    $elev = @($bad | Where-Object { $_.Status -eq "NeedsElevation" })
    if ($elev.Count -gt 0) {
      Write-Host ""
      Write-Host "  Re-run COSA as administrator to install those." -ForegroundColor Yellow
    }
  }

  if ($LogPath) {
    Write-Host ""
    Write-Host ("  Full log: " + $LogPath) -ForegroundColor DarkGray
  }
  Write-Host ""
}

function Read-CosaConfirm {
  param([string]$Prompt)
  while ($true) {
    Write-Host ("  " + $Prompt + " ") -NoNewline
    Write-Host "[y/N] " -NoNewline -ForegroundColor DarkGray
    $ans = Read-Host
    if ($null -eq $ans) { return $false }
    $a = $ans.Trim().ToLowerInvariant()
    if ($a -eq "y" -or $a -eq "yes") { return $true }
    if ($a -eq "" -or $a -eq "n" -or $a -eq "no") { return $false }
  }
}

function Show-CosaPlan {
  param($Apps, [string]$Verb = "Install")
  Write-Host ""
  Write-Host ("  {0} {1} app(s):" -f $Verb, (ConvertTo-CosaArray $Apps).Count) -ForegroundColor Cyan
  foreach ($a in $Apps) {
    $tag = ""
    if (-not $a.openSource) { $tag = "  (proprietary)" }
    Write-Host ("    - " + $a.name) -NoNewline
    Write-Host ("  [" + $a.wingetId + "]") -NoNewline -ForegroundColor DarkGray
    if ($tag) { Write-Host $tag -ForegroundColor DarkYellow } else { Write-Host "" }
  }
  Write-Host ""
}

# ----------------------------
# Fallback text menu
# ----------------------------
function Show-CosaSimpleMenu {
  <#
    Used when the host cannot do raw key input (ISE, redirected stdin).
    Returns the same action shape as Show-CosaBrowser.
  #>
  param($Catalog, $State, $InstalledMap, $UpgradeMap, [string]$Version = "")

  while ($true) {
    Write-Host ""
    Write-Host ("  COSA " + $Version + "  (simple mode)") -ForegroundColor Cyan
    Write-Host "  ------------------------------------------"
    for ($i = 0; $i -lt $Catalog.Bundles.Count; $i++) {
      Write-Host ("  {0}) Install bundle: {1}" -f ($i + 1), $Catalog.Bundles[$i].name)
    }
    Write-Host "  l) List all apps"
    Write-Host "  i) Install apps by number"
    Write-Host "  x) Uninstall apps by number"
    Write-Host "  u) Update everything COSA installed"
    Write-Host "  q) Quit"
    Write-Host ""

    $choice = Read-Host "  Choose"
    if ($null -eq $choice) { return [pscustomobject]@{ Action = "quit"; Apps = @() } }
    $c = $choice.Trim().ToLowerInvariant()

    if ($c -eq "q") { return [pscustomobject]@{ Action = "quit"; Apps = @() } }

    if ($c -eq "l") {
      Write-Host ""
      Write-Host ("  {0,-5} {1,-32} {2,-14} {3}" -f "ID", "Name", "Category", "Status") -ForegroundColor DarkGray
      foreach ($a in $Catalog.Apps) {
        $st = Get-CosaStatusText (Get-CosaAppStatus -App $a -InstalledMap $InstalledMap -UpgradeMap $UpgradeMap)
        $lic = if ($a.openSource) { "" } else { " (proprietary)" }
        Write-Host ("  {0,-5} {1,-32} {2,-14} {3}{4}" -f $a.id, $a.name, $a.category, $st, $lic)
      }
      continue
    }

    if ($c -match "^\d+$") {
      $bi = [int]$c - 1
      if ($bi -ge 0 -and $bi -lt $Catalog.Bundles.Count) {
        $b = $Catalog.Bundles[$bi]
        $apps = @()
        foreach ($id in $b.apps) {
          $a = Find-CosaApp -Catalog $Catalog -WingetId $id
          if ($a) { $apps += $a }
        }
        return [pscustomobject]@{ Action = "install"; Apps = (ConvertTo-CosaArray $apps) }
      }
      Write-Host "  No such bundle." -ForegroundColor Yellow
      continue
    }

    if ($c -eq "u") { return [pscustomobject]@{ Action = "update-managed"; Apps = @() } }

    if ($c -eq "i" -or $c -eq "x") {
      $sel = Read-Host "  Enter app IDs (e.g. 1,10,20-24), or blank to cancel"
      if ([string]::IsNullOrWhiteSpace($sel)) { continue }
      try { $ids = Get-CosaSelection $sel } catch {
        Write-Host ("  " + $_.Exception.Message) -ForegroundColor Yellow
        continue
      }
      $apps = @()
      foreach ($id in $ids) {
        $a = Find-CosaApp -Catalog $Catalog -Id $id
        if ($a) { $apps += $a } else { Write-Host ("  Unknown ID: " + $id) -ForegroundColor Yellow }
      }
      if ($apps.Count -eq 0) { continue }
      $action = if ($c -eq "i") { "install" } else { "uninstall" }
      return [pscustomobject]@{ Action = $action; Apps = (ConvertTo-CosaArray $apps) }
    }

    Write-Host "  Not a valid choice." -ForegroundColor Yellow
  }
}

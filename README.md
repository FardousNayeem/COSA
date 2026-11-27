# COSA — Curated Open Source Apps

A Windows terminal app that installs a curated set of desktop software through
[winget](https://learn.microsoft.com/windows/package-manager/), so you do not
have to hunt down installers one site at a time.

Pick apps from a searchable list, press Enter, and COSA installs them, tracks
what it installed, and can update or remove them later.

```
  COSA 1.0.0  curated app installer
  winget v1.11.400   administrator
  ──────────────────────────────────────────────────────────────────────
  Search: (press /)          Category: Media          FOSS only: off   6 of 63

       Name                     Category      Licence      Status
   >  [x] VLC media player      Media         GPL-2.0      installed
      [ ] Kodi                  Media         GPL-2.0      not installed
      [x] Spotify               Media         Proprietary  not installed
      [ ] foobar2000            Media         Proprietary  update available
  ──────────────────────────────────────────────────────────────────────
  2 selected   Plays essentially any audio or video file, no codec packs.
  space select  enter install  u update  x uninstall  b bundles
  / search  tab category  f foss only  a all  n none  r refresh  q quit
```

## Screenshots

<img src="docs/screenshots/app-list.webp" alt="The full catalog with category, licence and install status" width="100%">

*The full catalog with category, licence and install status*

<table>
  <tr>
    <td width="50%"><img src="docs/screenshots/selection.webp" alt="Apps ticked for install" width="100%"><br>Apps ticked for install</td>
    <td width="50%"><img src="docs/screenshots/bundles.webp" alt="Bundle picker" width="100%"><br>Bundle picker</td>
  </tr>
  <tr>
    <td width="50%"><img src="docs/screenshots/search.webp" alt="Search filtering the list as you type" width="100%"><br>Search filtering the list as you type</td>
    <td width="50%"></td>
  </tr>
</table>

## Install

Download `COSA.zip` from [Releases](../../releases), extract the **whole
folder**, and run `COSA.exe`.

COSA asks for administrator rights once at startup. Most winget packages
install for all users and fail without it — that one UAC prompt is what makes
the rest of the session work without interruption.

## Requirements

- Windows 10 (1809+) or Windows 11
- Windows PowerShell 5.1 (built in) or PowerShell 7+
- winget — COSA installs it for you if it is missing

## The catalog

63 apps across 11 categories. Most are open source; a handful of widely-used
proprietary apps (Chrome, Spotify, Discord, Docker Desktop, Postman and others)
are included and **clearly labelled** with `Proprietary` in the Licence column.
Press `f` to hide them and show only FOSS.

Four bundles pre-select a sensible group:

| Bundle | What it is |
|---|---|
| `basics` | The eight things almost every new machine needs |
| `dev` | Editor, version control, three common runtimes |
| `media` | Image, audio and video editing |
| `privacy` | Password manager, encryption, hardened browser |

## Keys

| Key | Action |
|---|---|
| `↑` `↓` `PgUp` `PgDn` `Home` `End` | Move |
| `space` | Select / deselect |
| `enter` | Install what is selected |
| `u` / `x` | Update / uninstall what is selected |
| `b` | Pick a bundle (pre-ticks its apps; nothing installs yet) |
| `/` | Search — matches name, category, description and winget id |
| `tab` | Cycle category |
| `f` | Show only open source apps |
| `a` / `n` | Select all in view / clear selection |
| `r` | Re-check what is installed |
| `q` or `esc` | Quit |

## Command line

Useful for setting up a machine from a script.

```powershell
.\cosa.ps1 -List                              # catalog with live status
.\cosa.ps1 -Bundle basics -Yes                # install a bundle, no prompts
.\cosa.ps1 -Install "VideoLAN.VLC,GIMP.GIMP" -Yes
.\cosa.ps1 -Install "40,50,70" -Yes           # catalog numbers work too
.\cosa.ps1 -Uninstall "VideoLAN.VLC" -Yes
.\cosa.ps1 -Update -Yes                       # update everything COSA installed
.\cosa.ps1 -Simple                            # plain numbered menu
.\cosa.ps1 -NoElevate                         # skip the UAC prompt
```

Exit codes: `0` success, `1` one or more operations failed, `2` install is
incomplete, `3` winget unavailable, `4` bad argument.

## How it works

```
cosa.ps1                 entry point: elevation, bootstrap, action loop
lib/Cosa.Common.ps1      logging, JSON, StrictMode-safe property access
lib/Cosa.Winget.ps1      winget discovery, process runner, result classifier
lib/Cosa.Catalog.ps1     catalog loading, search, selection parsing
lib/Cosa.State.ps1       record of what COSA installed (data/state.json)
lib/Cosa.Ui.ps1          full-screen browser and plain-text fallback
lib/Cosa.Bootstrap.ps1   installs App Installer when winget is missing
catalog/apps.json        the app list and bundles
tools/Test-Cosa.ps1      test suite (72 tests)
tools/Verify-Catalog.ps1 proves every winget id still resolves
```

COSA only ever touches apps you selected. `data/state.json` records what it
installed so `-Update` and the uninstall view stay scoped to COSA's own work
rather than everything on the machine. Every winget invocation is logged in
full to `logs/`.

## Development

```bash
pwsh -NoProfile -File tools/Test-Cosa.ps1              # 72 tests, runs anywhere
pwsh -NoProfile -File tools/Verify-Catalog.ps1         # needs Windows + winget
pwsh -NoProfile -File tools/Verify-Catalog.ps1 -StructureOnly
```

The test suite runs on Linux and macOS as well as Windows. `tools/mock/winget`
is a shim that stands in for winget so the process runner, output parsers and
state machine can be exercised without a Windows box. Exit-code classification
is covered by unit tests, because POSIX exit codes are 8-bit and cannot
reproduce winget's 32-bit error values.

Adding an app: add an entry to `catalog/apps.json` with a real `wingetId`
(`winget search <name>` gives you one), set `license` and `openSource`
consistently, then run `Verify-Catalog.ps1`.

## Licence

GPL-3.0 — see [LICENSE](LICENSE). Apps installed through COSA keep their own
licences; the Licence column shows each one.

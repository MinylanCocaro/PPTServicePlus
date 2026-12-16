# PPTService+

<p align="center">
  <img src="docs/images/banner.svg" alt="PPTService+" width="100%">
</p>

PPTService+ is a Windows presentation companion for **PowerPoint** and **WPS Presentation**. It shows a floating toolbar during a slideshow and adds freehand annotation, a whiteboard, slide overview, page navigation, click-through protection, and a three-finger eraser.

> Version 2.0.0. The public product name, executable and install directory are `PPTService+`. Source folders, namespaces and the local data directory keep the historical `PPTService.Next` name for upgrade and annotation compatibility.

> **Maintenance note**: This project is maintained by an individual in their spare time. Under special circumstances, further updates may not be possible due to limited developer time. Apologies in advance.

## Highlights

- **Two ink styles** — both use a [perfect-freehand](https://github.com/steveruizok/perfect-freehand) port drawn as filled outlines, so sharp turns and C/G shapes never break. “中” keeps a brush-like entry/exit taper; “中/英” is the hard-pen setup: only a light tip with a radius floor (never a needle), mitred 90° corners, and three speed bands.
- **Speed-aware width (中/英)** — slow / medium / fast writing maps to roughly 82% / 60% / 40% of the chosen width and blends over distance, so the change is a ramp rather than a step. A touchscreen pen only trims the width slightly (never below 75%), so the pressure drop when lifting cannot sharpen the stroke end.
- **Brush-like finish (中)** — entry/exit taper, simulated speed pressure and softer tips for thick pens; the highlighter stays uniform, translucent and taper-free in both styles.
- **Annotation tools** — pen, highlighter, eraser, 7 colors, preset and custom widths (1–40 px), undo/redo, clear, PNG export.
- **Whiteboard** — covers the current slide without changing slides; boards and slide ink are stored separately.
- **Slide overview** — thumbnails with click-to-jump and per-deck caching.
- **Reliable navigation** — bottom page capsules and keyboard shortcuts; page-change events are queued while a page loads instead of being dropped.
- **Accidental-touch guard** — blocks clicks/touches on the projected slide while keeping the toolbar usable.
- **Three-finger eraser** — reduces two-finger false positives; large palm contacts also enter eraser mode.
- **Local first** — no network calls, no telemetry; annotations, settings and logs stay on the machine.

## Install

1. Close all PowerPoint / WPS presentations.
2. Run `PPTService+.Setup.exe` (installs to `%ProgramFiles%\PPTService+`, bundles .NET Framework 4.8).
3. The install folder opens automatically — double-click `PPTService+.exe` there to start the tray process.
4. Start PowerPoint — a “演示” (Present) ribbon tab is added. Start a slideshow and the toolbar appears.

Portable build: copy `prebuilt/win-x64` to a permanent folder, run `PPTService+.exe`, then optionally register the PowerPoint add-in as administrator:

```powershell
powershell -ExecutionPolicy Bypass -File scripts\register-addin.ps1 -InstallDir "<extracted-folder>"
```

WPS Presentation does not need add-in registration; keep the tray process running.

> Keep the whole folder together. The package still ships 9 libmypaint DLLs (`libmypaint-0.dll`, `libglib-2.0-0.dll`, …) used by 1.6.4 and earlier; the current build renders 中/英 with vector outlines and no longer loads them, but the release layout expects the files to stay in place.

## Usage

The toolbar appears when a slideshow starts: pen / highlighter / eraser, whiteboard, a 7-color palette, width presets (细 / 中 / 粗 plus a custom slider), undo / redo / clear, PNG export, the 中 / 中/英 style switch (`更多`) and close.

| Shortcut | Action |
|---|---|
| `Space` / `Enter` / `PageDown` / `→` | Next slide / animation |
| `Backspace` / `PageUp` / `←` | Previous slide |
| `Esc` | Close the topmost popup; press again to leave annotation |
| Three-finger touch, or a large palm contact | Eraser |

Below the style switch a status line reports the ink engine: `引擎：perfect-freehand 矢量轮廓（三档速度宽度）` for 中/英, or `引擎：perfect-freehand 矢量轮廓` for 中. Both styles use the same vector outline renderer; 中/英 adds the three-band speed width, a light tip radius floor and mitred corners.

Full usage notes are available in Chinese: [docs/USAGE.md](docs/USAGE.md).

## Build

Requirements: Windows 10/11, .NET SDK 8+, NSIS 3.x (installer only), .NET Framework 4.8 developer pack or the reference-assemblies NuGet package. On Linux/macOS add `-p:EnableWindowsTargeting=true` to build the Windows-targeted projects.

```powershell
dotnet restore PPTService.Next.sln
dotnet build PPTService.Next.sln -c Release
powershell -ExecutionPolicy Bypass -File scripts\build.ps1
```

See [docs/BUILD.md](docs/BUILD.md) for the installer, portable package and version-bump steps. Usage, architecture and troubleshooting are documented in Chinese under [docs/](docs/).

## Compatibility

- Windows 10 / 11 (x64 and x86)
- .NET Framework 4.8
- PowerPoint 2016 / 2019 / 2021 / Microsoft 365 (32-bit and 64-bit)
- WPS Presentation (tray mode)
- Single or multiple monitors, 100%–200% DPI

## Data and privacy

Everything is local: `%LOCALAPPDATA%\PPTService.Next\` contains annotations, whiteboards, thumbnail cache, `settings.json` and logs. The app makes no network requests and collects no telemetry.

## License

GNU General Public License v3.0 — see [LICENSE](LICENSE). Third-party notices are in [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).

## Acknowledgements

- [perfect-freehand](https://github.com/steveruizok/perfect-freehand) by Steve Ruiz (MIT) for the stroke outline algorithm.
- [libmypaint](https://github.com/mypaint/libmypaint) (ISC) powered the 中/英 brush engine up to 1.6.4; its 9 runtime DLLs (including LGPL-2.1+ GLib components) are still bundled, while the current build renders 中/英 as vector outlines.
- [Ink-Canvas](https://github.com/WXRIW/Ink-Canvas) (GPL-3.0) as an early reference for annotation interactions.

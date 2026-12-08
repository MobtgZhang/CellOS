# CellOS 27 "Golden Gate"

A miniature desktop operating system that runs **inside a single Microsoft Excel workbook**. CellOS uses Excel shapes as its graphics engine and hidden worksheets as its storage layer, giving you a windowed, macOS-inspired desktop without installing any software beyond Excel.

![CellOS 27 desktop](./assets/cellos-desktop.png)

![CellOS Music player](./assets/cellos-music.png)

## Table of Contents

- [Overview](#overview)
- [Features](#features)
- [Built-in Applications](#built-in-applications)
- [Keyboard Shortcuts](#keyboard-shortcuts)
- [Architecture](#architecture)
- [Requirements](#requirements)
- [Build from Source](#build-from-source)
- [Running CellOS](#running-cellos)
- [Persistence and Settings](#persistence-and-settings)
- [Excel Configuration and Restore](#excel-configuration-and-restore)
- [Project Structure](#project-structure)
- [Troubleshooting](#troubleshooting)
- [License](#license)

## Overview

CellOS turns the Excel canvas into a 1280 x 800 virtual desktop. On open, the workbook hides the ribbon, formula bar, status bar, scrollbars, gridlines and sheet tabs, enters fullscreen mode, and renders a complete desktop environment:

- a menu bar with working dropdown menus,
- a Dock with running indicators,
- draggable, focusable, minimizable and zoomable windows with traffic-light buttons,
- a virtual file system and persistent settings,
- sixteen built-in applications, including a music player that produces real sound.

Closing the workbook or choosing **Shut Down** restores Excel exactly to the state it had before CellOS opened.

## Features

- **macOS 27 inspired interface** — "Liquid Glass" panels, traffic-light window controls, a translucent menu bar, a centered Dock, and a Golden Gate wallpaper.
- **Real window management** — open, close, focus, minimize, restore, zoom, drag and place windows with z-ordering.
- **Functional virtual file system** — create, rename, delete, browse and edit files and folders stored in a hidden worksheet.
- **Persistent settings** — appearance, accent color, wallpaper, Dock size, Liquid Glass level, Wi-Fi, Bluetooth, AirDrop and notifications survive workbook restarts.
- **Working music player** — four generated WAV loops played through Windows Media Player, with play/pause, previous, next, stop and volume controls.
- **Overlays** — Launchpad, Spotlight, Control Center and Mission Control.
- **Kiosk fullscreen mode** — the desktop fills the Excel window; scrolling with the mouse wheel is suppressed.
- **Automatic scaling** — resizing the Excel window rescales the entire desktop to fit.
- **Clean exit** — all Excel host settings, the original cell background and the previous selection are restored on close or Shut Down.

## Built-in Applications

| Application | Description |
| --- | --- |
| Finder | Browse the virtual file system, create folders, rename, delete and search |
| Launchpad | Grid view of every installed application |
| Safari | Offline simulated browser |
| Notes | Create, edit, rename and delete notes |
| Calculator | macOS-style calculator with basic arithmetic |
| Terminal | Virtual shell with `help`, `ls`, `cd`, `mkdir`, `touch`, `cat`, `rm`, `open`, `echo` and more |
| System Settings | Wi-Fi, Bluetooth, Network, Notifications, Appearance, Wallpaper, Dock, General and About |
| About This Mac | System information panel |
| Photos | Generated photo tiles |
| Calendar | Month view with events stored in settings |
| Music | Real audio playback with transport and volume controls |
| Messages | Simulated conversation view |
| App Store | Local application catalog |
| Siri AI | Simulated assistant with quick responses |
| Text Editor | Edit virtual text files |
| Trash | Deleted-file view |

## Keyboard Shortcuts

| Shortcut | Action |
| --- | --- |
| `Ctrl + Space` | Toggle Spotlight |
| `F3` | Toggle Mission Control |
| `Ctrl + Shift + M` | Toggle Mission Control |
| `Esc` | Close menus and overlays, cancel a window drag |

## Architecture

CellOS is written entirely in VBA and stored as plain UTF-8 source files. The build script imports these modules into a macro-enabled workbook.

| Layer | Modules | Responsibility |
| --- | --- | --- |
| Core | `State`, `Settings`, `FileSystem`, `AppManager`, `WindowManager`, `Dispatcher`, `Boot`, `Audio` | Global state, persistence, window lifecycle, event routing, startup/shutdown and sound |
| UI | `Theme`, `Draw`, `Icons`, `MenuBar`, `Desktop`, `Dock`, `Overlays` | Colors, shape primitives, vector icons, desktop chrome and overlays |
| Apps | `Finder`, `Notes`, `Calculator`, `Terminal`, `Safari`, `Photos`, `Calendar`, `Music`, `Messages`, `AppStore`, `Siri`, `SettingsApp`, `About`, `TextEdit` | Individual applications |
| Form | `frmDialog` | Text-input dialog used by rename and edit actions |
| Workbook | `ThisWorkbook` | Open and close event handlers |

Events are routed through shape metadata: every clickable shape stores a `COS|action` string in its `AlternativeText`, and all shapes call the single `COS_Click` macro. The central dispatcher parses the action string and invokes the appropriate handler.

The virtual file system lives on a hidden sheet named `_VFS`; settings live on a hidden sheet named `_Settings`. Both are set to very-hidden and are saved with the workbook.

## Requirements

- Windows with **Microsoft Excel 2016 or newer** (desktop version).
- Macros must be enabled for the workbook.
- To build from source: Python 3 with `pywin32`, and Microsoft Excel installed locally. The build script targets Microsoft Excel directly via its COM class ID, so it is not affected by other Office-compatible suites that may hijack the Excel ProgID.

## Build from Source

```powershell
python tools/build.py
```

The build script:

1. temporarily enables VBA project object model access in the registry,
2. creates a new workbook using Microsoft Excel's real COM class ID,
3. imports every `.bas` module, adds the dialog form and injects workbook event code,
4. embeds the wallpaper and saves a macro-enabled workbook,
5. runs boot and a broad smoke test covering every application and overlay,
6. reopens the result to verify automatic startup,
7. restores the original VBA access setting.

The output is written to `dist/CellOS.xlsm`. Note that generated build output and diagnostic helpers are intentionally not part of the source repository.

## Running CellOS

1. Build `dist/CellOS.xlsm`, or obtain a copy of the workbook.
2. Close any other Excel workbooks you have open.
3. Open `CellOS.xlsm` in Microsoft Excel and enable macros when prompted.
4. CellOS starts automatically in fullscreen mode.
5. Click Dock icons to launch applications, click the Apple menu for **System Settings** or **Shut Down**, and use the keyboard shortcuts above.

To exit, choose **Apple menu → Shut Down**, or **Control Center → Shut Down**. The window can also be closed normally; both paths restore the previous Excel configuration.

## Persistence and Settings

Files and settings are stored on two very-hidden worksheets and saved with the workbook. Changes to notes, virtual files, calendar events, accent color, wallpaper and toggles persist across sessions. Use **Save All** in the File menu or the save action in Control Center to flush changes to disk explicitly.

## Excel Configuration and Restore

On startup, CellOS records the original Excel state: fullscreen flag, status bar, formula bar, sheet tabs, scrollbars, gridlines, headings, zoom, scroll position, active sheet, selection, and the Desktop cell background. On Shut Down or workbook close it restores every one of these values, stops all timers and keyboard hooks, stops audio playback, removes all CellOS shapes, and restores the original cell formatting before saving.

## Project Structure

```text
CellOS/
├── assets/               wallpaper and interface screenshots
├── src/
│   ├── core/             state, storage, apps, windows, dispatcher, boot, audio
│   ├── ui/               theme, drawing, icons, menu bar, desktop, dock, overlays
│   ├── apps/             sixteen built-in applications
│   ├── forms/            input dialog form code
│   └── workbook/         workbook event handlers
├── tools/
│   └── build.py          Microsoft Excel build and verification script
├── README.md
└── LICENSE
```

## Troubleshooting

- **The workbook opens but the desktop is blank** — make sure macros are enabled and that you opened the file in Microsoft Excel rather than another spreadsheet application.
- **The build fails with a VBA access error** — run Excel once manually, accept the VBA project trust setting, then run `tools/build.py` again.
- **No sound from Music** — the player uses Windows Media Player's COM control; install or enable Windows Media Player features and check the system volume.
- **Excel starts with a different view than expected** — CellOS restores the configuration captured when the workbook was opened; adjust your Excel view before opening the file if you want a specific restored layout.

## License

See [LICENSE](./LICENSE).

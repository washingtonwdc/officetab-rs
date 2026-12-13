# OfficeTab-rs 📑✨

<p align="center"><a href="README.md">🇧🇷 Português</a> | <b>🇺🇸 English</b> | <a href="README.es.md">🇪🇸 Español</a></p>

> **Native Rust COM Add-in adding an ultra-fast, flicker-free Tabbed Document Interface (TDI) to the entire Microsoft Office suite.**

[![Direct Download v0.3.1](https://img.shields.io/badge/Direct_Download-v0.3.1_(Setup_x64)-blue?style=for-the-badge&logo=windows)](https://github.com/washingtonwdc/officetab-rs/releases/latest)
[![License](https://img.shields.io/badge/License-Apache_2.0-blue.svg?style=for-the-badge)](LICENSE)
[![Rust](https://img.shields.io/badge/Rust-2024-orange.svg?style=for-the-badge&logo=rust)](https://www.rust-lang.org/)
[![Microsoft Office](https://img.shields.io/badge/Office-2016_%7C_2019_%7C_2021_%7C_365-green.svg?style=for-the-badge)](https://www.office.com/)

---

### 🎨 Visual Gallery — Real Office Tabs & Windows 11 Fluent Design Configurator

| Real Tabs in Microsoft Word | Real Tabs in Microsoft Excel |
| :---: | :---: |
| ![Tabs in Microsoft Word](docs/images/word-tabs.png) | ![Tabs in Microsoft Excel](docs/images/excel-tabs.png) |

| The 5 Tab Styles (Chrome, Fluent, Glass 3D, Classic & Minimalist) | Modern Settings Panel (Light/Dark Mode & Live Preview) |
| :---: | :---: |
| ![OfficeTab-rs Tab Styles](docs/images/tab-styles.jpg) | ![OfficeTab-rs Fluent Configurator](docs/images/configurator-fluent.jpg) |

---

## Table of Contents

- [Overview](#-overview)
- [What's New in v0.3.1](#-whats-new-in-v031)
- [Key Features](#-key-features)
- [Supported Microsoft Office Suite](#-supported-microsoft-office-suite)
- [Shortcuts & Interactions](#-shortcuts--interactions)
- [Installation](#-installation)
- [Building & Development](#-building--development)
- [Diagnostics & Debugging](#-diagnostics--debugging)
- [Project Architecture](#-project-architecture)
- [Roadmap & How to Contribute](#-roadmap--how-to-contribute)
- [Additional Documentation](#-additional-documentation)
- [License](#-license)

---

## 📌 Overview

**OfficeTab-rs** is an in-process COM Add-in DLL written 100% in **Rust** directly on top of native Win32 APIs (`windows-rs`), designed to turn Microsoft Office document navigation into a smooth browser-like experience — with high performance, double-buffered GDI rendering (zero flicker), memory safety, and native COM (`IDispatch`) integration.

---

## 🆕 What's New in v0.3.1

Version **0.3.1** introduces a completely redesigned **Windows 11 Fluent Design** settings panel, **real-time reloading**, **5 configurable tab styles**, **automatic adaptation to Office Dark Mode**, and **multilingual support (PT-BR, EN, ES)**.

<details>
<summary>Click to expand v0.3.1 technical details</summary>

- **Windows 11 Fluent Design Configurator (`officetab-config.exe`):** sidebar navigation, light/dark mode toggle, modern toggle switches, theme-accurate live preview, dynamic multi-monitor/DPI support (`WM_DPICHANGED`), and keyboard navigation (`IsDialogMessageW`).
- **Real-Time Reloading in Office:** saving or importing settings sends `WM_OFFICETAB_RECARREGAR` to all open Office windows, immediately updating theme, tab style, language, and font without restarting Office.
- **5 Visual Tab Styles:** choose between **Chrome** (modern rounded), **Fluent** (elevated with accent), **Glass 3D** (adaptive depth for light & dark themes), **Classic** (traditional rectangular), and **Minimalist** (clean bottom indicator), with `SetWindowRgn` clipping aligned to the active style.
- **Automatic Office Dark Mode Adaptation:** automatically detects a dark Office Ribbon to ensure crisp text contrast, borders, and `+` button styling even when a light theme is selected.
- **Multilingual Support (`pt`, `en`, `es`):** live language switching in the configurator and automatic translation of tab tooltips and context menus in Office.
- **COM, Win32 & Persistence Hardening:** RAII guards for `VARIANT` (`VariantClear`), `HKEY` (`RegCloseKey`), and `LoadLibraryW`/`FreeLibrary`, atomic JSON writes for portable mode, full favorites sync in the Registry, and PE architecture validation in the installer script.

</details>

---

## ✨ Key Features

### 🗂️ Manage Multiple Files in a Single Window
- **Single Window Mode:** keeps a single window visible on screen and in the taskbar while switching seamlessly between open documents in Word, Excel, PowerPoint, and other suite apps.
- **Stable Global Order (`ordem_global`):** all windows share the exact same tab order — clicking a tab keeps it in place and highlights it as active.

### 🌐 Browser-Style Workflow
- **1-Click Switching:** instant tab switching with forced repaint outside the global lock (zero lag, zero white flash).
- **Safe Native COM Closing:** closing a tab via the `×` button (with localized tooltip), middle-click, or `Ctrl+W` invokes `Workbooks(i).Close()`, `Documents(i).Close()`, or `Presentations(i).Close()` directly via COM, closing only the target file without exiting the application.
- **Rename & Save Directly from the Tab:** use **Rename and Save...** in the context menu to save the active document under a new name via native COM (`SaveAs`), preserving focus and tab synchronization.
- **Quick Creation:** click the `+` button or double-click empty space on the tab bar to create a new document via COM.

### 📑 Flexible Drag-and-Drop Grouping
- **Drag-and-Drop on the Tab Bar:** drag any tab horizontally to reorder and organize your files by project or priority in real time.

### 🏷️ Smart Color Labels
- **Per-Tab Color Tagging:** right-click any tab to assign a color label (`Green`, `Blue`, `Purple`, `Red`, or `Clear Color`), making it effortless to spot key files among dozens of open tabs.
- **Theme & Accent Persistence:** supports light/dark themes, custom accent colors, and persistence in the Windows Registry (`HKCU`) or a portable JSON file.

### 🎨 Adaptive Layout & Zero-Flicker
- **Per-App Visual Identity:** native app badge on each tab (`W`, `X`, `P`, `A`, `J`, `V`, `B`), active tab highlighted with the theme's font and size, and generous tab widths for full file names.
- **Transparent Background Synced with Office Theme:** automatic Office UI color sampling (`amostrar_cor_office`) combined with style-aware `SetWindowRgn` clipping and GDI double-buffering (`CreateCompatibleDC` + `BitBlt`), eliminating white strips and flicker.
- **Smart Start Screen & Backstage Detection:** automatically hides the tab bar on the Office Start Screen, *File* menu (Backstage), and PowerPoint presentation mode.

---

## 🧩 Supported Microsoft Office Suite

COM registration automatically enables the add-in (`OfficeTabRs.Connect`, `LoadBehavior = 3`) across all **7 Office applications**, each supporting all **5 configurable tab styles** and **adaptive per-app palettes**:

| Application | Main Window Class | Badge | Tab Visual Style |
| :--- | :--- | :---: | :--- |
| **Microsoft Word** | `OpusApp` | `W` (Blue) | 5 configurable styles + adaptive palette |
| **Microsoft Excel** | `XLMAIN` | `X` (Green) | 5 configurable styles + adaptive palette |
| **Microsoft PowerPoint** | `PPTFrameClass` | `P` (Orange) | 5 configurable styles + adaptive palette |
| **Microsoft Access** | `OMain` | `A` (Burgundy) | 5 configurable styles + adaptive palette |
| **Microsoft Project** | `JWinProj` / `WINPROJ` | `J` (Green) | 5 configurable styles + adaptive palette |
| **Microsoft Visio** | `VISIOA` | `V` (Blue) | 5 configurable styles + adaptive palette |
| **Microsoft Publisher** | `MSPUB` | `B` (Teal) | 5 configurable styles + adaptive palette |

---

## ⌨️ Shortcuts & Interactions

| Action | Shortcut / Gesture |
| :--- | :--- |
| Switch to next tab | `Ctrl + Tab` or mouse wheel over tab bar |
| Switch to previous tab | `Ctrl + Shift + Tab` or mouse wheel |
| Create new document | `+` button, double-click tab bar, or `Ctrl + T` |
| Close current tab only | `×` button, middle-click, `Ctrl + W`, or `Ctrl + F4` |
| Reorder tabs | Horizontal Drag-and-Drop |
| Color labels & extra actions | Right-click tab (Close Others, Close to the Right, Copy Path, Open Folder, Tab Color) |

---

## 🚀 Installation

### Option 1: Windows Graphical Installer (Recommended)
Download and run the Inno Setup installer from [**Releases (`OfficeTab-rs-Setup-v0.3.1.exe`)**](https://github.com/washingtonwdc/officetab-rs/releases/latest):
- Installs the x64 COM DLL (`officetab_rs.dll`), the configurator (`officetab-config.exe`), and the official icon (`officetab-config.ico`).
- Automatically registers the add-in for all 7 Office applications and clears any *Disabled Items (Resiliency)* entries.

### Option 2: 1-Click Script (`Instalar.bat` / PowerShell)
```powershell
# Install and register the COM add-in
.\Instalar-OfficeTab.ps1

# Verify integrity and COM registration
.\Testar-OfficeTab.ps1

# Clean uninstall
.\Desinstalar-OfficeTab.ps1
```
You can also double-click [`Instalar.bat`](Instalar.bat), [`Configurar.bat`](Configurar.bat), [`Testar.bat`](Testar.bat), or [`Desinstalar.bat`](Desinstalar.bat).

> See [`GUIA_INSTALADORES.md`](GUIA_INSTALADORES.md) for detailed instructions.

---

## 🛠️ Building & Development

### Prerequisites
- Windows 10 or 11 (x64)
- Microsoft Office 2016, 2019, 2021, or Microsoft 365 (x64)
- [Rust Toolchain](https://rustup.rs/) (2024 edition)
- [Inno Setup 6](https://jrsoftware.org/isinfo.php) (optional, only to build the `.exe` installer)

### Verification & Build Commands
```powershell
# Clone the repository
git clone https://github.com/washingtonwdc/officetab-rs.git
cd officetab-rs

# Strict lint check (0 warnings)
cargo clippy --all-targets -- -W clippy::all

# Run full unit test suite (52 unit tests)
cargo test --workspace

# Build optimized release binaries (target\release\officetab_rs.dll and officetab-config.exe)
cargo build --release --lib --bin officetab-config

# Build Windows installer with Inno Setup 6 (outputs dist\OfficeTab-rs-Setup-v0.3.1.exe)
& "C:\Program Files (x86)\Inno Setup 6\ISCC.exe" installer.iss
```

---

## 🔍 Diagnostics & Debugging

To keep the Office UI thread as responsive as possible, disk logging is **disabled by default**.

To investigate an issue in a specific environment, set `OFFICETAB_DEBUG=1` before launching an Office application:

```powershell
$env:OFFICETAB_DEBUG = "1"
```

When enabled, diagnostic events are written to `officetab.log` in the same directory as `officetab_rs.dll`.

---

## 🏗️ Project Architecture

```text
officetab-rs/
├── src/
│   ├── lib.rs                 # COM exports (DllGetClassObject, DllCanUnloadNow, DllRegisterServer)
│   ├── com_addin_simple.rs    # Binary IDTExtensibility2/IClassFactory ABI, VariantGuard & COM automation
│   ├── tab_manager.rs         # Win32 lifecycle, Single Window Mode, 5 styles, i18n, Office Dark Mode
│   ├── tab_control.rs         # SysTabControl32 subclassing, drag-and-drop, WM_ERASEBKGND & DPI
│   ├── subclass.rs            # Office window subclassing & deferred WM_APP message dispatch
│   ├── theme.rs               # Palettes, presets & GDI utilities
│   ├── persistence.rs         # Windows Registry (HKCU) with RAII & atomic portable JSON mode
│   ├── utils.rs               # DPI helpers, document paths & clipboard utilities
│   ├── implementation.rs      # Add-in startup & shutdown orchestration
│   ├── license.rs             # Offline license validation & persistence module
│   └── config_main.rs         # Fluent Design GUI configurator (officetab-config.exe)
├── docs/
│   ├── images/                # Screenshots & official app icon
│   ├── API.md                 # Public Rust API reference
│   └── DEVELOPER_GUIDE.md     # Technical architecture & maintenance guide
├── build.rs                   # Build script (embeds icon & manifest into configurator)
├── installer.iss              # Inno Setup 6 installer script
├── officetab-config.ico       # Official app & installer icon
├── officetab-config.manifest  # Win32 manifest (Common Controls v6 + PerMonitorV2 DPI)
├── Instalar-OfficeTab.ps1     # Automated installation & COM registration script
├── Desinstalar-OfficeTab.ps1  # Clean uninstallation script
├── Testar-OfficeTab.ps1       # Diagnostics & integrity check script
└── Cargo.toml                 # Package manifest & Win32 features
```

---

## 🤝 Roadmap & How to Contribute

**OfficeTab-rs** is an independent open-source project and community contributions make all the difference:

- **Test across Office versions:** try it on Office 2016, 2019, 2021, and Microsoft 365 (Light, Colorful, Dark Gray, and Black Office themes) and report any issues.
- **Open Issues with diagnostic logs:** if you encounter a bug, enable `$env:OFFICETAB_DEBUG = "1"`, reproduce the behavior, and attach `officetab.log` to your Issue.
- **Contribute code & translations:** Pull Requests for additional languages, accessibility improvements, left/bottom/right tab bar positioning, and new theme presets are very welcome! See [`CONTRIBUTING.md`](CONTRIBUTING.md).

---

## 📚 Additional Documentation

- [**Changelog (`CHANGELOG.md`)**](CHANGELOG.md)
- [**API Reference (`docs/API.md`)**](docs/API.md)
- [**Developer Guide (`docs/DEVELOPER_GUIDE.md`)**](docs/DEVELOPER_GUIDE.md)
- [**Installer Guide (`GUIA_INSTALADORES.md`)**](GUIA_INSTALADORES.md)
- [**Contributing (`CONTRIBUTING.md`)**](CONTRIBUTING.md)

---

## 📜 License

Distributed under the **[Apache License 2.0](LICENSE)**.  
Independent open-source implementation containing no proprietary third-party code.

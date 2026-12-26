# 📦 Microsoft Office LTSC Professional Plus 2024 (Installer) 🇺🇸

<div align="center">

**🌐 Idiomas / Languages:**  
[![Documentação PT-BR](https://img.shields.io/badge/Documenta%C3%A7%C3%A3o-Portugu%C3%AAs%20(Brasil)-green?style=for-the-badge)](README.md)
[![Documentation EN](https://img.shields.io/badge/Documentation-English-0070F3?style=for-the-badge)](README-EN.md)

![Version](https://img.shields.io/badge/Version-v1.0.0-blue?style=for-the-badge)
![License](https://img.shields.io/badge/License-MIT-green?style=for-the-badge)
![Platform](https://img.shields.io/badge/Platform-Windows%2010%20%7C%2011-0078D4?style=for-the-badge)
![PowerShell](https://img.shields.io/badge/PowerShell-5.1%2B-5391FE?style=for-the-badge)
![Script UI](https://img.shields.io/badge/Script%20UI-PT--BR-2ea44f?style=for-the-badge)

</div>

---

Interactive, modular, and 100% portable PowerShell manager to **download, install, customize, update, diagnose, and uninstall** **Microsoft Office LTSC Professional Plus 2024** using Microsoft's official **Office Deployment Tool (ODT)** — without manually editing `configuration.xml` files or moving folders to `C:\`.

---

## 🚀 Key Features

- **📁 100% Portable & Modular:** Works from any folder, external drive, or USB stick with zero hardcoded `C:\` paths. Automatically detects the script directory, the real Office installation folder from the Registry, and Windows environment variables.
- **🕒 Session & Live Clock Header:** Displays **Session started**, **Current time**, **Version (1.0.0)**, **Administrator** privilege status, `setup.exe` status, detected Office product/build, active apps, and `ProofingTools` status.
- **✅ Interactive App Selection:** Toggle exactly which apps to install or keep (`Word`, `Excel`, `PowerPoint`, `Outlook`, `Access`, `OneDrive`, `OneNote`, `Publisher`, `Teams`, `Skype for Business`, `Lync`, `Groove`, `Bing`) with quick shortcuts (`W`, `P`, `T`, `N`).
- **🧭 10-Step Guided Wizard with Progress Bar:**
  - Architecture (`64`/`32`-bit), language (`pt-br`, `MatchOS`, `en-us`, or custom), version/build (`AUTO` or Version History), `FORCEAPPSHUTDOWN`, automatic updates, `ProofingTools`, `RemoveMSI`, `AUTOACTIVATE`, `PIDKEY`, and a full 7-section **config.office.com**-style advanced panel (Suites, Visio, Project, channels, `AllowCdnFallback`, `Display Level`, `PinIconsToTaskbar`, `UpdatePath`, `TargetVersion`, `IgnoreProduct`, shared/device licensing, logging, and OpenXML/ODF default file format).
- **🌐 Online & Offline Deployment with Live Monitoring:**
  - **Offline Download (`/download`):** Creates an organized subfolder, copies `setup.exe`, and renders a single fixed bottom progress bar showing percentage, downloaded size, speed (MB/s), ETA, and each file written.
  - **Online/Offline Configure (`/configure`):** Tracks real-time progress and lets you cancel safely at any time by pressing **`C`** or **`ESC`**.
- **🗑️ Full or Selective Uninstallation:**
  - Remove everything (`<Remove All="TRUE" />`), remove individual apps (accurately scanned from disk and Registry), use an existing `configuration-desinstalar.xml`, or remove only `ProofingTools (.proof)`.
- **🔄 Update Checker Directly from Microsoft's Official CDN:**
  - Compares your installed version against **Microsoft's official CDN** (`v64.cab` / `v32.cab` → `VersionDescriptor.xml`, the same source used by Office itself) **and** the **Microsoft Learn** update history page, displaying both sources separately.
- **🧹 Maintenance, Status & Cleanup:**
  - Check activation/status via Registry + `ospp.vbs /dstatus` (+ `vNextDiag.ps1`), clear cache (`OfficeFileCache` & `OfficeTelemetry`), clean old `%TEMP%` installer logs, remove all post-uninstall leftovers, and open official Microsoft links.
- **↩️ Standardized Navigation:** Press **`0`** to go back on every screen and submenu (with clean dynamic singular/plural grammar).

---

## 📦 Requirements

- **Windows 10 or Windows 11** (PowerShell 5.1+).
- Official **Office Deployment Tool (`setup.exe`)** placed in the same folder as the scripts.
  - Official link: [Microsoft Download Center — Office Deployment Tool](https://www.microsoft.com/download/details.aspx?id=49117)
- **Administrator** privileges (automatically requested by the `.bat` launcher).

---

## 🛠️ Quick Manual

1. Download **`Office-2024-Installer-v1.0.0.zip`** from the **Releases** tab.
2. Extract both files (`Office 2024 Installer.bat` and `Office 2024 Installer.ps1`) into the same folder as Microsoft's official `setup.exe`.
3. Double-click **`Office 2024 Installer.bat`** (automatically elevates to Administrator).
4. Choose an option from the **Main Menu**:

| Option | Description |
| :---: | :--- |
| **`[1]`** | **Install ONLINE** — select apps and download/install directly from Microsoft |
| **`[2]`** | **Download OFFLINE** — save an offline package folder for other PCs |
| **`[3]`** | **Install OFFLINE** — auto-detects `Office\Data` folders and installs locally |
| **`[4]`** | **Use existing `.xml`** — lists, summarizes, and runs XML files in the folder |
| **`[5]`** | **Generate custom `.xml`** — builds and saves a `configuration.xml` without installing |
| **`[6]`** | **Uninstall Office 2024** — remove all, selected apps, via XML, or only `ProofingTools` |
| **`[7]`** | **Maintenance** — activation status (`ospp.vbs`), CDN updater, cache/log/leftover cleanup, version history, and official links |
| **`[0]`** | **Exit / Back** (standardized across all screens) |

### Useful Shortcuts
- **During download, install, or uninstall:** press **`C`** or **`ESC`** to cancel and return to the menu.
- **In Step 3 (Version/Build):** choose **`[1]`** to always pull the latest build (`AUTO`) or **`[2]`** to pick a build from the official history.

---

## 🔗 Official Microsoft Links

- [Office Customization Tool (`config.office.com`)](https://config.office.com/deploymentsettings)
- [Office Deployment Tool (`setup.exe`)](https://www.microsoft.com/download/details.aspx?id=49117)
- [Office LTSC 2024 Update History (EN-US)](https://learn.microsoft.com/en-us/officeupdates/update-history-office-2024)

> **Note:** This utility relies exclusively on Microsoft's official **Office Deployment Tool (`setup.exe`)** and **does not include or integrate any unofficial activators**. Please use a valid license or KMS server for activation.

---

## 👨‍💻 About the Author

Developed and maintained by **Emerson Teles** (known in the community as **Emertels**).

Technology enthusiast focused on practical Windows utilities, productivity tools, PowerShell automation, system maintenance, and full Brazilian Portuguese (PT-BR) software localization.

### 🛠️ Projects & Contributions

- [AI-Chat-Vault](https://github.com/Emertels/AI-Chat-Vault) — Portable backup and recovery for local chats from 20+ AI tools and assistants.
- [Antigravity — Tradução PT-BR](https://github.com/Emertels/Antigravity-Traducao-PTBR) — Complete Brazilian Portuguese localization for Antigravity Desktop.
- [Firefox-Old-Theme](https://github.com/Emertels/Firefox-Old-Theme) — Bilingual (PT/EN) PowerShell manager to restore the classic Proton Anti-Nova theme on Firefox 157+.
- [PSBBN-Translator](https://github.com/Emertels/PSBBN-Translator) — Enterprise translation and localization suite for the PSBBN Definitive Project (PlayStation 2) in 40 languages.
- [Suite-Emuladores](https://github.com/Emertels/Suite-Emuladores) — Smart PowerShell suite for downloading and updating 56 emulators and frontends on Windows.
- [Windows-Update-Manager](https://github.com/Emertels/Windows-Update-Manager) — Multilingual PowerShell manager for searching, downloading, and maintaining Windows 10/11 updates.

### 🌐 Connect & Official Communities

<div align="left">

[![GitHub](https://img.shields.io/badge/GitHub-Emertels-181717?style=for-the-badge&logo=github&logoColor=white)](https://github.com/emertels)
[![Website](https://img.shields.io/badge/Website-Emerson_Teles-0070F3?style=for-the-badge&logo=googlechrome&logoColor=white)](https://emertels.github.io)
[![Discord](https://img.shields.io/badge/Discord-Emertels%20Server-5865F2?style=for-the-badge&logo=discord&logoColor=white)](https://emertels.github.io/discord)
[![X / Twitter](https://img.shields.io/badge/X_Twitter-@emertels-000000?style=for-the-badge&logo=x&logoColor=white)](https://x.com/emertels)
[![YouTube](https://img.shields.io/badge/YouTube-Emerson_Teles-FF0000?style=for-the-badge&logo=youtube&logoColor=white)](https://www.youtube.com/@emersonteles2379)
[![Telegram](https://img.shields.io/badge/Telegram-Aplicativos%20Mods-2CA5E0?style=for-the-badge&logo=telegram&logoColor=white)](https://t.me/apksmodsandroid)
[![Ko-fi](https://img.shields.io/badge/Ko--fi-Support%20Project-FF5E5B?style=for-the-badge&logo=kofi&logoColor=white)](https://ko-fi.com/emertels)

</div>

---

<div align="center">

**🌐 Idiomas / Languages:** [Português (Brasil)](README.md) • [English](README-EN.md)

</div>

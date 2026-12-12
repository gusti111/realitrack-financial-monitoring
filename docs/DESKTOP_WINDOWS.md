# RealiTrack Windows Desktop

## Purpose

The Windows desktop package is an optional way to run the existing RealiTrack local-first application in its own application window. It uses Tauri 2 and embeds the Vite production assets in the application bundle.

The desktop package does not replace the browser PWA. Both packages use the same React/TypeScript interface, workspace validation, calculations, and JSON backup/import format.

## Offline behavior

- The desktop application loads frontend assets from the installed application bundle. It does not need a prior online visit to cache the application shell.
- The desktop build does not register the PWA service worker because the frontend files are already embedded.
- Workspace records continue to use the existing local storage adapter inside the desktop WebView. The standard local-first build does not require Supabase.
- Desktop data is local to that Windows application profile. It is not automatically shared with the browser PWA or another computer.
- Use **Pengaturan → Cadangkan data** to export a JSON backup and **Impor JSON** to restore it on another installation or device.
- The current workspace validation and 5 MB payload limit remain in place. This desktop wrapper does not remove or raise those limits.
- The application does not create a central or automatic backup. Store exported backups somewhere separate from the computer running RealiTrack.

## Windows runtime and installer

Download the latest published setup file from [RealiTrack Releases](https://github.com/gusti111/realitrack-financial-monitoring/releases/latest) or use the direct [RealiTrack Setup (.exe)](https://github.com/gusti111/realitrack-financial-monitoring/releases/download/desktop-latest/RealiTrack-Setup.exe) link. The same download is available in the application's **Pengaturan → Aplikasi Windows** section. In the desktop app, the link opens in the system's default browser; the opener permission is scoped to this RealiTrack release URL.

The Windows build produces an NSIS setup executable. It uses the system WebView2 runtime through Tauri. Supported Windows 10 and Windows 11 installations commonly already have WebView2. The configured installer uses Tauri's download-bootstrapper behavior when the runtime is missing, so a machine without WebView2 may need an internet connection during installation.

For a completely offline installation on a computer without WebView2, Tauri provides an `offlineInstaller` mode that embeds the WebView2 offline installer. This makes the RealiTrack installer substantially larger (approximately 127 MB in the current Tauri documentation). Do not enable that option unless the client environment actually requires it.

Official references:

- [Tauri Windows prerequisites](https://v2.tauri.app/start/prerequisites/#windows)
- [Tauri Windows installer configuration](https://v2.tauri.app/reference/config/#windowsconfig)
- [Tauri application icons](https://v2.tauri.app/develop/icons/)

## Build locally on Windows

Prerequisites: Node.js 20.19+ (or 22.12+), Rust stable with the MSVC toolchain, Microsoft C++ Build Tools, and WebView2.

Install dependencies:

```powershell
npm install
```

Run the desktop app in development mode:

```powershell
npm run desktop:dev
```

Build the production installer:

```powershell
npm run desktop:build
```

The NSIS setup executable is created in:

```text
src-tauri/target/release/bundle/nsis/
```

The app icon is generated from `public/realitrack-mark.svg` during the desktop commands and is not committed as multiple platform-specific binaries.

## Automated build

The `.github/workflows/windows-desktop.yml` workflow validates Windows builds on pull requests and feature branches. After a push to `main` completes the full **RealiTrack Quality Gate** successfully, it builds the Windows NSIS installer from that exact tested commit and replaces the `RealiTrack-Setup.exe` asset in the rolling `desktop-latest` GitHub Release. The app's download link remains unchanged while the file is replaced for each successful main-branch update. If quality checks or the Windows build fail, the previously published installer is retained rather than replaced by an unverified build.

## Deliberate non-goals for this phase

- No SQLite migration.
- No automatic cloud synchronization or multi-device sharing.
- No new finance features or additional screens.
- No change to existing business calculations, validation rules, or visual design.

A move from the current JSON workspace to SQLite or another local database should only be considered after actual workspace sizes and client workflows demonstrate that the current storage model is insufficient. Such a move would require a tested data migration and a recovery/rollback strategy.

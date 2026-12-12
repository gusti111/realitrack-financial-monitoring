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

## Signed in-app updates

The Windows app checks the configured GitHub Release manifest when it starts. If a newer signed version exists, the user sees a notice and can install it from **Pengaturan → Aplikasi Windows → Pembaruan otomatis**. A manual **Periksa Pembaruan** action is also available. The updater downloads the NSIS update bundle, verifies its Minisign signature against the public key embedded in `src-tauri/tauri.conf.json`, then launches the Windows installer. The app is closed by the updater while the installation completes.

The repository stores the public key only. The matching private signing key and its password must remain in GitHub Actions Secrets named `TAURI_SIGNING_PRIVATE_KEY` and `TAURI_SIGNING_PRIVATE_KEY_PASSWORD`; never commit or share the private key. The signing key is required by the successful-main-branch release workflow.

## Automated build and publication

The `.github/workflows/windows-desktop.yml` workflow validates unsigned Windows installer builds on pull requests and feature branches. After a push to `main` completes the full **RealiTrack Quality Gate** successfully, it builds a signed NSIS installer and updater bundle from that exact tested commit. It publishes the standalone `RealiTrack-Setup.exe`, the signed `RealiTrack-Update.nsis.zip` bundle, its signature file, and `latest.json` to the rolling `desktop-latest` GitHub Release.

For each successful main-branch Quality Gate run, the workflow assigns a monotonically increasing patch version in the `1.2.<run number>` format. This is required because the updater compares semantic versions; publishing a different binary with the same version would not notify installed apps. The Release tag is moved only after all new assets have uploaded successfully. If checks, signing, or the Windows build fail, the previous published installer and updater manifest are retained.

The first installer that includes the updater is a one-time upgrade for existing desktop users. Earlier RealiTrack installers do not contain the updater plugin or its trusted public key, so they cannot update themselves; install the new `RealiTrack-Setup.exe` once. Future versions can then be installed from within the app.

## Deliberate non-goals for this phase

- No SQLite migration.
- No automatic cloud synchronization or multi-device sharing.
- No new finance features or additional screens.
- No change to existing business calculations, validation rules, or visual design.

A move from the current JSON workspace to SQLite or another local database should only be considered after actual workspace sizes and client workflows demonstrate that the current storage model is insufficient. Such a move would require a tested data migration and a recovery/rollback strategy.

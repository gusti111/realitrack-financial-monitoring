<div align="center">

<img src="assets/realitrack-logo.svg" alt="RealiTrack — Financial Monitoring" width="440" />

### Budget & Activity Realization Monitoring

A local-first workspace for organizing activity budgets, recording financial realization, and monitoring physical progress.

[![Quality Gate](https://github.com/gusti111/realitrack-financial-monitoring/actions/workflows/ci.yml/badge.svg?branch=main)](https://github.com/gusti111/realitrack-financial-monitoring/actions/workflows/ci.yml)
![React 19](https://img.shields.io/badge/React-19-20232A?logo=react)
![TypeScript 7](https://img.shields.io/badge/TypeScript-7-3178C6?logo=typescript&logoColor=white)
![Vite 8](https://img.shields.io/badge/Vite-8-646CFF?logo=vite&logoColor=white)
![PWA](https://img.shields.io/badge/App-PWA-5A67D8)
![Local First](https://img.shields.io/badge/Data-Local--First-2563EB)

**[Open Live Application](https://gusti111.github.io/realitrack-financial-monitoring/)** · **[View Source Code](https://github.com/gusti111/realitrack-financial-monitoring)**

Project version: **1.2.1** · Portfolio-stage application · Offline-capable Progressive Web App

</div>

---

## Contents

- [Overview](#overview)
- [Key capabilities](#key-capabilities)
- [How data is stored](#how-data-is-stored)
- [Technology stack](#technology-stack)
- [Getting started](#getting-started)
- [Application scripts](#application-scripts)
- [Deployment and quality checks](#deployment-and-quality-checks)
- [Calculation rules](#calculation-rules)
- [Security, scope, and limitations](#security-scope-and-limitations)
- [Project structure](#project-structure)
- [Related documentation](#related-documentation)
- [Origin and acknowledgement](#origin-and-acknowledgement)

## Overview

RealiTrack brings activity planning, budget components, procurement records, and realization monitoring into one structured interface. It helps users review financial and physical progress separately, follow monthly activity, and prepare summary reports.

The application is built with React and TypeScript. Its published GitHub Pages build uses a **local-first, per-device storage model**: workspace records are saved in the current browser profile. The standard deployment does not require a user account or a cloud database, and it does not synchronize records between devices.

> **Project status and intended use**
>
> RealiTrack is a portfolio and development project, not an approved government, accounting, or institutional financial system. Any sample figures are illustrative. Do not enter confidential, personal, or operational financial records into the public demonstration.

## Key capabilities

| Area | Capabilities |
| --- | --- |
| **Dashboard** | View total budget, financial realization, remaining balance, financial absorption, and physical progress. |
| **Activity management** | Create and manage activities with fiscal year, program, funding source, work unit, location, status, reporting month, and responsible-person details. |
| **Budget planning** | Add budget components with item name, category, planned volume, unit, unit price, and actual volume. The entry form keeps the required fields concise. |
| **Optional item metadata** | Existing optional item metadata is retained for compatibility, but it is not required in the normal budget-item entry flow. |
| **Procurement records** | Track purchase date, quantity, unit, unit price, supplier, reference number, and notes. Purchases can be linked to budget components. |
| **Realization monitoring** | Calculate linked component-level financial and physical realization from purchase records; retain manual monthly realization for months without purchase transactions. |
| **Issue follow-up** | Record implementation issues and follow-up actions for budget components. |
| **Periodic reports** | Review monthly, quarterly, semester, and annual summaries. Annual reports can be printed or saved as PDF through the browser. |\n| **In-app usage guide** | Follow the activity-to-procurement workflow, review a read-only sample workspace with sample purchase transactions, and download an example Excel workbook without changing the active workspace. |
| **Data export and recovery** | Export CSV data, a formatted `.xlsx` workbook with live Excel formulas, and validated JSON workspace backups. Import a JSON backup to restore or intentionally transfer a workspace. |
| **Workspace history** | Review a local activity log containing timestamps, actor labels, actions, and summaries. |
| **Personalization** | Use responsive layouts, light and dark themes, and restrained interface motion with reduced-motion support. |
| **Offline access** | Reopen the installed or previously visited PWA while offline after its application files have been cached on that device. |

### In-app usage guide and example workspace

Open **Panduan Penggunaan** from the sidebar to see the recommended workflow:

1. Create an activity and enter its program, funding source, year, and work unit.
2. Add budget components, planned volumes, units, and unit prices.
3. Record purchases and link each transaction to its budget component.
4. Enter manual monthly realization only where there is no purchase transaction for the same category and month.
5. Review financial realization, physical progress, and the period recap.

The guide contains a separate read-only sample workspace with three illustrative purchase records. The sample is not inserted into the active workspace. Use **Unduh contoh Excel** on the guide page to export the sample workbook for evaluation or training.

### Excel workbook export

From **Pengaturan → Ekspor laporan Excel (.xlsx)**, download a real Excel workbook with these worksheets:

- **Petunjuk** and **Ringkasan** for the workbook legend, headline totals, and category/activity summaries.
- **Data Kegiatan** and **Rincian Anggaran** for source activity and budget-component rows.
- **Transaksi Pembelian** and **Input Bulanan** for editable source inputs. Yellow cells are inputs.
- **Realisasi Bulanan** and **Rekapitulasi** for formula-driven monthly, quarterly, semester, and annual results. Light-blue cells contain formulas.
- **Riwayat Aktivitas** when workspace history is available.

The workbook includes formulas for planned budget, purchase totals, linked actual volume, remaining budget, physical progress, monthly realization, financial absorption, quarterly/semester totals, and annual recap. Excel is set to recalculate formulas when the workbook is opened. The file is a report copy: edits made in Excel do not synchronize back to RealiTrack. Use the JSON backup/import workflow to move or restore the application workspace.

## How data is stored

<div align="center">

**One device = one independent workspace**

</div>

RealiTrack is designed to keep each workspace separate. The published application stores workspace data in browser localStorage using the key **realitrack.workspace.v1**.

    User on Device A
          |
          v
    RealiTrack PWA
          |
          +---- Application files (service-worker cache)
          |
          +---- Workspace data (Device A browser storage)

    User on Device B
          |
          v
    RealiTrack PWA
          |
          +---- Application files (Device B service-worker cache)
          |
          +---- Separate workspace data (Device B browser storage)

This means:

- Data entered on one laptop is not automatically available on another laptop.
- Different browsers or browser profiles keep separate workspaces, even on the same computer.
- Online access does not turn the local workspace into a shared cloud database.
- Offline use follows the same per-device storage model.
- To move data intentionally, export a JSON backup from one device and import it on another. This is a manual transfer, not synchronization.
- Clearing browser site data can remove the local workspace. Keep regular JSON backups in a safe location.

### What offline means in RealiTrack

The service worker caches the application shell and same-origin application assets. After the application has completed an initial successful online load and its cache has been prepared, it can reopen without an internet connection on that device.

A first visit from a new device or browser profile still needs an internet connection to download the application. The cache contains application files; it does not contain another device's workspace data or provide a shared database. Some third-party resources, such as hosted fonts, may not be available offline.

## Windows desktop application

RealiTrack can also be packaged as a Windows desktop installer. The desktop build embeds the existing React application, so the installed app can open without a previous online visit.

**Download for Windows:** [RealiTrack Setup (.exe)](https://github.com/gusti111/realitrack-financial-monitoring/releases/download/desktop-latest/RealiTrack-Setup.exe). This rolling download is replaced automatically after each successful main-branch quality check and Windows desktop build.

The Windows desktop app also checks for signed updates when it starts. When a newer version is published, RealiTrack shows a notice; open **Pengaturan → Aplikasi Windows → Pembaruan otomatis** and choose **Pasang versi** to download and install it. Update packages are verified against the public signing key embedded in the app. The standalone setup file remains available for first-time installs and recovery.

The desktop version keeps the existing local-first workspace and JSON backup/import flow. It does not add cloud synchronization or a new database. Data belongs to that Windows application profile and is not automatically shared with the browser PWA or another computer. Export a JSON backup when moving data or keeping a separate copy.

Build and run on Windows:

    npm install
    npm run desktop:dev

Build the NSIS setup executable:

    npm run desktop:build

The installer is generated under `src-tauri/target/release/bundle/nsis/`. See [Windows desktop notes](docs/DESKTOP_WINDOWS.md) for installation, offline use, and data-storage limitations.

## Technology stack

| Layer | Technology | Purpose |
| --- | --- | --- |
| User interface | React 19 | Component-based application interface. |
| Language | TypeScript 7 | Typed application models and logic. |
| Build tooling | Vite 8 | Development server and production builds. |
| Styling | Custom CSS | Design tokens, responsive layouts, and themes. |
| Icons | Lucide React | Consistent interface iconography. |
| Workspace storage | Browser localStorage | Per-browser-profile data persistence. |
| Offline support | PWA service worker | Caching of the application shell and static assets. |
| Unit testing | Vitest | Validation of calculations, storage, and input logic. |
| Browser testing | Playwright | End-to-end smoke tests in Chromium. |
| CI/CD | GitHub Actions | Dependency audit, type checking, tests, builds, and GitHub Pages deployment. |

## Getting started

### Prerequisites

- Node.js **20.19+** or **22.12+**
- npm
- Git

### Run the application locally

The default local-first mode does not require an API key, database setup, or environment file.

    git clone https://github.com/gusti111/realitrack-financial-monitoring.git
    cd realitrack-financial-monitoring
    npm install
    npm run dev

Open the local URL printed by Vite. Data created in that browser profile stays in that profile; it is not shared with another device.

## Application scripts

| Command | Description |
| --- | --- |
| **npm run dev** | Start the local development server. |
| **npm run typecheck** | Run the TypeScript project checks. |
| **npm test** | Run the Vitest unit test suite. |
| **npm run build** | Type-check and build the local-first production application. |
| **npm run build:demo** | Build the separate demonstration application with illustrative data. |
| **npm run preview** | Preview the most recently generated production build. |
| **npm run test:e2e** | Run Playwright browser tests against the configured preview server. |

To run the browser suite locally, build the demo version and install Chromium first:

    npm run build:demo
    npx playwright install chromium
    npm run test:e2e

The demo build is intended for demonstrations and automated browser tests. Its sample data is simulated and remains local to the browser profile.

## Deployment and quality checks

**Live application:**  
https://gusti111.github.io/realitrack-financial-monitoring/

The repository uses the **RealiTrack Quality Gate** GitHub Actions workflow. It runs on pushes and pull requests and checks the project before deployment.

The workflow includes:

1. Supabase project configuration validation.
2. Dependency installation and a high-severity dependency audit.
3. TypeScript type checking and unit tests.
4. A local-first production build.
5. A separate demo build and Playwright Chromium browser tests.
6. Publication of the verified production artifact to GitHub Pages after a successful push to **main**.

The browser suite covers core activity and budget flows, responsive layouts, offline PWA startup, per-browser data isolation, JSON backup restoration, and report printing.

For a new repository deployment, configure **Settings → Pages → Build and deployment → Source → GitHub Actions**. The Vite base path is configured for this repository's GitHub Pages URL.

## Calculation rules

RealiTrack keeps financial realization and physical progress as separate indicators.

| Indicator | Current calculation |
| --- | --- |
| Component budget | Planned volume × unit price. |
| Purchase realization | Purchase quantity × purchase unit price. |
| Monthly financial realization | For a category and month with purchase records, sum the purchase amounts. Otherwise, use the manual monthly realization value. |
| Remaining budget | Total component budget − financial realization. |
| Financial absorption | Financial realization ÷ total budget × 100. |
| Component actual volume | Sum linked purchase quantities when linked purchases exist; otherwise, use the manually entered actual volume. |
| Physical progress | Arithmetic average of each budget component's actual-volume percentage. |
| Quarterly and semester summaries | Sum the monthly realization values in the selected period. |

The physical progress figure is a simple unweighted average; it is not a weighted performance measure or an institutionally approved KPI. The displayed calculations and report formats should be reviewed against the intended organization's financial rules before operational use.

## Security, scope, and limitations

The standard published build is intended for local demonstrations and portfolio evaluation. Browser localStorage is not encrypted application-level storage and can be removed by clearing site data.

| Capability | Current status |
| --- | --- |
| Local activity and budget workspace | Implemented. |
| PWA application-shell caching | Implemented; one successful online visit is required on each device first. |
| Per-device data separation | Implemented by design. |
| Manual JSON backup and restore | Implemented. |
| Automatic cloud synchronization | Not available by design. |
| Shared multi-user workspace | Not available in the standard published build. |
| Institutional authentication, roles, and approvals | Not part of the standard local-first deployment. |
| Server-side immutable audit trail | Not implemented; the current history is stored locally and can be changed with browser data. |
| Automatic cloud backup and centralized recovery | Not provided. |
| Formal accounting, security, and operational approval | Not completed. |

Before considering an institutional deployment, the project would need a reviewed access-control model, server-side audit logging, approval workflows, concurrency controls, secure backup and recovery, operational monitoring, and formal validation of calculation and reporting requirements.

For portfolio demonstrations:

- Use simulated or non-confidential data.
- Export JSON backups regularly.
- Do not treat the local activity log as a tamper-proof audit record.
- Do not assume that installing the PWA on another device transfers the original device's data.

## Project structure

    realitrack-financial-monitoring/
    ├── .github/
    │   └── workflows/       # CI quality gate and deployment automation
    ├── assets/              # Repository branding assets
    ├── e2e/                 # Playwright end-to-end tests
    ├── public/              # PWA manifest, service worker, and app mark
    ├── src/
    │   ├── components/      # Reusable interface components, including the usage guide
    │   ├── data/            # Demonstration workspace data
    │   ├── lib/             # Storage, calculations, validation, and utilities
    │   ├── App.tsx          # Main application interface
    │   ├── main.tsx         # Application entry point
    │   ├── styles.css       # Application styling
    │   └── types.ts         # Domain and workspace types
    ├── supabase/            # Separate database configuration and migrations
    ├── DESIGN_SYSTEM.md     # Design tokens and interface guidelines
    ├── package.json
    └── README.md

## Related documentation

- [Design system](DESIGN_SYSTEM.md) — visual foundations, component rules, responsive behavior, and accessibility guidance.
- [GitHub setup](GITHUB_SETUP.md) — repository and deployment setup notes.
- [Free build workflow](FREE_BUILD_WORKFLOW.md) — project workflow and free-tier development notes.
- [Supabase setup](SUPABASE_SETUP.md) — separate Supabase configuration documentation; this is not required by the standard published local-first build.
- [LinkedIn project entry](LINKEDIN_PROJECT_ENTRY.md) — prepared portfolio description.

## Origin and acknowledgement

RealiTrack is a React and TypeScript redevelopment of a supplied budget-monitoring prototype and its original project concept. The earlier reference project is [WEB-Realisasi_Keuangan](https://github.com/Apriyandi04/WEB-Realisasi_Keuangan).

Appropriate acknowledgement should be retained when reusing inherited materials. Confirm any permissions or licensing requirements before redistributing third-party assets or source material.

## Portfolio summary

RealiTrack demonstrates practical experience with:

- React, TypeScript, and component-based frontend development.
- Local-first data modeling and browser persistence.
- Progressive Web App service-worker caching and offline startup.
- Budget, procurement, and financial realization calculations.
- Data validation, CSV and Excel-compatible export, and JSON recovery.
- Responsive interface design and accessibility-minded interaction.
- Automated unit tests, browser tests, dependency auditing, and CI/CD deployment.

The project deliberately distinguishes implemented functionality from capabilities that are outside its current scope, especially shared workspaces, automatic synchronization, institutional authorization, and server-side audit controls.

---

<div align="center">

**RealiTrack**  
*Structured monitoring. Clearer realization. Better visibility.*

[Live Application](https://gusti111.github.io/realitrack-financial-monitoring/) · [Repository](https://github.com/gusti111/realitrack-financial-monitoring) · [Issues](https://github.com/gusti111/realitrack-financial-monitoring/issues) · [Actions](https://github.com/gusti111/realitrack-financial-monitoring/actions)

</div>

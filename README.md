<div align="center">

<img src="assets/realitrack-logo.svg" alt="RealiTrack — Financial Monitoring" width="560" />

### Budget & Activity Realization Monitoring

A focused workspace for monitoring activity budgets, financial realization, and physical progress.

[![Quality Gate](https://github.com/gusti111/realitrack-financial-monitoring/actions/workflows/ci.yml/badge.svg?branch=main)](https://github.com/gusti111/realitrack-financial-monitoring/actions/workflows/ci.yml)
![React](https://img.shields.io/badge/React-19-20232A?logo=react)
![TypeScript](https://img.shields.io/badge/TypeScript-7-3178C6?logo=typescript&logoColor=white)
![Vite](https://img.shields.io/badge/Vite-8-646CFF?logo=vite&logoColor=white)
![Local First](https://img.shields.io/badge/Storage-Local--First-2563EB)

**Current release: v1.2.1** · Portfolio-stage application · Offline-capable local-first PWA

</div>

---

## Overview

RealiTrack brings activity planning and realization monitoring into one structured interface. It helps users organize budget components, record monthly financial realization, follow physical progress, and review periodic summaries without mixing financial and physical indicators.

The project is built with React and TypeScript. Its default production mode stores workspace data in the browser on the current device. It does not require an account, send workspace records to a cloud database, or synchronize data between laptops.

> **Project status:** RealiTrack is a portfolio and development project. Demonstration figures are simulated. It is not an approved government, accounting, or institutional financial system and must not be used to process confidential operational data.

## Product capabilities

| Area | What it provides |
| --- | --- |
| **Dashboard** | Budget overview, financial realization, remaining balance, absorption, and physical progress indicators. |
| **Activity management** | Create, edit, and remove activities with fiscal year, program, funding source, work unit, report month, location, signatory, and PPTK details. |
| **Budget components** | Organize planned items and costs by built-in or custom categories, including item reference, product type, brand, model, technical specifications, and technical notes. |
| **Procurement ledger** | Record each purchase with date, quantity, unit (pcs, buah, liter, lusin, and other common units), unit price, supplier, and receipt/reference number; linked purchases use the budget component's unit. | 
| **Physical and financial realization** | Linked purchase quantities and values feed component-level physical and financial realization automatically. Unlinked legacy/manual entries remain supported. |
| **Issue tracking** | Record implementation issues and follow-up actions per budget component. |
| **Monthly realization** | Record monthly figures manually when no purchase transaction exists; months containing purchases are calculated from the ledger to prevent duplicate entry. |
| **Periodic reports** | Review quarterly, semester, and annual summaries with reporting month and signatory information. | 
| **Activity history** | Browse a client-side history of workspace changes with timestamp, actor, action, and summary. |
| **Data portability** | Export CSV reports, an Excel-compatible multi-sheet workbook, and create or restore validated JSON workspace backups (5 MB maximum). |
| **Workspace preferences** | Use responsive layouts, switch between light and dark themes, and enjoy restrained page, card, chart, modal, and interaction motion with reduced-motion support. |
| **PWA and offline access** | Install the PWA or reopen the site after its first successful online visit. The service worker caches the application shell, JavaScript, CSS, and same-origin assets for offline startup. |
| **Per-device storage** | Store activities, items, transactions, reports, categories, and history in the current browser profile. Data stays on that device online and offline. |
| **Independent devices** | Each laptop/browser profile has its own workspace. There is no automatic cloud sync, shared workspace, or cross-device access. Use JSON backup/restore only for intentional manual transfer. |
| **Printable reports** | Print the annual realization report or save it as PDF from the browser. |

## Technology

| Layer | Technology | Responsibility |
| --- | --- | --- |
| UI | React 19 | Component-based application interface. |
| Language | TypeScript 7 | Typed domain models and application logic. |
| Tooling | Vite 8 | Local development and production builds. |
| Styling | Custom CSS | Design tokens, responsive layouts, and display themes. |
| Icons | Lucide React | Consistent interface iconography. |
| Data storage | Browser localStorage | Persist the current browser profile's independent workspace. |
| Offline application | PWA service worker | Cache the app shell and static assets for offline startup after the initial online visit. |
| Unit testing | Vitest | Validate calculation, storage, and input logic. |
| Browser testing | Playwright | Run end-to-end smoke tests in Chromium. |
| CI and deployment | GitHub Actions | Audit, typecheck, tests, production build, and verified GitHub Pages deployment. |

## Architecture

RealiTrack is a **local-first, per-device web application**. The React interface stores its workspace in the browser using the key realitrack.workspace.v1. The published production application does not send workspace data to Supabase.

```mermaid
flowchart TB
    U[User on this device] --> APP[RealiTrack PWA]
    APP --> SW[Service worker]
    SW --> CACHE[(Cached HTML, JS, CSS, assets)]
    APP --> DATA[(This browser localStorage)]
    APP --> BACKUP[Manual JSON backup and restore]
    OTHER[Another laptop / browser profile] --> OTHERDATA[(Separate localStorage)]
```

### Per-device data model

- Each browser profile stores its own activities, budget items, procurement records, reports, categories, and workspace history.
- Online access does not upload or synchronize this workspace. Offline access does not change the storage model.
- A different laptop, browser profile, or cleared browser session starts with a separate workspace.
- To move data intentionally, export a JSON backup on the source device and import it on the destination device.

Supabase persistence code remains isolated behind an explicit development/test opt-in. It is not enabled in the published local-first application. Do not enable cloud mode for the production deployment.

## Quick start

### Requirements

- Node.js **20.19+** or **22.12+**
- npm
- Git

### Run locally

No account, database, API key, or environment file is required for the default local-first mode.

```bash
git clone https://github.com/gusti111/realitrack-financial-monitoring.git
cd realitrack-financial-monitoring
npm install
npm run dev
```

Open the local address printed by Vite. Workspace changes are stored in that browser profile. Another laptop does not receive those changes.

## Deployment

The PWA is published to GitHub Pages at:

https://gusti111.github.io/realitrack-financial-monitoring/

The **RealiTrack Quality Gate** checks the local-first production build, unit tests, and browser tests. A successful push to main publishes the verified realitrack-local-dist artifact to GitHub Pages.

For the first deployment, open **Repository Settings → Pages → Build and deployment** and set **Source** to **GitHub Actions**. The Vite production base path is configured for this repository; local development continues to use the root path.

## Offline access and data boundaries

**Offline access works after the application has been opened successfully online at least once on that device.** The service worker then stores the app shell and fingerprinted JavaScript/CSS files. RealiTrack can reopen from the cached application when the device is offline.

1. A first-ever visit, a fresh browser profile, or a cleared site cache requires an internet connection to download the application.
2. Workspace data is stored separately in that browser's local storage. It remains on that device in both online and offline use.
3. No cloud synchronization, shared office workspace, or automatic cross-laptop transfer is provided.
4. Clearing browser data can remove the local workspace. Export JSON backups regularly and keep them somewhere safe.
5. Fonts and other third-party resources may not load offline; the application uses local fallback fonts.

The PWA cache stores application files, not a shared database. Installing the PWA on another laptop does not copy the first laptop's workspace.

## Demo mode

A separate demo build is available for local demonstrations and automated browser tests. It uses the tracked .env.demo configuration and the same per-device local-storage model.

```bash
npm run build:demo
npm run preview
```

The demo dataset is illustrative. Do not interpret sample budgets or realization values as actual institutional records.

## Quality assurance

Run the core checks locally:

```bash
npm run typecheck
npm test
npm run build
```

Run the browser suite against the demo build:

```bash
npm run build:demo
npx playwright install chromium
npm run test:e2e
```

The **RealiTrack Quality Gate** runs on pushes and pull requests targeting `main`. It performs:

1. Supabase configuration validation.
2. Dependency installation and `npm audit --audit-level=high`.
3. TypeScript type checking and the Vitest unit test suite.
4. A local-first production build.
5. A separate demo build followed by Playwright Chromium smoke tests.

The local-first production build is uploaded as a GitHub Actions artifact and retained for seven days. Browser tests also cover offline PWA startup, per-browser data isolation, JSON backup restoration, and the report print action.

## Calculation model

The current dashboard uses straightforward monitoring calculations:

| Indicator | Calculation |
| --- | --- |
| Component budget | Planned volume × unit price |
| Financial realization | For a category and month with purchase rows, sum of purchase quantity × purchase unit price; otherwise use the manually entered monthly value |
| Remaining budget | Total component budget − financial realization |
| Financial absorption | Financial realization ÷ total budget × 100 |
| Component realization | Sum the quantity and total value of purchase rows linked to the budget item; when no linked purchase exists, keep the manually entered actual volume | 
| Physical progress | Average of each component's actual-volume percentage |
| Quarterly / semester totals | Sum of the monthly records in the selected period |

Financial realization and physical progress are recorded separately. The physical progress indicator is a simple average, not a weighted or institutionally approved performance measure. New monetary inputs require whole-rupiah values. Legacy fractional values are preserved and displayed without silent rounding; physical volume may be fractional. Formula definitions and report formats must be reviewed with the intended organization before any operational adoption.

## Security and current limitations

RealiTrack stores workspace data in browser storage on the current device. This is suitable for a local-first portfolio application, not a centrally managed institutional financial system. Browser storage is not encrypted application-level storage and can be removed by clearing site data.

| Capability | Current status |
| --- | --- |
| User authentication | Not required in the default local-first application |
| Printable annual report | Implemented through the browser print dialog |
| Per-device workspace storage | Implemented with browser localStorage |
| Offline PWA shell | Implemented; requires one successful online visit per device first |
| Automatic cross-device synchronization | Not available by design |
| Shared team workspace | Not available by design |
| Institutional roles and approvals | Not implemented |
| Workspace activity history | Implemented as a local change log stored with the device workspace; it is not immutable or independently verified by a server |
| Server-side / tamper-evident financial audit trail | Not implemented |
| Automatic cloud backup | Not provided; export JSON backups manually |
| Production security and operational review | Still required |

Before operational use, the system would need a reviewed authorization model, server-side audit logging, approval controls, robust concurrency handling, backup and recovery procedures, monitoring, and formal review of financial formulas and reporting requirements.

For development and portfolio demonstrations:

- Use simulated or non-confidential information.
- Export JSON backups regularly, especially before clearing browser data or moving data to another device.
- Each device's local workspace is independent. Importing a JSON backup is an explicit manual transfer and does not create ongoing synchronization.

## Repository guide

```text
realitrack-financial-monitoring/
├── .github/
│   └── workflows/
│       ├── ci.yml
│       └── supabase-auth-config.yml
├── e2e/
│   └── app.pw.ts
├── supabase/
│   ├── migrations/
│   │   ├── 20261211015913_create_realitrack_workspaces_rls.sql
│   │   ├── 20261211025825_limit_workspace_payload_size.sql
│   │   ├── 20261211031637_require_activities_array.sql
│   │   ├── 20261211032057_add_workspace_revision.sql
│   │   └── 20261211041354_manage_workspace_revision_server_side.sql
│   ├── config.toml
│   └── schema.sql
├── src/
│   ├── components/
│   │   ├── AuthScreen.tsx
│   │   └── PasswordRecoveryScreen.tsx
│   ├── data/
│   │   └── demo.ts
│   ├── lib/
│   │   ├── csv.ts
│   │   ├── format.ts
│   │   ├── metrics.ts
│   │   ├── storage.ts
│   │   ├── authRedirect.ts
│   │   ├── supabase.ts
│   │   └── validation.ts
│   ├── App.tsx
│   ├── main.tsx
│   ├── styles.css
│   └── types.ts
├── index.html
├── package.json
└── README.md
```

## Project documentation

- [Design system](DESIGN_SYSTEM.md) — visual tokens, responsive rules, components, and accessibility guidance.

## Origin and attribution

RealiTrack is a substantial React and TypeScript redevelopment of a supplied budget-monitoring prototype and its original project concept. The earlier reference project is [WEB-Realisasi_Keuangan](https://github.com/Apriyandi04/WEB-Realisasi_Keuangan). Retain appropriate acknowledgement and obtain any required permission when reusing inherited materials or presenting the work publicly.

## Portfolio positioning

This project demonstrates practical work with React, TypeScript, local-first data modeling, PWA service workers, offline caching, responsive interface design, financial calculations, CSV/Excel export, JSON validation, and automated testing.

The implementation emphasizes transparent scope and testable foundations. Features that are intentionally excluded—such as cross-device synchronization and shared workspaces—and controls not yet available—such as institutional RBAC, approval flows, and a server-side immutable audit trail—are clearly distinguished.

---

<div align="center">

**RealiTrack**  
*Structured monitoring. Clearer realization. Better visibility.*

[Repository](https://github.com/gusti111/realitrack-financial-monitoring) · [Issues](https://github.com/gusti111/realitrack-financial-monitoring/issues) · [Actions](https://github.com/gusti111/realitrack-financial-monitoring/actions)

</div>

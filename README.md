<div align="center">

<img src="assets/realitrack-logo.svg" alt="RealiTrack — Financial Monitoring" width="560" />

### Budget & Activity Realization Monitoring

A focused workspace for monitoring activity budgets, financial realization, and physical progress.

[![Quality Gate](https://github.com/gusti111/realitrack-financial-monitoring/actions/workflows/ci.yml/badge.svg?branch=main)](https://github.com/gusti111/realitrack-financial-monitoring/actions/workflows/ci.yml)
![React](https://img.shields.io/badge/React-19-20232A?logo=react)
![TypeScript](https://img.shields.io/badge/TypeScript-7-3178C6?logo=typescript&logoColor=white)
![Vite](https://img.shields.io/badge/Vite-8-646CFF?logo=vite&logoColor=white)
![Supabase](https://img.shields.io/badge/Backend-Supabase-3FCF8E?logo=supabase&logoColor=white)

**Current release: v1.2.1** · Portfolio-stage application · Responsive PWA foundation

</div>

---

## Overview

RealiTrack brings activity planning and realization monitoring into one structured interface. It helps users organize budget components, record monthly financial realization, follow physical progress, and review periodic summaries without mixing financial and physical indicators.

The project is built with React and TypeScript, with a Supabase-backed account workspace and a separate demo mode for isolated development and browser testing.

> **Project status:** RealiTrack is a portfolio and development project. Demonstration figures are simulated. It is not an approved government, accounting, or institutional financial system and must not be used to process confidential operational data.

## Product capabilities

| Area | What it provides |
| --- | --- |
| **Dashboard** | Budget overview, financial realization, remaining balance, absorption, and physical progress indicators. |
| **Activity management** | Create, edit, and remove activities with fiscal year, program, funding source, work unit, report month, location, signatory, and PPTK details. |
| **Budget components** | Organize planned items and costs by built-in or custom categories, including item reference, product type, brand, model, technical specifications, and technical notes. |
| **Procurement ledger** | Record each purchase with date, item specification, quantity, unit price, supplier, and receipt/reference number; optionally link it to a budget component. | 
| **Physical and financial realization** | Linked purchase quantities and values feed component-level physical and financial realization automatically. Unlinked legacy/manual entries remain supported. |
| **Issue tracking** | Record implementation issues and follow-up actions per budget component. |
| **Monthly realization** | Record monthly figures manually when no purchase transaction exists; months containing purchases are calculated from the ledger to prevent duplicate entry. |
| **Periodic reports** | Review quarterly, semester, and annual summaries with reporting month and signatory information. | 
| **Activity history** | Browse a client-side history of workspace changes with timestamp, actor, action, and summary. |
| **Data portability** | Export CSV reports, an Excel-compatible multi-sheet workbook, and create or restore validated JSON workspace backups (5 MB maximum). |
| **Workspace preferences** | Use responsive layouts, switch between light and dark themes, and enjoy restrained page, card, chart, modal, and interaction motion with reduced-motion support. |
| **PWA and offline continuity** | Install the application and reopen cached assets; previously loaded cloud workspace data can be read and edited on that same device from an account-scoped cache, with revision-checked retry when connectivity returns. |
| **Cloud workspace** | Sign in with email and password, then synchronize a personal workspace to Supabase. |
| **Account recovery** | Request a password reset and resend a pending signup verification email. |
| **Printable reports** | Print the annual realization report or save it as PDF from the browser. |

## Technology

| Layer | Technology | Responsibility |
| --- | --- | --- |
| UI | React 19 | Component-based application interface. |
| Language | TypeScript 7 | Typed domain models and application logic. |
| Tooling | Vite 8 | Local development and production builds. |
| Styling | Custom CSS | Design tokens, responsive layouts, and display themes. |
| Icons | Lucide React | Consistent interface iconography. |
| Authentication | Supabase Auth | Email/password account access. |
| Database | Supabase PostgreSQL | Persist each signed-in user's workspace. |
| Access control | PostgreSQL Row Level Security | Restrict workspace records by authenticated user ID. |
| Unit testing | Vitest | Validate calculation, storage, and input logic. |
| Browser testing | Playwright | Run end-to-end smoke tests in Chromium. |
| CI and deployment | GitHub Actions | Audit, typecheck, tests, production build, and verified GitHub Pages deployment. |

## Architecture

The application is a client-side React application. In cloud mode, Supabase Auth provides the session and the Supabase Data API reads or updates the signed-in user's workspace. PostgreSQL Row Level Security enforces row ownership.

```mermaid
flowchart TB
    U[User] --> APP[RealiTrack React application]
    APP --> AUTH[Supabase Auth]
    AUTH --> SESSION[Authenticated session]
    SESSION --> API[Supabase Data API]
    API --> RLS{PostgreSQL RLS}
    RLS --> DB[(public.workspaces)]
    APP --> LOCAL[Local demo workspace]
    APP --> BACKUP[CSV and JSON tools]
```

### Cloud data model

The current cloud model uses one row per authenticated user:

| Column | Type | Purpose |
| --- | --- | --- |
| `user_id` | `uuid` | Primary key linked to `auth.users.id`. |
| `data` | `jsonb` | Workspace object containing the activity collection. |
| `updated_at` | `timestamptz` | Timestamp of the most recent saved update. |
| `revision` | `integer` | Version used to detect stale writes from other tabs or devices. |

Three RLS policies control **SELECT**, **INSERT**, and **UPDATE**. Each policy checks that the row's `user_id` matches `auth.uid()`. Anonymous access to the table is not granted.

Cloud persistence is currently **personal and account-scoped**. It is not a shared organization workspace. The PWA service worker caches the application shell and previously visited same-origin assets; it does not make Supabase data available offline, synchronize offline edits, or provide a shared local-network server. Multi-user organization workspaces, role-based permissions, and LAN-hosted database mode remain future implementation work.

The database owns `revision` and `updated_at` through a private trigger. Authenticated clients can insert `user_id` and `data`, and update only `data`; they cannot forge revision values or timestamps.

## Quick start

### Requirements

- Node.js **20.19+** or **22.12+**
- npm
- Git

### Run locally

The repository already includes the public Supabase project URL and publishable key as frontend configuration. A local environment file is not required for the default project.

```bash
git clone https://github.com/gusti111/realitrack-financial-monitoring.git
cd realitrack-financial-monitoring
npm install
npm run dev
```

Open the local address printed by Vite. The default development address is usually:

`http://localhost:5173`

The application opens its account screen in cloud mode. Email verification and redirect behavior depend on the Supabase Auth URL configuration. The repository includes a GitHub Actions workflow for applying the Site URL and allowed redirect list from `supabase/config.toml`.

### Configure Supabase Auth URLs

The checked-in configuration sets the production URL as the default and retains localhost redirects for development:

| Setting | Production value | Local development |
| --- | --- | --- |
| Site URL | `https://gusti111.github.io/realitrack-financial-monitoring/` | `http://localhost:5173` |
| Allowed redirect URL | `https://gusti111.github.io/realitrack-financial-monitoring/**` | `http://localhost:5173/**` and `http://127.0.0.1:5173/**` |

To synchronize these values with the hosted Supabase project, the repository secret `SUPABASE_ACCESS_TOKEN` must contain a scoped Supabase token with **Auth Config — Read-write** and **Project Settings — Read-write** access for this project. The workflow applies only the Auth URL fields and verifies the result. A successful workflow run is required before treating the hosted redirect configuration as synchronized.

Never paste an access token into source code, a committed file, or a public issue. See [SUPABASE_SETUP.md](SUPABASE_SETUP.md) for the setup notes.

### Optional: use another Supabase project

Copy `.env.example` to `.env.local` and provide the target project's URL and publishable key:

```env
VITE_SUPABASE_URL=https://your-project-ref.supabase.co
VITE_SUPABASE_PUBLISHABLE_KEY=sb_publishable_your_public_key
```

Restart the Vite development server after changing environment values. Only publishable keys belong in browser configuration. **Never place a Supabase secret or service-role key in a `VITE_*` variable.**

## Deployment

The production build is published to GitHub Pages at:

`https://gusti111.github.io/realitrack-financial-monitoring/`

The **RealiTrack Quality Gate** workflow builds the cloud-connected application and runs its checks first. Only a successful push to `main` can run the deployment job, which publishes the exact `realitrack-cloud-dist` artifact produced by that verified run. Pull request runs do not deploy.

For the first deployment, open **Repository Settings → Pages → Build and deployment** and set **Source** to **GitHub Actions**. The Vite production base path is configured for this repository; local development continues to use the root path.

The Supabase Auth Site URL and redirect allow-list must also be synchronized with the production URL. This is managed by the **Sync Supabase Auth URL Configuration** workflow and requires the scoped `SUPABASE_ACCESS_TOKEN` secret described in [SUPABASE_SETUP.md](SUPABASE_SETUP.md). The last verified run still failed with `403 auth_config_write`, so hosted email verification and password recovery must not be treated as ready until that workflow passes.

**Important Pages setting:** GitHub also ran its generated branch/Jekyll Pages workflow on the same push. Set **Settings → Pages → Build and deployment → Source** to **GitHub Actions** so the branch-based Jekyll deployment cannot compete with the tested Vite artifact. After changing it, a successful `RealiTrack Quality Gate` deploy is the only expected Pages publisher.

## Offline and shared-data boundaries

The installed PWA can reopen cached application resources. After a successful cloud load, the current device also keeps an account-scoped local copy of that user's workspace. While offline, the cached workspace can be viewed and edited on that same device. When the browser reports that it is online again, RealiTrack retries the write using the previously loaded revision; if another device has already changed the cloud workspace, the stale write is rejected and the user must reconcile the two versions. There is no automatic merge.

The cache is device-specific and is cleared when the user explicitly signs out. A workspace is synchronized across devices when the same account is online and has access to the Supabase project. Multiple office laptops do **not** share one dataset through local Wi-Fi when the internet is unavailable. A true LAN mode still requires an always-on local server and a central database on the office network. The browser cache is not a replacement for a server-side backup or disaster-recovery plan.

## Demo mode

A separate demo build is available for local demonstrations and automated browser tests. It uses the tracked `.env.demo` configuration and does not use the connected cloud workspace.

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
4. A cloud-connected production build.
5. A separate demo build followed by Playwright Chromium smoke tests.

The cloud-connected production build is uploaded as a GitHub Actions artifact and retained for seven days. Browser tests also cover JSON backup restoration and the report print action. Cloud authentication and persistence still require a real account and email-based verification; demo browser tests do not substitute for that check.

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

RealiTrack includes a foundation for authenticated, account-isolated cloud persistence. It does not yet implement the controls expected of an institutional financial system.

| Capability | Current status |
| --- | --- |
| Email/password authentication | Implemented in the application |
| Password reset and signup verification resend | Implemented in the account interface; live email delivery still requires end-to-end verification |
| Printable annual report | Implemented through the browser print dialog |
| Per-user cloud workspace | Implemented |
| Row Level Security | Enabled for workspace ownership |
| Shared team workspace | Not implemented |
| Institutional roles and permissions | Not implemented |
| Invitations and approval workflow | Not implemented |
| Workspace activity history | Implemented as a client-side change log stored with the workspace; it is not immutable or independently verified by the server |
| Server-side / tamper-evident financial audit trail | Not implemented |
| Concurrent save detection | Implemented with per-workspace revision checks; stale writes are rejected instead of silently overwriting newer data |
| Automatic conflict merging | Not implemented; revision checks reject stale writes, and users must compare the cached copy with the current cloud workspace before retrying |
| Production security and operational review | Still required |

Before operational use, the system would need a reviewed authorization model, server-side audit logging, approval controls, robust concurrency handling, backup and recovery procedures, monitoring, and formal review of financial formulas and reporting requirements.

For development and portfolio demonstrations:

- Use simulated or non-confidential information.
- Export JSON backups regularly, especially before switching devices or clearing browser data.
- If another tab or device saves first, RealiTrack rejects the stale save and displays a conflict warning. Export the local workspace as JSON before loading the latest cloud copy; compare and reapply any changes that are still needed.
- Review current Supabase plan limits and service policies before relying on hosted availability.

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
- [Supabase setup](SUPABASE_SETUP.md) — cloud configuration, authentication, and data notes.

## Origin and attribution

RealiTrack is a substantial React and TypeScript redevelopment of a supplied budget-monitoring prototype and its original project concept. The earlier reference project is [WEB-Realisasi_Keuangan](https://github.com/Apriyandi04/WEB-Realisasi_Keuangan). Retain appropriate acknowledgement and obtain any required permission when reusing inherited materials or presenting the work publicly.

## Portfolio positioning

This project demonstrates practical work with React, TypeScript, Supabase Auth, PostgreSQL, Row Level Security, data modeling, responsive interface design, financial calculations, CSV export, JSON validation, and automated testing.

The implementation emphasizes transparent scope and testable foundations. Features that are not yet available—such as institutional RBAC, shared team workspaces, approval flows, a server-side immutable audit trail, automatic conflict merging, and a local-network server—are intentionally identified rather than presented as completed capabilities.

---

<div align="center">

**RealiTrack**  
*Structured monitoring. Clearer realization. Better visibility.*

[Repository](https://github.com/gusti111/realitrack-financial-monitoring) · [Issues](https://github.com/gusti111/realitrack-financial-monitoring/issues) · [Actions](https://github.com/gusti111/realitrack-financial-monitoring/actions)

</div>

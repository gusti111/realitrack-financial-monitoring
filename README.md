# RealiTrack

**Budget & Activity Realization Monitoring**

RealiTrack is a responsive web application prototype for tracking activity budgets, physical progress, monthly financial realization, and periodic summaries. It is designed as a portfolio project with a typed domain model and a modular frontend architecture.

> **Current release: v1.2.1.** RealiTrack is preconfigured to connect to its Supabase Auth + PostgreSQL project by default. A separate demo build remains available for tests. Sample figures are illustrative, not official financial data. This is a portfolio-stage application, not an approved government financial system.

## Technology stack

- **React 19** — component-based user interface.
- **TypeScript 7** — typed domain models and safer application logic.
- **Vite 8** — development server and production bundler.
- **Lucide React** — consistent interface iconography.
- **CSS** — custom design tokens, responsive layout, and light/dark themes.
- **Supabase** — email/password authentication and PostgreSQL workspace persistence with Row Level Security (RLS).
- **Vitest** — tests for core financial calculations and storage validation.

## Features

- Dashboard with budget, realization, remaining balance, and physical progress indicators.
- Activity management with create, edit, and delete actions; program, funding source, fiscal year, unit, and status metadata.
- Dashboard year filter so data from different budget years is not combined in one summary.
- Budget components grouped by spending category.
- Physical realization tracking by planned and actual volume.
- Monthly financial realization input by category.
- Quarter, semester, and annual summaries.
- CSV export for spreadsheet workflows.
- JSON backup and restore with data validation.
- Responsive desktop, tablet, and mobile layouts.
- Light and dark display themes.
- Demo workspace with clearly identified simulated records.
- Account sign-in and account-isolated cloud workspace.
- Automatic cloud save with a visible synchronization state.
- JSON export/import for workspace backup and migration.

## Design system and handoff

- [DESIGN_SYSTEM.md](DESIGN_SYSTEM.md) — visual tokens, responsive rules, component behavior, and accessibility guidance.
- [GITHUB_SETUP.md](GITHUB_SETUP.md) — repository workflow and branch conventions.
- [FREE_BUILD_WORKFLOW.md](FREE_BUILD_WORKFLOW.md) — free local development and GitHub Actions workflow.
- [LINKEDIN_PROJECT_ENTRY.md](LINKEDIN_PROJECT_ENTRY.md) — draft project description and skills for LinkedIn.

## Getting started

Requirements: Node.js 20.19+ or 22.12+ and npm.

The repository is preconfigured for the connected RealiTrack Supabase project. No manual environment-variable setup is needed:

```bash
npm install
npm run dev
```

Open the local URL printed by Vite (usually `http://localhost:5173`). The sign-in screen connects to Supabase automatically. Before registering the first account, configure the local URL under **Authentication → URL Configuration** as described in [SUPABASE_SETUP.md](SUPABASE_SETUP.md).

To override the connected project, copy `.env.example` to `.env.local` and replace the public URL and publishable key. `npm run build:demo` creates a local demo-mode bundle for browser testing.

## Quality checks

```bash
npm run typecheck
npm test
npm run build
npm run build:demo
npm run test:e2e
```

Every push runs the cloud-connected production build and a separate demo-mode Chromium test build.

## Project structure

```text
realitrack/
├── index.html
├── package.json
├── tsconfig.json
├── tsconfig.app.json
├── tsconfig.node.json
├── vite.config.ts
├── supabase/
│   └── schema.sql
├── .env.example
├── .env.demo
├── SUPABASE_SETUP.md
└── src/
    ├── App.tsx
    ├── main.tsx
    ├── styles.css
    ├── vite-env.d.ts
    ├── types.ts
    ├── data/
    │   └── demo.ts
    └── lib/
        ├── supabase.ts
        ├── format.ts
        ├── metrics.ts
        ├── storage.test.ts
        └── storage.ts
```

## Calculation rules

- **Component budget:** planned volume × unit price.
- **Financial realization:** sum of monthly financial entries within a category.
- **Remaining budget:** component budget − financial realization.
- **Financial absorption:** financial realization ÷ total budget × 100.
- **Physical progress:** average of each budget component’s actual-volume percentage. This is a simple dashboard indicator; it is not a weighted, agency-approved performance measure.
- **Quarter and semester reports:** sums of the corresponding monthly records.

Monthly financial records are maintained separately from physical volume. This avoids assuming that physical progress and financial absorption always move at the same rate.

## Data and security boundaries

Cloud mode uses Supabase email/password authentication, an account-scoped PostgreSQL workspace row, and RLS policies that restrict each signed-in user to their own workspace. The browser bundle contains only the Supabase publishable key; never place a service-role key in a `VITE_*` variable.

Still required before any operational/production use:

1. Role-based access for administrators, operators, reviewers, and read-only users.
2. Server-side, action-level audit trail and approval workflow for financial changes.
3. Stronger database-side schema constraints and conflict handling for simultaneous edits.
4. Automated integration tests against an isolated Supabase project, backups, and monitoring.
5. Security review and formal approval of financial formulas and report formats with the intended organization.

Cloud persistence is per account, not a shared team workspace. RLS isolates users; it does not yet define institutional roles.

## Portfolio and attribution note

This release is a substantial rewrite of the supplied HTML/CSS/JavaScript prototype, with a new React/TypeScript frontend, domain model, calculation layer, responsive design, and project documentation. Before publishing it as a public portfolio project, confirm permission to reuse the original project's concept or inherited material, and acknowledge previous contributors where appropriate. Do not present simulated figures as operational or government data.

## Role positioning

This project demonstrates React, TypeScript, Supabase Auth, PostgreSQL, Row Level Security, data modeling, responsive UI, financial calculations, CSV handling, JSON validation, and testable domain logic. The cloud backend is a portfolio-stage implementation; institutional RBAC, approval flow, and action-level audit trail remain out of scope for this release.

## Automated quality checks

Every push to a branch and every pull request targeting `main` runs the RealiTrack Quality Gate. The workflow checks TypeScript, executes the Vitest suite, runs an npm dependency audit for high-severity findings, creates a cloud-connected production build, and then executes Chromium tests against an isolated demo-mode build. Production bundles are retained as GitHub Actions artifacts for seven days.

The cloud-connected application synchronizes authenticated records to Supabase. Export a JSON backup regularly before clearing browser data or changing devices.

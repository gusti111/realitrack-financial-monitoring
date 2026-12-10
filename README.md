# RealiTrack

**Budget & Activity Realization Monitoring**

RealiTrack is a responsive web application concept for tracking public-sector activity budgets, physical progress, monthly financial realization, and periodic summaries. It is designed as a portfolio-grade business application with a clear domain model and a modular frontend architecture.

> **Current release: v1.0.1 local demo prototype.** Sample figures are illustrative, not official financial data. Workspace data is stored in the current browser using `localStorage`. This release is not a production financial system and must not be used to store confidential or personal information.

## Technology stack

- **React 19** — component-based user interface.
- **TypeScript 7** — typed domain models and safer application logic.
- **Vite 8** — development server and production bundler.
- **Lucide React** — consistent interface iconography.
- **CSS** — custom design tokens, responsive layout, and light/dark themes.
- **Vitest** — tests for core financial calculations.

The stack reflects current frontend hiring patterns: recent Indonesian LinkedIn listings explicitly mention React, TypeScript, Vite, responsive interfaces, REST API integration, Git workflows, and testing. See the references in the project notes below.

## Features

- Dashboard with budget, realization, remaining balance, and physical progress indicators.
- Activity management with program, funding source, fiscal year, unit, and status metadata.
- Budget components grouped by seven spending categories.
- Physical realization tracking by planned and actual volume.
- Monthly financial realization input by category.
- Automatic quarter, semester, and annual summaries.
- CSV export for spreadsheet workflows.
- JSON backup and restore for workspace data.
- Responsive desktop, tablet, and mobile layouts.
- Light and dark display themes.
- Demo workspace with clearly identified simulated records.

## Design system and handoff

See [DESIGN_SYSTEM.md](DESIGN_SYSTEM.md) for visual tokens, responsive rules, component behavior, and accessibility guidance. See [GITHUB_SETUP.md](GITHUB_SETUP.md) for the repository setup and [REPLIT_BUILD_BRIEF.md](REPLIT_BUILD_BRIEF.md) for a future hosted-workspace handoff.

## Getting started

Requirements: Node.js 20.19+ or 22.12+ and npm. Use a supported Node release for Vite 8.

```bash
npm install
npm run dev
```

Open the local URL printed by Vite (usually `http://localhost:5173`).

## Quality checks

```bash
npm run typecheck
npm test
npm run build
npm run preview
```

## Project structure

```text
realitrack/
├── index.html
├── package.json
├── tsconfig.json
├── tsconfig.app.json
├── tsconfig.node.json
├── vite.config.ts
└── src/
    ├── App.tsx
    ├── main.tsx
    ├── styles.css
    ├── types.ts
    ├── data/
    │   └── demo.ts
    └── lib/
        ├── format.ts
        ├── metrics.ts
        ├── metrics.test.ts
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

The monthly financial record is maintained separately from physical volume. This avoids assuming that physical progress and financial absorption always move at the same rate.

## Data and security boundaries

This version is intentionally local-first. `localStorage` is useful for a demonstrable prototype, but it is not a secure database and does not synchronize across devices. Client-side state must never be treated as an authorization boundary.

Before production use, implement:

1. A backend API and managed relational database (PostgreSQL is a suitable option).
2. Server-side authentication, authorization, and role-based access control.
3. Password hashing, secure session management, CSRF protections, input validation, and rate limiting.
4. Server-side audit logs and data validation for every financial mutation.
5. Database migrations, automated integration tests, backups, and deployment monitoring.
6. Formal approval of financial formulas and report formats with the intended organization.

## Portfolio and attribution note

This release is a substantial rewrite of the supplied HTML/CSS/JavaScript prototype, with a new React/TypeScript frontend, domain model, calculation layer, responsive design, and project documentation. Before publishing it as a public portfolio project, get the original contributor’s permission to reuse the concept or inherited material, and acknowledge their contribution where appropriate. Do not present the simulated figures as operational or government data.

## Role positioning

This project demonstrates practical experience with React, TypeScript, data modeling, reusable UI components, responsive design, client-side persistence, financial calculations, CSV handling, JSON validation, and testable domain logic. It does not yet demonstrate production backend, database, or authentication implementation.

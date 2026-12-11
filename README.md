# RealiTrack

**Budget & Activity Realization Monitoring**

RealiTrack is a responsive web application prototype for tracking activity budgets, physical progress, monthly financial realization, and periodic summaries. It is designed as a portfolio project with a typed domain model and a modular frontend architecture.

> **Current release: v1.1.0 local demo prototype.** All sample figures are illustrative, not official financial data. Workspace data is stored in the current browser using `localStorage`. This is not a production financial system and must not be used to store confidential or personal information.

## Technology stack

- **React 19** — component-based user interface.
- **TypeScript 7** — typed domain models and safer application logic.
- **Vite 8** — development server and production bundler.
- **Lucide React** — consistent interface iconography.
- **CSS** — custom design tokens, responsive layout, and light/dark themes.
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

## Design system and handoff

- [DESIGN_SYSTEM.md](DESIGN_SYSTEM.md) — visual tokens, responsive rules, component behavior, and accessibility guidance.
- [GITHUB_SETUP.md](GITHUB_SETUP.md) — repository workflow and branch conventions.
- [FREE_BUILD_WORKFLOW.md](FREE_BUILD_WORKFLOW.md) — free local development and GitHub Actions workflow.
- [LINKEDIN_PROJECT_ENTRY.md](LINKEDIN_PROJECT_ENTRY.md) — draft project description and skills for LinkedIn.

## Getting started

Requirements: Node.js 20.19+ or 22.12+ and npm.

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

The current GitHub Actions verification workflow has successfully completed dependency installation, typechecking, tests, and the Vite production build.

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
    ├── vite-env.d.ts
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

Monthly financial records are maintained separately from physical volume. This avoids assuming that physical progress and financial absorption always move at the same rate.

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

This release is a substantial rewrite of the supplied HTML/CSS/JavaScript prototype, with a new React/TypeScript frontend, domain model, calculation layer, responsive design, and project documentation. Before publishing it as a public portfolio project, confirm permission to reuse the original project's concept or inherited material, and acknowledge previous contributors where appropriate. Do not present simulated figures as operational or government data.

## Role positioning

This project demonstrates experience with React, TypeScript, data modeling, reusable UI components, responsive design, client-side persistence, financial calculations, CSV handling, JSON validation, and testable domain logic. It does not yet demonstrate a production backend, database, or authentication implementation.


## Automated quality checks

Every push to a branch and every pull request targeting `main` runs the RealiTrack Quality Gate. The workflow checks TypeScript, executes the Vitest suite, runs an npm dependency audit for high-severity findings, and produces a Vite production build. A successful build is retained as a GitHub Actions artifact for seven days so it can be inspected without publishing the site.

The current application remains a local-first demo. A successful CI run verifies the source build and covered unit tests; it does not replace manual browser testing or prove that the prototype is ready for real financial operations. Activity records, component budgets, monthly entries, and display preferences are stored in the current browser. Export a JSON backup regularly before clearing browser data or changing devices.

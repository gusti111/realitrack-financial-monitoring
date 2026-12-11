# RealiTrack — Current Build and Release Workflow

RealiTrack is now a React + TypeScript application with Supabase cloud persistence, GitHub Actions quality checks, and GitHub Pages deployment.

## Run locally

Requirements: Node.js 20.19+ or 22.12+, npm, and Git.

```bash
git clone https://github.com/gusti111/realitrack-financial-monitoring.git
cd realitrack-financial-monitoring
npm install
npm run dev
```

The default local URL is usually `http://localhost:5173`.

## Verify changes

```bash
npm run typecheck
npm test
npm run build
npm run build:demo
npx playwright install chromium
npm run test:e2e
```

GitHub Actions runs dependency audit, typecheck, unit tests, cloud and demo production builds, and Chromium browser tests. A successful push to `main` deploys the exact tested cloud artifact to GitHub Pages.

## Hosting and account setup

- Production app: `https://gusti111.github.io/realitrack-financial-monitoring/`
- GitHub Pages must use **Settings → Pages → Build and deployment → Source → GitHub Actions**. The generated branch/Jekyll workflow was still running during the last audit; switch the source so it cannot compete with the verified Vite artifact.
- Supabase Auth redirect sync requires the GitHub secret `SUPABASE_ACCESS_TOKEN` with **Auth Config — Read-write** and **Project Settings — Read-write**. The latest verified run returned HTTP 403 for `auth_config_write`; email verification and recovery must be tested after the secret is corrected.

Never put a Supabase secret/service-role key or GitHub token in frontend code, repository files, or chat. Only the Supabase publishable key belongs in the browser bundle.

## Project status

The product is a portfolio-stage prototype. Use simulated or non-confidential data only. It is not yet suitable for confidential financial records or institutional production workflows. Before operational use, complete real-account authentication and RLS tests, institutional formula review, server-side validation review, backup/recovery planning, and a security/operational acceptance review.

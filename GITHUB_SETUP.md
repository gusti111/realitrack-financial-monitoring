# GitHub Setup

## Repository

- Owner: `gusti111`
- Repository: `realitrack-financial-monitoring`
- Product name: **RealiTrack — Budget & Activity Realization Monitoring**
- Default branch: `main`
- Visibility: **Public** (verified from GitHub repository metadata).

Because the repository is public, keep all real financial records, account credentials, API secrets, and personal data out of commits and demo fixtures. The Supabase publishable key is public frontend configuration; never add a Supabase secret/service-role key or GitHub token to the repository.

Repository URL: https://github.com/gusti111/realitrack-financial-monitoring

## Development workflow

1. Clone the repository.
2. Create a focused feature branch for changes.
3. Install dependencies and run the local application.
4. Run typecheck, unit tests, and browser tests before merging.
5. Merge reviewed work into `main`.

Commands:

```bash
git clone https://github.com/gusti111/realitrack-financial-monitoring.git
cd realitrack-financial-monitoring
npm install
npm run dev
```

Quality checks:

```bash
npm run typecheck
npm test
npm run build
npm run build:demo
npm run test:e2e
```

## Branch convention

- `main`: reviewed release branch. A successful quality workflow deploys the verified production artifact.
- `feature/<short-name>`: focused feature or fix branches.

## GitHub Pages

The production URL is:

`https://gusti111.github.io/realitrack-financial-monitoring/`

Set **Settings → Pages → Build and deployment → Source** to **GitHub Actions**. The last audit still observed the generated branch/Jekyll Pages workflow running alongside the custom artifact deployment; switch the source to GitHub Actions so it cannot race or overwrite the tested Vite bundle.

## Supabase Auth secret

The repository Actions secret `SUPABASE_ACCESS_TOKEN` must have **Auth Config — Read-write** and **Project Settings — Read-write**. The most recent successful application deploy did not imply Auth settings were synchronized; the latest Auth workflow result still failed with `403 auth_config_write`. Replace the secret with a correctly scoped token, then rerun the Auth configuration workflow.

Never paste any token into source code, issues, or chat.

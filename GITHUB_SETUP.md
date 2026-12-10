# GitHub Setup

## Repository

- Owner: `gusti111`
- Repository: `realitrack-financial-monitoring`
- Product name: **RealiTrack — Budget & Activity Realization Monitoring**
- Default branch: `main`
- Visibility: **Keep private during development.** Only change to public after the owner confirms the release is complete and reuse/attribution permissions are clear.

Repository URL: https://github.com/gusti111/realitrack-financial-monitoring

## Development workflow

1. Clone the repository.
2. Create a focused feature branch for changes.
3. Install dependencies and run the local application.
4. Run typecheck, tests, and production build before merging.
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
```

## Branch convention

- `main`: reviewed, stable portfolio version.
- `develop`: integration branch if a team workflow is needed.
- `feature/<short-name>`: focused feature or fix branches.

## Free verification

The repository includes GitHub Actions workflows that run typecheck, unit tests, and the Vite production build when relevant files change. GitHub Free personal accounts include limited monthly Actions usage for private repositories; review the account's billing page before increasing workflow frequency.

## Release checklist

- Build and test workflows pass.
- Demo values are clearly marked as simulated.
- No secrets, private financial records, personal data, or environment credentials are committed.
- Original project contributor permissions and attribution are documented.
- The owner intentionally decides when to change repository visibility.

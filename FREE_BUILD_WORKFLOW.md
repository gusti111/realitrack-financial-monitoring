# RealiTrack — Free Build Workflow

This repository uses a no-paid-builder workflow.

## Publish the application source

1. Download and extract the supplied RealiTrack source ZIP.
2. Run `PUBLISH_TO_GITHUB.bat` from the extracted archive root on Windows.
3. The helper clones this repository, copies the application files into the repository root, commits, and pushes to `main`.
4. GitHub Actions then runs typecheck, unit tests, and the production build.

Requirements: Git for Windows and a signed-in Git Credential Manager session. Never paste a GitHub token or password into chat.

## Run locally

```bash
npm install
npm run dev
```

## Free CI

GitHub Free personal accounts include a monthly Actions allowance for private repositories. Usage beyond the included amount can be billed; review the account's billing and Actions usage before enabling high-frequency workflows.

## Optional preview hosting

Vercel Hobby is listed at $0/month and is intended for personal, non-commercial use. It can be suitable for a portfolio demo, subject to its current usage limits and terms. Do not use a Hobby deployment as an operational government or commercial financial system.

## Current status

The CI workflow and this guide are committed. The application source still needs to be pushed from the supplied archive using the helper script. The project remains a local-first prototype with simulated data and no production backend or authentication.

# Supabase setup for RealiTrack

RealiTrack is connected to its Supabase project. The frontend defaults point to the project's URL and public publishable key, so a local environment file is not required.

## 1. Database status

The project already has the `public.workspaces` table, three Row Level Security (RLS) policies, and explicit grants. The SQL in `supabase/schema.sql` is kept in sync with the deployed table.

Each signed-in user can read, create, and update only the workspace row whose `user_id` matches their authenticated account. Anonymous access is denied.

## 2. Apply email authentication redirect URLs through GitHub

The Auth URL settings are stored as code in `supabase/config.toml`:

- **Site URL:** `http://localhost:5173`
- **Allowed redirect URL:** `http://localhost:5173/**`

To apply these settings to the connected Supabase project:

1. Create a Supabase personal access token from the Supabase account settings.
2. In this GitHub repository, open **Settings → Secrets and variables → Actions**.
3. Add a repository secret named `SUPABASE_ACCESS_TOKEN` and paste the token as its value. Do not put the token in a tracked file, workflow YAML, or chat.
4. Open **Actions → Sync Supabase Auth URL Configuration → Run workflow** and run it from the `main` branch.
5. Confirm that the workflow completes successfully. It validates the config, displays the remote config diff in the run log, and applies the Auth URL settings.

The workflow is deliberately manual and restricted to `main`. It changes only the Auth settings declared in `supabase/config.toml`; it does not apply database migrations or change workspace data. If the repository secret is missing, the workflow stops with a clear error before making any remote change.

When a permanent public application URL is selected, add that exact origin and its required redirect path to `additional_redirect_urls` in `supabase/config.toml`, review the diff, and run the workflow again. Do not add a guessed deployment URL.

## 3. Run RealiTrack

```bash
npm install
npm run dev
```

Open the local URL printed by Vite (usually `http://localhost:5173`). RealiTrack should open the sign-in screen and connect to Supabase automatically.

Create an account using an email you can access. If email confirmation is enabled, open the verification email and follow its link. Then return to RealiTrack and sign in. The first sign-in creates an empty personal workspace; it does not copy the simulated demo data into the cloud.

To migrate local records, export the existing workspace as JSON before switching modes, then import it after signing in from **Pengaturan → Impor cadangan**.

## 4. Optional: use another Supabase project

Copy `.env.example` to `.env.local` in the repository root and replace the URL and publishable key. Restart the development server after changing environment values.

Never put a `service_role` or secret key in any `VITE_*` environment variable. Browser code is public. Only a publishable key belongs in the frontend.

## 5. Test and demo mode

```bash
npm run typecheck
npm test
npm run build
npm run build:demo
npx playwright install chromium
npm run test:e2e
```

The regular `npm run build` creates a cloud-connected bundle. The `build:demo` command uses the tracked `.env.demo` file and is intended for isolated browser smoke tests without creating real accounts.

## 6. Current scope and limitations

- Cloud records are isolated per user, not shared as one organization workspace.
- There are no administrator/operator/reviewer roles, invitations, or approval workflows yet.
- The application saves a validated workspace snapshot after a short debounce. Concurrent edits from multiple tabs/devices are last-write-wins; avoid editing the same account simultaneously from multiple devices.
- The current release does not include an action-level financial audit trail or formal organization-grade controls.
- Free Supabase projects may pause after a period of low activity. Check current Supabase quotas and policies before relying on the service.
- Continue exporting JSON backups. Do not use this prototype for confidential production financial data.

# Supabase setup for RealiTrack

RealiTrack is already connected to the Supabase project used for this application. Its frontend defaults point to the project's URL and public publishable key, so a local environment file is not required.

## 1. Database status

The project already has the `public.workspaces` table, three Row Level Security (RLS) policies, and explicit grants. The SQL in `supabase/schema.sql` is kept in sync with the deployed table.

Each signed-in user can read, create, and update only the workspace row whose `user_id` matches their authenticated account. Anonymous access is denied.

## 2. Configure email authentication redirect URLs once

Email/password authentication is enabled by default on hosted Supabase projects. Email confirmation is enabled by default on hosted projects, so a new user normally needs to verify their email before signing in.

Open **Supabase Dashboard → Authentication → URL Configuration** and set:

- **Site URL:** `http://localhost:5173`
- **Redirect URLs:** add `http://localhost:5173/**`

When the application is deployed, add its exact public origin and redirect path to the allowed redirect URLs as well.

This dashboard setting is required because Supabase must know where to return the user after email verification. It cannot be configured by the frontend application.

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

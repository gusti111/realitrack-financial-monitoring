# Supabase setup for RealiTrack

This connects the application to Supabase Auth and a PostgreSQL table. The frontend uses a publishable key only; database access is restricted by Row Level Security (RLS).

## 1. Create a Supabase project

Create a project from the Supabase dashboard. The Free plan is sufficient for a portfolio/demo workload, subject to its current usage limits and inactivity pause policy.

## 2. Create the database table and RLS policies

Open **SQL Editor** in the Supabase dashboard and run the full contents of `supabase/schema.sql`.

The script creates `public.workspaces`, enables RLS, and grants each authenticated user access only to the row whose `user_id` matches their authenticated UID.

## 3. Configure email authentication

In **Authentication → Providers**, enable Email. Choose whether email confirmation is required. With confirmation enabled, a new user must verify the email before signing in.

In **Authentication → URL Configuration**, set the Site URL to the application origin and add the local development URL (usually `http://localhost:5173`) to the allowed redirect URLs.

## 4. Configure the frontend environment

From the Supabase project Connect panel, copy the Project URL and publishable key. Create `.env.local` in the repository root (do not commit this file):

```env
VITE_SUPABASE_URL=https://YOUR_PROJECT_REF.supabase.co
VITE_SUPABASE_PUBLISHABLE_KEY=YOUR_SUPABASE_PUBLISHABLE_KEY
```

A legacy anon key can also be supplied as `VITE_SUPABASE_ANON_KEY`, but prefer the publishable key where available.

Never put a `service_role` or secret key in any `VITE_*` environment variable. Browser code is public. RLS is the authorization boundary.

## 5. Start and verify

```bash
npm install
npm run dev
npm run typecheck
npm test
npm run build
```

When both Supabase variables are present, RealiTrack opens the sign-in screen. Create an account or sign in. The first sign-in creates an empty personal workspace; it does not copy demo data into the cloud. Import a previously exported RealiTrack JSON backup from **Pengaturan → Impor cadangan** if you need to migrate local records.

Without both variables, the application continues to run in local demo mode.

## 6. Current scope and limitations

- Cloud records are isolated per user, not shared as one organization workspace.
- There are no administrator/operator/reviewer roles, invitations, or approval workflows yet.
- The application saves a validated workspace snapshot after a short debounce. Concurrent edits from multiple tabs/devices are last-write-wins; avoid editing the same account simultaneously from multiple devices.
- The current release does not include an action-level financial audit trail or formal organization-grade controls.
- Free Supabase projects may pause after a period of low activity. Check current Supabase quotas and policies before relying on the service.
- Continue exporting JSON backups. Do not use this prototype for confidential production financial data.

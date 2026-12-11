# Supabase setup

This guide documents the Supabase configuration used by RealiTrack v1.2.1.

## 1. Connected project

The frontend is preconfigured with the project's public Supabase URL and publishable key. A local `.env.local` file is optional when using the default project.

The browser application uses:

- **Supabase Auth** for email/password registration and sign-in.
- Account recovery through email reset links, including the password update screen.
- Resending an email confirmation when signup requires verification.
- **PostgreSQL** for cloud workspace persistence.
- **Row Level Security (RLS)** to restrict each account to its own workspace.

The frontend must contain only a publishable key. Never expose a Supabase secret key or `service_role` key in client code or any `VITE_*` environment variable.

## 2. Database and access control

The hosted project already contains `public.workspaces` with the following structure:

| Column | Type | Description |
| --- | --- | --- |
| `user_id` | `uuid` | Primary key referencing `auth.users.id`. |
| `data` | `jsonb` | Workspace object containing the user's activities. |
| `updated_at` | `timestamptz` | Last workspace update timestamp. |
| `revision` | `integer` | Server-managed workspace version used to detect stale concurrent updates. |

A private trigger sets `revision` to 1 on insert and increments it on every update. It also sets `updated_at` using the database clock. Authenticated clients are granted only `INSERT(user_id, data)`, `UPDATE(data)`, and `SELECT`; they cannot supply or modify revision/timestamp values.

RLS is enabled with three ownership policies:

- **SELECT** — a user can read only the row where `user_id = auth.uid()`.
- **INSERT** — a user can create only a workspace owned by their authenticated user ID.
- **UPDATE** — a user can update only their own row, and the ownership value must remain unchanged.

Database-level JSON checks protect the outer workspace object, activity array, maximum activity count, and payload size. The application performs stricter nested field validation before save. Direct manual Data API writes should still be avoided; institutional use needs a fully reviewed server-side data validation policy.

Anonymous table access is not granted. The current data model stores one personal workspace per signed-in account; it does not provide a shared team or institutional workspace.

The canonical fresh-project schema is maintained in [`supabase/schema.sql`](supabase/schema.sql). Ordered migrations are stored under [`supabase/migrations/`](supabase/migrations/). The repository includes the full sequence from initial table creation through server-managed concurrency revisions.

## 3. Auth Site URL and redirect allow-list

The checked-in configuration in `supabase/config.toml` declares the production GitHub Pages URL and local development redirects:

| Setting | Production value | Local development |
| --- | --- | --- |
| Site URL | `https://gusti111.github.io/realitrack-financial-monitoring/` | `http://localhost:5173` |
| Allowed redirect URL | `https://gusti111.github.io/realitrack-financial-monitoring/**` | `http://localhost:5173/**` and `http://127.0.0.1:5173/**` |

The production bundle is served under the repository path. Email verification, resend-verification, and password-recovery redirects use Vite's base URL so they return to the application instead of the domain root.

The GitHub Actions workflow named **Sync Supabase Auth URL Configuration** applies only the `site_url` and `uri_allow_list` fields through the Supabase Auth configuration endpoint, then reads the settings back to verify the update. It does not apply database migrations or modify workspace records.

### Required GitHub secret

The workflow reads a repository Actions secret named:

`SUPABASE_ACCESS_TOKEN`

Create a scoped Supabase personal access token for this project with these permissions:

| Permission | Access |
| --- | --- |
| **Auth Config** | **Read-write** |
| **Project Settings** | **Read-write** |

Then add or replace the secret in GitHub:

1. Open the repository's **Settings → Secrets and variables → Actions**.
2. Create or update `SUPABASE_ACCESS_TOKEN`.
3. Paste the new token as the secret value and save it.
4. Open **Actions → Sync Supabase Auth URL Configuration** and run it from `main`, or push a change to `supabase/config.toml` / the workflow file on `main`.
5. Confirm that the run completes successfully and the verification step passes.

The workflow is restricted to `main`. The access token is supplied through GitHub Secrets and is not stored in the repository. Never paste the token into source code, a committed file, an issue, or a chat.

**Troubleshooting:** If the workflow reports `403` with `Missing required permission(s): auth_config_write`, the token does not have the required Auth Config write permission. Create a scoped token with both permissions listed above, replace the GitHub secret, and rerun the workflow. A successful workflow run is the confirmation that the hosted URL settings match the repository configuration. As of the latest audit, the workflow returned HTTP 403 with `Missing required permission(s): auth_config_write`; until the secret is replaced with the correct scoped permission, production email verification and recovery redirects remain unverified.

The current production URL is the GitHub Pages project URL listed above. Update `supabase/config.toml` and the hosted Auth settings together if the deployment URL changes.

## 4. Run RealiTrack locally

Requirements: Node.js 20.19+ or 22.12+ and npm.

```bash
npm install
npm run dev
```

Open the local address printed by Vite, usually `http://localhost:5173`.

The application opens the RealiTrack account screen. Create an account with an email address you can access. Hosted Supabase projects normally require email confirmation by default:

1. Submit the registration form.
2. Open the confirmation email and follow its link.
3. When signup remains unverified, use **Kirim ulang email verifikasi** on the account screen when needed.
4. Return to RealiTrack and sign in with the registered account.

For an existing account, use **Lupa kata sandi?** on the sign-in screen. Follow the emailed recovery link, enter the new password, and return to the workspace. Email delivery and redirect behavior still depend on hosted Supabase Auth configuration and the email provider.

The first cloud sign-in creates an empty personal workspace. Simulated demo records are not copied into the cloud automatically.

To move existing local records into the cloud, export the workspace as JSON before changing modes, sign in, and use **Pengaturan → Impor cadangan**. Workspace JSON is limited to 5 MB. In cloud mode, the interface waits for the Supabase write to succeed before confirming the import; a failed write leaves the currently displayed workspace unchanged.

## 5. Optional project override

To connect a different Supabase project, copy `.env.example` to `.env.local` and replace the values:

```env
VITE_SUPABASE_URL=https://your-project-ref.supabase.co
VITE_SUPABASE_PUBLISHABLE_KEY=sb_publishable_your_public_key
```

Restart the Vite development server after editing environment values.

Only a publishable key belongs in browser configuration. Never use a secret or `service_role` key in a `VITE_*` variable.

## 6. GitHub Pages deployment

The repository deploys through the `deploy` job in `.github/workflows/ci.yml`:

1. The `quality` job runs dependency audit, TypeScript checks, unit tests, cloud and demo builds, and Chromium browser tests.
2. The production cloud build is uploaded as `realitrack-cloud-dist`.
3. Only a successful push to `main` downloads that artifact and deploys it to the `github-pages` environment.

For first-time setup, open **Repository Settings → Pages → Build and deployment** and choose **GitHub Actions** as the source. The Pages deployment job requires `pages: write` and `id-token: write` permissions, which are scoped to that job.

## 7. Build and test

Run the application checks:

```bash
npm run typecheck
npm test
npm run build
```

Build the isolated local demo and run the Chromium browser tests:

```bash
npm run build:demo
npx playwright install chromium
npm run test:e2e
```

- `npm run build` creates the cloud-connected production bundle.
- `npm run build:demo` creates a demo-mode bundle for isolated browser tests.
- The demo build uses simulated data and should not be used to validate cloud authentication or persistence.

## 8. Current scope and operational limitations

- Cloud workspace data is isolated per account; shared team access is not implemented.
- Institutional roles, invitations, approval workflows, and action-level audit trails are not implemented.
- Workspace updates are saved as a validated snapshot after a short debounce.
- Cloud saves use an optimistic revision check. When another tab or device saves a newer revision first, the stale update is rejected instead of silently replacing it. RealiTrack does not automatically merge the two copies: export the local workspace as JSON before loading the latest cloud data, then reconcile any remaining changes manually.
- The project has not completed a formal security, operational, or institutional acceptance review.
- Annual reports can be printed or saved as PDF through the browser print dialog; the PDF layout is generated client-side.
- Hosted email recovery, signup verification, and cross-account isolation still require a real-user end-to-end test. Automated browser tests use demo mode and cannot verify hosted email delivery.
- Continue exporting JSON backups. Do not use this portfolio-stage application for confidential production financial records.
- Review current Supabase plan limits and service policies before relying on hosted availability.

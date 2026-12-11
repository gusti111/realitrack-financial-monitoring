/**
 * Resolve a Supabase email-action redirect against Vite's configured app base.
 * This keeps verification and recovery links inside GitHub Pages project paths.
 */
export function buildAuthRedirectUrl(origin: string, baseUrl: string): string {
  return new URL(baseUrl || '/', origin).toString();
}

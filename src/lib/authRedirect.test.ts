import { describe, expect, it } from 'vitest';
import { buildAuthRedirectUrl } from './authRedirect';

describe('authentication redirect URL', () => {
  it('keeps email actions inside the GitHub Pages project path', () => {
    expect(buildAuthRedirectUrl(
      'https://gusti111.github.io',
      '/realitrack-financial-monitoring/',
    )).toBe('https://gusti111.github.io/realitrack-financial-monitoring/');
  });

  it('keeps local development redirects at the local app root', () => {
    expect(buildAuthRedirectUrl('http://localhost:5173', '/'))
      .toBe('http://localhost:5173/');
  });

  it('normalizes base paths without a trailing slash', () => {
    expect(buildAuthRedirectUrl(
      'https://gusti111.github.io',
      '/realitrack-financial-monitoring',
    )).toBe('https://gusti111.github.io/realitrack-financial-monitoring');
  });
});

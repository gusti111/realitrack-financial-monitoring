import { isWorkspaceData } from './storage';
import type { WorkspaceData } from '../types';

export interface CachedCloudWorkspace {
  userId: string;
  revision: number | null;
  savedAt: string;
  data: WorkspaceData;
}

const cacheKey = (userId: string) => `realitrack.cloud-cache.v1.${userId}`;

export function readCloudCache(userId: string): CachedCloudWorkspace | null {
  try {
    const raw = localStorage.getItem(cacheKey(userId));
    if (!raw) return null;
    const parsed: unknown = JSON.parse(raw);
    if (typeof parsed !== 'object' || parsed === null || Array.isArray(parsed)) return null;
    const value = parsed as Partial<CachedCloudWorkspace>;
    if (value.userId !== userId || !isWorkspaceData(value.data)) return null;
    if (value.revision !== null && (!Number.isSafeInteger(value.revision) || Number(value.revision) < 1)) return null;
    if (typeof value.savedAt !== 'string' || Number.isNaN(Date.parse(value.savedAt))) return null;
    return value as CachedCloudWorkspace;
  } catch {
    return null;
  }
}

export function writeCloudCache(
  userId: string,
  data: WorkspaceData,
  revision: number | null,
): boolean {
  if (!isWorkspaceData(data)) return false;
  try {
    const value: CachedCloudWorkspace = {
      userId,
      revision,
      savedAt: new Date().toISOString(),
      data,
    };
    localStorage.setItem(cacheKey(userId), JSON.stringify(value));
    return true;
  } catch (error) {
    console.error('RealiTrack could not save the account-scoped offline cache.', error);
    return false;
  }
}

export function clearCloudCache(userId: string): void {
  try {
    localStorage.removeItem(cacheKey(userId));
  } catch (error) {
    console.error('RealiTrack could not clear the account-scoped offline cache.', error);
  }
}

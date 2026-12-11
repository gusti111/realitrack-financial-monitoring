import { beforeEach, describe, expect, it, vi } from 'vitest';
import { freshDemoWorkspace } from '../data/demo';

const { mockFrom } = vi.hoisted(() => ({
  mockFrom: vi.fn(),
}));

vi.mock('@supabase/supabase-js', () => ({
  createClient: vi.fn(() => ({ from: mockFrom })),
}));

import { cloudEnabled, loadCloudWorkspace, saveCloudWorkspace } from './supabase';

describe('version-checked cloud workspace persistence', () => {
  it('enables cloud access only in the isolated test configuration', () => {
    expect(cloudEnabled).toBe(true);
  });

  beforeEach(() => {
    mockFrom.mockReset();
  });

  it('loads a complete workspace together with its current revision', async () => {
    const workspace = freshDemoWorkspace();
    const query = {
      eq: vi.fn().mockReturnThis(),
      maybeSingle: vi.fn().mockResolvedValue({
        data: { data: workspace, revision: 12 },
        error: null,
      }),
    };
    const select = vi.fn().mockReturnValue(query);
    mockFrom.mockReturnValue({ select });

    const snapshot = await loadCloudWorkspace('user-1');

    expect(select).toHaveBeenCalledWith('data, revision');
    expect(query.eq).toHaveBeenCalledWith('user_id', 'user-1');
    expect(snapshot).toEqual({ data: workspace, revision: 12 });
  });

  it('starts a new cloud workspace at revision null when no row exists', async () => {
    const query = {
      eq: vi.fn().mockReturnThis(),
      maybeSingle: vi.fn().mockResolvedValue({ data: null, error: null }),
    };
    mockFrom.mockReturnValue({ select: vi.fn().mockReturnValue(query) });

    const snapshot = await loadCloudWorkspace('user-1');

    expect(snapshot).toEqual({ data: { activities: [] }, revision: null });
  });

  it('creates a workspace with revision 1 when no cloud row exists', async () => {
    const query = {
      select: vi.fn().mockReturnThis(),
      single: vi.fn().mockResolvedValue({ data: { revision: 1 }, error: null }),
    };
    const insert = vi.fn().mockReturnValue(query);
    mockFrom.mockReturnValue({ insert });

    const workspace = freshDemoWorkspace();
    const revision = await saveCloudWorkspace('user-1', workspace, null);

    expect(revision).toBe(1);
    expect(mockFrom).toHaveBeenCalledWith('workspaces');
    expect(insert).toHaveBeenCalledWith({
      user_id: 'user-1',
      data: workspace,
    });
  });

  it('updates only the expected revision and increments it once', async () => {
    const query = {
      eq: vi.fn().mockReturnThis(),
      select: vi.fn().mockReturnThis(),
      maybeSingle: vi.fn().mockResolvedValue({ data: { revision: 8 }, error: null }),
    };
    const update = vi.fn().mockReturnValue(query);
    mockFrom.mockReturnValue({ update });

    const workspace = freshDemoWorkspace();
    const revision = await saveCloudWorkspace('user-1', workspace, 7);

    expect(revision).toBe(8);
    expect(update).toHaveBeenCalledWith({ data: workspace });
    expect(query.eq).toHaveBeenNthCalledWith(1, 'user_id', 'user-1');
    expect(query.eq).toHaveBeenNthCalledWith(2, 'revision', 7);
  });

  it('reports a conflict when the expected revision no longer matches', async () => {
    const query = {
      eq: vi.fn().mockReturnThis(),
      select: vi.fn().mockReturnThis(),
      maybeSingle: vi.fn().mockResolvedValue({ data: null, error: null }),
    };
    const update = vi.fn().mockReturnValue(query);
    mockFrom.mockReturnValue({ update });

    await expect(saveCloudWorkspace('user-1', freshDemoWorkspace(), 4))
      .rejects.toThrow('Konflik sinkronisasi');
  });

  it('reports a conflict when another tab creates the first row first', async () => {
    const query = {
      select: vi.fn().mockReturnThis(),
      single: vi.fn().mockResolvedValue({
        data: null,
        error: { code: '23505', message: 'duplicate key value' },
      }),
    };
    mockFrom.mockReturnValue({ insert: vi.fn().mockReturnValue(query) });

    await expect(saveCloudWorkspace('user-1', freshDemoWorkspace(), null))
      .rejects.toThrow('Konflik sinkronisasi');
  });

  it('rejects an invalid workspace before making a database request', async () => {
    const workspace = freshDemoWorkspace();
    workspace.activities[0]!.items[0]!.plannedVolume = -1;

    await expect(saveCloudWorkspace('user-1', workspace, null))
      .rejects.toThrow('tidak lolos validasi');
    expect(mockFrom).not.toHaveBeenCalled();
  });
});

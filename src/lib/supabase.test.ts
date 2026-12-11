import { beforeEach, describe, expect, it, vi } from 'vitest';
import { freshDemoWorkspace } from '../data/demo';

const { mockFrom } = vi.hoisted(() => ({
  mockFrom: vi.fn(),
}));

vi.mock('@supabase/supabase-js', () => ({
  createClient: vi.fn(() => ({ from: mockFrom })),
}));

import { saveCloudWorkspace } from './supabase';

describe('version-checked cloud workspace persistence', () => {
  beforeEach(() => {
    mockFrom.mockReset();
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
    expect(insert).toHaveBeenCalledWith(expect.objectContaining({
      user_id: 'user-1',
      data: workspace,
      revision: 1,
    }));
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
    expect(update).toHaveBeenCalledWith(expect.objectContaining({
      user_id: undefined,
      data: workspace,
      revision: 8,
    }));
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

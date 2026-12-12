import { describe, expect, it, vi } from 'vitest';
import { freshDemoWorkspace } from '../data/demo';
import { CATEGORY_OPTIONS } from '../types';
import { clearWorkspaceRecovery, createInitialWorkspace, isLocalDemoStorage, isWorkspaceData, loadWorkspace, readWorkspaceRecovery } from './storage';

describe('workspace initialization', () => {
  it('starts with an empty workspace in production and demo data only in demo mode', () => {
    expect(createInitialWorkspace(false)).toEqual({ activities: [] });
    expect(createInitialWorkspace(true)).toEqual(freshDemoWorkspace());
  });
});

describe('workspace storage mode', () => {
  it('allows demo reset only for local demo storage', () => {
    expect(isLocalDemoStorage('Penyimpanan lokal')).toBe(true);
    expect(isLocalDemoStorage('Supabase Cloud')).toBe(false);
  });
});

describe('workspace import validation', () => {
  it('accepts a complete workspace fixture', () => {
    expect(isWorkspaceData(freshDemoWorkspace())).toBe(true);
  });

  it('rejects an incomplete monthly realization array', () => {
    const workspace = freshDemoWorkspace();
    const firstActivity = workspace.activities[0];
    if (!firstActivity) throw new Error('Demo activity fixture is missing.');
    firstActivity.monthlyRealization.atk = [100, 200];

    expect(isWorkspaceData(workspace)).toBe(false);
  });

  it('preserves valid legacy fractional amounts and fractional physical volumes', () => {
    const legacyAmounts = freshDemoWorkspace();
    legacyAmounts.activities[0]!.items[0]!.unitPrice = 125000.5;
    legacyAmounts.activities[0]!.monthlyRealization.atk![0] = 125000.5;
    legacyAmounts.activities[0]!.items[0]!.plannedVolume = 1.5;

    expect(isWorkspaceData(legacyAmounts)).toBe(true);
  });

  it('rejects negative and non-finite financial values', () => {
    const negativeWorkspace = freshDemoWorkspace();
    const firstItem = negativeWorkspace.activities[0]?.items[0];
    if (!firstItem) throw new Error('Demo budget item fixture is missing.');
    firstItem.unitPrice = -1;
    expect(isWorkspaceData(negativeWorkspace)).toBe(false);

    const nonFiniteWorkspace = freshDemoWorkspace();
    const nonFiniteItem = nonFiniteWorkspace.activities[0]?.items[0];
    if (!nonFiniteItem) throw new Error('Demo budget item fixture is missing.');
    nonFiniteItem.unitPrice = Number.POSITIVE_INFINITY;
    expect(isWorkspaceData(nonFiniteWorkspace)).toBe(false);
  });

  it('rejects duplicate activity IDs and duplicate activity codes', () => {
    const duplicateId = freshDemoWorkspace();
    const secondById = duplicateId.activities[1];
    if (!secondById) throw new Error('Second demo activity fixture is missing.');
    secondById.id = duplicateId.activities[0]!.id;
    expect(isWorkspaceData(duplicateId)).toBe(false);

    const duplicateCode = freshDemoWorkspace();
    const secondByCode = duplicateCode.activities[1];
    if (!secondByCode) throw new Error('Second demo activity fixture is missing.');
    secondByCode.code = duplicateCode.activities[0]!.code;
    expect(isWorkspaceData(duplicateCode)).toBe(false);
  });

  it('rejects duplicate item IDs, blank required fields, and zero planned volume', () => {
    const duplicateItem = freshDemoWorkspace();
    const items = duplicateItem.activities[0]?.items;
    if (!items || !items[1]) throw new Error('Demo budget items are missing.');
    items[1].id = items[0]!.id;
    expect(isWorkspaceData(duplicateItem)).toBe(false);

    const blankName = freshDemoWorkspace();
    blankName.activities[0]!.name = '   ';
    expect(isWorkspaceData(blankName)).toBe(false);

    const zeroVolume = freshDemoWorkspace();
    zeroVolume.activities[0]!.items[0]!.plannedVolume = 0;
    expect(isWorkspaceData(zeroVolume)).toBe(false);
  });

  it('rejects invalid fiscal years', () => {
    const workspace = freshDemoWorkspace();
    workspace.activities[0]!.fiscalYear = 1800;
    expect(isWorkspaceData(workspace)).toBe(false);
  });

  it('rejects unsafe numeric magnitudes that could overflow calculations', () => {
    const workspace = freshDemoWorkspace();
    workspace.activities[0]!.items[0]!.unitPrice = Number.MAX_SAFE_INTEGER * 2;
    expect(isWorkspaceData(workspace)).toBe(false);
  });

  it('rejects aggregate budgets and realization totals beyond safe numeric precision', () => {
    const budgetOverflow = freshDemoWorkspace();
    const items = budgetOverflow.activities[0]!.items;
    if (!items[1]) throw new Error('Two demo budget items are required for this test.');
    items[0]!.plannedVolume = 1;
    items[0]!.unitPrice = 5_000_000_000_000_000;
    items[1].plannedVolume = 1;
    items[1].unitPrice = 5_000_000_000_000_000;
    expect(isWorkspaceData(budgetOverflow)).toBe(false);

    const realizationOverflow = freshDemoWorkspace();
    // Isolate manual monthly fallback from seeded demo purchases, which take precedence for matching months.
    realizationOverflow.activities[0]!.purchaseRecords = [];
    realizationOverflow.activities[0]!.monthlyRealization.atk![0] = 5_000_000_000_000_000;
    realizationOverflow.activities[0]!.monthlyRealization.paper![0] = 5_000_000_000_000_000;
    expect(isWorkspaceData(realizationOverflow)).toBe(false);
  });

  it('rejects physical progress ratios that overflow numeric precision', () => {
    const workspace = freshDemoWorkspace();
    const item = workspace.activities[0]!.items[0]!;
    item.plannedVolume = Number.MIN_VALUE;
    item.actualVolume = Number.MAX_SAFE_INTEGER;
    expect(isWorkspaceData(workspace)).toBe(false);
  });

  it('rejects workspace payloads larger than the 5 MB import limit', () => {
    const workspace = {
      ...freshDemoWorkspace(),
      unexpectedPayload: 'x'.repeat(5 * 1024 * 1024),
    };
    expect(isWorkspaceData(workspace)).toBe(false);
  });
});


describe('extended procurement workspace validation', () => {
  it('accepts user categories, linked purchase records, and audit history', () => {
    const workspace = freshDemoWorkspace();
    const custom = { id: 'custom-it', name: 'Perangkat Teknologi Informasi', short: 'Perangkat TI' };
    workspace.categories = [...CATEGORY_OPTIONS, custom];
    for (const activity of workspace.activities) {
      activity.monthlyRealization[custom.id] = Array(12).fill(0);
      activity.manualMonthlyRealization = { ...activity.monthlyRealization };
    }
    const activity = workspace.activities[0]!;
    const item = {
      id: 'custom-item',
      categoryId: custom.id,
      name: 'Perangkat jaringan',
      unit: 'Unit',
      plannedVolume: 2,
      unitPrice: 1_500_000,
      actualVolume: 0,
      specifications: 'Gigabit Ethernet',
    };
    activity.items.push(item);
    activity.purchaseRecords = [{
      id: 'custom-purchase',
      budgetItemId: item.id,
      categoryId: custom.id,
      name: item.name,
      specification: item.specifications,
      quantity: 1,
      unitPrice: 1_450_000,
      purchaseDate: `${activity.fiscalYear}-03-15`,
      supplier: 'Penyedia',
      reference: 'KW-01',
      notes: '',
    }];
    workspace.logs = [{
      id: 'log-1',
      occurredAt: new Date().toISOString(),
      actor: 'Operator',
      action: 'Tambah transaksi',
      summary: 'Pembelian uji',
      activityId: activity.id,
    }];
    expect(isWorkspaceData(workspace)).toBe(true);
  });

  it('still accepts legacy workspaces without the categories and logs properties', () => {
    const workspace = freshDemoWorkspace();
    expect(isWorkspaceData(workspace)).toBe(true);
  });
});


describe('workspace recovery preservation', () => {
  it('preserves unreadable workspace data until the user explicitly clears the recovery copy', () => {
    const values = new Map<string, string>([['realitrack.workspace.v1', '{"activities":']]);
    vi.stubGlobal('localStorage', {
      getItem: (key: string) => values.get(key) ?? null,
      setItem: (key: string, value: string) => { values.set(key, String(value)); },
      removeItem: (key: string) => { values.delete(key); },
    });

    try {
      const workspace = loadWorkspace();
      expect(workspace).toEqual({ activities: [] });
      expect(readWorkspaceRecovery()).toBe('{"activities":');
      expect(values.get('realitrack.workspace.v1')).toBe('{"activities":');

      expect(clearWorkspaceRecovery()).toBe(true);
      expect(readWorkspaceRecovery()).toBeNull();
    } finally {
      vi.unstubAllGlobals();
    }
  });
});


describe('workspace recovery when browser storage is full', () => {
  it('keeps the damaged source available in memory when saving the recovery key fails', () => {
    const damagedPayload = '{"activities":';
    const values = new Map<string, string>([['realitrack.workspace.v1', damagedPayload]]);
    vi.stubGlobal('localStorage', {
      getItem: (key: string) => values.get(key) ?? null,
      setItem: (key: string, value: string) => {
        if (key === 'realitrack.workspace.recovery.v1') throw new Error('QuotaExceededError');
        values.set(key, String(value));
      },
      removeItem: (key: string) => { values.delete(key); },
    });

    try {
      expect(loadWorkspace()).toEqual({ activities: [] });
      expect(readWorkspaceRecovery()).toBe(damagedPayload);
      expect(values.get('realitrack.workspace.v1')).toBe(damagedPayload);
    } finally {
      clearWorkspaceRecovery();
      vi.unstubAllGlobals();
    }
  });
});

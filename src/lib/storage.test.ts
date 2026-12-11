import { describe, expect, it } from 'vitest';
import { freshDemoWorkspace } from '../data/demo';
import { isLocalDemoStorage, isWorkspaceData } from './storage';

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

  it('rejects fractional rupiah values while allowing fractional physical volumes', () => {
    const fractionalPrice = freshDemoWorkspace();
    fractionalPrice.activities[0]!.items[0]!.unitPrice = 125000.5;
    expect(isWorkspaceData(fractionalPrice)).toBe(false);

    const fractionalRealization = freshDemoWorkspace();
    fractionalRealization.activities[0]!.monthlyRealization.atk[0] = 125000.5;
    expect(isWorkspaceData(fractionalRealization)).toBe(false);

    const fractionalVolume = freshDemoWorkspace();
    fractionalVolume.activities[0]!.items[0]!.plannedVolume = 1.5;
    fractionalVolume.activities[0]!.items[0]!.unitPrice = 1000;
    expect(isWorkspaceData(fractionalVolume)).toBe(true);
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
    realizationOverflow.activities[0]!.monthlyRealization.atk[0] = 5_000_000_000_000_000;
    realizationOverflow.activities[0]!.monthlyRealization.paper[0] = 5_000_000_000_000_000;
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

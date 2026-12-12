import { describe, expect, it } from 'vitest';
import { freshDemoWorkspace } from '../data/demo';
import { activityMetrics, categoryMetrics, categoryRealizationBreakdown, itemActualVolume, itemBudget, itemRealizedAmount, quarterTotals, workspaceMetrics } from './metrics';

describe('financial metrics', () => {
  it('calculates activity budget and monthly realization from source rows', () => {
    const activity = freshDemoWorkspace().activities[0];
    if (!activity) throw new Error('Demo activity fixture is missing.');

    const result = activityMetrics(activity);
    const expectedBudget = activity.items.reduce((sum, item) => sum + item.plannedVolume * item.unitPrice, 0);
    const expectedRealized = Object.values(activity.monthlyRealization)
      .flat()
      .reduce((sum, amount) => sum + amount, 0);

    expect(result.budget).toBe(expectedBudget);
    expect(result.realized).toBe(expectedRealized);
    expect(result.monthly).toHaveLength(12);
  });

  it('aggregates workspace totals across activities', () => {
    const data = freshDemoWorkspace();
    const result = workspaceMetrics(data);
    const sumOfActivityBudgets = data.activities.reduce(
      (sum, activity) => sum + activityMetrics(activity).budget,
      0,
    );

    expect(result.budget).toBe(sumOfActivityBudgets);
    expect(result.itemCount).toBe(data.activities.reduce((sum, activity) => sum + activity.items.length, 0));
  });

  it('groups monthly amounts into four quarters', () => {
    expect(quarterTotals([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12])).toEqual([6, 15, 24, 33]);
  });

  it('normalizes invalid numeric inputs instead of propagating NaN or Infinity', () => {
    const activity = freshDemoWorkspace().activities[0]!;
    activity.items[0]!.unitPrice = Number.POSITIVE_INFINITY;
    activity.monthlyRealization.atk![0] = Number.NaN;

    const metrics = activityMetrics(activity);
    expect(itemBudget(activity.items[0]!)).toBe(0);
    expect(Number.isFinite(metrics.budget)).toBe(true);
    expect(Number.isFinite(metrics.realized)).toBe(true);
    expect(Number.isFinite(metrics.monthly[0])).toBe(true);
  });

  it('prevents negative monthly values from reducing workspace totals', () => {
    const workspace = freshDemoWorkspace();
    workspace.activities[0]!.monthlyRealization.atk![0] = -500;

    expect(workspaceMetrics(workspace).realized).toBeGreaterThanOrEqual(0);
    expect(quarterTotals([-5, 10, Number.NaN, 2])).toEqual([10, 2, 0, 0]);
  });

  it('keeps physical progress numeric when actual volume is invalid', () => {
    const activity = freshDemoWorkspace().activities[0]!;
    activity.items[0]!.actualVolume = Number.NaN;

    expect(activityMetrics(activity).physicalRate).toBeGreaterThanOrEqual(0);
    expect(Number.isFinite(activityMetrics(activity).physicalRate)).toBe(true);
  });

  it('keeps physical progress finite for extreme volume ratios', () => {
    const activity = freshDemoWorkspace().activities[0]!;
    activity.items[0]!.plannedVolume = Number.MIN_VALUE;
    activity.items[0]!.actualVolume = Number.MAX_SAFE_INTEGER;

    expect(Number.isFinite(activityMetrics(activity).physicalRate)).toBe(true);
  });

  it('does not overflow component budgets for extreme finite values', () => {
    const item = freshDemoWorkspace().activities[0]!.items[0]!;
    item.plannedVolume = 1e308;
    item.unitPrice = 1e308;

    expect(itemBudget(item)).toBe(0);
    expect(Number.isFinite(itemBudget(item))).toBe(true);
  });
});


describe('purchase-aware realization metrics', () => {
  it('uses linked purchase quantities and amounts for the matching month', () => {
    const activity = freshDemoWorkspace().activities[0]!;
    const item = activity.items[0]!;
    const oldMonthAmount = activity.monthlyRealization[item.categoryId]![3]!;
    const purchase = {
      id: 'purchase-test',
      budgetItemId: item.id,
      categoryId: item.categoryId,
      name: item.name,
      specification: 'Test specification',
      quantity: 2,
      unitPrice: 12_500,
      purchaseDate: `${activity.fiscalYear}-04-15`,
      supplier: 'Supplier test',
      reference: 'INV-001',
      notes: '',
    };
    activity.purchaseRecords = [purchase];
    const metrics = activityMetrics(activity);
    expect(itemActualVolume(activity, item)).toBe(2);
    expect(itemRealizedAmount(activity, item)).toBe(25_000);
    expect(categoryMetrics(activity).find((entry) => entry.categoryId === item.categoryId)?.monthly[3]).toBe(25_000);
    expect(metrics.realized).toBe(
      Object.values(activity.monthlyRealization).flat().reduce((sum, value) => sum + value, 0)
      - oldMonthAmount + 25_000,
    );
  });

  it('reconciles linked purchases, legacy unlinked purchases, and manual fallback separately', () => {
    const activity = freshDemoWorkspace().activities[0]!;
    const item = activity.items[0]!;
    const categoryId = item.categoryId;
    const manual = Array(12).fill(0) as number[];
    manual[0] = 5_000;
    manual[1] = 6_000;
    manual[2] = 7_000;
    activity.manualMonthlyRealization = {
      ...(activity.manualMonthlyRealization ?? activity.monthlyRealization),
      [categoryId]: manual,
    };
    activity.monthlyRealization = {
      ...activity.monthlyRealization,
      [categoryId]: manual,
    };
    activity.purchaseRecords = [
      {
        id: 'linked-january',
        budgetItemId: item.id,
        categoryId,
        name: item.name,
        specification: item.unit,
        quantity: 1,
        unitPrice: 100,
        purchaseDate: `${activity.fiscalYear}-01-15`,
        supplier: '',
        reference: '',
        notes: '',
      },
      {
        id: 'legacy-unlinked-february',
        budgetItemId: '',
        categoryId,
        name: 'Transaksi lama tanpa tautan',
        specification: 'pcs',
        quantity: 2,
        unitPrice: 100,
        purchaseDate: `${activity.fiscalYear}-02-15`,
        supplier: '',
        reference: 'OLD-001',
        notes: '',
      },
    ];

    const breakdown = categoryRealizationBreakdown(activity, categoryId);
    const category = categoryMetrics(activity).find((entry) => entry.categoryId === categoryId)!;

    expect(category.monthly.slice(0, 3)).toEqual([100, 200, 7_000]);
    expect(breakdown.linkedPurchaseRealized).toBe(100);
    expect(breakdown.unlinkedPurchaseRealized).toBe(200);
    expect(breakdown.manualRealized).toBe(7_000);
    expect(breakdown.suppressedManualRealized).toBe(11_000);
    expect(breakdown.totalRealized).toBe(7_300);
    expect(category.realized).toBe(breakdown.totalRealized);
  });

  it('does not let a zero-quantity legacy row suppress manual monthly realization', () => {
    const activity = freshDemoWorkspace().activities[0]!;
    const item = activity.items[0]!;
    const manual = [...(activity.manualMonthlyRealization?.[item.categoryId] ?? activity.monthlyRealization[item.categoryId]!)];
    manual[3] = 12_345;
    activity.manualMonthlyRealization = {
      ...(activity.manualMonthlyRealization ?? activity.monthlyRealization),
      [item.categoryId]: manual,
    };
    activity.purchaseRecords = [{
      id: 'zero-quantity-legacy',
      budgetItemId: '',
      categoryId: item.categoryId,
      name: 'Baris lama tidak lengkap',
      specification: 'pcs',
      quantity: 0,
      unitPrice: 100,
      purchaseDate: `${activity.fiscalYear}-04-15`,
      supplier: '',
      reference: '',
      notes: '',
    }];

    const category = categoryMetrics(activity).find((entry) => entry.categoryId === item.categoryId)!;
    const breakdown = categoryRealizationBreakdown(activity, item.categoryId);
    expect(category.monthly[3]).toBe(12_345);
    expect(breakdown.unlinkedPurchaseRealized).toBe(0);
    expect(breakdown.manualRealized).toBeGreaterThanOrEqual(12_345);
  });

  it('does not include a transaction in a different fiscal year', () => {
    const activity = freshDemoWorkspace().activities[0]!;
    const item = activity.items[0]!;
    activity.purchaseRecords = [{
      id: 'purchase-other-year',
      budgetItemId: item.id,
      categoryId: item.categoryId,
      name: item.name,
      specification: '',
      quantity: 5,
      unitPrice: 1_000,
      purchaseDate: `${activity.fiscalYear - 1}-04-15`,
      supplier: '',
      reference: '',
      notes: '',
    }];
    expect(itemActualVolume(activity, item)).toBe(item.actualVolume);
    expect(activityMetrics(activity).monthly[3]).toBe(
      Object.values(activity.monthlyRealization).reduce((sum, series) => sum + (series[3] ?? 0), 0),
    );
  });
});

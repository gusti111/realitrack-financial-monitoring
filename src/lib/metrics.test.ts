import { describe, expect, it } from 'vitest';
import { freshDemoWorkspace } from '../data/demo';
import { activityMetrics, itemBudget, quarterTotals, workspaceMetrics } from './metrics';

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
    activity.monthlyRealization.atk[0] = Number.NaN;

    const metrics = activityMetrics(activity);
    expect(itemBudget(activity.items[0]!)).toBe(0);
    expect(Number.isFinite(metrics.budget)).toBe(true);
    expect(Number.isFinite(metrics.realized)).toBe(true);
    expect(Number.isFinite(metrics.monthly[0])).toBe(true);
  });

  it('prevents negative monthly values from reducing workspace totals', () => {
    const workspace = freshDemoWorkspace();
    workspace.activities[0]!.monthlyRealization.atk[0] = -500;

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

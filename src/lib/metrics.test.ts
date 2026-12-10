import { describe, expect, it } from 'vitest';
import { freshDemoWorkspace } from '../data/demo';
import { activityMetrics, quarterTotals, workspaceMetrics } from './metrics';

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
});

import { CATEGORY_OPTIONS, type Activity, type CategoryId, type WorkspaceData } from '../types';

export interface ActivityMetrics {
  budget: number;
  realized: number;
  remaining: number;
  financialRate: number;
  physicalRate: number;
  itemCount: number;
  monthly: number[];
}

export interface CategoryMetrics {
  categoryId: CategoryId;
  name: string;
  budget: number;
  realized: number;
  remaining: number;
  rate: number;
  monthly: number[];
}

function nonNegativeFinite(value: number): number {
  return Number.isFinite(value) ? Math.max(0, value) : 0;
}

function physicalProgress(item: Activity['items'][number]): number {
  if (!Number.isFinite(item.plannedVolume) || item.plannedVolume <= 0) return 0;
  const progress = (nonNegativeFinite(item.actualVolume) / item.plannedVolume) * 100;
  return Number.isFinite(progress) ? progress : 0;
}

export function itemBudget(item: Activity['items'][number]): number {
  const budget = nonNegativeFinite(item.plannedVolume) * nonNegativeFinite(item.unitPrice);
  return Number.isFinite(budget) && budget <= Number.MAX_SAFE_INTEGER ? budget : 0;
}

export function categoryMetrics(activity: Activity): CategoryMetrics[] {
  return CATEGORY_OPTIONS.map((category) => {
    const budget = activity.items
      .filter((item) => item.categoryId === category.id)
      .reduce((total, item) => total + itemBudget(item), 0);
    const monthly = Array.from({ length: 12 }, (_, month) =>
      nonNegativeFinite(activity.monthlyRealization[category.id]?.[month] ?? 0),
    );
    const realized = monthly.reduce((total, amount) => total + amount, 0);
    return {
      categoryId: category.id,
      name: category.name,
      budget,
      realized,
      remaining: budget - realized,
      rate: budget > 0 ? (realized / budget) * 100 : 0,
      monthly,
    };
  });
}

export function activityMetrics(activity: Activity): ActivityMetrics {
  const budget = activity.items.reduce((total, item) => total + itemBudget(item), 0);
  const categories = categoryMetrics(activity);
  const realized = categories.reduce((total, category) => total + category.realized, 0);
  const physicalRate = activity.items.length > 0
    ? activity.items.reduce((total, item) => total + physicalProgress(item), 0) / activity.items.length
    : 0;
  const monthly = Array.from({ length: 12 }, (_, month) =>
    categories.reduce((total, category) => total + (category.monthly[month] ?? 0), 0),
  );
  return {
    budget,
    realized,
    remaining: budget - realized,
    financialRate: budget > 0 ? (realized / budget) * 100 : 0,
    physicalRate,
    itemCount: activity.items.length,
    monthly,
  };
}

export function workspaceMetrics(data: WorkspaceData): ActivityMetrics {
  const metrics = data.activities.map(activityMetrics);
  const budget = metrics.reduce((total, item) => total + item.budget, 0);
  const realized = metrics.reduce((total, item) => total + item.realized, 0);
  const allItems = data.activities.flatMap((activity) => activity.items);
  const physicalRate = allItems.length > 0
    ? allItems.reduce((total, item) => total + physicalProgress(item), 0) / allItems.length
    : 0;
  const monthly = Array.from({ length: 12 }, (_, month) =>
    metrics.reduce((total, item) => total + (item.monthly[month] ?? 0), 0),
  );
  return {
    budget,
    realized,
    remaining: budget - realized,
    financialRate: budget > 0 ? (realized / budget) * 100 : 0,
    physicalRate,
    itemCount: data.activities.reduce((total, activity) => total + activity.items.length, 0),
    monthly,
  };
}

export function workspaceCategoryMetrics(data: WorkspaceData): CategoryMetrics[] {
  return CATEGORY_OPTIONS.map((category) => {
    const activities = data.activities;
    const budget = activities.reduce(
      (total, activity) => total + activity.items
        .filter((item) => item.categoryId === category.id)
        .reduce((sum, item) => sum + itemBudget(item), 0),
      0,
    );
    const monthly = Array.from({ length: 12 }, (_, month) =>
      activities.reduce(
        (total, activity) => total + nonNegativeFinite(activity.monthlyRealization[category.id]?.[month] ?? 0),
        0,
      ),
    );
    const realized = monthly.reduce((total, amount) => total + amount, 0);
    return {
      categoryId: category.id,
      name: category.name,
      budget,
      realized,
      remaining: budget - realized,
      rate: budget > 0 ? (realized / budget) * 100 : 0,
      monthly,
    };
  });
}

export function quarterTotals(monthly: number[]): number[] {
  return [0, 1, 2, 3].map((quarter) =>
    monthly.slice(quarter * 3, quarter * 3 + 3)
      .reduce((total, amount) => total + nonNegativeFinite(amount), 0),
  );
}

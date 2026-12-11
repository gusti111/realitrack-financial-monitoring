import { CATEGORY_OPTIONS, type Activity, type BudgetCategory, type CategoryId, type PurchaseRecord, type WorkspaceData } from '../types';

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

export function purchaseAmount(purchase: PurchaseRecord): number {
  const amount = nonNegativeFinite(purchase.quantity) * nonNegativeFinite(purchase.unitPrice);
  return Number.isFinite(amount) && amount <= Number.MAX_SAFE_INTEGER ? amount : 0;
}

function belongsToActivityYear(activity: Activity, purchase: PurchaseRecord): boolean {
  const date = new Date(`${purchase.purchaseDate}T00:00:00`);
  return !Number.isNaN(date.getTime()) && date.getFullYear() === activity.fiscalYear;
}

export function itemActualVolume(activity: Activity, item: Activity['items'][number]): number {
  const linked = (activity.purchaseRecords ?? []).filter((purchase) => purchase.budgetItemId === item.id && belongsToActivityYear(activity, purchase));
  if (linked.length === 0) return nonNegativeFinite(item.actualVolume);
  return linked.reduce((total, purchase) => total + nonNegativeFinite(purchase.quantity), 0);
}

export function itemRealizedAmount(activity: Activity, item: Activity['items'][number]): number {
  return (activity.purchaseRecords ?? [])
    .filter((purchase) => purchase.budgetItemId === item.id && belongsToActivityYear(activity, purchase))
    .reduce((total, purchase) => total + purchaseAmount(purchase), 0);
}

function physicalProgress(activity: Activity, item: Activity['items'][number]): number {
  if (!Number.isFinite(item.plannedVolume) || item.plannedVolume <= 0) return 0;
  const progress = (itemActualVolume(activity, item) / item.plannedVolume) * 100;
  return Number.isFinite(progress) ? progress : 0;
}

export function itemBudget(item: Activity['items'][number]): number {
  const budget = nonNegativeFinite(item.plannedVolume) * nonNegativeFinite(item.unitPrice);
  return Number.isFinite(budget) && budget <= Number.MAX_SAFE_INTEGER ? budget : 0;
}

function monthlyForCategory(activity: Activity, categoryId: CategoryId): number[] {
  const purchases = (activity.purchaseRecords ?? []).filter((purchase) => purchase.categoryId === categoryId);
  const fallback = activity.manualMonthlyRealization?.[categoryId]
    ?? activity.monthlyRealization[categoryId]
    ?? Array(12).fill(0);
  return Array.from({ length: 12 }, (_, month) => {
    const monthPurchases = purchases.filter((purchase) => {
      const date = new Date(`${purchase.purchaseDate}T00:00:00`);
      return !Number.isNaN(date.getTime()) && date.getFullYear() === activity.fiscalYear && date.getMonth() === month;
    });
    if (monthPurchases.length > 0) {
      return monthPurchases.reduce((total, purchase) => total + purchaseAmount(purchase), 0);
    }
    return nonNegativeFinite(fallback[month] ?? 0);
  });
}

export function categoryMetrics(
  activity: Activity,
  categories: readonly BudgetCategory[] = CATEGORY_OPTIONS,
): CategoryMetrics[] {
  return categories.map((category) => {
    const budget = activity.items
      .filter((item) => item.categoryId === category.id)
      .reduce((total, item) => total + itemBudget(item), 0);
    const monthly = monthlyForCategory(activity, category.id);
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

export function activityMetrics(
  activity: Activity,
  categories: readonly BudgetCategory[] = CATEGORY_OPTIONS,
): ActivityMetrics {
  const budget = activity.items.reduce((total, item) => total + itemBudget(item), 0);
  const categorySummary = categoryMetrics(activity, categories);
  const realized = categorySummary.reduce((total, category) => total + category.realized, 0);
  const physicalRate = activity.items.length > 0
    ? activity.items.reduce((total, item) => total + physicalProgress(activity, item), 0) / activity.items.length
    : 0;
  const monthly = Array.from({ length: 12 }, (_, month) =>
    categorySummary.reduce((total, category) => total + (category.monthly[month] ?? 0), 0),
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
  const categories = data.categories?.length ? data.categories : CATEGORY_OPTIONS;
  const metrics = data.activities.map((activity) => activityMetrics(activity, categories));
  const budget = metrics.reduce((total, item) => total + item.budget, 0);
  const realized = metrics.reduce((total, item) => total + item.realized, 0);
  const allItems = data.activities.flatMap((activity) => activity.items.map((item) => ({ activity, item })));
  const physicalRate = allItems.length > 0
    ? allItems.reduce((total, entry) => total + physicalProgress(entry.activity, entry.item), 0) / allItems.length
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
  const categories = data.categories?.length ? data.categories : CATEGORY_OPTIONS;
  return categories.map((category) => {
    const budget = data.activities.reduce(
      (total, activity) => total + activity.items
        .filter((item) => item.categoryId === category.id)
        .reduce((sum, item) => sum + itemBudget(item), 0),
      0,
    );
    const monthly = Array.from({ length: 12 }, (_, month) =>
      data.activities.reduce(
        (total, activity) => total + monthlyForCategory(activity, category.id)[month]!,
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

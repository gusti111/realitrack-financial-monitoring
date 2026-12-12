import { CATEGORY_OPTIONS, type Activity, type BudgetCategory, type CategoryId, type PurchaseRecord, type WorkspaceData } from '../types';

export interface RealizationBreakdown {
  /** Realisasi dari pembelian yang tertaut ke komponen dengan kategori yang cocok. */
  linkedPurchaseRealized: number;
  /** Realisasi pembelian lama yang belum tertaut ke komponen yang valid. */
  unlinkedPurchaseRealized: number;
  /** Realisasi manual yang dipakai sebagai fallback pada kategori-bulan tanpa transaksi. */
  manualRealized: number;
  /** Nilai manual yang tersimpan tetapi tidak dihitung karena transaksi sudah ada pada kategori-bulan itu. */
  suppressedManualRealized: number;
  /** Jumlah yang masuk ke realisasi laporan: tertaut + tidak tertaut + manual fallback. */
  totalRealized: number;
}

export interface ActivityMetrics extends RealizationBreakdown {
  budget: number;
  realized: number;
  remaining: number;
  financialRate: number;
  physicalRate: number;
  itemCount: number;
  monthly: number[];
}

export interface CategoryMetrics extends RealizationBreakdown {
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
  const linked = (activity.purchaseRecords ?? []).filter((purchase) =>
    purchase.budgetItemId === item.id
    && purchase.categoryId === item.categoryId
    && purchase.quantity > 0
    && belongsToActivityYear(activity, purchase),
  );
  if (linked.length === 0) return nonNegativeFinite(item.actualVolume);
  return linked.reduce((total, purchase) => total + nonNegativeFinite(purchase.quantity), 0);
}

export function itemRealizedAmount(activity: Activity, item: Activity['items'][number]): number {
  return (activity.purchaseRecords ?? [])
    .filter((purchase) =>
      purchase.budgetItemId === item.id
      && purchase.categoryId === item.categoryId
      && purchase.quantity > 0
      && belongsToActivityYear(activity, purchase),
    )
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

function manualMonthlyValues(activity: Activity, categoryId: CategoryId): number[] {
  const source = activity.manualMonthlyRealization?.[categoryId]
    ?? activity.monthlyRealization[categoryId]
    ?? Array(12).fill(0);
  return Array.from({ length: 12 }, (_, month) => nonNegativeFinite(source[month] ?? 0));
}

function purchasesForCategory(activity: Activity, categoryId: CategoryId): PurchaseRecord[] {
  return (activity.purchaseRecords ?? []).filter((purchase) =>
    purchase.categoryId === categoryId
    && purchase.quantity > 0
    && belongsToActivityYear(activity, purchase),
  );
}

export function categoryRealizationBreakdown(activity: Activity, categoryId: CategoryId): RealizationBreakdown {
  const purchases = purchasesForCategory(activity, categoryId);
  const manual = manualMonthlyValues(activity, categoryId);
  const linkedPurchaseRealized = purchases
    .filter((purchase) => activity.items.some((item) => item.id === purchase.budgetItemId && item.categoryId === categoryId))
    .reduce((total, purchase) => total + purchaseAmount(purchase), 0);
  const unlinkedPurchaseRealized = purchases
    .filter((purchase) => !activity.items.some((item) => item.id === purchase.budgetItemId && item.categoryId === categoryId))
    .reduce((total, purchase) => total + purchaseAmount(purchase), 0);

  let manualRealized = 0;
  let suppressedManualRealized = 0;
  for (let month = 0; month < 12; month += 1) {
    const hasPurchase = purchases.some((purchase) => {
      const date = new Date(`${purchase.purchaseDate}T00:00:00`);
      return !Number.isNaN(date.getTime()) && date.getMonth() === month;
    });
    if (hasPurchase) suppressedManualRealized += manual[month] ?? 0;
    else manualRealized += manual[month] ?? 0;
  }

  return {
    linkedPurchaseRealized,
    unlinkedPurchaseRealized,
    manualRealized,
    suppressedManualRealized,
    totalRealized: linkedPurchaseRealized + unlinkedPurchaseRealized + manualRealized,
  };
}

function monthlyForCategory(activity: Activity, categoryId: CategoryId): number[] {
  const purchases = purchasesForCategory(activity, categoryId);
  const fallback = manualMonthlyValues(activity, categoryId);
  return Array.from({ length: 12 }, (_, month) => {
    const monthPurchases = purchases.filter((purchase) => {
      const date = new Date(`${purchase.purchaseDate}T00:00:00`);
      return !Number.isNaN(date.getTime()) && date.getMonth() === month;
    });
    if (monthPurchases.length > 0) {
      return monthPurchases.reduce((total, purchase) => total + purchaseAmount(purchase), 0);
    }
    return nonNegativeFinite(fallback[month] ?? 0);
  });
}

export function activityRealizationBreakdown(
  activity: Activity,
  categories: readonly BudgetCategory[] = CATEGORY_OPTIONS,
): RealizationBreakdown {
  return categories.reduce<RealizationBreakdown>((total, category) => {
    const breakdown = categoryRealizationBreakdown(activity, category.id);
    return {
      linkedPurchaseRealized: total.linkedPurchaseRealized + breakdown.linkedPurchaseRealized,
      unlinkedPurchaseRealized: total.unlinkedPurchaseRealized + breakdown.unlinkedPurchaseRealized,
      manualRealized: total.manualRealized + breakdown.manualRealized,
      suppressedManualRealized: total.suppressedManualRealized + breakdown.suppressedManualRealized,
      totalRealized: total.totalRealized + breakdown.totalRealized,
    };
  }, {
    linkedPurchaseRealized: 0,
    unlinkedPurchaseRealized: 0,
    manualRealized: 0,
    suppressedManualRealized: 0,
    totalRealized: 0,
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
    const breakdown = categoryRealizationBreakdown(activity, category.id);
    return {
      ...breakdown,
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
    ...activityRealizationBreakdown(activity, categories),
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
  const breakdown = data.activities.reduce<RealizationBreakdown>((total, activity) => {
    const next = activityRealizationBreakdown(activity, categories);
    return {
      linkedPurchaseRealized: total.linkedPurchaseRealized + next.linkedPurchaseRealized,
      unlinkedPurchaseRealized: total.unlinkedPurchaseRealized + next.unlinkedPurchaseRealized,
      manualRealized: total.manualRealized + next.manualRealized,
      suppressedManualRealized: total.suppressedManualRealized + next.suppressedManualRealized,
      totalRealized: total.totalRealized + next.totalRealized,
    };
  }, { linkedPurchaseRealized: 0, unlinkedPurchaseRealized: 0, manualRealized: 0, suppressedManualRealized: 0, totalRealized: 0 });
  return {
    ...breakdown,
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
    const breakdown = data.activities.reduce<RealizationBreakdown>((total, activity) => {
      const next = categoryRealizationBreakdown(activity, category.id);
      return {
        linkedPurchaseRealized: total.linkedPurchaseRealized + next.linkedPurchaseRealized,
        unlinkedPurchaseRealized: total.unlinkedPurchaseRealized + next.unlinkedPurchaseRealized,
        manualRealized: total.manualRealized + next.manualRealized,
        suppressedManualRealized: total.suppressedManualRealized + next.suppressedManualRealized,
        totalRealized: total.totalRealized + next.totalRealized,
      };
    }, { linkedPurchaseRealized: 0, unlinkedPurchaseRealized: 0, manualRealized: 0, suppressedManualRealized: 0, totalRealized: 0 });
    return {
      ...breakdown,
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

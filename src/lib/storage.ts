import { CATEGORY_OPTIONS, type Activity, type ActivityStatus, type BudgetCategory, type BudgetItem, type PurchaseRecord, type WorkspaceData } from '../types';
import { freshDemoWorkspace } from '../data/demo';
import { isValidIsoDate } from './validation';

const STORAGE_KEY = 'realitrack.workspace.v1';
const RECOVERY_KEY = 'realitrack.workspace.recovery.v1';
const ACTIVITY_STATUSES: ActivityStatus[] = ['Berjalan', 'Selesai', 'Draf'];
const MAX_ACTIVITIES = 500;
const MAX_ITEMS_PER_ACTIVITY = 1_000;
const MAX_PURCHASES_PER_ACTIVITY = 5_000;
const MAX_CATEGORIES = 50;
const MAX_LOGS = 1_000;
const MAX_WORKSPACE_BYTES = 5 * 1024 * 1024;
let inMemoryRecoveryCopy: string | null = null;

export function createInitialWorkspace(demoMode = import.meta.env.VITE_REALITRACK_DEMO_MODE === 'true'): WorkspaceData {
  return demoMode ? freshDemoWorkspace() : { activities: [] };
}

function preserveInvalidWorkspace(raw: string): void {
  // Keep a page-lifetime copy even when localStorage is full. The invalid
  // primary value is left untouched, so it can be read again after a reload.
  inMemoryRecoveryCopy = raw;
  try {
    if (!localStorage.getItem(RECOVERY_KEY)) localStorage.setItem(RECOVERY_KEY, raw);
  } catch {
    // The in-memory copy remains downloadable for this page session.
  }
}

export function isLocalDemoStorage(storageMode: string): boolean {
  return storageMode === 'Penyimpanan lokal';
}

export function getWorkspaceCategories(data: Pick<WorkspaceData, 'categories'>): BudgetCategory[] {
  return data.categories?.length ? data.categories : [...CATEGORY_OPTIONS];
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function isText(value: unknown, maxLength: number, allowEmpty = false): value is string {
  return typeof value === 'string'
    && value.length <= maxLength
    && (allowEmpty || value.trim().length > 0);
}

function isNonNegativeNumber(value: unknown): value is number {
  return typeof value === 'number' && Number.isFinite(value) && value >= 0 && value <= Number.MAX_SAFE_INTEGER;
}

function isCategoryList(value: unknown): value is BudgetCategory[] {
  if (!Array.isArray(value) || value.length < 1 || value.length > MAX_CATEGORIES) return false;
  if (!value.every((entry) => isRecord(entry)
    && isText(entry.id, 100)
    && isText(entry.name, 120)
    && isText(entry.short, 40))) return false;
  const categories = value as BudgetCategory[];
  return new Set(categories.map((category) => category.id)).size === categories.length
    && new Set(categories.map((category) => category.name.trim().toLowerCase())).size === categories.length;
}

function isBudgetItem(value: unknown, categoryIds: ReadonlySet<string>): value is BudgetItem {
  if (!isRecord(value)) return false;
  return isText(value.id, 100)
    && isText(value.name, 300)
    && categoryIds.has(String(value.categoryId))
    && isText(value.unit, 40)
    && typeof value.plannedVolume === 'number'
    && Number.isFinite(value.plannedVolume)
    && value.plannedVolume > 0
    && value.plannedVolume <= Number.MAX_SAFE_INTEGER
    && isNonNegativeNumber(value.unitPrice)
    && isNonNegativeNumber(value.actualVolume)
    && (value.itemCode === undefined || isText(value.itemCode, 100, true))
    && (value.productType === undefined || isText(value.productType, 120, true))
    && (value.brand === undefined || isText(value.brand, 120, true))
    && (value.model === undefined || isText(value.model, 120, true))
    && (value.specifications === undefined || isText(value.specifications, 2000, true))
    && (value.technicalNotes === undefined || isText(value.technicalNotes, 2000, true))
    && (value.issueDescription === undefined || isText(value.issueDescription, 2000, true))
    && (value.followUp === undefined || isText(value.followUp, 2000, true))
    && Number.isFinite(value.plannedVolume * value.unitPrice)
    && value.plannedVolume * value.unitPrice <= Number.MAX_SAFE_INTEGER
    && Number.isFinite((value.actualVolume / value.plannedVolume) * 100);
}

function isMonthlyRealization(value: unknown, categoryIds: ReadonlySet<string>): value is Activity['monthlyRealization'] {
  if (!isRecord(value)) return false;
  return [...categoryIds].every((categoryId) => {
    const months = value[categoryId];
    return Array.isArray(months)
      && months.length === 12
      && months.every(isNonNegativeNumber);
  });
}

function isPurchaseRecord(value: unknown, items: readonly BudgetItem[], categoryIds: ReadonlySet<string>, fiscalYear: number): value is PurchaseRecord {
  if (!isRecord(value)) return false;
  const item = typeof value.budgetItemId === 'string' && value.budgetItemId
    ? items.find((entry) => entry.id === value.budgetItemId)
    : undefined;
  const validDate = typeof value.purchaseDate === 'string' && isValidIsoDate(value.purchaseDate);
  const amount = Number(value.quantity) * Number(value.unitPrice);
  return isText(value.id, 100)
    && isText(value.budgetItemId, 100, true)
    && categoryIds.has(String(value.categoryId))
    && (!value.budgetItemId || Boolean(item && item.categoryId === value.categoryId))
    && isText(value.name, 300)
    && isText(value.specification, 2000, true)
    && isNonNegativeNumber(value.quantity)
    && isNonNegativeNumber(value.unitPrice)
    && validDate
    && Number(String(value.purchaseDate).slice(0, 4)) === fiscalYear
    && isText(value.supplier, 200, true)
    && isText(value.reference, 120, true)
    && isText(value.notes, 1000, true)
    && Number.isFinite(amount)
    && amount <= Number.MAX_SAFE_INTEGER;
}

function isActivity(value: unknown, categoryIds: ReadonlySet<string>): value is Activity {
  if (!isRecord(value)) return false;
  if (!Array.isArray(value.items) || value.items.length > MAX_ITEMS_PER_ACTIVITY) return false;
  if (!value.items.every((item) => isBudgetItem(item, categoryIds))) return false;

  const items = value.items as BudgetItem[];
  const itemIds = new Set(items.map((item) => item.id));
  if (itemIds.size !== items.length) return false;
  const purchases = value.purchaseRecords === undefined ? [] : value.purchaseRecords;
  if (!Array.isArray(purchases) || purchases.length > MAX_PURCHASES_PER_ACTIVITY) return false;
  if (!purchases.every((purchase) => isPurchaseRecord(purchase, items, categoryIds, Number(value.fiscalYear)))) return false;
  if (new Set((purchases as PurchaseRecord[]).map((purchase) => purchase.id)).size !== purchases.length) return false;

  const validIdentityFields = ['signatoryName', 'signatoryNip', 'pptkName', 'pptkNip'] as const;
  if (!validIdentityFields.every((key) => value[key] === undefined || isText(value[key], 160, true))) return false;
  if (value.reportMonth !== undefined && (!Number.isInteger(value.reportMonth) || Number(value.reportMonth) < 0 || Number(value.reportMonth) > 11)) return false;

  const manualMonthly = value.manualMonthlyRealization;
  return isText(value.id, 100)
    && isText(value.code, 100)
    && isText(value.name, 300)
    && isText(value.program, 300, true)
    && isText(value.fundingSource, 80)
    && typeof value.fiscalYear === 'number'
    && Number.isInteger(value.fiscalYear)
    && value.fiscalYear >= 2000
    && value.fiscalYear <= 2100
    && isText(value.unit, 160)
    && isText(value.location, 200, true)
    && ACTIVITY_STATUSES.includes(value.status as ActivityStatus)
    && isMonthlyRealization(value.monthlyRealization, categoryIds)
    && (manualMonthly === undefined || isMonthlyRealization(manualMonthly, categoryIds))
    && isText(value.updatedAt, 64)
    && Number.isFinite(Date.parse(value.updatedAt));
}

export function isWorkspaceData(value: unknown): value is WorkspaceData {
  if (!isRecord(value) || !Array.isArray(value.activities)) return false;
  if (value.activities.length > MAX_ACTIVITIES) return false;
  const categories = value.categories === undefined
    ? [...CATEGORY_OPTIONS]
    : value.categories;
  if (!isCategoryList(categories)) return false;
  const categoryIds = new Set(categories.map((category) => category.id));
  if (!value.activities.every((activity) => isActivity(activity, categoryIds))) return false;

  const activities = value.activities as Activity[];
  const activityIds = new Set(activities.map((activity) => activity.id));
  const activityCodes = new Set(activities.map((activity) => activity.code.trim().toLowerCase()));
  if (activityIds.size !== activities.length || activityCodes.size !== activities.length) return false;

  if (value.logs !== undefined) {
    if (!Array.isArray(value.logs) || value.logs.length > MAX_LOGS) return false;
    if (!value.logs.every((log) => isRecord(log)
      && isText(log.id, 100)
      && isText(log.occurredAt, 64)
      && Number.isFinite(Date.parse(String(log.occurredAt)))
      && isText(log.actor, 200)
      && isText(log.action, 80)
      && isText(log.summary, 1000, true)
      && (log.activityId === undefined || isText(log.activityId, 100)))) return false;
  }

  let totalBudget = 0;
  let totalRealized = 0;
  for (const activity of activities) {
    for (const item of activity.items) {
      totalBudget += item.plannedVolume * item.unitPrice;
      if (!Number.isFinite(totalBudget) || totalBudget > Number.MAX_SAFE_INTEGER) return false;
    }
    for (const categoryId of categoryIds) {
      for (let month = 0; month < 12; month += 1) {
        const transactionMonth = (activity.purchaseRecords ?? []).some((purchase) => {
          const date = new Date(`${purchase.purchaseDate}T00:00:00`);
          return purchase.categoryId === categoryId
            && date.getFullYear() === activity.fiscalYear
            && date.getMonth() === month;
        });
        if (!transactionMonth) totalRealized += activity.manualMonthlyRealization?.[categoryId]?.[month]
          ?? activity.monthlyRealization[categoryId]?.[month]
          ?? 0;
        if (!Number.isFinite(totalRealized) || totalRealized > Number.MAX_SAFE_INTEGER) return false;
      }
    }
    for (const purchase of activity.purchaseRecords ?? []) {
      totalRealized += purchase.quantity * purchase.unitPrice;
      if (!Number.isFinite(totalRealized) || totalRealized > Number.MAX_SAFE_INTEGER) return false;
    }
  }

  try {
    return new TextEncoder().encode(JSON.stringify(value)).byteLength <= MAX_WORKSPACE_BYTES;
  } catch {
    return false;
  }
}

export function loadWorkspace(): WorkspaceData {
  let raw: string | null = null;
  try {
    raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return createInitialWorkspace();
    const parsed: unknown = JSON.parse(raw);
    if (isWorkspaceData(parsed)) return parsed;
    preserveInvalidWorkspace(raw);
    return createInitialWorkspace();
  } catch {
    if (raw) preserveInvalidWorkspace(raw);
    return createInitialWorkspace();
  }
}

export function saveWorkspace(data: WorkspaceData): boolean {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(data));
    return true;
  } catch (error) {
    console.error('Workspace could not be saved to local storage.', error);
    return false;
  }
}

export function replaceWorkspace(data: WorkspaceData): void {
  if (!isWorkspaceData(data)) throw new Error('File data tidak sesuai dengan format RealiTrack.');
  if (!saveWorkspace(data)) {
    throw new Error('Browser tidak dapat menyimpan data. Periksa ruang penyimpanan atau izin browser.');
  }
}

export function clearWorkspace(): void {
  try {
    localStorage.removeItem(STORAGE_KEY);
  } catch (error) {
    console.error('Workspace could not be cleared from local storage.', error);
  }
}


/**
 * Returns the original workspace payload preserved when the saved data could
 * not be parsed or validated. It is intentionally kept until the user makes
 * an explicit recovery decision.
 */
export function readWorkspaceRecovery(): string | null {
  try {
    return localStorage.getItem(RECOVERY_KEY) ?? inMemoryRecoveryCopy;
  } catch {
    return inMemoryRecoveryCopy;
  }
}

/** Remove the preserved recovery copy only after an explicit user decision. */
export function clearWorkspaceRecovery(): boolean {
  try {
    localStorage.removeItem(RECOVERY_KEY);
    const cleared = localStorage.getItem(RECOVERY_KEY) === null;
    if (cleared) inMemoryRecoveryCopy = null;
    return cleared;
  } catch (error) {
    console.error('Workspace recovery copy could not be cleared.', error);
    return false;
  }
}

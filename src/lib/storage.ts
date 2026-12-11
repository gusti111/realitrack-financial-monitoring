import { CATEGORY_OPTIONS, type Activity, type ActivityStatus, type BudgetItem, type CategoryId, type WorkspaceData } from '../types';
import { freshDemoWorkspace } from '../data/demo';

const STORAGE_KEY = 'realitrack.workspace.v1';
const ACTIVITY_STATUSES: ActivityStatus[] = ['Berjalan', 'Selesai', 'Draf'];
const CATEGORY_IDS = CATEGORY_OPTIONS.map(({ id }) => id);
const MAX_ACTIVITIES = 500;
const MAX_ITEMS_PER_ACTIVITY = 1_000;
const MAX_WORKSPACE_BYTES = 5 * 1024 * 1024;

export function isLocalDemoStorage(storageMode: string): boolean {
  return storageMode === 'Penyimpanan lokal';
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

function isBudgetItem(value: unknown): value is BudgetItem {
  if (!isRecord(value)) return false;
  return isText(value.id, 100)
    && isText(value.name, 300)
    && CATEGORY_IDS.includes(value.categoryId as CategoryId)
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
    && Number.isFinite(value.plannedVolume * value.unitPrice)
    && value.plannedVolume * value.unitPrice <= Number.MAX_SAFE_INTEGER
    && Number.isFinite((value.actualVolume / value.plannedVolume) * 100);
}

function isMonthlyRealization(value: unknown): value is Activity['monthlyRealization'] {
  if (!isRecord(value)) return false;
  return CATEGORY_IDS.every((categoryId) => {
    const months = value[categoryId];
    return Array.isArray(months)
      && months.length === 12
      && months.every(isNonNegativeNumber);
  });
}

function isActivity(value: unknown): value is Activity {
  if (!isRecord(value)) return false;
  if (!Array.isArray(value.items) || value.items.length > MAX_ITEMS_PER_ACTIVITY) return false;
  if (!value.items.every(isBudgetItem)) return false;

  const items = value.items as BudgetItem[];
  const itemIds = new Set(items.map((item) => item.id));
  if (itemIds.size !== items.length) return false;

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
    && isMonthlyRealization(value.monthlyRealization)
    && isText(value.updatedAt, 64)
    && Number.isFinite(Date.parse(value.updatedAt));
}

export function isWorkspaceData(value: unknown): value is WorkspaceData {
  if (!isRecord(value) || !Array.isArray(value.activities)) return false;
  if (value.activities.length > MAX_ACTIVITIES || !value.activities.every(isActivity)) return false;

  const activities = value.activities as Activity[];
  const activityIds = new Set(activities.map((activity) => activity.id));
  const activityCodes = new Set(activities.map((activity) => activity.code.trim().toLowerCase()));
  if (activityIds.size !== activities.length || activityCodes.size !== activities.length) return false;

  let totalBudget = 0;
  let totalRealized = 0;
  for (const activity of activities) {
    for (const item of activity.items) {
      totalBudget += item.plannedVolume * item.unitPrice;
      if (!Number.isFinite(totalBudget) || totalBudget > Number.MAX_SAFE_INTEGER) return false;
    }
    for (const categoryId of CATEGORY_IDS) {
      for (const amount of activity.monthlyRealization[categoryId]) {
        totalRealized += amount;
        if (!Number.isFinite(totalRealized) || totalRealized > Number.MAX_SAFE_INTEGER) return false;
      }
    }
  }

  try {
    return new TextEncoder().encode(JSON.stringify(value)).byteLength <= MAX_WORKSPACE_BYTES;
  } catch {
    return false;
  }
}

export function loadWorkspace(): WorkspaceData {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return freshDemoWorkspace();
    const parsed: unknown = JSON.parse(raw);
    return isWorkspaceData(parsed) ? parsed : freshDemoWorkspace();
  } catch {
    return freshDemoWorkspace();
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

import { CATEGORY_OPTIONS, type Activity, type ActivityStatus, type BudgetItem, type CategoryId, type WorkspaceData } from '../types';
import { freshDemoWorkspace } from '../data/demo';

const STORAGE_KEY = 'realitrack.workspace.v1';
const ACTIVITY_STATUSES: ActivityStatus[] = ['Berjalan', 'Selesai', 'Draf'];
const CATEGORY_IDS = CATEGORY_OPTIONS.map(({ id }) => id);

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function isNonNegativeNumber(value: unknown): value is number {
  return typeof value === 'number' && Number.isFinite(value) && value >= 0;
}

function isBudgetItem(value: unknown): value is BudgetItem {
  if (!isRecord(value)) return false;
  return typeof value.id === 'string'
    && CATEGORY_IDS.includes(value.categoryId as CategoryId)
    && typeof value.name === 'string'
    && typeof value.unit === 'string'
    && isNonNegativeNumber(value.plannedVolume)
    && isNonNegativeNumber(value.unitPrice)
    && isNonNegativeNumber(value.actualVolume);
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
  return typeof value.id === 'string'
    && typeof value.code === 'string'
    && typeof value.name === 'string'
    && typeof value.program === 'string'
    && typeof value.fundingSource === 'string'
    && typeof value.fiscalYear === 'number'
    && Number.isInteger(value.fiscalYear)
    && typeof value.unit === 'string'
    && typeof value.location === 'string'
    && ACTIVITY_STATUSES.includes(value.status as ActivityStatus)
    && Array.isArray(value.items)
    && value.items.every(isBudgetItem)
    && isMonthlyRealization(value.monthlyRealization)
    && typeof value.updatedAt === 'string';
}

export function isWorkspaceData(value: unknown): value is WorkspaceData {
  return isRecord(value)
    && Array.isArray(value.activities)
    && value.activities.every(isActivity);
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

export function saveWorkspace(data: WorkspaceData): void {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(data));
  } catch (error) {
    console.error('Workspace could not be saved to local storage.', error);
  }
}

export function replaceWorkspace(data: WorkspaceData): void {
  if (!isWorkspaceData(data)) throw new Error('File data tidak sesuai dengan format RealiTrack.');
  saveWorkspace(data);
}

export function clearWorkspace(): void {
  localStorage.removeItem(STORAGE_KEY);
}

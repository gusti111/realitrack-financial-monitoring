export const CATEGORY_OPTIONS = [
  { id: 'atk', name: 'Alat Tulis Kantor', short: 'ATK' },
  { id: 'paper', name: 'Kertas dan Cover', short: 'Kertas' },
  { id: 'printing', name: 'Bahan Cetak', short: 'Cetak' },
  { id: 'computer', name: 'Bahan Komputer', short: 'Komputer' },
  { id: 'office', name: 'Perabot dan Kebersihan', short: 'Perabot' },
  { id: 'meeting', name: 'Makanan dan Minuman Rapat', short: 'Konsumsi' },
  { id: 'travel', name: 'Perjalanan Dinas', short: 'Perjalanan' },
] as const;

export const UNIT_OPTIONS = [
  'pcs', 'buah', 'unit', 'set', 'paket', 'lusin', 'rim', 'box',
  'bungkus', 'botol', 'liter', 'ml', 'kg', 'gram', 'meter', 'cm',
  'roll', 'lembar', 'batang', 'pasang', 'karung', 'hari', 'orang', 'kegiatan',
] as const;

export type CategoryId = string;
export interface BudgetCategory {
  id: CategoryId;
  name: string;
  short: string;
}
export type ActivityStatus = 'Berjalan' | 'Selesai' | 'Draf';

export interface BudgetItem {
  id: string;
  categoryId: CategoryId;
  name: string;
  unit: string;
  plannedVolume: number;
  unitPrice: number;
  actualVolume: number;
  itemCode?: string;
  productType?: string;
  brand?: string;
  model?: string;
  specifications?: string;
  technicalNotes?: string;
  issueDescription?: string;
  followUp?: string;
}

export interface PurchaseRecord {
  id: string;
  budgetItemId: string;
  categoryId: CategoryId;
  name: string;
  specification: string;
  quantity: number;
  unitPrice: number;
  purchaseDate: string;
  supplier: string;
  reference: string;
  notes: string;
}

export interface ActivityLog {
  id: string;
  occurredAt: string;
  actor: string;
  action: string;
  summary: string;
  activityId?: string;
}

export interface Activity {
  id: string;
  code: string;
  name: string;
  program: string;
  fundingSource: string;
  fiscalYear: number;
  unit: string;
  location: string;
  status: ActivityStatus;
  items: BudgetItem[];
  monthlyRealization: Record<CategoryId, number[]>;
  manualMonthlyRealization?: Record<CategoryId, number[]>;
  purchaseRecords?: PurchaseRecord[];
  reportMonth?: number;
  signatoryName?: string;
  signatoryNip?: string;
  pptkName?: string;
  pptkNip?: string;
  updatedAt: string;
}

export interface WorkspaceData {
  activities: Activity[];
  categories?: BudgetCategory[];
  logs?: ActivityLog[];
}

export type ViewKey = 'dashboard' | 'activities' | 'realization' | 'expenses' | 'purchases' | 'monthly' | 'reports' | 'guide' | 'logs' | 'settings';

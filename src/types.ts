export const CATEGORY_OPTIONS = [
  { id: 'atk', name: 'Alat Tulis Kantor', short: 'ATK' },
  { id: 'paper', name: 'Kertas dan Cover', short: 'Kertas' },
  { id: 'printing', name: 'Bahan Cetak', short: 'Cetak' },
  { id: 'computer', name: 'Bahan Komputer', short: 'Komputer' },
  { id: 'office', name: 'Perabot dan Kebersihan', short: 'Perabot' },
  { id: 'meeting', name: 'Makanan dan Minuman Rapat', short: 'Konsumsi' },
  { id: 'travel', name: 'Perjalanan Dinas', short: 'Perjalanan' },
] as const;

export type CategoryId = (typeof CATEGORY_OPTIONS)[number]['id'];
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
  updatedAt: string;
}

export interface WorkspaceData {
  activities: Activity[];
}

export type ViewKey = 'dashboard' | 'activities' | 'realization' | 'expenses' | 'monthly' | 'reports' | 'settings';

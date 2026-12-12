import type { Activity, BudgetCategory, BudgetItem, PurchaseRecord } from '../types';

export type ActivityInput = Pick<
  Activity,
  'name' | 'code' | 'program' | 'fundingSource' | 'fiscalYear' | 'unit' | 'location' | 'status'
> & Pick<Activity, 'signatoryName' | 'signatoryNip' | 'pptkName' | 'pptkNip' | 'reportMonth'>;

export type BudgetItemInput = Omit<BudgetItem, 'id'>;
export type PurchaseRecordInput = Omit<PurchaseRecord, 'id'>;

const MAX_SAFE_AMOUNT = Number.MAX_SAFE_INTEGER;

export function isValidIsoDate(value: string): boolean {
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(value);
  if (!match) return false;
  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  const date = new Date(Date.UTC(year, month - 1, day));
  return date.getUTCFullYear() === year
    && date.getUTCMonth() === month - 1
    && date.getUTCDate() === day;
}

export function validateActivityInput(values: ActivityInput, existingCodes: readonly string[] = []): string | null {
  if (!values.name.trim()) return 'Nama kegiatan wajib diisi.';
  if (values.name.trim().length > 300) return 'Nama kegiatan maksimal 300 karakter.';
  if (!values.code.trim()) return 'Kode kegiatan wajib diisi.';
  if (values.code.trim().length > 100) return 'Kode kegiatan maksimal 100 karakter.';
  if (existingCodes.some((code) => code.trim().toLowerCase() === values.code.trim().toLowerCase())) {
    return 'Kode kegiatan sudah digunakan. Gunakan kode yang berbeda.';
  }
  if (values.program.length > 300) return 'Nama program maksimal 300 karakter.';
  if (!values.fundingSource.trim() || values.fundingSource.length > 80) return 'Sumber dana wajib diisi dan maksimal 80 karakter.';
  if (!Number.isInteger(values.fiscalYear) || values.fiscalYear < 2000 || values.fiscalYear > 2100) {
    return 'Tahun anggaran harus berupa bilangan bulat antara 2000 dan 2100.';
  }
  if (!values.unit.trim() || values.unit.length > 160) return 'Unit kerja wajib diisi dan maksimal 160 karakter.';
  if (values.location.length > 200) return 'Lokasi maksimal 200 karakter.';
  if (values.reportMonth !== undefined && (!Number.isInteger(values.reportMonth) || values.reportMonth < 0 || values.reportMonth > 11)) return 'Bulan laporan tidak valid.';
  for (const [label, value] of [['Nama pejabat', values.signatoryName], ['NIP pejabat', values.signatoryNip], ['Nama PPTK', values.pptkName], ['NIP PPTK', values.pptkNip]] as const) {
    if ((value ?? '').length > 160) return `${label} maksimal 160 karakter.`;
  }
  return null;
}

export function validateBudgetItemInput(
  values: BudgetItemInput,
  allowUnchangedLegacyFractionalPrice = false,
): string | null {
  if (!values.name.trim()) return 'Nama komponen wajib diisi.';
  if (values.name.trim().length > 300) return 'Nama komponen maksimal 300 karakter.';
  if (!values.unit.trim() || values.unit.length > 40) return 'Satuan wajib diisi dan maksimal 40 karakter.';
  if ((values.itemCode ?? '').length > 100) return 'Kode barang maksimal 100 karakter.';
  if ((values.productType ?? '').length > 120) return 'Jenis barang maksimal 120 karakter.';
  if ((values.brand ?? '').length > 120) return 'Merek maksimal 120 karakter.';
  if ((values.model ?? '').length > 120) return 'Model/tipe maksimal 120 karakter.';
  if ((values.specifications ?? '').length > 2000) return 'Spesifikasi maksimal 2.000 karakter.';
  if ((values.technicalNotes ?? '').length > 2000) return 'Catatan teknis maksimal 2.000 karakter.';
  if ((values.issueDescription ?? '').length > 2000) return 'Permasalahan maksimal 2.000 karakter.';
  if ((values.followUp ?? '').length > 2000) return 'Tindak lanjut maksimal 2.000 karakter.';
  if (!Number.isFinite(values.plannedVolume) || values.plannedVolume <= 0 || values.plannedVolume > MAX_SAFE_AMOUNT) {
    return 'Volume rencana harus lebih besar dari nol dan berada dalam batas angka yang aman.';
  }
  const hasValidMoneyAmount = Number.isSafeInteger(values.unitPrice)
    || (allowUnchangedLegacyFractionalPrice && Number.isFinite(values.unitPrice));
  if (!hasValidMoneyAmount || values.unitPrice < 0 || values.unitPrice > MAX_SAFE_AMOUNT) {
    return 'Harga satuan harus berupa rupiah bulat dan tidak boleh negatif.';
  }
  if (!Number.isFinite(values.actualVolume) || values.actualVolume < 0 || values.actualVolume > MAX_SAFE_AMOUNT) {
    return 'Volume aktual harus berupa angka nol atau lebih dan berada dalam batas aman.';
  }
  if (!Number.isFinite((values.actualVolume / values.plannedVolume) * 100)) {
    return 'Perbandingan volume aktual terhadap rencana terlalu besar untuk dihitung dengan aman.';
  }
  const budget = values.plannedVolume * values.unitPrice;
  if (!Number.isFinite(budget) || budget < 0 || budget > MAX_SAFE_AMOUNT) {
    return 'Hasil volume dikalikan harga satuan melebihi batas angka yang aman.';
  }
  return null;
}

export function validatePurchaseRecordInput(
  values: PurchaseRecordInput,
  activity: Activity,
): string | null {
  if (!values.name.trim()) return 'Nama barang pada transaksi wajib diisi.';
  if (values.name.trim().length > 300) return 'Nama barang maksimal 300 karakter.';
  if (values.specification.length > 2000) return 'Spesifikasi maksimal 2.000 karakter.';
  if (!Number.isFinite(values.quantity) || values.quantity <= 0 || values.quantity > MAX_SAFE_AMOUNT) {
    return 'Jumlah pembelian harus lebih besar dari nol.';
  }
  if (!Number.isSafeInteger(values.unitPrice) || values.unitPrice < 0 || values.unitPrice > MAX_SAFE_AMOUNT) {
    return 'Harga beli satuan harus berupa rupiah bulat dan tidak boleh negatif.';
  }
  if (!isValidIsoDate(values.purchaseDate)) {
    return 'Tanggal pembelian tidak valid.';
  }
  if (Number(values.purchaseDate.slice(0, 4)) !== activity.fiscalYear) {
    return `Tanggal transaksi harus berada pada tahun anggaran ${activity.fiscalYear}.`;
  }
  if (values.supplier.length > 200) return 'Nama penyedia maksimal 200 karakter.';
  if (values.reference.length > 120) return 'Nomor bukti maksimal 120 karakter.';
  if (values.notes.length > 1000) return 'Catatan transaksi maksimal 1.000 karakter.';
  if (values.categoryId.trim() === '') return 'Kategori transaksi wajib dipilih.';
  if (!values.budgetItemId.trim()) {
    return 'Pilih komponen anggaran agar transaksi baru dapat direkonsiliasi dengan pagu dan realisasi fisik.';
  }
  const item = activity.items.find((entry) => entry.id === values.budgetItemId);
  if (!item || item.categoryId !== values.categoryId) {
    return 'Komponen anggaran tidak cocok dengan kategori transaksi.';
  }
  if (item && values.specification !== item.unit) {
    return `Satuan transaksi harus sama dengan satuan komponen (${item.unit}).`;
  }
  const amount = values.quantity * values.unitPrice;
  if (!Number.isFinite(amount) || amount > MAX_SAFE_AMOUNT) return 'Total transaksi melebihi batas angka yang aman.';
  return null;
}

export function validateCategoryInput(
  values: Pick<BudgetCategory, 'name' | 'short'>,
  existing: readonly BudgetCategory[],
  editingId?: string,
): string | null {
  const name = values.name.trim();
  const short = values.short.trim();
  if (!name) return 'Nama kategori wajib diisi.';
  if (name.length > 120) return 'Nama kategori maksimal 120 karakter.';
  if (!short) return 'Nama singkat kategori wajib diisi.';
  if (short.length > 40) return 'Nama singkat maksimal 40 karakter.';
  if (existing.some((category) => category.id !== editingId && category.name.trim().toLowerCase() === name.toLowerCase())) {
    return 'Nama kategori sudah tersedia.';
  }
  return null;
}

/** Returns 0 for an intentionally cleared field and null for unsafe values. */
export function parseNonNegativeNumberInput(rawValue: string): number | null {
  if (rawValue.trim() === '') return 0;
  const parsed = Number(rawValue);
  if (!Number.isSafeInteger(parsed) || parsed < 0 || parsed > MAX_SAFE_AMOUNT) return null;
  return parsed;
}

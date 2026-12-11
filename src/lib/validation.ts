import type { Activity, BudgetItem } from '../types';

export type ActivityInput = Pick<
  Activity,
  'name' | 'code' | 'program' | 'fundingSource' | 'fiscalYear' | 'unit' | 'location' | 'status'
>;

export type BudgetItemInput = Omit<BudgetItem, 'id'>;

const MAX_SAFE_AMOUNT = Number.MAX_SAFE_INTEGER;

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

/** Returns 0 for an intentionally cleared field and null for unsafe values. */
export function parseNonNegativeNumberInput(rawValue: string): number | null {
  if (rawValue.trim() === '') return 0;
  const parsed = Number(rawValue);
  if (!Number.isSafeInteger(parsed) || parsed < 0 || parsed > MAX_SAFE_AMOUNT) return null;
  return parsed;
}

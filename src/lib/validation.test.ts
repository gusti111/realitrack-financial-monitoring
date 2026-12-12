import { describe, expect, it } from 'vitest';
import { isValidIsoDate, validateActivityInput, validateBudgetItemInput, validateCategoryInput, validatePurchaseRecordInput, parseNonNegativeNumberInput } from './validation';

const validActivity = {
  name: 'Laporan kinerja',
  code: 'ACT-2026-001',
  program: 'Program penunjang',
  fundingSource: 'APBD',
  fiscalYear: 2026,
  unit: 'Bagian Perencanaan',
  location: '',
  status: 'Draf' as const,
};

const validItem = {
  categoryId: 'atk' as const,
  name: 'Kertas A4',
  unit: 'Rim',
  plannedVolume: 10,
  unitPrice: 75000,
  actualVolume: 2,
};

describe('activity input validation', () => {
  it('accepts a valid activity and rejects duplicate codes case-insensitively', () => {
    expect(validateActivityInput(validActivity)).toBeNull();
    expect(validateActivityInput(validActivity, ['act-2026-001'])).toContain('sudah digunakan');
  });

  it('rejects blank names, invalid years, and missing units', () => {
    expect(validateActivityInput({ ...validActivity, name: '  ' })).toContain('Nama kegiatan');
    expect(validateActivityInput({ ...validActivity, fiscalYear: 1800 })).toContain('Tahun anggaran');
    expect(validateActivityInput({ ...validActivity, unit: '' })).toContain('Unit kerja');
  });
});

describe('budget item input validation', () => {
  it('accepts a valid item and rejects a zero or negative planned volume', () => {
    expect(validateBudgetItemInput(validItem)).toBeNull();
    expect(validateBudgetItemInput({ ...validItem, plannedVolume: 0 })).toContain('Volume rencana');
    expect(validateBudgetItemInput({ ...validItem, unitPrice: -1 })).toContain('Harga satuan');
  });

  it('rejects physical progress ratios that cannot be represented safely', () => {
    expect(validateBudgetItemInput({
      ...validItem,
      plannedVolume: Number.MIN_VALUE,
      actualVolume: Number.MAX_SAFE_INTEGER,
    })).toContain('Perbandingan volume');
  });

  it('rejects new fractional rupiah amounts but can preserve an unchanged legacy price', () => {
    const legacyPrice = { ...validItem, unitPrice: 125000.5 };
    expect(validateBudgetItemInput(legacyPrice)).toContain('rupiah bulat');
    expect(validateBudgetItemInput(legacyPrice, true)).toBeNull();
    expect(validateBudgetItemInput({ ...legacyPrice, unitPrice: 125001 }, true)).toBeNull();
  });

  it('allows fractional physical volumes with whole-rupiah unit prices', () => {
    expect(validateBudgetItemInput({ ...validItem, plannedVolume: 1.5, unitPrice: 1001 })).toBeNull();
  });

  it('rejects non-finite inputs and multiplication overflow', () => {
    expect(validateBudgetItemInput({ ...validItem, unitPrice: Number.POSITIVE_INFINITY })).toContain('Harga satuan');
    expect(validateBudgetItemInput({ ...validItem, plannedVolume: 1e12, unitPrice: 1e12 })).toContain('melebihi batas');
  });
});

describe('monthly numeric input', () => {
  it('treats a cleared field as zero and parses valid amounts', () => {
    expect(parseNonNegativeNumberInput('')).toBe(0);
    expect(parseNonNegativeNumberInput('125000')).toBe(125000);
  });

  it('rejects negative, fractional, non-finite, and unsafe values', () => {
    expect(parseNonNegativeNumberInput('-1')).toBeNull();
    expect(parseNonNegativeNumberInput('12.5')).toBeNull();
    expect(parseNonNegativeNumberInput('Infinity')).toBeNull();
    expect(parseNonNegativeNumberInput('1e30')).toBeNull();
  });
});


describe('purchase and category validation', () => {
  const activity = {
    id: 'activity-1',
    code: validActivity.code,
    name: validActivity.name,
    program: validActivity.program,
    fundingSource: validActivity.fundingSource,
    fiscalYear: 2026,
    unit: validActivity.unit,
    location: '',
    status: 'Berjalan' as const,
    items: [{ id: 'item-1', ...validItem }],
    monthlyRealization: { atk: Array(12).fill(0) },
    updatedAt: new Date().toISOString(),
  };

  const purchase = {
    budgetItemId: 'item-1',
    categoryId: 'atk',
    name: 'Kertas A4',
    specification: 'Rim',
    quantity: 2,
    unitPrice: 75_000,
    purchaseDate: '2026-04-12',
    supplier: 'Penyedia',
    reference: 'KW-001',
    notes: '',
  };

  it('accepts valid purchase details and enforces the selected activity year', () => {
    expect(validatePurchaseRecordInput(purchase, activity)).toBeNull();
    expect(validatePurchaseRecordInput({ ...purchase, purchaseDate: '2025-04-12' }, activity)).toContain('tahun anggaran');
  });

  it('rejects impossible calendar dates while accepting leap days', () => {
    expect(isValidIsoDate('2026-02-31')).toBe(false);
    expect(isValidIsoDate('2026-04-31')).toBe(false);
    expect(isValidIsoDate('2024-02-29')).toBe(true);
    expect(isValidIsoDate('2025-02-29')).toBe(false);
    expect(validatePurchaseRecordInput({ ...purchase, purchaseDate: '2026-02-31' }, activity)).toContain('Tanggal pembelian');
  });

  it('requires linked purchase records to use the budget item unit', () => {
    const linkedPurchase = { ...purchase, budgetItemId: activity.items[0]!.id, categoryId: activity.items[0]!.categoryId, specification: 'liter' };
    expect(validatePurchaseRecordInput(linkedPurchase, activity)).toContain('Satuan transaksi harus sama');
  });

  it('rejects new purchases that do not select a budget component', () => {
    expect(validatePurchaseRecordInput({ ...purchase, budgetItemId: '' }, activity)).toContain('Pilih komponen anggaran');
  });

  it('rejects purchase records that point to a category mismatch', () => {
    expect(validatePurchaseRecordInput({ ...purchase, categoryId: 'paper' }, activity)).toContain('tidak cocok');
  });

  it('rejects duplicate and missing category names', () => {
    const categories = [{ id: 'atk', name: 'Alat Tulis Kantor', short: 'ATK' }];
    expect(validateCategoryInput({ name: '  ', short: 'X' }, categories)).toContain('wajib diisi');
    expect(validateCategoryInput({ name: 'Alat Tulis Kantor', short: 'ATK' }, categories)).toContain('sudah tersedia');
    expect(validateCategoryInput({ name: 'Konsumsi Rapat', short: 'Rapat' }, categories)).toBeNull();
  });
});

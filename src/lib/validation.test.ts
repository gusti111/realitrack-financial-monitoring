import { describe, expect, it } from 'vitest';
import { validateActivityInput, validateBudgetItemInput, parseNonNegativeNumberInput } from './validation';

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

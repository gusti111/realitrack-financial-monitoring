import { describe, expect, it } from 'vitest';
import ExcelJS from 'exceljs-community';
import { freshDemoWorkspace } from '../data/demo';
import { buildExcelWorkbook } from './excel';

describe('Excel workbook export', () => {
  it('creates a real XLSX workbook with the guide, data, and formula sheets', async () => {
    const bytes = await buildExcelWorkbook(freshDemoWorkspace());

    expect(bytes[0]).toBe(0x50);
    expect(bytes[1]).toBe(0x4b);

    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(bytes.buffer as ArrayBuffer);

    expect(workbook.worksheets.map((sheet) => sheet.name)).toEqual([
      'Petunjuk',
      'Ringkasan',
      'Data Kegiatan',
      'Rincian Anggaran',
      'Transaksi Pembelian',
      'Input Bulanan',
      'Realisasi Bulanan',
      'Rekapitulasi',
      'Riwayat Aktivitas',
    ]);

    const detail = workbook.getWorksheet('Rincian Anggaran');
    const totalFormula = detail?.getCell(5, 13).value as { formula?: string } | undefined;
    expect(totalFormula?.formula).toBe('J5*L5');

    const monthly = workbook.getWorksheet('Realisasi Bulanan');
    const monthlyFormula = monthly?.getCell(5, 6).value as { formula?: string } | undefined;
    expect(monthlyFormula?.formula).toContain('COUNTIFS');
    expect(monthlyFormula?.formula).toContain('SUMIFS');

    const transactions = workbook.getWorksheet('Transaksi Pembelian');
    const transactionFormula = transactions?.getCell(5, 11).value as { formula?: string } | undefined;
    expect(transactionFormula?.formula).toContain('H5*J5');
    expect(transactions?.getCell(5, 6).value).toBe('Monitor LED 24 inci');
  });

  it('creates a valid minimal workbook when a workspace has no activities', async () => {
    const bytes = await buildExcelWorkbook({ activities: [] });
    expect(bytes[0]).toBe(0x50);
    expect(bytes[1]).toBe(0x4b);
    expect(bytes.byteLength).toBeGreaterThan(1000);
  });
});

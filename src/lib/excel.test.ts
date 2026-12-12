import { describe, expect, it } from 'vitest';
import ExcelJS from 'exceljs-community';
import { freshDemoWorkspace } from '../data/demo';
import { CATEGORY_OPTIONS } from '../types';
import { buildExcelWorkbook, buildMonthlyExcelWorkbook } from './excel';

describe('Excel workbook export', () => {
  it('creates a real XLSX workbook with populated demo sheets and purchase history', async () => {
    const bytes = await buildExcelWorkbook(freshDemoWorkspace());

    expect(bytes[0]).toBe(0x50);
    expect(bytes[1]).toBe(0x4b);

    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(bytes.buffer as ArrayBuffer);

    expect(workbook.worksheets.map((sheet) => sheet.name)).toEqual([
      'Ringkasan',
      'Petunjuk',
      'Data Kegiatan',
      'Rincian Anggaran',
      'Rincian ATK',
      'Rincian Kertas',
      'Rincian Cetak',
      'Rincian Komputer',
      'Rincian Perabot',
      'Rincian Konsumsi',
      'Rincian Perjalanan',
      'Transaksi Pembelian',
      'Input Bulanan',
      'Realisasi Bulanan',
      'Rekapitulasi 3-6-12 Bulan',
      'Database Bulanan',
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
    const populatedTransactions = transactions
      ? Array.from({ length: transactions.rowCount - 4 }, (_, index) => transactions.getCell(index + 5, 1).value)
        .filter((value) => value !== null && value !== undefined && value !== '')
      : [];
    expect(populatedTransactions.length).toBe(36);
    expect(transactions?.getCell(5, 6).value).toBeTruthy();
    const atkDetails = workbook.getWorksheet('Rincian ATK');
    expect(atkDetails?.getCell(5, 1).value).toBe('PRG-001/2026');
    expect(atkDetails?.getCell(5, 5).value).toBe('Paket alat tulis administrasi');
    expect(atkDetails?.getCell(5, 10).value).toBeTruthy();
    const travelDetails = workbook.getWorksheet('Rincian Perjalanan');
    expect(travelDetails?.getCell(5, 5).value).toBeTruthy();

    const logs = workbook.getWorksheet('Riwayat Aktivitas');
    expect(logs?.getCell(5, 1).value).toBeTruthy();

    const titleFont = workbook.getWorksheet('Ringkasan')?.getCell(1, 1).font;
    expect(titleFont?.name).toBe('Aptos');
    expect(titleFont?.size).toBeGreaterThanOrEqual(18);

    const database = workbook.getWorksheet('Database Bulanan');
    expect(database).toBeTruthy();
    expect(database?.getCell(5, 1).value).toBe('Kode kegiatan');
    expect(database?.getCell(5, 6).value).toBe('Januari');
    expect(database?.getCell(5, 17).value).toBe('Desember');
    expect(database?.getCell(6, 1).value).toBe('PRG-001/2026');
    expect(database?.getCell(6, 4).value).toBe('Alat Tulis Kantor');
    const januaryCell = database?.getCell(6, 6).value as { formula?: string; result?: number } | undefined;
    expect(januaryCell?.formula).toContain("'Realisasi Bulanan'!F5");
    expect(januaryCell?.result).toBe(350000);
    const annualCell = database?.getCell(6, 18).value as { formula?: string; result?: number } | undefined;
    expect(annualCell?.result).toBe(2310000);
    expect(database?.getCell(27, 4).value).toBe('TOTAL REALISASI PER BULAN');

    const periodic = workbook.getWorksheet('Rekapitulasi 3-6-12 Bulan');
    expect(periodic).toBeTruthy();
    expect(periodic?.getCell(4, 6).value).toBe('PERHITUNGAN SETIAP 3 BULAN (TRIWULAN)');
    expect(periodic?.getCell(5, 6).value).toBe('Triwulan I (Jan–Mar)');
    const q1 = periodic?.getCell(6, 6).value as { formula?: string; result?: number } | undefined;
    expect(q1?.formula).toContain("'Realisasi Bulanan'!F5:H5");
    expect(q1?.result).toBe(770000);
    const yearly = periodic?.getCell(6, 12).value as { formula?: string; result?: number } | undefined;
    expect(yearly?.result).toBe(2310000);

  });

  it('exports only the selected activity month with category recap and transaction details', async () => {
    const activity = freshDemoWorkspace().activities[2]!;
    const bytes = await buildMonthlyExcelWorkbook(activity, CATEGORY_OPTIONS, 10);

    expect(bytes[0]).toBe(0x50);
    expect(bytes[1]).toBe(0x4b);

    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(bytes.buffer as ArrayBuffer);

    expect(workbook.worksheets.map((sheet) => sheet.name)).toEqual([
      'Ringkasan Bulanan',
      'Rincian Kategori',
      'Transaksi Bulanan',
    ]);

    const categorySheet = workbook.getWorksheet('Rincian Kategori');
    expect(categorySheet?.getCell(5, 1).value).toBeTruthy();

    const transactions = workbook.getWorksheet('Transaksi Bulanan');
    const transactionNames = [transactions?.getCell(5, 3).value, transactions?.getCell(6, 3).value];
    expect(transactionNames).toEqual(['Kursi kerja ergonomis', 'Pencetakan dokumen kegiatan']);
    expect(transactions?.rowCount).toBe(6);
    expect(workbook.getWorksheet('Ringkasan Bulanan')?.getCell(4, 2).value).toBe(activity.name);
    const absorption = workbook.getWorksheet('Ringkasan Bulanan')?.getCell(8, 9).value as { formula?: string } | undefined;
    expect(absorption?.formula).toBe('IFERROR(E8/A8,0)');
  });

  it('rejects a month index outside the calendar year', async () => {
    const activity = freshDemoWorkspace().activities[0]!;
    await expect(buildMonthlyExcelWorkbook(activity, CATEGORY_OPTIONS, 12)).rejects.toThrow(RangeError);
  });

  it('creates a valid minimal workbook when a workspace has no activities', async () => {
    const bytes = await buildExcelWorkbook({ activities: [] });
    expect(bytes[0]).toBe(0x50);
    expect(bytes[1]).toBe(0x4b);
    expect(bytes.byteLength).toBeGreaterThan(1000);
  });
});

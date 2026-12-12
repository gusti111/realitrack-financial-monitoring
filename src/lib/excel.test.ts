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
      'Realisasi Tidak Teralokasi',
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
    const categoryFormula = transactions?.getCell(5, 3).value as { formula?: string } | undefined;
    expect(categoryFormula?.formula).toContain('MATCH($A5&"|"&$D5');
    expect(transactions?.getCell(5, 4).dataValidation?.type).toBe('list');
    expect(transactions?.getCell(5, 4).dataValidation?.formulae?.[0]).toContain('INDIRECT');
    const atkDetails = workbook.getWorksheet('Rincian ATK');
    const atkCode = atkDetails?.getCell(5, 1).value as { formula?: string; result?: string } | undefined;
    const atkName = atkDetails?.getCell(5, 5).value as { formula?: string; result?: string } | undefined;
    const atkTotal = atkDetails?.getCell(5, 10).value as { formula?: string; result?: number } | undefined;
    expect(atkCode?.formula).toContain("'Transaksi Pembelian'!$A$5");
    expect(atkCode?.result).toBe('PRG-001/2026');
    expect(atkName?.formula).toContain("'Transaksi Pembelian'!$F$5");
    expect(atkName?.result).toBe('Paket alat tulis administrasi');
    expect(atkTotal?.formula).toContain("'Transaksi Pembelian'!$K$5");
    expect(atkTotal?.result).toBeGreaterThan(0);
    expect(atkDetails?.getColumn(20).hidden).toBe(true);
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

    const unallocated = workbook.getWorksheet('Realisasi Tidak Teralokasi');
    expect(unallocated).toBeTruthy();
    const unallocatedFormula = unallocated?.getCell(5, 9).value as { formula?: string } | undefined;
    expect(unallocatedFormula?.formula).toContain('COUNTIFS');
    const unallocatedTotalRow = unallocated!.rowCount;
    expect((unallocated?.getCell(unallocatedTotalRow, 9).value as { formula?: string } | undefined)?.formula).toContain('SUM(I5:I');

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
      'Sumber Tidak Tertaut',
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
    expect(workbook.getWorksheet('Ringkasan Bulanan')?.getCell(2, 1).value).toBeTruthy();
    expect(workbook.getWorksheet('Ringkasan Bulanan')?.getCell(1, 1).value).toBe('REALITRACK | LAPORAN REALISASI BULANAN');
  });


  it('keeps historical unlinked purchases visible and reconciles their values in the annual workbook', async () => {
    const workspace = freshDemoWorkspace();
    const activity = workspace.activities[0]!;
    const item = activity.items[0]!;
    activity.purchaseRecords = [
      ...(activity.purchaseRecords ?? []),
      {
        id: 'legacy-unlinked-test',
        budgetItemId: 'missing-budget-item',
        categoryId: item.categoryId,
        name: 'Transaksi lama belum tertaut',
        specification: item.unit,
        quantity: 2,
        unitPrice: 1_500,
        purchaseDate: `${activity.fiscalYear}-12-01`,
        supplier: 'Penyedia uji',
        reference: 'OLD-RECON-01',
        notes: 'Data historis untuk uji rekonsiliasi',
      },
    ];

    const bytes = await buildExcelWorkbook(workspace);
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(bytes.buffer as ArrayBuffer);

    const master = workbook.getWorksheet('Transaksi Pembelian')!;
    const legacyRow = Array.from({ length: master.rowCount - 4 }, (_, index) => index + 5)
      .find((row) => master.getCell(row, 6).value === 'Transaksi lama belum tertaut');
    expect(legacyRow).toBeTruthy();

    const reconciliation = workbook.getWorksheet('Realisasi Tidak Teralokasi')!;
    const matchingRow = Array.from({ length: reconciliation.rowCount - 5 }, (_, index) => index + 5)
      .find((row) => (reconciliation.getCell(row, 8).value as { result?: string } | undefined)?.result === 'Transaksi lama belum tertaut');
    expect(matchingRow).toBeTruthy();
    const reconciledAmount = reconciliation.getCell(matchingRow!, 9).value as { formula?: string; result?: number };
    expect(reconciledAmount.formula).toContain("'Transaksi Pembelian'!$K$");
    expect(reconciledAmount.result).toBe(3_000);
  });

  it('exports only valid positive-quantity transactions and labels the monthly source sheet', async () => {
    const activity = freshDemoWorkspace().activities[0]!;
    const item = activity.items[0]!;
    activity.purchaseRecords = [
      ...(activity.purchaseRecords ?? []),
      {
        id: 'legacy-monthly-zero',
        budgetItemId: '',
        categoryId: item.categoryId,
        name: 'Transaksi nol tidak boleh dihitung',
        specification: item.unit,
        quantity: 0,
        unitPrice: 50_000,
        purchaseDate: `${activity.fiscalYear}-12-05`,
        supplier: '',
        reference: 'ZERO-01',
        notes: '',
      },
      {
        id: 'legacy-monthly-unlinked',
        budgetItemId: 'missing-item',
        categoryId: item.categoryId,
        name: 'Pembelian lama tanpa tautan',
        specification: item.unit,
        quantity: 1,
        unitPrice: 25_000,
        purchaseDate: `${activity.fiscalYear}-12-06`,
        supplier: '',
        reference: 'UNLINKED-01',
        notes: '',
      },
    ];
    const bytes = await buildMonthlyExcelWorkbook(activity, CATEGORY_OPTIONS, 11);
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(bytes.buffer as ArrayBuffer);

    const transactions = workbook.getWorksheet('Transaksi Bulanan')!;
    const names = Array.from({ length: transactions.rowCount - 4 }, (_, index) => transactions.getCell(index + 5, 3).value);
    expect(names).toContain('Pembelian lama tanpa tautan');
    expect(names).not.toContain('Transaksi nol tidak boleh dihitung');

    const source = workbook.getWorksheet('Sumber Tidak Tertaut')!;
    const legacyRow = Array.from({ length: source.rowCount - 4 }, (_, index) => index + 5)
      .find((row) => source.getCell(row, 4).value === 'Pembelian lama tanpa tautan');
    expect(legacyRow).toBeTruthy();
    expect(source.getCell(legacyRow!, 8).value).toBe(25_000);
    expect(source.getCell(1, 1).value).toBe('Sumber Tidak Tertaut');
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

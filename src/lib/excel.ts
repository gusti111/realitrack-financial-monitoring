import ExcelJS, { type Worksheet, type Workbook } from 'exceljs-community';
import { activityMetrics, activityRealizationBreakdown, categoryMetrics, itemActualVolume, itemBudget, itemRealizedAmount, purchaseAmount, workspaceCategoryMetrics, workspaceMetrics } from './metrics';
import { getWorkspaceCategories } from './storage';
import { formatMonth } from './format';
import type { Activity, BudgetCategory, WorkspaceData } from '../types';

const HEADER_ROW = 4;
const FIRST_DATA_ROW = HEADER_ROW + 1;
const TRANSACTION_BUFFER_ROWS = 500;

const palette = {
  navy: '14283D',
  navySoft: '203D55',
  teal: '0F766E',
  tealSoft: 'DDF1EE',
  blue: 'E8EFF6',
  blueText: '294B63',
  lightBlue: 'EDF4F8',
  gold: 'C6A66B',
  goldSoft: 'F6F0E3',
  input: 'FFF5DE',
  green: 'E5F2EB',
  greenText: '25624D',
  red: 'FBE8E6',
  line: 'D6E0E8',
  white: 'FFFFFF',
  muted: '647487',
  ink: '243447',
  stripe: 'F5F8FA',
};

const currencyFormat = '"Rp" #,##0;[Red]("Rp" #,##0);-';
const numberFormat = '#,##0.##;[Red](#,##0.##);-';
const percentFormat = '0.0%';
type CategoryRow = { activity: Activity; category: BudgetCategory; monthly: number[]; budget: number };

function addTitle(sheet: Worksheet, title: string, subtitle: string, columnCount: number): void {
  sheet.mergeCells(1, 1, 1, columnCount);
  const titleCell = sheet.getCell(1, 1);
  titleCell.value = title;
  titleCell.font = { name: 'Aptos', size: 20, bold: true, color: { argb: palette.white } };
  titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.navy } };
  titleCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  titleCell.border = { bottom: { style: 'medium', color: { argb: palette.teal } } };
  sheet.getRow(1).height = 38;

  sheet.mergeCells(2, 1, 2, columnCount);
  const subtitleCell = sheet.getCell(2, 1);
  subtitleCell.value = subtitle;
  subtitleCell.font = { name: 'Aptos', size: 10, color: { argb: palette.muted } };
  subtitleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.blue } };
  subtitleCell.alignment = { vertical: 'middle', wrapText: true, indent: 1 };
  sheet.getRow(2).height = 25;
  sheet.addRow([]);
  sheet.getRow(3).height = 8;
}

function createDataSheet(
  workbook: Workbook,
  name: string,
  title: string,
  subtitle: string,
  headers: string[],
  widths: number[],
): Worksheet {
  const sheet = workbook.addWorksheet(name);
  sheet.columns = widths.map((width) => ({ width }));
  addTitle(sheet, title, subtitle, headers.length);
  const header = sheet.addRow(headers);
  header.height = 32;
  header.eachCell((cell) => {
    cell.font = { name: 'Aptos', size: 9, bold: true, color: { argb: palette.white } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.navy } };
    cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
    cell.border = { bottom: { style: 'thin', color: { argb: palette.white } } };
  });
  sheet.views = [{ state: 'frozen', ySplit: HEADER_ROW, xSplit: headers.length >= 10 ? 2 : 0, showGridLines: false, zoomScale: headers.length >= 10 ? 80 : 90 }];
  sheet.pageSetup = {
    orientation: 'landscape',
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0,
    paperSize: 9,
    margins: { left: 0.25, right: 0.25, top: 0.5, bottom: 0.5, header: 0.2, footer: 0.2 },
  };
  sheet.properties.defaultRowHeight = 19;
  return sheet;
}

function uniqueWorksheetName(workbook: Workbook, preferred: string): string {
  const base = String(preferred || 'Rincian')
    .replace(/[\\\/:*?\[\]]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .replace(/^'+|'+$/g, '')
    .slice(0, 31) || 'Rincian';
  let candidate = base;
  let sequence = 2;
  while (workbook.worksheets.some((sheet) => sheet.name.toLowerCase() === candidate.toLowerCase())) {
    const suffix = ' (' + sequence++ + ')';
    candidate = base.slice(0, 31 - suffix.length).trim() + suffix;
  }
  return candidate;
}

function createGroupedDataSheet(
  workbook: Workbook,
  name: string,
  title: string,
  subtitle: string,
  headers: string[],
  widths: number[],
  groups: Array<{ label: string; start: number; end: number }>,
): Worksheet {
  const sheet = workbook.addWorksheet(name);
  sheet.columns = widths.map((width) => ({ width }));
  addTitle(sheet, title, subtitle, headers.length);

  const groupRow = sheet.getRow(4);
  groupRow.height = 25;
  groups.forEach((group) => {
    if (group.end > group.start) sheet.mergeCells(4, group.start, 4, group.end);
    const cell = sheet.getCell(4, group.start);
    cell.value = group.label;
    cell.font = { name: 'Aptos', size: 9, bold: true, color: { argb: palette.white } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.teal } };
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    cell.border = { bottom: { style: 'medium', color: { argb: palette.gold } } };
  });

  const header = sheet.addRow(headers);
  header.height = 38;
  header.eachCell((cell) => {
    cell.font = { name: 'Aptos', size: 9, bold: true, color: { argb: palette.white } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.navySoft } };
    cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
    cell.border = { bottom: { style: 'medium', color: { argb: palette.gold } } };
  });

  sheet.views = [{ state: 'frozen', ySplit: 5, xSplit: 4, showGridLines: false, zoomScale: 80 }];
  sheet.pageSetup = {
    orientation: 'landscape',
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0,
    paperSize: 9,
    margins: { left: 0.25, right: 0.25, top: 0.5, bottom: 0.5, header: 0.2, footer: 0.2 },
  };
  sheet.properties.defaultRowHeight = 21;
  sheet.properties.tabColor = { argb: palette.teal };
  return sheet;
}

function styleGroupedTotalRow(sheet: Worksheet, rowNumber: number, columnCount: number): void {
  const row = sheet.getRow(rowNumber);
  row.height = 26;
  row.eachCell({ includeEmpty: true }, (cell, column) => {
    cell.font = { name: 'Aptos', size: 10, bold: true, color: { argb: palette.navy } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
    cell.alignment = { vertical: 'middle', horizontal: column >= 5 ? 'right' : 'left', wrapText: true };
    cell.border = { top: { style: 'medium', color: { argb: palette.teal } } };
  });
  for (let column = 1; column <= columnCount; column += 1) {
    if (row.getCell(column).value === null) row.getCell(column).value = '';
  }
}

function styleRows(
  sheet: Worksheet,
  startRow: number,
  endRow: number,
  options: {
    inputColumns?: number[];
    formulaColumns?: number[];
    currencyColumns?: number[];
    percentColumns?: number[];
    numberColumns?: number[];
    dateColumns?: number[];
    wrapColumns?: number[];
  } = {},
): void {
  for (let rowNumber = startRow; rowNumber <= endRow; rowNumber += 1) {
    const row = sheet.getRow(rowNumber);
    row.eachCell({ includeEmpty: true }, (cell, column) => {
      cell.font = { name: 'Aptos', size: 9, color: { argb: '202B40' } };
      cell.alignment = {
        vertical: 'middle',
        wrapText: options.wrapColumns?.includes(column) ?? false,
      };
      cell.border = { bottom: { style: 'hair', color: { argb: palette.line } } };
      if (options.inputColumns?.includes(column)) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.input } };
      } else if (options.formulaColumns?.includes(column)) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.lightBlue } };
      } else if (rowNumber % 2 === 0) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.stripe } };
      }
      if (options.currencyColumns?.includes(column)) cell.numFmt = currencyFormat;
      if (options.percentColumns?.includes(column)) cell.numFmt = percentFormat;
      if (options.numberColumns?.includes(column)) cell.numFmt = numberFormat;
      if (options.dateColumns?.includes(column)) cell.numFmt = 'dd/mm/yyyy';
    });
  }
}

function setFormula(sheet: Worksheet, row: number, column: number, formula: string, result: number | string): void {
  sheet.getCell(row, column).value = { formula, result };
}

function addFilter(sheet: Worksheet, columnCount: number, endRow: number): void {
  sheet.autoFilter = {
    from: { row: HEADER_ROW, column: 1 },
    to: { row: Math.max(HEADER_ROW, endRow), column: columnCount },
  };
}

function excelDate(value: string): Date | string {
  const date = new Date(`${value}T00:00:00.000Z`);
  return Number.isNaN(date.getTime()) ? value : date;
}

function categoryRowsFor(data: WorkspaceData, categories: readonly BudgetCategory[]): CategoryRow[] {
  return data.activities.flatMap((activity) =>
    categoryMetrics(activity, categories).map((metric) => ({
      activity,
      category: categories.find((entry) => entry.id === metric.categoryId) ?? { id: metric.categoryId, name: metric.name, short: metric.name },
      monthly: metric.monthly,
      budget: metric.budget,
    })),
  );
}

function addInstructionSheet(workbook: Workbook): void {
  const sheet = workbook.addWorksheet('Petunjuk');
  sheet.columns = [{ width: 28 }, { width: 100 }];
  addTitle(sheet, 'PETUNJUK PENGGUNAAN WORKBOOK REALITRACK', 'Workbook Excel untuk membaca, memeriksa, dan melanjutkan pencatatan anggaran serta realisasi.', 2);
  const rows = [
    ['LANGKAH', 'CARA MENGGUNAKAN'],
    ['1. Mulai dari Ringkasan', 'Lihat jumlah kegiatan, jumlah komponen, pagu, realisasi, sisa anggaran, dan tren serapan. Ringkasan menggunakan rumus yang terhubung ke lembar data.'],
    ['2. Data Kegiatan', 'Satu baris mewakili satu kegiatan. Jumlah komponen, pagu, realisasi, sisa, serapan, dan progres fisik dihitung otomatis.'],
    ['3. Rincian Anggaran', 'Periksa volume rencana, harga satuan, pagu komponen, realisasi pembelian, volume aktual, sisa pagu, dan progres fisik.'],
    ['4. Transaksi Pembelian', 'Ini adalah lembar sumber transaksi utama pada salinan workbook. Untuk transaksi baru, isi kode kegiatan, tanggal, ID komponen, nama barang/jasa, jumlah, harga satuan, penyedia, dan bukti. Kategori, nama komponen, satuan, serta total dihitung atau ditarik dari komponen yang dipilih. Transaksi baru harus tertaut ke komponen.'],
    ['5. Rincian per Kategori', 'Setiap lembar kategori merupakan tampilan formula yang membaca Transaksi Pembelian. Perubahan transaksi yang ada akan tercermin di sini; baris transaksi baru dapat muncul selama masih dalam kapasitas input yang disediakan.'],
    ['6. Rincian Tidak Teralokasi', 'Menampilkan transaksi lama yang belum tertaut serta realisasi manual kategori-bulan. Nilai yang dihitung di lembar ini menjelaskan selisih antara total realisasi dan jumlah pembelian yang tertaut pada Rincian Anggaran.'],
    ['7. Input Bulanan', 'Berisi realisasi manual dari workspace. Nilai ini hanya menjadi fallback apabila tidak ada transaksi valid pada kategori dan bulan yang sama.'],
    ['8. Realisasi Bulanan', 'Rumus mengutamakan transaksi dengan jumlah lebih dari nol pada bulan/kategori terkait. Baris transaksi yang belum lengkap atau jumlahnya nol tidak menonaktifkan realisasi manual.'],
    ['9. Database Bulanan', 'Matriks Januari–Desember untuk setiap kombinasi kegiatan dan kategori. Nilai bulanan terhubung ke Realisasi Bulanan dan baris terakhir menjumlahkan seluruh kegiatan.'],
    ['10. Rekapitulasi 3-6-12 Bulan', 'Rekap per kegiatan dan kategori untuk Triwulan I–IV, Semester I–II, total tahunan, persentase serapan, dan sisa pagu.'],
    ['Warna kuning', 'Sel input yang dapat diisi atau disesuaikan pengguna.'],
    ['Warna biru muda', 'Sel rumus. Hindari menimpa rumus bila ingin perhitungan otomatis tetap berjalan.'],
    ['Warna hijau muda', 'Ringkasan atau hasil total.'],
    ['Referensi struktur', 'Pola Database Bulanan dan Rekapitulasi Triwulan/Semester/Tahunan mengadaptasi REALKU — Apriyandi04/WEB-Realisasi_Keuangan. Model data dan rumus tetap mengikuti RealiTrack.'],
    ['Penting', 'File Excel adalah salinan laporan. Perubahan di workbook tidak otomatis dikirim kembali ke aplikasi. Gunakan ekspor JSON untuk mencadangkan dan memulihkan workspace.'],
    ['Kapasitas transaksi', `Disediakan ${TRANSACTION_BUFFER_ROWS} baris input transaksi tambahan dan kapasitas tampilan per kategori yang mengikuti lembar sumber. Jika kapasitas transaksi perlu ditambah, sisipkan baris di dalam rentang input utama agar rumus, validasi, dan referensi rentang ikut menyesuaikan.`],
    ['Jenis workbook', 'Workbook tahunan adalah salinan kerja mandiri pada saat ekspor. Transaksi Pembelian dan Input Bulanan dapat diedit di Excel, tetapi perubahan tidak dikirim kembali ke aplikasi. Ekspor bulanan adalah SNAPSHOT satu periode, bukan template dinamis.'],
    ['Aturan rekonsiliasi', 'Total realisasi terdiri dari pembelian tertaut, transaksi lama yang belum tertaut, dan realisasi manual fallback. Jumlah pembelian tertaut ada di Rincian Anggaran; komponen yang belum tertaut dan manual dijelaskan di Rincian Tidak Teralokasi. Nilai manual pada kategori-bulan yang sudah memiliki transaksi tidak dihitung dua kali.'],
    ['Catatan perhitungan', 'Realisasi fisik adalah rata-rata sederhana persentase volume setiap komponen, sesuai perhitungan aplikasi. Periksa kembali aturan pelaporan instansi sebelum digunakan untuk keperluan resmi.'],
  ];
  for (const row of rows) sheet.addRow(row);
  sheet.getRow(4).eachCell((cell) => {
    cell.font = { name: 'Aptos', size: 9, bold: true, color: { argb: palette.white } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.navy } };
    cell.alignment = { vertical: 'middle', horizontal: 'center' };
  });
  for (let index = 5; index <= sheet.rowCount; index += 1) {
    const row = sheet.getRow(index);
    row.height = 36;
    row.eachCell((cell, col) => {
      cell.font = { name: 'Aptos', size: 10, bold: col === 1, color: { argb: palette.ink } };
      cell.alignment = { vertical: 'middle', wrapText: true };
      cell.border = { bottom: { style: 'thin', color: { argb: palette.line } } };
      if (col === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.blue } };
    });
  }
  sheet.views = [{ state: 'frozen', ySplit: 4 }];
  sheet.pageSetup = { orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };
}


export async function buildMonthlyExcelWorkbook(
  activity: Activity,
  categories: readonly BudgetCategory[],
  monthIndex: number,
): Promise<Uint8Array> {
  if (!Number.isInteger(monthIndex) || monthIndex < 0 || monthIndex > 11) {
    throw new RangeError('Bulan laporan harus berada di antara Januari dan Desember.');
  }

  const categorySummary = categoryMetrics(activity, categories);
  const metrics = activityMetrics(activity, categories);
  const monthTotal = categorySummary.reduce((total, category) => total + (category.monthly[monthIndex] ?? 0), 0);
  const cumulativeTotal = categorySummary.reduce(
    (total, category) => total + category.monthly.slice(0, monthIndex + 1).reduce((sum, amount) => sum + amount, 0),
    0,
  );
  const purchases = (activity.purchaseRecords ?? [])
    .filter((purchase) => {
      const date = new Date(purchase.purchaseDate + 'T00:00:00');
      return !Number.isNaN(date.getTime()) && date.getFullYear() === activity.fiscalYear && date.getMonth() === monthIndex;
    })
    .sort((left, right) => left.purchaseDate.localeCompare(right.purchaseDate));

  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'RealiTrack';
  workbook.subject = 'Laporan realisasi anggaran bulanan';
  workbook.title = 'RealiTrack - Laporan Bulanan ' + activity.code;
  workbook.company = 'RealiTrack';
  workbook.created = new Date();
  workbook.modified = new Date();
  workbook.calcProperties.fullCalcOnLoad = true;

  const summary = workbook.addWorksheet('Ringkasan Bulanan');
  summary.columns = [30, 23, 22, 23, 20, 20, 20, 20, 18, 18].map((width) => ({ width }));
  addTitle(
    summary,
    'REALITRACK | LAPORAN REALISASI BULANAN',
    'SNAPSHOT satu periode — salinan data pada saat ekspor, bukan template kerja dinamis.',
    10,
  );
  summary.addRow(['Nama kegiatan', activity.name, 'Bulan laporan', formatMonth(monthIndex)]);
  summary.addRow(['Kode kegiatan', activity.code, 'Tahun anggaran', activity.fiscalYear]);
  summary.getRow(4).height = 27;
  summary.getRow(5).height = 25;
  [4, 5].forEach((rowNumber) => {
    for (const column of [1, 3]) {
      const cell = summary.getCell(rowNumber, column);
      cell.font = { name: 'Aptos', size: 10, bold: true, color: { argb: palette.blueText } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.blue } };
    }
    for (const column of [2, 4]) {
      const cell = summary.getCell(rowNumber, column);
      cell.font = { name: 'Aptos', size: 10, bold: true, color: { argb: palette.ink } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.stripe } };
      cell.alignment = { vertical: 'middle', wrapText: true };
    }
  });

  const detailStart = FIRST_DATA_ROW;
  const detailEnd = detailStart + Math.max(0, categorySummary.length - 1);
  const kpis = [
    { column: 1, label: 'PAGU TAHUNAN', formula: "SUM('Rincian Kategori'!B" + detailStart + ':B' + detailEnd + ')', result: metrics.budget, format: currencyFormat },
    { column: 3, label: 'REALISASI BULAN INI', formula: "SUM('Rincian Kategori'!C" + detailStart + ':C' + detailEnd + ')', result: monthTotal, format: currencyFormat },
    { column: 5, label: 'REALISASI KUMULATIF', formula: "SUM('Rincian Kategori'!D" + detailStart + ':D' + detailEnd + ')', result: cumulativeTotal, format: currencyFormat },
    { column: 7, label: 'SISA PAGU KUMULATIF', formula: "SUM('Rincian Kategori'!F" + detailStart + ':F' + detailEnd + ')', result: metrics.budget - cumulativeTotal, format: currencyFormat },
    { column: 9, label: 'SERAPAN KUMULATIF', formula: "IFERROR(E8/A8,0)", result: metrics.budget > 0 ? cumulativeTotal / metrics.budget : 0, format: percentFormat },
  ];
  for (const kpi of kpis) {
    summary.mergeCells(7, kpi.column, 7, kpi.column + 1);
    summary.mergeCells(8, kpi.column, 8, kpi.column + 1);
    const label = summary.getCell(7, kpi.column);
    label.value = kpi.label;
    label.font = { name: 'Aptos', size: 9, bold: true, color: { argb: palette.white } };
    label.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.navySoft } };
    label.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    const value = summary.getCell(8, kpi.column);
    value.value = { formula: kpi.formula, result: kpi.result };
    value.font = { name: 'Aptos Display', size: 13, bold: true, color: { argb: palette.greenText } };
    value.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
    value.alignment = { horizontal: 'center', vertical: 'middle' };
    value.numFmt = kpi.format;
  }
  summary.getRow(7).height = 30;
  summary.getRow(8).height = 34;
  summary.mergeCells(10, 1, 10, 10);
  summary.getCell(10, 1).value = 'CATATAN PERIODE';
  summary.getCell(10, 1).font = { name: 'Aptos', size: 10, bold: true, color: { argb: palette.white } };
  summary.getCell(10, 1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.teal } };
  summary.mergeCells(11, 1, 11, 10);
  summary.getCell(11, 1).value = 'SNAPSHOT: realisasi kumulatif menghitung Januari sampai ' + formatMonth(monthIndex) + ' tahun ' + activity.fiscalYear + '. Nilai transaksi berasal dari pembelian pada saat ekspor; realisasi manual menjadi fallback hanya bila tidak ada transaksi pada kategori-bulan yang sama. Perubahan workbook tidak memperbarui aplikasi.';
  summary.getCell(11, 1).font = { name: 'Aptos', size: 10, color: { argb: palette.muted } };
  summary.getCell(11, 1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.blue } };
  summary.getCell(11, 1).alignment = { vertical: 'middle', wrapText: true };
  summary.getRow(11).height = 42;
  summary.views = [{ state: 'frozen', ySplit: 5, showGridLines: false, zoomScale: 90 }];
  summary.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 1 };

  const categorySheet = createDataSheet(
    workbook,
    'Rincian Kategori',
    'REKAP REALISASI PER KATEGORI',
    'Perbandingan pagu tahunan, realisasi bulan berjalan, akumulasi sampai bulan laporan, dan sisa pagu.',
    ['Kategori', 'Pagu tahunan', 'Realisasi bulan ini', 'Realisasi kumulatif', 'Serapan kumulatif', 'Sisa pagu'],
    [32, 20, 22, 22, 18, 20],
  );
  categorySummary.forEach((category, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    const monthAmount = category.monthly[monthIndex] ?? 0;
    const cumulativeAmount = category.monthly.slice(0, monthIndex + 1).reduce((total, amount) => total + amount, 0);
    categorySheet.addRow([category.name, category.budget, monthAmount, cumulativeAmount, null, null]);
    setFormula(categorySheet, rowNumber, 5, 'IFERROR(D' + rowNumber + '/B' + rowNumber + ',0)', category.budget > 0 ? cumulativeAmount / category.budget : 0);
    setFormula(categorySheet, rowNumber, 6, 'B' + rowNumber + '-D' + rowNumber, category.budget - cumulativeAmount);
  });
  styleRows(categorySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categorySummary.length - 1), {
    formulaColumns: [5, 6],
    currencyColumns: [2, 3, 4, 6],
    percentColumns: [5],
    wrapColumns: [1],
  });
  addFilter(categorySheet, 6, FIRST_DATA_ROW + categorySummary.length - 1);

  const transactionSheet = createDataSheet(
    workbook,
    'Transaksi Bulanan',
    'DAFTAR TRANSAKSI PADA BULAN LAPORAN',
    'Hanya transaksi pada bulan dan tahun kegiatan yang dipilih yang ditampilkan.',
    ['Tanggal', 'Kategori', 'Nama barang/jasa', 'Jumlah', 'Satuan', 'Harga satuan', 'Total pembelian', 'Penyedia', 'Nomor bukti', 'Komponen anggaran'],
    [15, 24, 34, 12, 12, 18, 20, 26, 20, 34],
  );
  if (purchases.length > 0) {
    purchases.forEach((purchase) => {
      const linkedItem = activity.items.find((item) => item.id === purchase.budgetItemId);
      const rowNumber = transactionSheet.rowCount + 1;
      transactionSheet.addRow([
        excelDate(purchase.purchaseDate),
        categories.find((category) => category.id === purchase.categoryId)?.name ?? purchase.categoryId,
        purchase.name,
        purchase.quantity,
        linkedItem?.unit ?? purchase.specification,
        purchase.unitPrice,
        null,
        purchase.supplier,
        purchase.reference,
        linkedItem?.name ?? '',
      ]);
      setFormula(transactionSheet, rowNumber, 7, 'D' + rowNumber + '*F' + rowNumber, purchaseAmount(purchase));
    });
    styleRows(transactionSheet, FIRST_DATA_ROW, transactionSheet.rowCount, {
      formulaColumns: [7],
      currencyColumns: [6, 7],
      numberColumns: [4],
      dateColumns: [1],
      wrapColumns: [2, 3, 8, 9, 10],
    });
    addFilter(transactionSheet, 10, transactionSheet.rowCount);
  } else {
    transactionSheet.addRow(['Tidak ada transaksi pembelian pada bulan laporan yang dipilih.']);
    styleRows(transactionSheet, FIRST_DATA_ROW, FIRST_DATA_ROW, { wrapColumns: [1] });
  }

  const unallocatedMonthlySheet = createDataSheet(
    workbook,
    'Realisasi Tidak Teralokasi',
    'RINCIAN SUMBER REALISASI YANG BELUM TERTAUT',
    'Snapshot sumber untuk bulan laporan: realisasi manual fallback, transaksi lama tanpa komponen, serta nilai manual yang tidak dihitung karena sudah ada transaksi.',
    ['Kategori', 'Sumber', 'Tanggal', 'Nama barang/jasa / catatan', 'Jumlah', 'Satuan', 'Harga satuan', 'Nilai (Rp)', 'Status perhitungan', 'Nomor bukti'],
    [28, 30, 15, 42, 12, 12, 18, 20, 30, 22],
  );
  const unallocatedRows: Array<[string, string, Date | string, string, number | string, string, number | string, number, string, string]> = [];
  const monthHasPurchase = (categoryId: string) => purchases.some((purchase) =>
    purchase.categoryId === categoryId && purchase.quantity > 0
    && new Date(purchase.purchaseDate + 'T00:00:00').getFullYear() === activity.fiscalYear
    && new Date(purchase.purchaseDate + 'T00:00:00').getMonth() === monthIndex,
  );
  for (const category of categorySummary) {
    const rawManual = activity.manualMonthlyRealization?.[category.categoryId]?.[monthIndex]
      ?? activity.monthlyRealization[category.categoryId]?.[monthIndex] ?? 0;
    const hasPurchase = monthHasPurchase(category.categoryId);
    if (rawManual > 0) {
      unallocatedRows.push([
        category.name, 'Input manual kategori-bulan', '', 'Input manual pada bulan laporan',
        '', '', '', hasPurchase ? 0 : rawManual,
        hasPurchase ? 'Tidak dihitung — ada transaksi' : 'Dihitung sebagai fallback',
        '',
      ]);
    }
  }
  purchases.filter((purchase) => {
    const date = new Date(purchase.purchaseDate + 'T00:00:00');
    const linked = activity.items.some((item) => item.id === purchase.budgetItemId && item.categoryId === purchase.categoryId);
    return !linked && purchase.quantity > 0 && !Number.isNaN(date.getTime())
      && date.getFullYear() === activity.fiscalYear && date.getMonth() === monthIndex;
  }).forEach((purchase) => {
    unallocatedRows.push([
      categories.find((entry) => entry.id === purchase.categoryId)?.name ?? purchase.categoryId,
      'Transaksi lama belum tertaut', excelDate(purchase.purchaseDate), purchase.name,
      purchase.quantity, purchase.specification, purchase.unitPrice, purchaseAmount(purchase),
      'Dihitung — perlu ditautkan ke komponen', purchase.reference,
    ]);
  });
  if (unallocatedRows.length > 0) {
    unallocatedRows.forEach((row) => unallocatedMonthlySheet.addRow(row));
    styleRows(unallocatedMonthlySheet, FIRST_DATA_ROW, unallocatedMonthlySheet.rowCount, {
      currencyColumns: [7, 8], numberColumns: [5], dateColumns: [3], wrapColumns: [1, 2, 4, 9, 10],
    });
    addFilter(unallocatedMonthlySheet, 10, unallocatedMonthlySheet.rowCount);
  } else {
    unallocatedMonthlySheet.addRow(['Tidak ada realisasi manual atau transaksi yang belum tertaut pada periode ini.']);
    styleRows(unallocatedMonthlySheet, FIRST_DATA_ROW, FIRST_DATA_ROW, { wrapColumns: [1] });
  }

  for (const sheet of workbook.worksheets) {
    sheet.properties.tabColor = { argb: sheet.name === 'Ringkasan Bulanan' ? palette.teal : palette.gold };
  }
  const output = await workbook.xlsx.writeBuffer();
  return new Uint8Array(output);
}

export async function buildExcelWorkbook(data: WorkspaceData): Promise<Uint8Array> {
  const categories = getWorkspaceCategories(data);
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'RealiTrack';
  workbook.subject = 'Laporan anggaran dan realisasi kegiatan';
  workbook.title = 'RealiTrack - Laporan Anggaran dan Realisasi';
  workbook.company = 'RealiTrack';
  workbook.created = new Date();
  workbook.modified = new Date();
  workbook.calcProperties.fullCalcOnLoad = true;

  const items = data.activities.flatMap((activity) =>
    activity.items.map((item) => ({ activity, item })),
  );
  const purchases = data.activities.flatMap((activity) =>
    (activity.purchaseRecords ?? []).map((purchase) => ({ activity, purchase })),
  );
  const categoryRows = categoryRowsFor(data, categories);
  const metricsByActivity = new Map(data.activities.map((activity) => [activity.id, activityMetrics(activity, categories)]));
  const itemStart = FIRST_DATA_ROW;
  const itemEnd = Math.max(itemStart, itemStart + items.length - 1);
  const purchaseRowCount = purchases.length + TRANSACTION_BUFFER_ROWS;
  const purchaseEnd = FIRST_DATA_ROW + purchaseRowCount - 1;
  const monthlyStart = FIRST_DATA_ROW;
  const monthlyEnd = Math.max(monthlyStart, monthlyStart + categoryRows.length - 1);

  const simulationWorkspace = data.logs?.some((log) => log.actor === 'Operator Simulasi' && log.summary.includes('[DATA SIMULASI]')) ?? false;
  const summary = workbook.addWorksheet('Ringkasan');
  addInstructionSheet(workbook);
  summary.properties.tabColor = { argb: palette.teal };
  summary.columns = [{ width: 28 }, { width: 20 }, { width: 17 }, { width: 18 }, { width: 18 }, { width: 18 }, { width: 18 }, { width: 18 }, { width: 18 }, { width: 18 }];
  addTitle(summary, 'REALITRACK — RINGKASAN ANGGARAN DAN REALISASI', `Dibuat pada ${new Date().toLocaleString('id-ID')} · Sumber: salinan workspace saat ekspor.`, 10);
  if (simulationWorkspace) {
    summary.mergeCells(3, 1, 3, 10);
    summary.getCell(3, 1).value = 'DATA SIMULASI — BUKAN DATA KEUANGAN RIIL ATAU BUKTI PENGADAAN';
    summary.getCell(3, 1).font = { name: 'Aptos', size: 9, bold: true, color: { argb: '845C1C' } };
    summary.getCell(3, 1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.goldSoft } };
    summary.getCell(3, 1).alignment = { vertical: 'middle', indent: 1 };
    summary.getRow(3).height = 21;
  }
  const kpiLabels = [
    ['Jumlah kegiatan', ''],
    ['Jumlah komponen', ''],
    ['Total pagu', ''],
    ['Total realisasi', ''],
    ['Sisa anggaran', ''],
  ];
  const kpiColumns = [1, 3, 5, 7, 9];
  for (let index = 0; index < kpiLabels.length; index += 1) {
    const column = kpiColumns[index]!;
    summary.getCell(4, column).value = kpiLabels[index]![0];
    summary.getCell(4, column).font = { name: 'Aptos', size: 9, bold: true, color: { argb: palette.blueText } };
    summary.getCell(4, column).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.blue } };
    const activityLastRow = Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + data.activities.length - 1);
    const kpiFormulas = [
      `COUNTA('Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${activityLastRow})`,
      `SUM('Data Kegiatan'!$I${FIRST_DATA_ROW}:$I${activityLastRow})`,
      `SUM('Data Kegiatan'!$J${FIRST_DATA_ROW}:$J${activityLastRow})`,
      `SUM('Data Kegiatan'!$K${FIRST_DATA_ROW}:$K${activityLastRow})`,
      `SUM('Data Kegiatan'!$L${FIRST_DATA_ROW}:$L${activityLastRow})`,
    ];
    const kpiResults = [
      data.activities.length,
      items.length,
      workspaceMetrics(data).budget,
      workspaceMetrics(data).realized,
      workspaceMetrics(data).remaining,
    ];
    summary.getCell(5, column + 1).value = { formula: kpiFormulas[index]!, result: kpiResults[index]! };
    summary.getCell(5, column + 1).font = { name: 'Aptos', size: 11, bold: true, color: { argb: palette.greenText } };
    summary.getCell(5, column + 1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
    summary.getCell(5, column + 1).alignment = { horizontal: 'center', vertical: 'middle' };
  }
  summary.getRow(4).height = 24;
  summary.getRow(5).height = 30;

  summary.mergeCells(7, 1, 7, 5);
  summary.getCell(7, 1).value = 'REKAPITULASI PER KATEGORI';
  summary.getCell(7, 1).font = { name: 'Aptos', size: 10, bold: true, color: { argb: palette.white } };
  summary.getCell(7, 1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.navy } };
  const categoryHeader = summary.getRow(8);
  ['Kategori', 'Pagu', 'Realisasi', 'Sisa', 'Serapan'].forEach((value, index) => {
    categoryHeader.getCell(index + 1).value = value;
    categoryHeader.getCell(index + 1).font = { name: 'Aptos', size: 9, bold: true, color: { argb: palette.white } };
    categoryHeader.getCell(index + 1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.navy } };
    categoryHeader.getCell(index + 1).alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  });
  const categorySummary = workspaceCategoryMetrics(data);
  categorySummary.forEach((metric, index) => {
    const rowNumber = 9 + index;
    summary.getCell(rowNumber, 1).value = metric.name;
    const detailCategory = `'Rincian Anggaran'!$E$${itemStart}:$E$${itemEnd}`;
    const detailBudget = `'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd}`;
    const monthlyCategory = `'Realisasi Bulanan'!$D$${monthlyStart}:$D$${monthlyEnd}`;
    const monthlyTotal = `'Realisasi Bulanan'!$R$${monthlyStart}:$R$${monthlyEnd}`;
    setFormula(summary, rowNumber, 2, `SUMIF(${detailCategory},A${rowNumber},${detailBudget})`, metric.budget);
    setFormula(summary, rowNumber, 3, `SUMIF(${monthlyCategory},A${rowNumber},${monthlyTotal})`, metric.realized);
    setFormula(summary, rowNumber, 4, `B${rowNumber}-C${rowNumber}`, metric.remaining);
    setFormula(summary, rowNumber, 5, `IFERROR(C${rowNumber}/B${rowNumber},0)`, metric.rate / 100);
  });
  styleRows(summary, 9, 8 + categorySummary.length, { formulaColumns: [2, 3, 4, 5], currencyColumns: [2, 3, 4], percentColumns: [5] });
  const activitySectionRow = 10 + categorySummary.length;
  const activityHeaderRow = activitySectionRow + 1;
  const activityStartRow = activityHeaderRow + 1;
  summary.mergeCells(activitySectionRow, 1, activitySectionRow, 10);
  summary.getCell(activitySectionRow, 1).value = 'RINGKASAN PER KEGIATAN';
  summary.getCell(activitySectionRow, 1).font = { name: 'Aptos', size: 10, bold: true, color: { argb: palette.white } };
  summary.getCell(activitySectionRow, 1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.navy } };
  const activityHeaders = ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Status', 'Jumlah komponen', 'Pagu', 'Realisasi', 'Sisa', 'Serapan', 'Progres fisik'];
  activityHeaders.forEach((value, index) => {
    const cell = summary.getCell(activityHeaderRow, index + 1);
    cell.value = value;
    cell.font = { name: 'Aptos', size: 9, bold: true, color: { argb: palette.white } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.navy } };
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  });
  const sourceColumns = ['A', 'C', 'B', 'H', 'I', 'J', 'K', 'L'];
  data.activities.forEach((activity, index) => {
    const rowNumber = activityStartRow + index;
    const sourceRow = FIRST_DATA_ROW + index;
    sourceColumns.forEach((sourceColumn, columnIndex) => {
      summary.getCell(rowNumber, columnIndex + 1).value = {
        formula: `'Data Kegiatan'!${sourceColumn}${sourceRow}`,
        result: [
          activity.code, activity.name, activity.fiscalYear, activity.status,
          activity.items.length,
          activityMetrics(activity, categories).budget,
          activityMetrics(activity, categories).realized,
          activityMetrics(activity, categories).remaining,
        ][columnIndex],
      };
    });
    summary.getCell(rowNumber, 9).value = { formula: `'Data Kegiatan'!M${sourceRow}`, result: activityMetrics(activity, categories).financialRate / 100 };
    summary.getCell(rowNumber, 10).value = { formula: `'Data Kegiatan'!N${sourceRow}`, result: activityMetrics(activity, categories).physicalRate / 100 };
  });
  styleRows(summary, activityStartRow, Math.max(activityStartRow, activityStartRow + data.activities.length - 1), {
    formulaColumns: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10],
    currencyColumns: [6, 7, 8],
    percentColumns: [9, 10],
    wrapColumns: [2],
  });
  const trendTitleRow = activityStartRow + data.activities.length + 3;
  summary.mergeCells(trendTitleRow, 1, trendTitleRow, 3);
  summary.getCell(trendTitleRow, 1).value = 'TREN REALISASI BULANAN';
  summary.getCell(trendTitleRow, 1).font = { name: 'Aptos', size: 10, bold: true, color: { argb: palette.white } };
  summary.getCell(trendTitleRow, 1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.teal } };
  ['Bulan', 'Realisasi', 'Tren'].forEach((label, index) => {
    const cell = summary.getCell(trendTitleRow + 1, index + 1);
    cell.value = label;
    cell.font = { name: 'Aptos', size: 9, bold: true, color: { argb: palette.white } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.navySoft } };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
  });
  const trendValues = workspaceMetrics(data).monthly;
  const trendStartRow = trendTitleRow + 2;
  const trendEndRow = trendStartRow + 11;
  trendValues.forEach((amount, index) => {
    const rowNumber = trendStartRow + index;
    const sourceColumn = String.fromCharCode(70 + index);
    summary.getCell(rowNumber, 1).value = formatMonth(index);
    summary.getCell(rowNumber, 2).value = {
      formula: "SUM('Realisasi Bulanan'!" + sourceColumn + monthlyStart + ":" + sourceColumn + monthlyEnd + ")",
      result: amount,
    };
    summary.getCell(rowNumber, 2).numFmt = currencyFormat;
    summary.getCell(rowNumber, 3).value = {
      formula: 'REPT("■",ROUND(IFERROR(B' + rowNumber + '/MAX($B
  summary.views = [{ state: 'frozen', ySplit: 8, showGridLines: false, zoomScale: 90 }];
  summary.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };

  const activitySheet = createDataSheet(
    workbook,
    'Data Kegiatan',
    'DATA KEGIATAN',
    'Satu baris untuk setiap kegiatan. Kolom hasil dihitung otomatis dari rincian anggaran, transaksi, dan realisasi bulanan.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Program', 'Sumber dana', 'Unit kerja', 'Lokasi', 'Status', 'Jumlah komponen', 'Pagu', 'Realisasi', 'Sisa', 'Serapan', 'Progres fisik'],
    [20, 10, 36, 34, 18, 22, 26, 14, 15, 18, 18, 18, 13, 14],
  );
  data.activities.forEach((activity, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    const metrics = metricsByActivity.get(activity.id) ?? activityMetrics(activity, categories);
    activitySheet.addRow([activity.code, activity.fiscalYear, activity.name, activity.program, activity.fundingSource, activity.unit, activity.location, activity.status, null, null, null, null, null, null]);
    setFormula(activitySheet, rowNumber, 9, `COUNTIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber})`, activity.items.length);
    setFormula(activitySheet, rowNumber, 10, `SUMIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd})`, metrics.budget);
    setFormula(activitySheet, rowNumber, 11, `SUMIF('Realisasi Bulanan'!$A$${monthlyStart}:$A$${monthlyEnd},A${rowNumber},'Realisasi Bulanan'!$R$${monthlyStart}:$R$${monthlyEnd})`, metrics.realized);
    setFormula(activitySheet, rowNumber, 12, `J${rowNumber}-K${rowNumber}`, metrics.remaining);
    setFormula(activitySheet, rowNumber, 13, `IFERROR(K${rowNumber}/J${rowNumber},0)`, metrics.financialRate / 100);
    setFormula(activitySheet, rowNumber, 14, `IFERROR(AVERAGEIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$Q$${itemStart}:$Q$${itemEnd}),0)`, metrics.physicalRate / 100);
  });
  styleRows(activitySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + data.activities.length - 1), {
    formulaColumns: [9, 10, 11, 12, 13, 14],
    currencyColumns: [10, 11, 12],
    percentColumns: [13, 14],
    wrapColumns: [3, 4, 7],
  });
  addFilter(activitySheet, 14, FIRST_DATA_ROW + data.activities.length - 1);

  const detailSheet = createDataSheet(
    workbook,
    'Rincian Anggaran',
    'RINCIAN ANGGARAN PER KOMPONEN',
    'Pagu, volume realisasi, realisasi pembelian, sisa pagu, dan progres fisik memakai rumus Excel.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Unit kerja', 'Kategori', 'ID komponen', 'Kode barang', 'Nama komponen', 'Spesifikasi', 'Volume rencana', 'Satuan', 'Harga satuan', 'Pagu', 'Volume realisasi', 'Realisasi pembelian', 'Sisa pagu', 'Progres fisik', 'Permasalahan', 'Tindak lanjut'],
    [20, 10, 34, 20, 24, 20, 16, 34, 30, 14, 12, 17, 18, 16, 19, 18, 14, 30, 30],
  );
  items.forEach(({ activity, item }) => {
    const rowNumber = detailSheet.rowCount + 1;
    detailSheet.addRow([
      activity.code, activity.fiscalYear, activity.name, activity.unit,
      categories.find((category) => category.id === item.categoryId)?.name ?? item.categoryId,
      item.id, item.itemCode ?? '', item.name, item.specifications ?? '',
      item.plannedVolume, item.unit, item.unitPrice, null, null, null, null, null,
      item.issueDescription ?? '', item.followUp ?? '',
    ]);
    const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
    const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
    const itemRange = `'Transaksi Pembelian'!$D$${FIRST_DATA_ROW}:$D$${purchaseEnd}`;
    const quantityRange = `'Transaksi Pembelian'!$H$${FIRST_DATA_ROW}:$H$${purchaseEnd}`;
    const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
    const dateCriteria = `${dateRange},">="&DATE($B${rowNumber},1,1),${dateRange},"<"&DATE($B${rowNumber}+1,1,1)`;
    const countFormula = `COUNTIFS(${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`;
    const manualVolume = itemActualVolume(activity, item);
    setFormula(detailSheet, rowNumber, 13, `J${rowNumber}*L${rowNumber}`, itemBudget(item));
    setFormula(detailSheet, rowNumber, 14, `IF(${countFormula}>0,SUMIFS(${quantityRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria}),${manualVolume})`, manualVolume);
    setFormula(detailSheet, rowNumber, 15, `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`, itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 16, `M${rowNumber}-O${rowNumber}`, itemBudget(item) - itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 17, `IFERROR(N${rowNumber}/J${rowNumber},0)`, item.plannedVolume > 0 ? manualVolume / item.plannedVolume : 0);
  });
  styleRows(detailSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + items.length - 1), {
    inputColumns: [8, 9, 10, 11, 12, 18, 19],
    formulaColumns: [13, 14, 15, 16, 17],
    currencyColumns: [12, 13, 15, 16],
    numberColumns: [10, 14],
    percentColumns: [17],
    wrapColumns: [3, 8, 9, 18, 19],
  });
  addFilter(detailSheet, 19, FIRST_DATA_ROW + items.length - 1);

  categories.forEach((category) => {
    const sheetName = uniqueWorksheetName(workbook, 'Rincian ' + (category.short || category.name));
    const categorySheet = createDataSheet(
      workbook,
      sheetName,
      'RINCIAN BELANJA — ' + category.name.toUpperCase(),
      'Rincian transaksi pembelian untuk kategori ini dari seluruh kegiatan pada workspace.',
      ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Tanggal', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total pembelian', 'Penyedia', 'Nomor bukti', 'Komponen anggaran'],
      [20, 34, 10, 15, 32, 30, 12, 12, 18, 20, 26, 20, 34],
    );
    const categoryPurchases = purchases.filter(({ purchase }) => purchase.categoryId === category.id);
    const firstCategoryRow = FIRST_DATA_ROW;
    const categoryRowCapacity = categoryPurchases.length + TRANSACTION_BUFFER_ROWS;
    const categoryEndRow = firstCategoryRow + categoryRowCapacity - 1;
    const escapedCategoryName = category.name.replace(/"/g, '""');
    const categoryRange = `'Transaksi Pembelian'!$C${FIRST_DATA_ROW}:$C${purchaseEnd}`;
    const aggregateIndex = (rowNumber: number) =>
      `AGGREGATE(15,6,(ROW(${categoryRange})-ROW('Transaksi Pembelian'!$C${FIRST_DATA_ROW})+1)/(${categoryRange}="${escapedCategoryName}"),ROWS($A${FIRST_DATA_ROW}:A${rowNumber}))`;
    const masterValue = (column: string, rowNumber: number) =>
      `IFERROR(INDEX('Transaksi Pembelian'!${column}${FIRST_DATA_ROW}:${column}${purchaseEnd},${aggregateIndex(rowNumber)}),"")`;
    for (let index = 0; index < categoryRowCapacity; index += 1) {
      const rowNumber = categorySheet.rowCount + 1;
      const entry = categoryPurchases[index];
      const linkedItem = entry?.activity.items.find((item) => item.id === entry.purchase.budgetItemId);
      const results: Array<string | number | Date> = entry
        ? [
            entry.activity.code, entry.activity.name, entry.activity.fiscalYear,
            excelDate(entry.purchase.purchaseDate), entry.purchase.name, entry.purchase.specification,
            entry.purchase.quantity, linkedItem?.unit ?? entry.purchase.specification,
            entry.purchase.unitPrice, purchaseAmount(entry.purchase), entry.purchase.supplier,
            entry.purchase.reference, linkedItem?.name ?? '',
          ]
        : Array(13).fill('') as string[];
      categorySheet.addRow(Array(13).fill(null));
      const formulas = [
        masterValue('A', rowNumber),
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$C${FIRST_DATA_ROW}:$C${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$B${FIRST_DATA_ROW}:$B${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        masterValue('B', rowNumber), masterValue('F', rowNumber), masterValue('G', rowNumber),
        masterValue('H', rowNumber), masterValue('I', rowNumber), masterValue('J', rowNumber),
        masterValue('K', rowNumber), masterValue('L', rowNumber), masterValue('M', rowNumber),
        masterValue('E', rowNumber),
      ];
      formulas.forEach((formula, columnIndex) => {
        setFormula(categorySheet, rowNumber, columnIndex + 1, formula, results[columnIndex] ?? '');
      });
    }
    styleRows(categorySheet, firstCategoryRow, categoryEndRow, {
      formulaColumns: Array.from({ length: 13 }, (_, index) => index + 1),
      currencyColumns: [9, 10],
      numberColumns: [7],
      dateColumns: [4],
      wrapColumns: [2, 5, 6, 11, 12, 13],
    });
    addFilter(categorySheet, 13, categoryEndRow);
    const totalRow = categoryEndRow + 1;
    categorySheet.addRow(['', '', '', '', 'TOTAL KATEGORI', '', null, '', '', null, '', '', '']);
    const quantityTotal = categoryPurchases.reduce((sum, entry) => sum + entry.purchase.quantity, 0);
    const purchaseTotal = categoryPurchases.reduce((sum, entry) => sum + purchaseAmount(entry.purchase), 0);
    setFormula(categorySheet, totalRow, 7, `SUM(G${firstCategoryRow}:G${categoryEndRow})`, quantityTotal);
    setFormula(categorySheet, totalRow, 10, `SUM(J${firstCategoryRow}:J${categoryEndRow})`, purchaseTotal);
    styleGroupedTotalRow(categorySheet, totalRow, 13);
  });

  const transactionSheet = createDataSheet(
    workbook,
    'Transaksi Pembelian',
    'TRANSAKSI PEMBELIAN',
    `Input transaksi aktual. Baris kuning disiapkan untuk penambahan transaksi; total dihitung otomatis. ${TRANSACTION_BUFFER_ROWS} baris input tambahan tersedia.`,
    ['Kode kegiatan', 'Tanggal', 'Kategori', 'ID komponen', 'Nama komponen', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total', 'Penyedia', 'Nomor bukti', 'Catatan'],
    [20, 14, 22, 20, 30, 30, 30, 12, 12, 18, 18, 26, 20, 30],
  );
  for (let index = 0; index < purchaseRowCount; index += 1) {
    const entry = purchases[index];
    const rowNumber = FIRST_DATA_ROW + index;
    if (entry) {
      const { activity, purchase } = entry;
      const linkedItem = activity.items.find((item) => item.id === purchase.budgetItemId);
      transactionSheet.addRow([
        activity.code, excelDate(purchase.purchaseDate),
        categories.find((category) => category.id === purchase.categoryId)?.name ?? purchase.categoryId,
        purchase.budgetItemId, linkedItem?.name ?? '', purchase.name,
        purchase.specification, purchase.quantity, linkedItem?.unit ?? '', purchase.unitPrice,
        null, purchase.supplier, purchase.reference, purchase.notes,
      ]);
    } else {
      transactionSheet.addRow(Array(14).fill(null));
    }
    if (!entry || entry.purchase.budgetItemId) {
      const itemRange = `'Rincian Anggaran'!$F${itemStart}:$F${itemEnd}`;
      const lookup = (sourceColumn: string) => `IFERROR(INDEX('Rincian Anggaran'!${sourceColumn}${itemStart}:${sourceColumn}${itemEnd},MATCH($D${rowNumber},${itemRange},0)),"")`;
      setFormula(transactionSheet, rowNumber, 3, `IF($D${rowNumber}="","",${lookup('E')})`, entry ? categories.find((category) => category.id === entry.purchase.categoryId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 5, `IF($D${rowNumber}="","",${lookup('H')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 9, `IF($D${rowNumber}="","",${lookup('K')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.unit ?? '' : '');
    }
    setFormula(transactionSheet, rowNumber, 11, `IF(OR(H${rowNumber}="",H${rowNumber}<=0,J${rowNumber}=""),"",H${rowNumber}*J${rowNumber})`, entry ? purchaseAmount(entry.purchase) : '');
  }
  styleRows(transactionSheet, FIRST_DATA_ROW, purchaseEnd, {
    inputColumns: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 12, 13, 14],
    formulaColumns: [11],
    currencyColumns: [10, 11],
    numberColumns: [8],
    dateColumns: [2],
    wrapColumns: [5, 6, 7, 14],
  });
  for (let row = FIRST_DATA_ROW; row <= purchaseEnd; row += 1) {
    transactionSheet.getCell(row, 2).dataValidation = { type: 'date', operator: 'greaterThan', formulae: ['DATE(2000,1,1)'], allowBlank: true };
    transactionSheet.getCell(row, 8).dataValidation = { type: 'decimal', operator: 'greaterThan', formulae: [0], allowBlank: true };
    transactionSheet.getCell(row, 10).dataValidation = { type: 'decimal', operator: 'greaterThanOrEqual', formulae: [0], allowBlank: true };
  }
  addFilter(transactionSheet, 14, purchaseEnd);

  const inputSheet = createDataSheet(
    workbook,
    'Input Bulanan',
    'INPUT REALISASI BULANAN',
    'Nilai manual dari workspace. Jika transaksi pembelian tersedia pada kategori dan bulan yang sama, nilai transaksi akan dipakai oleh Realisasi Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember', 'Catatan'],
    [20, 34, 10, 24, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 28],
  );
  categoryRows.forEach(({ activity, category }) => {
    const fallback = activity.manualMonthlyRealization?.[category.id] ?? activity.monthlyRealization[category.id] ?? Array(12).fill(0);
    inputSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      ...Array.from({ length: 12 }, (_, month) => Number(fallback[month] ?? 0)), '',
    ]);
  });
  styleRows(inputSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    inputColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    wrapColumns: [2, 4],
  });
  addFilter(inputSheet, 17, FIRST_DATA_ROW + categoryRows.length - 1);

  const monthlySheet = createDataSheet(
    workbook,
    'Realisasi Bulanan',
    'REALISASI KEUANGAN BULANAN',
    'Rumus mengutamakan transaksi aktual pada bulan dan kategori terkait; jika tidak ada transaksi, rumus mengambil Input Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Pagu', ...Array.from({ length: 12 }, (_, month) => formatMonth(month)), 'Total setahun', 'Serapan', 'Sisa'],
    [20, 34, 10, 24, 18, ...Array(12).fill(16), 18, 13, 18],
  );
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    monthlySheet.addRow([activity.code, activity.name, activity.fiscalYear, category.name, null, ...Array(12).fill(null), null, null, null]);
    const detailCode = `'Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd}`;
    const detailCategory = `'Rincian Anggaran'!$E$${itemStart}:$E$${itemEnd}`;
    const detailBudget = `'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd}`;
    setFormula(monthlySheet, rowNumber, 5, `SUMIFS(${detailBudget},${detailCode},$A${rowNumber},${detailCategory},$D${rowNumber})`, budget);
    for (let month = 0; month < 12; month += 1) {
      const monthColumn = 6 + month;
      const inputColumn = 5 + month;
      const excelColumn = String.fromCharCode(64 + inputColumn);
      const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
      const categoryRange = `'Transaksi Pembelian'!$C$${FIRST_DATA_ROW}:$C$${purchaseEnd}`;
      const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
      const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
      const startDate = `DATE($C${rowNumber},${month + 1},1)`;
      const endDate = `EDATE(${startDate},1)`;
      const quantityRange = `'Transaksi Pembelian'!$H${FIRST_DATA_ROW}:$H${purchaseEnd}`;
      const count = `COUNTIFS(${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      const total = `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      setFormula(monthlySheet, rowNumber, monthColumn, `IF(${count}>0,${total},'Input Bulanan'!${excelColumn}${rowNumber})`, monthly[month] ?? 0);
    }
    setFormula(monthlySheet, rowNumber, 18, `SUM(F${rowNumber}:Q${rowNumber})`, monthly.reduce((sum, amount) => sum + amount, 0));
    const rate = budget > 0 ? monthly.reduce((sum, amount) => sum + amount, 0) / budget : 0;
    setFormula(monthlySheet, rowNumber, 19, `IFERROR(R${rowNumber}/E${rowNumber},0)`, rate);
    setFormula(monthlySheet, rowNumber, 20, `E${rowNumber}-R${rowNumber}`, budget - monthly.reduce((sum, amount) => sum + amount, 0));
  });
  styleRows(monthlySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5),
    percentColumns: [19],
    wrapColumns: [2, 4],
  });
  addFilter(monthlySheet, 20, FIRST_DATA_ROW + categoryRows.length - 1);

  const periodicHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    'Triwulan I (Jan–Mar)', 'Triwulan II (Apr–Jun)', 'Triwulan III (Jul–Sep)', 'Triwulan IV (Okt–Des)',
    'Semester I (Jan–Jun)', 'Semester II (Jul–Des)',
    'Total 1 tahun (Jan–Des)', 'Serapan 1 tahun (%)', 'Sisa anggaran 1 tahun (Rp)',
  ];
  const periodicSheet = createGroupedDataSheet(
    workbook,
    'Rekapitulasi 3-6-12 Bulan',
    'REKAPITULASI REALISASI KEUANGAN BERKALA',
    'Rekap Triwulan (3 bulan), Semester (6 bulan), dan Tahunan (12 bulan). Semua angka ditarik dari Database Bulanan/Realisasi Bulanan.',
    periodicHeaders,
    [20, 34, 10, 24, 20, 19, 19, 19, 19, 19, 19, 20, 15, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'PERHITUNGAN SETIAP 3 BULAN (TRIWULAN)', start: 6, end: 9 },
      { label: 'PERHITUNGAN SETIAP 6 BULAN (SEMESTER)', start: 10, end: 11 },
      { label: 'PERHITUNGAN 1 TAHUN (TAHUNAN)', start: 12, end: 14 },
    ],
  );
  const periodicStartRow = 6;
  const monthlyColumnNames = Array.from({ length: 12 }, (_, month) => String.fromCharCode(70 + month));
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = periodicStartRow + index;
    const sourceRow = FIRST_DATA_ROW + index;
    periodicSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      null, null, null, null, null, null, null, null, null, null,
    ]);
    setFormula(periodicSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
    const quarterRanges = [
      [0, 2], [3, 5], [6, 8], [9, 11],
    ] as const;
    const quarterTotals = quarterRanges.map(([start, end]) =>
      monthly.slice(start, end + 1).reduce((sum, amount) => sum + amount, 0),
    );
    quarterRanges.forEach(([start, end], quarter) => {
      const firstColumn = monthlyColumnNames[start]!;
      const lastColumn = monthlyColumnNames[end]!;
      setFormula(
        periodicSheet,
        rowNumber,
        6 + quarter,
        "SUM('Realisasi Bulanan'!" + firstColumn + sourceRow + ':' + lastColumn + sourceRow + ')',
        quarterTotals[quarter]!,
      );
    });
    const semesterOne = monthly.slice(0, 6).reduce((sum, amount) => sum + amount, 0);
    const semesterTwo = monthly.slice(6, 12).reduce((sum, amount) => sum + amount, 0);
    const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(periodicSheet, rowNumber, 10, 'SUM(F' + rowNumber + ':G' + rowNumber + ')', semesterOne);
    setFormula(periodicSheet, rowNumber, 11, 'SUM(H' + rowNumber + ':I' + rowNumber + ')', semesterTwo);
    setFormula(periodicSheet, rowNumber, 12, 'SUM(F' + rowNumber + ':I' + rowNumber + ')', annualRealized);
    setFormula(periodicSheet, rowNumber, 13, 'IFERROR(L' + rowNumber + '/E' + rowNumber + ',0)', budget > 0 ? annualRealized / budget : 0);
    setFormula(periodicSheet, rowNumber, 14, 'E' + rowNumber + '-L' + rowNumber, budget - annualRealized);
  });
  if (categoryRows.length > 0) {
    const periodicEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(periodicSheet, periodicStartRow, periodicEndRow, {
      formulaColumns: Array.from({ length: 10 }, (_, index) => index + 5),
      currencyColumns: [5, 6, 7, 8, 9, 10, 11, 12, 14],
      percentColumns: [13],
      wrapColumns: [2, 4],
    });
    periodicSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: periodicEndRow, column: 14 },
    };
    const totalRow = periodicEndRow + 1;
    periodicSheet.addRow(['', '', '', 'TOTAL KESELURUHAN', ...Array(10).fill(null)]);
    for (let column = 5; column <= 12; column += 1) {
      const columnName = String.fromCharCode(64 + column);
      const total = column === 5
        ? categoryRows.reduce((sum, row) => sum + row.budget, 0)
        : column === 6 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 3).reduce((a, b) => a + b, 0), 0)
        : column === 7 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(3, 6).reduce((a, b) => a + b, 0), 0)
        : column === 8 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 9).reduce((a, b) => a + b, 0), 0)
        : column === 9 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(9, 12).reduce((a, b) => a + b, 0), 0)
        : column === 10 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 6).reduce((a, b) => a + b, 0), 0)
        : column === 11 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 12).reduce((a, b) => a + b, 0), 0)
        : categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
      setFormula(periodicSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + periodicEndRow + ')', total);
    }
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalRealized = categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
    setFormula(periodicSheet, totalRow, 13, 'IFERROR(L' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(periodicSheet, totalRow, 14, 'E' + totalRow + '-L' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(periodicSheet, totalRow, 14);
  } else {
    periodicSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk direkap.', ...Array(10).fill('')]);
  }

  const monthNames = Array.from({ length: 12 }, (_, month) => formatMonth(month));
  const databaseHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    ...monthNames, 'Total 1 tahun (Rp)', 'Serapan 1 tahun (%)', 'Sisa anggaran (Rp)',
  ];
  const databaseSheet = createGroupedDataSheet(
    workbook,
    'Database Bulanan',
    'DATABASE REALISASI KEUANGAN BULANAN (JANUARI–DESEMBER)',
    'Setiap baris menunjukkan satu kategori dalam satu kegiatan. Nilai bulan, total tahunan, serapan, dan sisa terhubung dengan lembar Realisasi Bulanan.',
    databaseHeaders,
    [20, 34, 10, 24, 21, ...Array(12).fill(15), 20, 16, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'REALISASI PER BULAN', start: 6, end: 17 },
      { label: 'REKAPITULASI TAHUNAN', start: 18, end: 20 },
    ],
  );
  if (categoryRows.length > 0) {
    categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
      const rowNumber = periodicStartRow + index;
      const sourceRow = FIRST_DATA_ROW + index;
      databaseSheet.addRow([
        activity.code, activity.name, activity.fiscalYear, category.name,
        null, ...Array(12).fill(null), null, null, null,
      ]);
      setFormula(databaseSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
      for (let month = 0; month < 12; month += 1) {
        const sourceColumn = String.fromCharCode(70 + month);
        setFormula(databaseSheet, rowNumber, 6 + month, "'Realisasi Bulanan'!" + sourceColumn + sourceRow, monthly[month] ?? 0);
      }
      const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
      setFormula(databaseSheet, rowNumber, 18, "'Realisasi Bulanan'!R" + sourceRow, annualRealized);
      setFormula(databaseSheet, rowNumber, 19, "'Realisasi Bulanan'!S" + sourceRow, budget > 0 ? annualRealized / budget : 0);
      setFormula(databaseSheet, rowNumber, 20, "'Realisasi Bulanan'!T" + sourceRow, budget - annualRealized);
    });
    const databaseEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(databaseSheet, periodicStartRow, databaseEndRow, {
      formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
      currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5).concat([20]),
      percentColumns: [19],
      wrapColumns: [2, 4],
    });
    databaseSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: databaseEndRow, column: 20 },
    };
    const totalRow = databaseEndRow + 1;
    databaseSheet.addRow(['', '', '', 'TOTAL REALISASI PER BULAN', ...Array(16).fill(null)]);
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalMonthly = Array.from({ length: 12 }, (_, month) =>
      categoryRows.reduce((sum, row) => sum + (row.monthly[month] ?? 0), 0),
    );
    const totalRealized = totalMonthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(databaseSheet, totalRow, 5, 'SUM(E' + periodicStartRow + ':E' + databaseEndRow + ')', totalBudget);
    totalMonthly.forEach((amount, month) => {
      const column = 6 + month;
      const columnName = String.fromCharCode(64 + column);
      setFormula(databaseSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + databaseEndRow + ')', amount);
    });
    setFormula(databaseSheet, totalRow, 18, 'SUM(R' + periodicStartRow + ':R' + databaseEndRow + ')', totalRealized);
    setFormula(databaseSheet, totalRow, 19, 'IFERROR(R' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(databaseSheet, totalRow, 20, 'E' + totalRow + '-R' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(databaseSheet, totalRow, 20);
  } else {
    databaseSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk ditampilkan.', ...Array(16).fill('')]);
  }

  const unallocatedSheet = createDataSheet(
    workbook,
    'Realisasi Tidak Teralokasi',
    'REKONSILIASI REALISASI YANG BELUM TERTAUT',
    'Sumber realisasi yang masuk ke total laporan tetapi belum melekat pada satu komponen: fallback manual kategori-bulan dan transaksi lama yang belum tertaut. Nilai pada kolom Nilai dihitung, sedangkan Nilai manual sumber menunjukkan nilai input asli.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Bulan', 'Kategori', 'Sumber', 'Tanggal transaksi', 'Nama barang/jasa', 'Jumlah', 'Satuan', 'Harga satuan', 'Nilai dihitung (Rp)', 'Status perhitungan', 'Nomor bukti / catatan', 'Nilai manual sumber (Rp)'],
    [20, 34, 10, 14, 24, 32, 16, 34, 12, 12, 18, 20, 30, 32, 20],
  );
  const unallocatedStartRow = FIRST_DATA_ROW;
  const allBreakdowns = data.activities.map((activity) => activityRealizationBreakdown(activity, categories));
  const manualIncludedTotal = allBreakdowns.reduce((sum, breakdown) => sum + breakdown.manualRealized, 0);
  const unlinkedPurchaseTotal = allBreakdowns.reduce((sum, breakdown) => sum + breakdown.unlinkedPurchaseRealized, 0);
  const rawManualTotal = allBreakdowns.reduce((sum, breakdown) => sum + breakdown.manualRealized + breakdown.suppressedManualRealized, 0);
  const activityEndForLookup = Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + data.activities.length - 1);

  categoryRows.forEach(({ activity, category }, categoryIndex) => {
    const inputRow = FIRST_DATA_ROW + categoryIndex;
    const manualSeries = activity.manualMonthlyRealization?.[category.id]
      ?? activity.monthlyRealization[category.id]
      ?? Array(12).fill(0);
    for (let month = 0; month < 12; month += 1) {
      const rowNumber = unallocatedSheet.rowCount + 1;
      const inputColumn = String.fromCharCode(69 + month);
      const activityRange = "'Transaksi Pembelian'!$A$" + FIRST_DATA_ROW + ":$A$" + purchaseEnd;
      const categoryRange = "'Transaksi Pembelian'!$C$" + FIRST_DATA_ROW + ":$C$" + purchaseEnd;
      const dateRange = "'Transaksi Pembelian'!$B$" + FIRST_DATA_ROW + ":$B$" + purchaseEnd;
      const quantityRange = "'Transaksi Pembelian'!$H$" + FIRST_DATA_ROW + ":$H$" + purchaseEnd;
      const monthStart = "DATE($C" + rowNumber + "," + (month + 1) + ",1)";
      const monthEnd = "EDATE(" + monthStart + ",1)";
      const countFormula = "COUNTIFS(" + activityRange + ",$A" + rowNumber + "," + categoryRange + ",$E" + rowNumber + "," + dateRange + ",\">=\"&" + monthStart + "," + dateRange + ",\"<\"&" + monthEnd + "," + quantityRange + ",\">0\")";
      const hasPurchase = (activity.purchaseRecords ?? []).some((purchase) => {
        const date = new Date(purchase.purchaseDate + 'T00:00:00');
        return purchase.categoryId === category.id && purchase.quantity > 0
          && !Number.isNaN(date.getTime()) && date.getFullYear() === activity.fiscalYear && date.getMonth() === month;
      });
      const manualValue = Number(manualSeries[month] ?? 0);
      const effectiveValue = hasPurchase ? 0 : manualValue;
      unallocatedSheet.addRow([
        activity.code, activity.name, activity.fiscalYear, formatMonth(month), category.name,
        'Realisasi manual kategori-bulan', '', 'Input Bulanan', '', '', '', null, null,
        'Belum dialokasikan ke komponen anggaran', null,
      ]);
      setFormula(unallocatedSheet, rowNumber, 12,
        "IF(" + countFormula + ">0,0,'Input Bulanan'!" + inputColumn + inputRow + ")", effectiveValue);
      setFormula(unallocatedSheet, rowNumber, 13,
        'IF(' + countFormula + '>0,IF(O' + rowNumber + '>0,"Tidak dihitung — transaksi tersedia","Transaksi tersedia"),IF(L' + rowNumber + '>0,"Dihitung sebagai manual","Nihil"))',
        hasPurchase ? (manualValue > 0 ? 'Tidak dihitung — transaksi tersedia' : 'Transaksi tersedia') : (manualValue > 0 ? 'Dihitung sebagai manual' : 'Nihil'));
      setFormula(unallocatedSheet, rowNumber, 15, "'Input Bulanan'!" + inputColumn + inputRow, manualValue);
    }
  });

  for (let index = 0; index < purchaseRowCount; index += 1) {
    const masterRow = FIRST_DATA_ROW + index;
    const rowNumber = unallocatedSheet.rowCount + 1;
    const entry = purchases[index];
    const linkedItem = entry?.activity.items.find((item) =>
      item.id === entry.purchase.budgetItemId && item.categoryId === entry.purchase.categoryId);
    const categoryMatchRange = "'Rincian Anggaran'!$F$" + itemStart + ":$F$" + itemEnd;
    const activityMatchRange = "'Rincian Anggaran'!$A$" + itemStart + ":$A$" + itemEnd;
    const isUnallocatedFormula = "OR('Transaksi Pembelian'!$D$" + masterRow + "=\"\",COUNTIFS(" + categoryMatchRange + ",'Transaksi Pembelian'!$D$" + masterRow + "," + activityMatchRange + ",'Transaksi Pembelian'!$A$" + masterRow + ")=0)";
    const includeFormula = "AND('Transaksi Pembelian'!$H$" + masterRow + ">0," + isUnallocatedFormula + ")";
    const sourceCode = entry && !linkedItem ? entry.activity.code : '';
    const sourceActivityName = entry && !linkedItem ? entry.activity.name : '';
    const sourceYear = entry && !linkedItem ? entry.activity.fiscalYear : '';
    const sourcePurchase = entry && !linkedItem ? entry.purchase : undefined;
    const sourceCategory = sourcePurchase
      ? categories.find((category) => category.id === sourcePurchase.categoryId)?.name ?? sourcePurchase.categoryId : '';
    const sourceMonth = sourcePurchase ? formatMonth(new Date(sourcePurchase.purchaseDate + 'T00:00:00').getMonth()) : '';
    const sourceDate = sourcePurchase ? excelDate(sourcePurchase.purchaseDate) : '';
    const sourceName = sourcePurchase?.name ?? '';
    const sourceQuantity = sourcePurchase?.quantity ?? '';
    const sourceUnit = sourcePurchase?.specification ?? '';
    const sourcePrice = sourcePurchase?.unitPrice ?? '';
    const sourceAmount = sourcePurchase ? purchaseAmount(sourcePurchase) : 0;
    unallocatedSheet.addRow([
      null, null, null, null, null, 'Transaksi lama belum tertaut',
      null, null, null, null, null, null, null, null, '',
    ]);
    const master = (column: string) => "'Transaksi Pembelian'!$" + column + "$" + masterRow;
    const activityNameFormula = 'IF($A' + rowNumber + '="","",IFERROR(INDEX(\'Data Kegiatan\'!$C
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Riwayat yang tersedia pada workspace saat file diekspor.',
      ['Waktu', 'Pengguna', 'Aksi', 'Ringkasan', 'ID kegiatan'],
      [22, 24, 24, 70, 24],
    );
    data.logs.forEach((log) => logSheet.addRow([log.occurredAt, log.actor, log.action, log.summary, log.activityId ?? '']));
    styleRows(logSheet, FIRST_DATA_ROW, FIRST_DATA_ROW + data.logs.length - 1, { wrapColumns: [4] });
    addFilter(logSheet, 5, FIRST_DATA_ROW + data.logs.length - 1);
  } else {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Belum ada catatan aktivitas pada workspace saat file diekspor.',
      ['Keterangan'],
      [100],
    );
    logSheet.addRow(['Belum ada riwayat aktivitas yang dapat diekspor.']);
  }

  // Keep currency cells visually consistent and make summary input/result colors easy to identify.
  summary.getCell('B5').numFmt = numberFormat;
  summary.getCell('D5').numFmt = numberFormat;
  summary.getCell('F5').numFmt = currencyFormat;
  summary.getCell('H5').numFmt = currencyFormat;
  summary.getCell('J5').numFmt = currencyFormat;
  summary.getRow(5).height = 30;
  summary.getRow(5).eachCell((cell) => {
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.font = { name: 'Aptos', size: 11, bold: true, color: { argb: palette.greenText } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
  });

  for (const sheet of workbook.worksheets) {
    sheet.views = (sheet.views ?? []).map((view) => ({ ...view, showGridLines: false, zoomScale: view.zoomScale ?? 90 }));
    if (!sheet.properties.tabColor) sheet.properties.tabColor = { argb: palette.blueText };
    sheet.headerFooter = {
      oddFooter: '&LRealiTrack | Laporan anggaran dan realisasi&RHalaman &P dari &N',
    };
  }

  const output = await workbook.xlsx.writeBuffer();
  return new Uint8Array(output);
}
 + trendStartRow + ':$B
  summary.views = [{ state: 'frozen', ySplit: 8, showGridLines: false, zoomScale: 90 }];
  summary.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };

  const activitySheet = createDataSheet(
    workbook,
    'Data Kegiatan',
    'DATA KEGIATAN',
    'Satu baris untuk setiap kegiatan. Kolom hasil dihitung otomatis dari rincian anggaran, transaksi, dan realisasi bulanan.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Program', 'Sumber dana', 'Unit kerja', 'Lokasi', 'Status', 'Jumlah komponen', 'Pagu', 'Realisasi', 'Sisa', 'Serapan', 'Progres fisik'],
    [20, 10, 36, 34, 18, 22, 26, 14, 15, 18, 18, 18, 13, 14],
  );
  data.activities.forEach((activity, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    const metrics = metricsByActivity.get(activity.id) ?? activityMetrics(activity, categories);
    activitySheet.addRow([activity.code, activity.fiscalYear, activity.name, activity.program, activity.fundingSource, activity.unit, activity.location, activity.status, null, null, null, null, null, null]);
    setFormula(activitySheet, rowNumber, 9, `COUNTIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber})`, activity.items.length);
    setFormula(activitySheet, rowNumber, 10, `SUMIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd})`, metrics.budget);
    setFormula(activitySheet, rowNumber, 11, `SUMIF('Realisasi Bulanan'!$A$${monthlyStart}:$A$${monthlyEnd},A${rowNumber},'Realisasi Bulanan'!$R$${monthlyStart}:$R$${monthlyEnd})`, metrics.realized);
    setFormula(activitySheet, rowNumber, 12, `J${rowNumber}-K${rowNumber}`, metrics.remaining);
    setFormula(activitySheet, rowNumber, 13, `IFERROR(K${rowNumber}/J${rowNumber},0)`, metrics.financialRate / 100);
    setFormula(activitySheet, rowNumber, 14, `IFERROR(AVERAGEIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$Q$${itemStart}:$Q$${itemEnd}),0)`, metrics.physicalRate / 100);
  });
  styleRows(activitySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + data.activities.length - 1), {
    formulaColumns: [9, 10, 11, 12, 13, 14],
    currencyColumns: [10, 11, 12],
    percentColumns: [13, 14],
    wrapColumns: [3, 4, 7],
  });
  addFilter(activitySheet, 14, FIRST_DATA_ROW + data.activities.length - 1);

  const detailSheet = createDataSheet(
    workbook,
    'Rincian Anggaran',
    'RINCIAN ANGGARAN PER KOMPONEN',
    'Pagu, volume realisasi, realisasi pembelian, sisa pagu, dan progres fisik memakai rumus Excel.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Unit kerja', 'Kategori', 'ID komponen', 'Kode barang', 'Nama komponen', 'Spesifikasi', 'Volume rencana', 'Satuan', 'Harga satuan', 'Pagu', 'Volume realisasi', 'Realisasi pembelian', 'Sisa pagu', 'Progres fisik', 'Permasalahan', 'Tindak lanjut'],
    [20, 10, 34, 20, 24, 20, 16, 34, 30, 14, 12, 17, 18, 16, 19, 18, 14, 30, 30],
  );
  items.forEach(({ activity, item }) => {
    const rowNumber = detailSheet.rowCount + 1;
    detailSheet.addRow([
      activity.code, activity.fiscalYear, activity.name, activity.unit,
      categories.find((category) => category.id === item.categoryId)?.name ?? item.categoryId,
      item.id, item.itemCode ?? '', item.name, item.specifications ?? '',
      item.plannedVolume, item.unit, item.unitPrice, null, null, null, null, null,
      item.issueDescription ?? '', item.followUp ?? '',
    ]);
    const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
    const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
    const itemRange = `'Transaksi Pembelian'!$D$${FIRST_DATA_ROW}:$D$${purchaseEnd}`;
    const quantityRange = `'Transaksi Pembelian'!$H$${FIRST_DATA_ROW}:$H$${purchaseEnd}`;
    const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
    const dateCriteria = `${dateRange},">="&DATE($B${rowNumber},1,1),${dateRange},"<"&DATE($B${rowNumber}+1,1,1)`;
    const countFormula = `COUNTIFS(${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`;
    const manualVolume = itemActualVolume(activity, item);
    setFormula(detailSheet, rowNumber, 13, `J${rowNumber}*L${rowNumber}`, itemBudget(item));
    setFormula(detailSheet, rowNumber, 14, `IF(${countFormula}>0,SUMIFS(${quantityRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria}),${manualVolume})`, manualVolume);
    setFormula(detailSheet, rowNumber, 15, `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`, itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 16, `M${rowNumber}-O${rowNumber}`, itemBudget(item) - itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 17, `IFERROR(N${rowNumber}/J${rowNumber},0)`, item.plannedVolume > 0 ? manualVolume / item.plannedVolume : 0);
  });
  styleRows(detailSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + items.length - 1), {
    inputColumns: [8, 9, 10, 11, 12, 18, 19],
    formulaColumns: [13, 14, 15, 16, 17],
    currencyColumns: [12, 13, 15, 16],
    numberColumns: [10, 14],
    percentColumns: [17],
    wrapColumns: [3, 8, 9, 18, 19],
  });
  addFilter(detailSheet, 19, FIRST_DATA_ROW + items.length - 1);

  categories.forEach((category) => {
    const sheetName = uniqueWorksheetName(workbook, 'Rincian ' + (category.short || category.name));
    const categorySheet = createDataSheet(
      workbook,
      sheetName,
      'RINCIAN BELANJA — ' + category.name.toUpperCase(),
      'Rincian transaksi pembelian untuk kategori ini dari seluruh kegiatan pada workspace.',
      ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Tanggal', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total pembelian', 'Penyedia', 'Nomor bukti', 'Komponen anggaran'],
      [20, 34, 10, 15, 32, 30, 12, 12, 18, 20, 26, 20, 34],
    );
    const categoryPurchases = purchases.filter(({ purchase }) => purchase.categoryId === category.id);
    const firstCategoryRow = FIRST_DATA_ROW;
    const categoryRowCapacity = categoryPurchases.length + TRANSACTION_BUFFER_ROWS;
    const categoryEndRow = firstCategoryRow + categoryRowCapacity - 1;
    const escapedCategoryName = category.name.replace(/"/g, '""');
    const categoryRange = `'Transaksi Pembelian'!$C${FIRST_DATA_ROW}:$C${purchaseEnd}`;
    const aggregateIndex = (rowNumber: number) =>
      `AGGREGATE(15,6,(ROW(${categoryRange})-ROW('Transaksi Pembelian'!$C${FIRST_DATA_ROW})+1)/(${categoryRange}="${escapedCategoryName}"),ROWS($A${FIRST_DATA_ROW}:A${rowNumber}))`;
    const masterValue = (column: string, rowNumber: number) =>
      `IFERROR(INDEX('Transaksi Pembelian'!${column}${FIRST_DATA_ROW}:${column}${purchaseEnd},${aggregateIndex(rowNumber)}),"")`;
    for (let index = 0; index < categoryRowCapacity; index += 1) {
      const rowNumber = categorySheet.rowCount + 1;
      const entry = categoryPurchases[index];
      const linkedItem = entry?.activity.items.find((item) => item.id === entry.purchase.budgetItemId);
      const results: Array<string | number | Date> = entry
        ? [
            entry.activity.code, entry.activity.name, entry.activity.fiscalYear,
            excelDate(entry.purchase.purchaseDate), entry.purchase.name, entry.purchase.specification,
            entry.purchase.quantity, linkedItem?.unit ?? entry.purchase.specification,
            entry.purchase.unitPrice, purchaseAmount(entry.purchase), entry.purchase.supplier,
            entry.purchase.reference, linkedItem?.name ?? '',
          ]
        : Array(13).fill('') as string[];
      categorySheet.addRow(Array(13).fill(null));
      const formulas = [
        masterValue('A', rowNumber),
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$C${FIRST_DATA_ROW}:$C${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$B${FIRST_DATA_ROW}:$B${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        masterValue('B', rowNumber), masterValue('F', rowNumber), masterValue('G', rowNumber),
        masterValue('H', rowNumber), masterValue('I', rowNumber), masterValue('J', rowNumber),
        masterValue('K', rowNumber), masterValue('L', rowNumber), masterValue('M', rowNumber),
        masterValue('E', rowNumber),
      ];
      formulas.forEach((formula, columnIndex) => {
        setFormula(categorySheet, rowNumber, columnIndex + 1, formula, results[columnIndex] ?? '');
      });
    }
    styleRows(categorySheet, firstCategoryRow, categoryEndRow, {
      formulaColumns: Array.from({ length: 13 }, (_, index) => index + 1),
      currencyColumns: [9, 10],
      numberColumns: [7],
      dateColumns: [4],
      wrapColumns: [2, 5, 6, 11, 12, 13],
    });
    addFilter(categorySheet, 13, categoryEndRow);
    const totalRow = categoryEndRow + 1;
    categorySheet.addRow(['', '', '', '', 'TOTAL KATEGORI', '', null, '', '', null, '', '', '']);
    const quantityTotal = categoryPurchases.reduce((sum, entry) => sum + entry.purchase.quantity, 0);
    const purchaseTotal = categoryPurchases.reduce((sum, entry) => sum + purchaseAmount(entry.purchase), 0);
    setFormula(categorySheet, totalRow, 7, `SUM(G${firstCategoryRow}:G${categoryEndRow})`, quantityTotal);
    setFormula(categorySheet, totalRow, 10, `SUM(J${firstCategoryRow}:J${categoryEndRow})`, purchaseTotal);
    styleGroupedTotalRow(categorySheet, totalRow, 13);
  });

  const transactionSheet = createDataSheet(
    workbook,
    'Transaksi Pembelian',
    'TRANSAKSI PEMBELIAN',
    `Input transaksi aktual. Baris kuning disiapkan untuk penambahan transaksi; total dihitung otomatis. ${TRANSACTION_BUFFER_ROWS} baris input tambahan tersedia.`,
    ['Kode kegiatan', 'Tanggal', 'Kategori', 'ID komponen', 'Nama komponen', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total', 'Penyedia', 'Nomor bukti', 'Catatan'],
    [20, 14, 22, 20, 30, 30, 30, 12, 12, 18, 18, 26, 20, 30],
  );
  for (let index = 0; index < purchaseRowCount; index += 1) {
    const entry = purchases[index];
    const rowNumber = FIRST_DATA_ROW + index;
    if (entry) {
      const { activity, purchase } = entry;
      const linkedItem = activity.items.find((item) => item.id === purchase.budgetItemId);
      transactionSheet.addRow([
        activity.code, excelDate(purchase.purchaseDate),
        categories.find((category) => category.id === purchase.categoryId)?.name ?? purchase.categoryId,
        purchase.budgetItemId, linkedItem?.name ?? '', purchase.name,
        purchase.specification, purchase.quantity, linkedItem?.unit ?? '', purchase.unitPrice,
        null, purchase.supplier, purchase.reference, purchase.notes,
      ]);
    } else {
      transactionSheet.addRow(Array(14).fill(null));
    }
    if (!entry || entry.purchase.budgetItemId) {
      const itemRange = `'Rincian Anggaran'!$F${itemStart}:$F${itemEnd}`;
      const lookup = (sourceColumn: string) => `IFERROR(INDEX('Rincian Anggaran'!${sourceColumn}${itemStart}:${sourceColumn}${itemEnd},MATCH($D${rowNumber},${itemRange},0)),"")`;
      setFormula(transactionSheet, rowNumber, 3, `IF($D${rowNumber}="","",${lookup('E')})`, entry ? categories.find((category) => category.id === entry.purchase.categoryId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 5, `IF($D${rowNumber}="","",${lookup('H')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 9, `IF($D${rowNumber}="","",${lookup('K')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.unit ?? '' : '');
    }
    setFormula(transactionSheet, rowNumber, 11, `IF(OR(H${rowNumber}="",H${rowNumber}<=0,J${rowNumber}=""),"",H${rowNumber}*J${rowNumber})`, entry ? purchaseAmount(entry.purchase) : '');
  }
  styleRows(transactionSheet, FIRST_DATA_ROW, purchaseEnd, {
    inputColumns: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 12, 13, 14],
    formulaColumns: [11],
    currencyColumns: [10, 11],
    numberColumns: [8],
    dateColumns: [2],
    wrapColumns: [5, 6, 7, 14],
  });
  for (let row = FIRST_DATA_ROW; row <= purchaseEnd; row += 1) {
    transactionSheet.getCell(row, 2).dataValidation = { type: 'date', operator: 'greaterThan', formulae: ['DATE(2000,1,1)'], allowBlank: true };
    transactionSheet.getCell(row, 8).dataValidation = { type: 'decimal', operator: 'greaterThan', formulae: [0], allowBlank: true };
    transactionSheet.getCell(row, 10).dataValidation = { type: 'decimal', operator: 'greaterThanOrEqual', formulae: [0], allowBlank: true };
  }
  addFilter(transactionSheet, 14, purchaseEnd);

  const inputSheet = createDataSheet(
    workbook,
    'Input Bulanan',
    'INPUT REALISASI BULANAN',
    'Nilai manual dari workspace. Jika transaksi pembelian tersedia pada kategori dan bulan yang sama, nilai transaksi akan dipakai oleh Realisasi Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember', 'Catatan'],
    [20, 34, 10, 24, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 28],
  );
  categoryRows.forEach(({ activity, category }) => {
    const fallback = activity.manualMonthlyRealization?.[category.id] ?? activity.monthlyRealization[category.id] ?? Array(12).fill(0);
    inputSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      ...Array.from({ length: 12 }, (_, month) => Number(fallback[month] ?? 0)), '',
    ]);
  });
  styleRows(inputSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    inputColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    wrapColumns: [2, 4],
  });
  addFilter(inputSheet, 17, FIRST_DATA_ROW + categoryRows.length - 1);

  const monthlySheet = createDataSheet(
    workbook,
    'Realisasi Bulanan',
    'REALISASI KEUANGAN BULANAN',
    'Rumus mengutamakan transaksi aktual pada bulan dan kategori terkait; jika tidak ada transaksi, rumus mengambil Input Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Pagu', ...Array.from({ length: 12 }, (_, month) => formatMonth(month)), 'Total setahun', 'Serapan', 'Sisa'],
    [20, 34, 10, 24, 18, ...Array(12).fill(16), 18, 13, 18],
  );
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    monthlySheet.addRow([activity.code, activity.name, activity.fiscalYear, category.name, null, ...Array(12).fill(null), null, null, null]);
    const detailCode = `'Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd}`;
    const detailCategory = `'Rincian Anggaran'!$E$${itemStart}:$E$${itemEnd}`;
    const detailBudget = `'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd}`;
    setFormula(monthlySheet, rowNumber, 5, `SUMIFS(${detailBudget},${detailCode},$A${rowNumber},${detailCategory},$D${rowNumber})`, budget);
    for (let month = 0; month < 12; month += 1) {
      const monthColumn = 6 + month;
      const inputColumn = 5 + month;
      const excelColumn = String.fromCharCode(64 + inputColumn);
      const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
      const categoryRange = `'Transaksi Pembelian'!$C$${FIRST_DATA_ROW}:$C$${purchaseEnd}`;
      const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
      const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
      const startDate = `DATE($C${rowNumber},${month + 1},1)`;
      const endDate = `EDATE(${startDate},1)`;
      const quantityRange = `'Transaksi Pembelian'!$H${FIRST_DATA_ROW}:$H${purchaseEnd}`;
      const count = `COUNTIFS(${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      const total = `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      setFormula(monthlySheet, rowNumber, monthColumn, `IF(${count}>0,${total},'Input Bulanan'!${excelColumn}${rowNumber})`, monthly[month] ?? 0);
    }
    setFormula(monthlySheet, rowNumber, 18, `SUM(F${rowNumber}:Q${rowNumber})`, monthly.reduce((sum, amount) => sum + amount, 0));
    const rate = budget > 0 ? monthly.reduce((sum, amount) => sum + amount, 0) / budget : 0;
    setFormula(monthlySheet, rowNumber, 19, `IFERROR(R${rowNumber}/E${rowNumber},0)`, rate);
    setFormula(monthlySheet, rowNumber, 20, `E${rowNumber}-R${rowNumber}`, budget - monthly.reduce((sum, amount) => sum + amount, 0));
  });
  styleRows(monthlySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5),
    percentColumns: [19],
    wrapColumns: [2, 4],
  });
  addFilter(monthlySheet, 20, FIRST_DATA_ROW + categoryRows.length - 1);

  const periodicHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    'Triwulan I (Jan–Mar)', 'Triwulan II (Apr–Jun)', 'Triwulan III (Jul–Sep)', 'Triwulan IV (Okt–Des)',
    'Semester I (Jan–Jun)', 'Semester II (Jul–Des)',
    'Total 1 tahun (Jan–Des)', 'Serapan 1 tahun (%)', 'Sisa anggaran 1 tahun (Rp)',
  ];
  const periodicSheet = createGroupedDataSheet(
    workbook,
    'Rekapitulasi 3-6-12 Bulan',
    'REKAPITULASI REALISASI KEUANGAN BERKALA',
    'Rekap Triwulan (3 bulan), Semester (6 bulan), dan Tahunan (12 bulan). Semua angka ditarik dari Database Bulanan/Realisasi Bulanan.',
    periodicHeaders,
    [20, 34, 10, 24, 20, 19, 19, 19, 19, 19, 19, 20, 15, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'PERHITUNGAN SETIAP 3 BULAN (TRIWULAN)', start: 6, end: 9 },
      { label: 'PERHITUNGAN SETIAP 6 BULAN (SEMESTER)', start: 10, end: 11 },
      { label: 'PERHITUNGAN 1 TAHUN (TAHUNAN)', start: 12, end: 14 },
    ],
  );
  const periodicStartRow = 6;
  const monthlyColumnNames = Array.from({ length: 12 }, (_, month) => String.fromCharCode(70 + month));
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = periodicStartRow + index;
    const sourceRow = FIRST_DATA_ROW + index;
    periodicSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      null, null, null, null, null, null, null, null, null, null,
    ]);
    setFormula(periodicSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
    const quarterRanges = [
      [0, 2], [3, 5], [6, 8], [9, 11],
    ] as const;
    const quarterTotals = quarterRanges.map(([start, end]) =>
      monthly.slice(start, end + 1).reduce((sum, amount) => sum + amount, 0),
    );
    quarterRanges.forEach(([start, end], quarter) => {
      const firstColumn = monthlyColumnNames[start]!;
      const lastColumn = monthlyColumnNames[end]!;
      setFormula(
        periodicSheet,
        rowNumber,
        6 + quarter,
        "SUM('Realisasi Bulanan'!" + firstColumn + sourceRow + ':' + lastColumn + sourceRow + ')',
        quarterTotals[quarter]!,
      );
    });
    const semesterOne = monthly.slice(0, 6).reduce((sum, amount) => sum + amount, 0);
    const semesterTwo = monthly.slice(6, 12).reduce((sum, amount) => sum + amount, 0);
    const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(periodicSheet, rowNumber, 10, 'SUM(F' + rowNumber + ':G' + rowNumber + ')', semesterOne);
    setFormula(periodicSheet, rowNumber, 11, 'SUM(H' + rowNumber + ':I' + rowNumber + ')', semesterTwo);
    setFormula(periodicSheet, rowNumber, 12, 'SUM(F' + rowNumber + ':I' + rowNumber + ')', annualRealized);
    setFormula(periodicSheet, rowNumber, 13, 'IFERROR(L' + rowNumber + '/E' + rowNumber + ',0)', budget > 0 ? annualRealized / budget : 0);
    setFormula(periodicSheet, rowNumber, 14, 'E' + rowNumber + '-L' + rowNumber, budget - annualRealized);
  });
  if (categoryRows.length > 0) {
    const periodicEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(periodicSheet, periodicStartRow, periodicEndRow, {
      formulaColumns: Array.from({ length: 10 }, (_, index) => index + 5),
      currencyColumns: [5, 6, 7, 8, 9, 10, 11, 12, 14],
      percentColumns: [13],
      wrapColumns: [2, 4],
    });
    periodicSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: periodicEndRow, column: 14 },
    };
    const totalRow = periodicEndRow + 1;
    periodicSheet.addRow(['', '', '', 'TOTAL KESELURUHAN', ...Array(10).fill(null)]);
    for (let column = 5; column <= 12; column += 1) {
      const columnName = String.fromCharCode(64 + column);
      const total = column === 5
        ? categoryRows.reduce((sum, row) => sum + row.budget, 0)
        : column === 6 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 3).reduce((a, b) => a + b, 0), 0)
        : column === 7 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(3, 6).reduce((a, b) => a + b, 0), 0)
        : column === 8 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 9).reduce((a, b) => a + b, 0), 0)
        : column === 9 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(9, 12).reduce((a, b) => a + b, 0), 0)
        : column === 10 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 6).reduce((a, b) => a + b, 0), 0)
        : column === 11 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 12).reduce((a, b) => a + b, 0), 0)
        : categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
      setFormula(periodicSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + periodicEndRow + ')', total);
    }
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalRealized = categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
    setFormula(periodicSheet, totalRow, 13, 'IFERROR(L' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(periodicSheet, totalRow, 14, 'E' + totalRow + '-L' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(periodicSheet, totalRow, 14);
  } else {
    periodicSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk direkap.', ...Array(10).fill('')]);
  }

  const monthNames = Array.from({ length: 12 }, (_, month) => formatMonth(month));
  const databaseHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    ...monthNames, 'Total 1 tahun (Rp)', 'Serapan 1 tahun (%)', 'Sisa anggaran (Rp)',
  ];
  const databaseSheet = createGroupedDataSheet(
    workbook,
    'Database Bulanan',
    'DATABASE REALISASI KEUANGAN BULANAN (JANUARI–DESEMBER)',
    'Setiap baris menunjukkan satu kategori dalam satu kegiatan. Nilai bulan, total tahunan, serapan, dan sisa terhubung dengan lembar Realisasi Bulanan.',
    databaseHeaders,
    [20, 34, 10, 24, 21, ...Array(12).fill(15), 20, 16, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'REALISASI PER BULAN', start: 6, end: 17 },
      { label: 'REKAPITULASI TAHUNAN', start: 18, end: 20 },
    ],
  );
  if (categoryRows.length > 0) {
    categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
      const rowNumber = periodicStartRow + index;
      const sourceRow = FIRST_DATA_ROW + index;
      databaseSheet.addRow([
        activity.code, activity.name, activity.fiscalYear, category.name,
        null, ...Array(12).fill(null), null, null, null,
      ]);
      setFormula(databaseSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
      for (let month = 0; month < 12; month += 1) {
        const sourceColumn = String.fromCharCode(70 + month);
        setFormula(databaseSheet, rowNumber, 6 + month, "'Realisasi Bulanan'!" + sourceColumn + sourceRow, monthly[month] ?? 0);
      }
      const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
      setFormula(databaseSheet, rowNumber, 18, "'Realisasi Bulanan'!R" + sourceRow, annualRealized);
      setFormula(databaseSheet, rowNumber, 19, "'Realisasi Bulanan'!S" + sourceRow, budget > 0 ? annualRealized / budget : 0);
      setFormula(databaseSheet, rowNumber, 20, "'Realisasi Bulanan'!T" + sourceRow, budget - annualRealized);
    });
    const databaseEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(databaseSheet, periodicStartRow, databaseEndRow, {
      formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
      currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5).concat([20]),
      percentColumns: [19],
      wrapColumns: [2, 4],
    });
    databaseSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: databaseEndRow, column: 20 },
    };
    const totalRow = databaseEndRow + 1;
    databaseSheet.addRow(['', '', '', 'TOTAL REALISASI PER BULAN', ...Array(16).fill(null)]);
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalMonthly = Array.from({ length: 12 }, (_, month) =>
      categoryRows.reduce((sum, row) => sum + (row.monthly[month] ?? 0), 0),
    );
    const totalRealized = totalMonthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(databaseSheet, totalRow, 5, 'SUM(E' + periodicStartRow + ':E' + databaseEndRow + ')', totalBudget);
    totalMonthly.forEach((amount, month) => {
      const column = 6 + month;
      const columnName = String.fromCharCode(64 + column);
      setFormula(databaseSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + databaseEndRow + ')', amount);
    });
    setFormula(databaseSheet, totalRow, 18, 'SUM(R' + periodicStartRow + ':R' + databaseEndRow + ')', totalRealized);
    setFormula(databaseSheet, totalRow, 19, 'IFERROR(R' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(databaseSheet, totalRow, 20, 'E' + totalRow + '-R' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(databaseSheet, totalRow, 20);
  } else {
    databaseSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk ditampilkan.', ...Array(16).fill('')]);
  }

  if (data.logs?.length) {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Riwayat yang tersedia pada workspace saat file diekspor.',
      ['Waktu', 'Pengguna', 'Aksi', 'Ringkasan', 'ID kegiatan'],
      [22, 24, 24, 70, 24],
    );
    data.logs.forEach((log) => logSheet.addRow([log.occurredAt, log.actor, log.action, log.summary, log.activityId ?? '']));
    styleRows(logSheet, FIRST_DATA_ROW, FIRST_DATA_ROW + data.logs.length - 1, { wrapColumns: [4] });
    addFilter(logSheet, 5, FIRST_DATA_ROW + data.logs.length - 1);
  } else {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Belum ada catatan aktivitas pada workspace saat file diekspor.',
      ['Keterangan'],
      [100],
    );
    logSheet.addRow(['Belum ada riwayat aktivitas yang dapat diekspor.']);
  }

  // Keep currency cells visually consistent and make summary input/result colors easy to identify.
  summary.getCell('B5').numFmt = numberFormat;
  summary.getCell('D5').numFmt = numberFormat;
  summary.getCell('F5').numFmt = currencyFormat;
  summary.getCell('H5').numFmt = currencyFormat;
  summary.getCell('J5').numFmt = currencyFormat;
  summary.getRow(5).height = 30;
  summary.getRow(5).eachCell((cell) => {
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.font = { name: 'Aptos', size: 11, bold: true, color: { argb: palette.greenText } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
  });

  for (const sheet of workbook.worksheets) {
    sheet.views = (sheet.views ?? []).map((view) => ({ ...view, showGridLines: false, zoomScale: view.zoomScale ?? 90 }));
    if (!sheet.properties.tabColor) sheet.properties.tabColor = { argb: palette.blueText };
    sheet.headerFooter = {
      oddFooter: '&LRealiTrack | Laporan anggaran dan realisasi&RHalaman &P dari &N',
    };
  }

  const output = await workbook.xlsx.writeBuffer();
  return new Uint8Array(output);
}
 + trendEndRow + '),0)*24,0))',
      result: '■'.repeat(Math.max(0, Math.round((amount / Math.max(1, ...trendValues)) * 24))),
    };
    summary.getCell(rowNumber, 3).font = { name: 'Aptos', size: 10, bold: true, color: { argb: palette.teal } };
    summary.getCell(rowNumber, 1).font = { name: 'Aptos', size: 9, color: { argb: palette.ink } };
  });
  summary.views = [{ state: 'frozen', ySplit: 8, showGridLines: false, zoomScale: 90 }];
  summary.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };

  const activitySheet = createDataSheet(
    workbook,
    'Data Kegiatan',
    'DATA KEGIATAN',
    'Satu baris untuk setiap kegiatan. Kolom hasil dihitung otomatis dari rincian anggaran, transaksi, dan realisasi bulanan.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Program', 'Sumber dana', 'Unit kerja', 'Lokasi', 'Status', 'Jumlah komponen', 'Pagu', 'Realisasi', 'Sisa', 'Serapan', 'Progres fisik'],
    [20, 10, 36, 34, 18, 22, 26, 14, 15, 18, 18, 18, 13, 14],
  );
  data.activities.forEach((activity, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    const metrics = metricsByActivity.get(activity.id) ?? activityMetrics(activity, categories);
    activitySheet.addRow([activity.code, activity.fiscalYear, activity.name, activity.program, activity.fundingSource, activity.unit, activity.location, activity.status, null, null, null, null, null, null]);
    setFormula(activitySheet, rowNumber, 9, `COUNTIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber})`, activity.items.length);
    setFormula(activitySheet, rowNumber, 10, `SUMIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd})`, metrics.budget);
    setFormula(activitySheet, rowNumber, 11, `SUMIF('Realisasi Bulanan'!$A$${monthlyStart}:$A$${monthlyEnd},A${rowNumber},'Realisasi Bulanan'!$R$${monthlyStart}:$R$${monthlyEnd})`, metrics.realized);
    setFormula(activitySheet, rowNumber, 12, `J${rowNumber}-K${rowNumber}`, metrics.remaining);
    setFormula(activitySheet, rowNumber, 13, `IFERROR(K${rowNumber}/J${rowNumber},0)`, metrics.financialRate / 100);
    setFormula(activitySheet, rowNumber, 14, `IFERROR(AVERAGEIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$Q$${itemStart}:$Q$${itemEnd}),0)`, metrics.physicalRate / 100);
  });
  styleRows(activitySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + data.activities.length - 1), {
    formulaColumns: [9, 10, 11, 12, 13, 14],
    currencyColumns: [10, 11, 12],
    percentColumns: [13, 14],
    wrapColumns: [3, 4, 7],
  });
  addFilter(activitySheet, 14, FIRST_DATA_ROW + data.activities.length - 1);

  const detailSheet = createDataSheet(
    workbook,
    'Rincian Anggaran',
    'RINCIAN ANGGARAN PER KOMPONEN',
    'Pagu, volume realisasi, realisasi pembelian, sisa pagu, dan progres fisik memakai rumus Excel.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Unit kerja', 'Kategori', 'ID komponen', 'Kode barang', 'Nama komponen', 'Spesifikasi', 'Volume rencana', 'Satuan', 'Harga satuan', 'Pagu', 'Volume realisasi', 'Realisasi pembelian', 'Sisa pagu', 'Progres fisik', 'Permasalahan', 'Tindak lanjut'],
    [20, 10, 34, 20, 24, 20, 16, 34, 30, 14, 12, 17, 18, 16, 19, 18, 14, 30, 30],
  );
  items.forEach(({ activity, item }) => {
    const rowNumber = detailSheet.rowCount + 1;
    detailSheet.addRow([
      activity.code, activity.fiscalYear, activity.name, activity.unit,
      categories.find((category) => category.id === item.categoryId)?.name ?? item.categoryId,
      item.id, item.itemCode ?? '', item.name, item.specifications ?? '',
      item.plannedVolume, item.unit, item.unitPrice, null, null, null, null, null,
      item.issueDescription ?? '', item.followUp ?? '',
    ]);
    const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
    const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
    const itemRange = `'Transaksi Pembelian'!$D$${FIRST_DATA_ROW}:$D$${purchaseEnd}`;
    const quantityRange = `'Transaksi Pembelian'!$H$${FIRST_DATA_ROW}:$H$${purchaseEnd}`;
    const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
    const dateCriteria = `${dateRange},">="&DATE($B${rowNumber},1,1),${dateRange},"<"&DATE($B${rowNumber}+1,1,1)`;
    const countFormula = `COUNTIFS(${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`;
    const manualVolume = itemActualVolume(activity, item);
    setFormula(detailSheet, rowNumber, 13, `J${rowNumber}*L${rowNumber}`, itemBudget(item));
    setFormula(detailSheet, rowNumber, 14, `IF(${countFormula}>0,SUMIFS(${quantityRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria}),${manualVolume})`, manualVolume);
    setFormula(detailSheet, rowNumber, 15, `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`, itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 16, `M${rowNumber}-O${rowNumber}`, itemBudget(item) - itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 17, `IFERROR(N${rowNumber}/J${rowNumber},0)`, item.plannedVolume > 0 ? manualVolume / item.plannedVolume : 0);
  });
  styleRows(detailSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + items.length - 1), {
    inputColumns: [8, 9, 10, 11, 12, 18, 19],
    formulaColumns: [13, 14, 15, 16, 17],
    currencyColumns: [12, 13, 15, 16],
    numberColumns: [10, 14],
    percentColumns: [17],
    wrapColumns: [3, 8, 9, 18, 19],
  });
  addFilter(detailSheet, 19, FIRST_DATA_ROW + items.length - 1);

  categories.forEach((category) => {
    const sheetName = uniqueWorksheetName(workbook, 'Rincian ' + (category.short || category.name));
    const categorySheet = createDataSheet(
      workbook,
      sheetName,
      'RINCIAN BELANJA — ' + category.name.toUpperCase(),
      'Rincian transaksi pembelian untuk kategori ini dari seluruh kegiatan pada workspace.',
      ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Tanggal', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total pembelian', 'Penyedia', 'Nomor bukti', 'Komponen anggaran'],
      [20, 34, 10, 15, 32, 30, 12, 12, 18, 20, 26, 20, 34],
    );
    const categoryPurchases = purchases.filter(({ purchase }) => purchase.categoryId === category.id);
    const firstCategoryRow = FIRST_DATA_ROW;
    const categoryRowCapacity = categoryPurchases.length + TRANSACTION_BUFFER_ROWS;
    const categoryEndRow = firstCategoryRow + categoryRowCapacity - 1;
    const escapedCategoryName = category.name.replace(/"/g, '""');
    const categoryRange = `'Transaksi Pembelian'!$C${FIRST_DATA_ROW}:$C${purchaseEnd}`;
    const aggregateIndex = (rowNumber: number) =>
      `AGGREGATE(15,6,(ROW(${categoryRange})-ROW('Transaksi Pembelian'!$C${FIRST_DATA_ROW})+1)/(${categoryRange}="${escapedCategoryName}"),ROWS($A${FIRST_DATA_ROW}:A${rowNumber}))`;
    const masterValue = (column: string, rowNumber: number) =>
      `IFERROR(INDEX('Transaksi Pembelian'!${column}${FIRST_DATA_ROW}:${column}${purchaseEnd},${aggregateIndex(rowNumber)}),"")`;
    for (let index = 0; index < categoryRowCapacity; index += 1) {
      const rowNumber = categorySheet.rowCount + 1;
      const entry = categoryPurchases[index];
      const linkedItem = entry?.activity.items.find((item) => item.id === entry.purchase.budgetItemId);
      const results: Array<string | number | Date> = entry
        ? [
            entry.activity.code, entry.activity.name, entry.activity.fiscalYear,
            excelDate(entry.purchase.purchaseDate), entry.purchase.name, entry.purchase.specification,
            entry.purchase.quantity, linkedItem?.unit ?? entry.purchase.specification,
            entry.purchase.unitPrice, purchaseAmount(entry.purchase), entry.purchase.supplier,
            entry.purchase.reference, linkedItem?.name ?? '',
          ]
        : Array(13).fill('') as string[];
      categorySheet.addRow(Array(13).fill(null));
      const formulas = [
        masterValue('A', rowNumber),
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$C${FIRST_DATA_ROW}:$C${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$B${FIRST_DATA_ROW}:$B${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        masterValue('B', rowNumber), masterValue('F', rowNumber), masterValue('G', rowNumber),
        masterValue('H', rowNumber), masterValue('I', rowNumber), masterValue('J', rowNumber),
        masterValue('K', rowNumber), masterValue('L', rowNumber), masterValue('M', rowNumber),
        masterValue('E', rowNumber),
      ];
      formulas.forEach((formula, columnIndex) => {
        setFormula(categorySheet, rowNumber, columnIndex + 1, formula, results[columnIndex] ?? '');
      });
    }
    styleRows(categorySheet, firstCategoryRow, categoryEndRow, {
      formulaColumns: Array.from({ length: 13 }, (_, index) => index + 1),
      currencyColumns: [9, 10],
      numberColumns: [7],
      dateColumns: [4],
      wrapColumns: [2, 5, 6, 11, 12, 13],
    });
    addFilter(categorySheet, 13, categoryEndRow);
    const totalRow = categoryEndRow + 1;
    categorySheet.addRow(['', '', '', '', 'TOTAL KATEGORI', '', null, '', '', null, '', '', '']);
    const quantityTotal = categoryPurchases.reduce((sum, entry) => sum + entry.purchase.quantity, 0);
    const purchaseTotal = categoryPurchases.reduce((sum, entry) => sum + purchaseAmount(entry.purchase), 0);
    setFormula(categorySheet, totalRow, 7, `SUM(G${firstCategoryRow}:G${categoryEndRow})`, quantityTotal);
    setFormula(categorySheet, totalRow, 10, `SUM(J${firstCategoryRow}:J${categoryEndRow})`, purchaseTotal);
    styleGroupedTotalRow(categorySheet, totalRow, 13);
  });

  const transactionSheet = createDataSheet(
    workbook,
    'Transaksi Pembelian',
    'TRANSAKSI PEMBELIAN',
    `Input transaksi aktual. Baris kuning disiapkan untuk penambahan transaksi; total dihitung otomatis. ${TRANSACTION_BUFFER_ROWS} baris input tambahan tersedia.`,
    ['Kode kegiatan', 'Tanggal', 'Kategori', 'ID komponen', 'Nama komponen', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total', 'Penyedia', 'Nomor bukti', 'Catatan'],
    [20, 14, 22, 20, 30, 30, 30, 12, 12, 18, 18, 26, 20, 30],
  );
  for (let index = 0; index < purchaseRowCount; index += 1) {
    const entry = purchases[index];
    const rowNumber = FIRST_DATA_ROW + index;
    if (entry) {
      const { activity, purchase } = entry;
      const linkedItem = activity.items.find((item) => item.id === purchase.budgetItemId);
      transactionSheet.addRow([
        activity.code, excelDate(purchase.purchaseDate),
        categories.find((category) => category.id === purchase.categoryId)?.name ?? purchase.categoryId,
        purchase.budgetItemId, linkedItem?.name ?? '', purchase.name,
        purchase.specification, purchase.quantity, linkedItem?.unit ?? '', purchase.unitPrice,
        null, purchase.supplier, purchase.reference, purchase.notes,
      ]);
    } else {
      transactionSheet.addRow(Array(14).fill(null));
    }
    if (!entry || entry.purchase.budgetItemId) {
      const itemRange = `'Rincian Anggaran'!$F${itemStart}:$F${itemEnd}`;
      const lookup = (sourceColumn: string) => `IFERROR(INDEX('Rincian Anggaran'!${sourceColumn}${itemStart}:${sourceColumn}${itemEnd},MATCH($D${rowNumber},${itemRange},0)),"")`;
      setFormula(transactionSheet, rowNumber, 3, `IF($D${rowNumber}="","",${lookup('E')})`, entry ? categories.find((category) => category.id === entry.purchase.categoryId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 5, `IF($D${rowNumber}="","",${lookup('H')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 9, `IF($D${rowNumber}="","",${lookup('K')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.unit ?? '' : '');
    }
    setFormula(transactionSheet, rowNumber, 11, `IF(OR(H${rowNumber}="",H${rowNumber}<=0,J${rowNumber}=""),"",H${rowNumber}*J${rowNumber})`, entry ? purchaseAmount(entry.purchase) : '');
  }
  styleRows(transactionSheet, FIRST_DATA_ROW, purchaseEnd, {
    inputColumns: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 12, 13, 14],
    formulaColumns: [11],
    currencyColumns: [10, 11],
    numberColumns: [8],
    dateColumns: [2],
    wrapColumns: [5, 6, 7, 14],
  });
  for (let row = FIRST_DATA_ROW; row <= purchaseEnd; row += 1) {
    transactionSheet.getCell(row, 2).dataValidation = { type: 'date', operator: 'greaterThan', formulae: ['DATE(2000,1,1)'], allowBlank: true };
    transactionSheet.getCell(row, 8).dataValidation = { type: 'decimal', operator: 'greaterThan', formulae: [0], allowBlank: true };
    transactionSheet.getCell(row, 10).dataValidation = { type: 'decimal', operator: 'greaterThanOrEqual', formulae: [0], allowBlank: true };
  }
  addFilter(transactionSheet, 14, purchaseEnd);

  const inputSheet = createDataSheet(
    workbook,
    'Input Bulanan',
    'INPUT REALISASI BULANAN',
    'Nilai manual dari workspace. Jika transaksi pembelian tersedia pada kategori dan bulan yang sama, nilai transaksi akan dipakai oleh Realisasi Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember', 'Catatan'],
    [20, 34, 10, 24, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 28],
  );
  categoryRows.forEach(({ activity, category }) => {
    const fallback = activity.manualMonthlyRealization?.[category.id] ?? activity.monthlyRealization[category.id] ?? Array(12).fill(0);
    inputSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      ...Array.from({ length: 12 }, (_, month) => Number(fallback[month] ?? 0)), '',
    ]);
  });
  styleRows(inputSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    inputColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    wrapColumns: [2, 4],
  });
  addFilter(inputSheet, 17, FIRST_DATA_ROW + categoryRows.length - 1);

  const monthlySheet = createDataSheet(
    workbook,
    'Realisasi Bulanan',
    'REALISASI KEUANGAN BULANAN',
    'Rumus mengutamakan transaksi aktual pada bulan dan kategori terkait; jika tidak ada transaksi, rumus mengambil Input Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Pagu', ...Array.from({ length: 12 }, (_, month) => formatMonth(month)), 'Total setahun', 'Serapan', 'Sisa'],
    [20, 34, 10, 24, 18, ...Array(12).fill(16), 18, 13, 18],
  );
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    monthlySheet.addRow([activity.code, activity.name, activity.fiscalYear, category.name, null, ...Array(12).fill(null), null, null, null]);
    const detailCode = `'Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd}`;
    const detailCategory = `'Rincian Anggaran'!$E$${itemStart}:$E$${itemEnd}`;
    const detailBudget = `'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd}`;
    setFormula(monthlySheet, rowNumber, 5, `SUMIFS(${detailBudget},${detailCode},$A${rowNumber},${detailCategory},$D${rowNumber})`, budget);
    for (let month = 0; month < 12; month += 1) {
      const monthColumn = 6 + month;
      const inputColumn = 5 + month;
      const excelColumn = String.fromCharCode(64 + inputColumn);
      const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
      const categoryRange = `'Transaksi Pembelian'!$C$${FIRST_DATA_ROW}:$C$${purchaseEnd}`;
      const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
      const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
      const startDate = `DATE($C${rowNumber},${month + 1},1)`;
      const endDate = `EDATE(${startDate},1)`;
      const quantityRange = `'Transaksi Pembelian'!$H${FIRST_DATA_ROW}:$H${purchaseEnd}`;
      const count = `COUNTIFS(${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      const total = `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      setFormula(monthlySheet, rowNumber, monthColumn, `IF(${count}>0,${total},'Input Bulanan'!${excelColumn}${rowNumber})`, monthly[month] ?? 0);
    }
    setFormula(monthlySheet, rowNumber, 18, `SUM(F${rowNumber}:Q${rowNumber})`, monthly.reduce((sum, amount) => sum + amount, 0));
    const rate = budget > 0 ? monthly.reduce((sum, amount) => sum + amount, 0) / budget : 0;
    setFormula(monthlySheet, rowNumber, 19, `IFERROR(R${rowNumber}/E${rowNumber},0)`, rate);
    setFormula(monthlySheet, rowNumber, 20, `E${rowNumber}-R${rowNumber}`, budget - monthly.reduce((sum, amount) => sum + amount, 0));
  });
  styleRows(monthlySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5),
    percentColumns: [19],
    wrapColumns: [2, 4],
  });
  addFilter(monthlySheet, 20, FIRST_DATA_ROW + categoryRows.length - 1);

  const periodicHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    'Triwulan I (Jan–Mar)', 'Triwulan II (Apr–Jun)', 'Triwulan III (Jul–Sep)', 'Triwulan IV (Okt–Des)',
    'Semester I (Jan–Jun)', 'Semester II (Jul–Des)',
    'Total 1 tahun (Jan–Des)', 'Serapan 1 tahun (%)', 'Sisa anggaran 1 tahun (Rp)',
  ];
  const periodicSheet = createGroupedDataSheet(
    workbook,
    'Rekapitulasi 3-6-12 Bulan',
    'REKAPITULASI REALISASI KEUANGAN BERKALA',
    'Rekap Triwulan (3 bulan), Semester (6 bulan), dan Tahunan (12 bulan). Semua angka ditarik dari Database Bulanan/Realisasi Bulanan.',
    periodicHeaders,
    [20, 34, 10, 24, 20, 19, 19, 19, 19, 19, 19, 20, 15, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'PERHITUNGAN SETIAP 3 BULAN (TRIWULAN)', start: 6, end: 9 },
      { label: 'PERHITUNGAN SETIAP 6 BULAN (SEMESTER)', start: 10, end: 11 },
      { label: 'PERHITUNGAN 1 TAHUN (TAHUNAN)', start: 12, end: 14 },
    ],
  );
  const periodicStartRow = 6;
  const monthlyColumnNames = Array.from({ length: 12 }, (_, month) => String.fromCharCode(70 + month));
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = periodicStartRow + index;
    const sourceRow = FIRST_DATA_ROW + index;
    periodicSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      null, null, null, null, null, null, null, null, null, null,
    ]);
    setFormula(periodicSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
    const quarterRanges = [
      [0, 2], [3, 5], [6, 8], [9, 11],
    ] as const;
    const quarterTotals = quarterRanges.map(([start, end]) =>
      monthly.slice(start, end + 1).reduce((sum, amount) => sum + amount, 0),
    );
    quarterRanges.forEach(([start, end], quarter) => {
      const firstColumn = monthlyColumnNames[start]!;
      const lastColumn = monthlyColumnNames[end]!;
      setFormula(
        periodicSheet,
        rowNumber,
        6 + quarter,
        "SUM('Realisasi Bulanan'!" + firstColumn + sourceRow + ':' + lastColumn + sourceRow + ')',
        quarterTotals[quarter]!,
      );
    });
    const semesterOne = monthly.slice(0, 6).reduce((sum, amount) => sum + amount, 0);
    const semesterTwo = monthly.slice(6, 12).reduce((sum, amount) => sum + amount, 0);
    const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(periodicSheet, rowNumber, 10, 'SUM(F' + rowNumber + ':G' + rowNumber + ')', semesterOne);
    setFormula(periodicSheet, rowNumber, 11, 'SUM(H' + rowNumber + ':I' + rowNumber + ')', semesterTwo);
    setFormula(periodicSheet, rowNumber, 12, 'SUM(F' + rowNumber + ':I' + rowNumber + ')', annualRealized);
    setFormula(periodicSheet, rowNumber, 13, 'IFERROR(L' + rowNumber + '/E' + rowNumber + ',0)', budget > 0 ? annualRealized / budget : 0);
    setFormula(periodicSheet, rowNumber, 14, 'E' + rowNumber + '-L' + rowNumber, budget - annualRealized);
  });
  if (categoryRows.length > 0) {
    const periodicEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(periodicSheet, periodicStartRow, periodicEndRow, {
      formulaColumns: Array.from({ length: 10 }, (_, index) => index + 5),
      currencyColumns: [5, 6, 7, 8, 9, 10, 11, 12, 14],
      percentColumns: [13],
      wrapColumns: [2, 4],
    });
    periodicSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: periodicEndRow, column: 14 },
    };
    const totalRow = periodicEndRow + 1;
    periodicSheet.addRow(['', '', '', 'TOTAL KESELURUHAN', ...Array(10).fill(null)]);
    for (let column = 5; column <= 12; column += 1) {
      const columnName = String.fromCharCode(64 + column);
      const total = column === 5
        ? categoryRows.reduce((sum, row) => sum + row.budget, 0)
        : column === 6 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 3).reduce((a, b) => a + b, 0), 0)
        : column === 7 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(3, 6).reduce((a, b) => a + b, 0), 0)
        : column === 8 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 9).reduce((a, b) => a + b, 0), 0)
        : column === 9 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(9, 12).reduce((a, b) => a + b, 0), 0)
        : column === 10 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 6).reduce((a, b) => a + b, 0), 0)
        : column === 11 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 12).reduce((a, b) => a + b, 0), 0)
        : categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
      setFormula(periodicSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + periodicEndRow + ')', total);
    }
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalRealized = categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
    setFormula(periodicSheet, totalRow, 13, 'IFERROR(L' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(periodicSheet, totalRow, 14, 'E' + totalRow + '-L' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(periodicSheet, totalRow, 14);
  } else {
    periodicSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk direkap.', ...Array(10).fill('')]);
  }

  const monthNames = Array.from({ length: 12 }, (_, month) => formatMonth(month));
  const databaseHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    ...monthNames, 'Total 1 tahun (Rp)', 'Serapan 1 tahun (%)', 'Sisa anggaran (Rp)',
  ];
  const databaseSheet = createGroupedDataSheet(
    workbook,
    'Database Bulanan',
    'DATABASE REALISASI KEUANGAN BULANAN (JANUARI–DESEMBER)',
    'Setiap baris menunjukkan satu kategori dalam satu kegiatan. Nilai bulan, total tahunan, serapan, dan sisa terhubung dengan lembar Realisasi Bulanan.',
    databaseHeaders,
    [20, 34, 10, 24, 21, ...Array(12).fill(15), 20, 16, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'REALISASI PER BULAN', start: 6, end: 17 },
      { label: 'REKAPITULASI TAHUNAN', start: 18, end: 20 },
    ],
  );
  if (categoryRows.length > 0) {
    categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
      const rowNumber = periodicStartRow + index;
      const sourceRow = FIRST_DATA_ROW + index;
      databaseSheet.addRow([
        activity.code, activity.name, activity.fiscalYear, category.name,
        null, ...Array(12).fill(null), null, null, null,
      ]);
      setFormula(databaseSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
      for (let month = 0; month < 12; month += 1) {
        const sourceColumn = String.fromCharCode(70 + month);
        setFormula(databaseSheet, rowNumber, 6 + month, "'Realisasi Bulanan'!" + sourceColumn + sourceRow, monthly[month] ?? 0);
      }
      const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
      setFormula(databaseSheet, rowNumber, 18, "'Realisasi Bulanan'!R" + sourceRow, annualRealized);
      setFormula(databaseSheet, rowNumber, 19, "'Realisasi Bulanan'!S" + sourceRow, budget > 0 ? annualRealized / budget : 0);
      setFormula(databaseSheet, rowNumber, 20, "'Realisasi Bulanan'!T" + sourceRow, budget - annualRealized);
    });
    const databaseEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(databaseSheet, periodicStartRow, databaseEndRow, {
      formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
      currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5).concat([20]),
      percentColumns: [19],
      wrapColumns: [2, 4],
    });
    databaseSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: databaseEndRow, column: 20 },
    };
    const totalRow = databaseEndRow + 1;
    databaseSheet.addRow(['', '', '', 'TOTAL REALISASI PER BULAN', ...Array(16).fill(null)]);
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalMonthly = Array.from({ length: 12 }, (_, month) =>
      categoryRows.reduce((sum, row) => sum + (row.monthly[month] ?? 0), 0),
    );
    const totalRealized = totalMonthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(databaseSheet, totalRow, 5, 'SUM(E' + periodicStartRow + ':E' + databaseEndRow + ')', totalBudget);
    totalMonthly.forEach((amount, month) => {
      const column = 6 + month;
      const columnName = String.fromCharCode(64 + column);
      setFormula(databaseSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + databaseEndRow + ')', amount);
    });
    setFormula(databaseSheet, totalRow, 18, 'SUM(R' + periodicStartRow + ':R' + databaseEndRow + ')', totalRealized);
    setFormula(databaseSheet, totalRow, 19, 'IFERROR(R' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(databaseSheet, totalRow, 20, 'E' + totalRow + '-R' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(databaseSheet, totalRow, 20);
  } else {
    databaseSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk ditampilkan.', ...Array(16).fill('')]);
  }

  if (data.logs?.length) {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Riwayat yang tersedia pada workspace saat file diekspor.',
      ['Waktu', 'Pengguna', 'Aksi', 'Ringkasan', 'ID kegiatan'],
      [22, 24, 24, 70, 24],
    );
    data.logs.forEach((log) => logSheet.addRow([log.occurredAt, log.actor, log.action, log.summary, log.activityId ?? '']));
    styleRows(logSheet, FIRST_DATA_ROW, FIRST_DATA_ROW + data.logs.length - 1, { wrapColumns: [4] });
    addFilter(logSheet, 5, FIRST_DATA_ROW + data.logs.length - 1);
  } else {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Belum ada catatan aktivitas pada workspace saat file diekspor.',
      ['Keterangan'],
      [100],
    );
    logSheet.addRow(['Belum ada riwayat aktivitas yang dapat diekspor.']);
  }

  // Keep currency cells visually consistent and make summary input/result colors easy to identify.
  summary.getCell('B5').numFmt = numberFormat;
  summary.getCell('D5').numFmt = numberFormat;
  summary.getCell('F5').numFmt = currencyFormat;
  summary.getCell('H5').numFmt = currencyFormat;
  summary.getCell('J5').numFmt = currencyFormat;
  summary.getRow(5).height = 30;
  summary.getRow(5).eachCell((cell) => {
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.font = { name: 'Aptos', size: 11, bold: true, color: { argb: palette.greenText } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
  });

  for (const sheet of workbook.worksheets) {
    sheet.views = (sheet.views ?? []).map((view) => ({ ...view, showGridLines: false, zoomScale: view.zoomScale ?? 90 }));
    if (!sheet.properties.tabColor) sheet.properties.tabColor = { argb: palette.blueText };
    sheet.headerFooter = {
      oddFooter: '&LRealiTrack | Laporan anggaran dan realisasi&RHalaman &P dari &N',
    };
  }

  const output = await workbook.xlsx.writeBuffer();
  return new Uint8Array(output);
}
 + FIRST_DATA_ROW + ':$C
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Riwayat yang tersedia pada workspace saat file diekspor.',
      ['Waktu', 'Pengguna', 'Aksi', 'Ringkasan', 'ID kegiatan'],
      [22, 24, 24, 70, 24],
    );
    data.logs.forEach((log) => logSheet.addRow([log.occurredAt, log.actor, log.action, log.summary, log.activityId ?? '']));
    styleRows(logSheet, FIRST_DATA_ROW, FIRST_DATA_ROW + data.logs.length - 1, { wrapColumns: [4] });
    addFilter(logSheet, 5, FIRST_DATA_ROW + data.logs.length - 1);
  } else {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Belum ada catatan aktivitas pada workspace saat file diekspor.',
      ['Keterangan'],
      [100],
    );
    logSheet.addRow(['Belum ada riwayat aktivitas yang dapat diekspor.']);
  }

  // Keep currency cells visually consistent and make summary input/result colors easy to identify.
  summary.getCell('B5').numFmt = numberFormat;
  summary.getCell('D5').numFmt = numberFormat;
  summary.getCell('F5').numFmt = currencyFormat;
  summary.getCell('H5').numFmt = currencyFormat;
  summary.getCell('J5').numFmt = currencyFormat;
  summary.getRow(5).height = 30;
  summary.getRow(5).eachCell((cell) => {
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.font = { name: 'Aptos', size: 11, bold: true, color: { argb: palette.greenText } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
  });

  for (const sheet of workbook.worksheets) {
    sheet.views = (sheet.views ?? []).map((view) => ({ ...view, showGridLines: false, zoomScale: view.zoomScale ?? 90 }));
    if (!sheet.properties.tabColor) sheet.properties.tabColor = { argb: palette.blueText };
    sheet.headerFooter = {
      oddFooter: '&LRealiTrack | Laporan anggaran dan realisasi&RHalaman &P dari &N',
    };
  }

  const output = await workbook.xlsx.writeBuffer();
  return new Uint8Array(output);
}
 + trendStartRow + ':$B
  summary.views = [{ state: 'frozen', ySplit: 8, showGridLines: false, zoomScale: 90 }];
  summary.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };

  const activitySheet = createDataSheet(
    workbook,
    'Data Kegiatan',
    'DATA KEGIATAN',
    'Satu baris untuk setiap kegiatan. Kolom hasil dihitung otomatis dari rincian anggaran, transaksi, dan realisasi bulanan.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Program', 'Sumber dana', 'Unit kerja', 'Lokasi', 'Status', 'Jumlah komponen', 'Pagu', 'Realisasi', 'Sisa', 'Serapan', 'Progres fisik'],
    [20, 10, 36, 34, 18, 22, 26, 14, 15, 18, 18, 18, 13, 14],
  );
  data.activities.forEach((activity, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    const metrics = metricsByActivity.get(activity.id) ?? activityMetrics(activity, categories);
    activitySheet.addRow([activity.code, activity.fiscalYear, activity.name, activity.program, activity.fundingSource, activity.unit, activity.location, activity.status, null, null, null, null, null, null]);
    setFormula(activitySheet, rowNumber, 9, `COUNTIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber})`, activity.items.length);
    setFormula(activitySheet, rowNumber, 10, `SUMIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd})`, metrics.budget);
    setFormula(activitySheet, rowNumber, 11, `SUMIF('Realisasi Bulanan'!$A$${monthlyStart}:$A$${monthlyEnd},A${rowNumber},'Realisasi Bulanan'!$R$${monthlyStart}:$R$${monthlyEnd})`, metrics.realized);
    setFormula(activitySheet, rowNumber, 12, `J${rowNumber}-K${rowNumber}`, metrics.remaining);
    setFormula(activitySheet, rowNumber, 13, `IFERROR(K${rowNumber}/J${rowNumber},0)`, metrics.financialRate / 100);
    setFormula(activitySheet, rowNumber, 14, `IFERROR(AVERAGEIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$Q$${itemStart}:$Q$${itemEnd}),0)`, metrics.physicalRate / 100);
  });
  styleRows(activitySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + data.activities.length - 1), {
    formulaColumns: [9, 10, 11, 12, 13, 14],
    currencyColumns: [10, 11, 12],
    percentColumns: [13, 14],
    wrapColumns: [3, 4, 7],
  });
  addFilter(activitySheet, 14, FIRST_DATA_ROW + data.activities.length - 1);

  const detailSheet = createDataSheet(
    workbook,
    'Rincian Anggaran',
    'RINCIAN ANGGARAN PER KOMPONEN',
    'Pagu, volume realisasi, realisasi pembelian, sisa pagu, dan progres fisik memakai rumus Excel.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Unit kerja', 'Kategori', 'ID komponen', 'Kode barang', 'Nama komponen', 'Spesifikasi', 'Volume rencana', 'Satuan', 'Harga satuan', 'Pagu', 'Volume realisasi', 'Realisasi pembelian', 'Sisa pagu', 'Progres fisik', 'Permasalahan', 'Tindak lanjut'],
    [20, 10, 34, 20, 24, 20, 16, 34, 30, 14, 12, 17, 18, 16, 19, 18, 14, 30, 30],
  );
  items.forEach(({ activity, item }) => {
    const rowNumber = detailSheet.rowCount + 1;
    detailSheet.addRow([
      activity.code, activity.fiscalYear, activity.name, activity.unit,
      categories.find((category) => category.id === item.categoryId)?.name ?? item.categoryId,
      item.id, item.itemCode ?? '', item.name, item.specifications ?? '',
      item.plannedVolume, item.unit, item.unitPrice, null, null, null, null, null,
      item.issueDescription ?? '', item.followUp ?? '',
    ]);
    const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
    const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
    const itemRange = `'Transaksi Pembelian'!$D$${FIRST_DATA_ROW}:$D$${purchaseEnd}`;
    const quantityRange = `'Transaksi Pembelian'!$H$${FIRST_DATA_ROW}:$H$${purchaseEnd}`;
    const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
    const dateCriteria = `${dateRange},">="&DATE($B${rowNumber},1,1),${dateRange},"<"&DATE($B${rowNumber}+1,1,1)`;
    const countFormula = `COUNTIFS(${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`;
    const manualVolume = itemActualVolume(activity, item);
    setFormula(detailSheet, rowNumber, 13, `J${rowNumber}*L${rowNumber}`, itemBudget(item));
    setFormula(detailSheet, rowNumber, 14, `IF(${countFormula}>0,SUMIFS(${quantityRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria}),${manualVolume})`, manualVolume);
    setFormula(detailSheet, rowNumber, 15, `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`, itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 16, `M${rowNumber}-O${rowNumber}`, itemBudget(item) - itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 17, `IFERROR(N${rowNumber}/J${rowNumber},0)`, item.plannedVolume > 0 ? manualVolume / item.plannedVolume : 0);
  });
  styleRows(detailSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + items.length - 1), {
    inputColumns: [8, 9, 10, 11, 12, 18, 19],
    formulaColumns: [13, 14, 15, 16, 17],
    currencyColumns: [12, 13, 15, 16],
    numberColumns: [10, 14],
    percentColumns: [17],
    wrapColumns: [3, 8, 9, 18, 19],
  });
  addFilter(detailSheet, 19, FIRST_DATA_ROW + items.length - 1);

  categories.forEach((category) => {
    const sheetName = uniqueWorksheetName(workbook, 'Rincian ' + (category.short || category.name));
    const categorySheet = createDataSheet(
      workbook,
      sheetName,
      'RINCIAN BELANJA — ' + category.name.toUpperCase(),
      'Rincian transaksi pembelian untuk kategori ini dari seluruh kegiatan pada workspace.',
      ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Tanggal', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total pembelian', 'Penyedia', 'Nomor bukti', 'Komponen anggaran'],
      [20, 34, 10, 15, 32, 30, 12, 12, 18, 20, 26, 20, 34],
    );
    const categoryPurchases = purchases.filter(({ purchase }) => purchase.categoryId === category.id);
    const firstCategoryRow = FIRST_DATA_ROW;
    const categoryRowCapacity = categoryPurchases.length + TRANSACTION_BUFFER_ROWS;
    const categoryEndRow = firstCategoryRow + categoryRowCapacity - 1;
    const escapedCategoryName = category.name.replace(/"/g, '""');
    const categoryRange = `'Transaksi Pembelian'!$C${FIRST_DATA_ROW}:$C${purchaseEnd}`;
    const aggregateIndex = (rowNumber: number) =>
      `AGGREGATE(15,6,(ROW(${categoryRange})-ROW('Transaksi Pembelian'!$C${FIRST_DATA_ROW})+1)/(${categoryRange}="${escapedCategoryName}"),ROWS($A${FIRST_DATA_ROW}:A${rowNumber}))`;
    const masterValue = (column: string, rowNumber: number) =>
      `IFERROR(INDEX('Transaksi Pembelian'!${column}${FIRST_DATA_ROW}:${column}${purchaseEnd},${aggregateIndex(rowNumber)}),"")`;
    for (let index = 0; index < categoryRowCapacity; index += 1) {
      const rowNumber = categorySheet.rowCount + 1;
      const entry = categoryPurchases[index];
      const linkedItem = entry?.activity.items.find((item) => item.id === entry.purchase.budgetItemId);
      const results: Array<string | number | Date> = entry
        ? [
            entry.activity.code, entry.activity.name, entry.activity.fiscalYear,
            excelDate(entry.purchase.purchaseDate), entry.purchase.name, entry.purchase.specification,
            entry.purchase.quantity, linkedItem?.unit ?? entry.purchase.specification,
            entry.purchase.unitPrice, purchaseAmount(entry.purchase), entry.purchase.supplier,
            entry.purchase.reference, linkedItem?.name ?? '',
          ]
        : Array(13).fill('') as string[];
      categorySheet.addRow(Array(13).fill(null));
      const formulas = [
        masterValue('A', rowNumber),
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$C${FIRST_DATA_ROW}:$C${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$B${FIRST_DATA_ROW}:$B${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        masterValue('B', rowNumber), masterValue('F', rowNumber), masterValue('G', rowNumber),
        masterValue('H', rowNumber), masterValue('I', rowNumber), masterValue('J', rowNumber),
        masterValue('K', rowNumber), masterValue('L', rowNumber), masterValue('M', rowNumber),
        masterValue('E', rowNumber),
      ];
      formulas.forEach((formula, columnIndex) => {
        setFormula(categorySheet, rowNumber, columnIndex + 1, formula, results[columnIndex] ?? '');
      });
    }
    styleRows(categorySheet, firstCategoryRow, categoryEndRow, {
      formulaColumns: Array.from({ length: 13 }, (_, index) => index + 1),
      currencyColumns: [9, 10],
      numberColumns: [7],
      dateColumns: [4],
      wrapColumns: [2, 5, 6, 11, 12, 13],
    });
    addFilter(categorySheet, 13, categoryEndRow);
    const totalRow = categoryEndRow + 1;
    categorySheet.addRow(['', '', '', '', 'TOTAL KATEGORI', '', null, '', '', null, '', '', '']);
    const quantityTotal = categoryPurchases.reduce((sum, entry) => sum + entry.purchase.quantity, 0);
    const purchaseTotal = categoryPurchases.reduce((sum, entry) => sum + purchaseAmount(entry.purchase), 0);
    setFormula(categorySheet, totalRow, 7, `SUM(G${firstCategoryRow}:G${categoryEndRow})`, quantityTotal);
    setFormula(categorySheet, totalRow, 10, `SUM(J${firstCategoryRow}:J${categoryEndRow})`, purchaseTotal);
    styleGroupedTotalRow(categorySheet, totalRow, 13);
  });

  const transactionSheet = createDataSheet(
    workbook,
    'Transaksi Pembelian',
    'TRANSAKSI PEMBELIAN',
    `Input transaksi aktual. Baris kuning disiapkan untuk penambahan transaksi; total dihitung otomatis. ${TRANSACTION_BUFFER_ROWS} baris input tambahan tersedia.`,
    ['Kode kegiatan', 'Tanggal', 'Kategori', 'ID komponen', 'Nama komponen', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total', 'Penyedia', 'Nomor bukti', 'Catatan'],
    [20, 14, 22, 20, 30, 30, 30, 12, 12, 18, 18, 26, 20, 30],
  );
  for (let index = 0; index < purchaseRowCount; index += 1) {
    const entry = purchases[index];
    const rowNumber = FIRST_DATA_ROW + index;
    if (entry) {
      const { activity, purchase } = entry;
      const linkedItem = activity.items.find((item) => item.id === purchase.budgetItemId);
      transactionSheet.addRow([
        activity.code, excelDate(purchase.purchaseDate),
        categories.find((category) => category.id === purchase.categoryId)?.name ?? purchase.categoryId,
        purchase.budgetItemId, linkedItem?.name ?? '', purchase.name,
        purchase.specification, purchase.quantity, linkedItem?.unit ?? '', purchase.unitPrice,
        null, purchase.supplier, purchase.reference, purchase.notes,
      ]);
    } else {
      transactionSheet.addRow(Array(14).fill(null));
    }
    if (!entry || entry.purchase.budgetItemId) {
      const itemRange = `'Rincian Anggaran'!$F${itemStart}:$F${itemEnd}`;
      const lookup = (sourceColumn: string) => `IFERROR(INDEX('Rincian Anggaran'!${sourceColumn}${itemStart}:${sourceColumn}${itemEnd},MATCH($D${rowNumber},${itemRange},0)),"")`;
      setFormula(transactionSheet, rowNumber, 3, `IF($D${rowNumber}="","",${lookup('E')})`, entry ? categories.find((category) => category.id === entry.purchase.categoryId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 5, `IF($D${rowNumber}="","",${lookup('H')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 9, `IF($D${rowNumber}="","",${lookup('K')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.unit ?? '' : '');
    }
    setFormula(transactionSheet, rowNumber, 11, `IF(OR(H${rowNumber}="",H${rowNumber}<=0,J${rowNumber}=""),"",H${rowNumber}*J${rowNumber})`, entry ? purchaseAmount(entry.purchase) : '');
  }
  styleRows(transactionSheet, FIRST_DATA_ROW, purchaseEnd, {
    inputColumns: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 12, 13, 14],
    formulaColumns: [11],
    currencyColumns: [10, 11],
    numberColumns: [8],
    dateColumns: [2],
    wrapColumns: [5, 6, 7, 14],
  });
  for (let row = FIRST_DATA_ROW; row <= purchaseEnd; row += 1) {
    transactionSheet.getCell(row, 2).dataValidation = { type: 'date', operator: 'greaterThan', formulae: ['DATE(2000,1,1)'], allowBlank: true };
    transactionSheet.getCell(row, 8).dataValidation = { type: 'decimal', operator: 'greaterThan', formulae: [0], allowBlank: true };
    transactionSheet.getCell(row, 10).dataValidation = { type: 'decimal', operator: 'greaterThanOrEqual', formulae: [0], allowBlank: true };
  }
  addFilter(transactionSheet, 14, purchaseEnd);

  const inputSheet = createDataSheet(
    workbook,
    'Input Bulanan',
    'INPUT REALISASI BULANAN',
    'Nilai manual dari workspace. Jika transaksi pembelian tersedia pada kategori dan bulan yang sama, nilai transaksi akan dipakai oleh Realisasi Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember', 'Catatan'],
    [20, 34, 10, 24, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 28],
  );
  categoryRows.forEach(({ activity, category }) => {
    const fallback = activity.manualMonthlyRealization?.[category.id] ?? activity.monthlyRealization[category.id] ?? Array(12).fill(0);
    inputSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      ...Array.from({ length: 12 }, (_, month) => Number(fallback[month] ?? 0)), '',
    ]);
  });
  styleRows(inputSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    inputColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    wrapColumns: [2, 4],
  });
  addFilter(inputSheet, 17, FIRST_DATA_ROW + categoryRows.length - 1);

  const monthlySheet = createDataSheet(
    workbook,
    'Realisasi Bulanan',
    'REALISASI KEUANGAN BULANAN',
    'Rumus mengutamakan transaksi aktual pada bulan dan kategori terkait; jika tidak ada transaksi, rumus mengambil Input Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Pagu', ...Array.from({ length: 12 }, (_, month) => formatMonth(month)), 'Total setahun', 'Serapan', 'Sisa'],
    [20, 34, 10, 24, 18, ...Array(12).fill(16), 18, 13, 18],
  );
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    monthlySheet.addRow([activity.code, activity.name, activity.fiscalYear, category.name, null, ...Array(12).fill(null), null, null, null]);
    const detailCode = `'Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd}`;
    const detailCategory = `'Rincian Anggaran'!$E$${itemStart}:$E$${itemEnd}`;
    const detailBudget = `'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd}`;
    setFormula(monthlySheet, rowNumber, 5, `SUMIFS(${detailBudget},${detailCode},$A${rowNumber},${detailCategory},$D${rowNumber})`, budget);
    for (let month = 0; month < 12; month += 1) {
      const monthColumn = 6 + month;
      const inputColumn = 5 + month;
      const excelColumn = String.fromCharCode(64 + inputColumn);
      const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
      const categoryRange = `'Transaksi Pembelian'!$C$${FIRST_DATA_ROW}:$C$${purchaseEnd}`;
      const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
      const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
      const startDate = `DATE($C${rowNumber},${month + 1},1)`;
      const endDate = `EDATE(${startDate},1)`;
      const quantityRange = `'Transaksi Pembelian'!$H${FIRST_DATA_ROW}:$H${purchaseEnd}`;
      const count = `COUNTIFS(${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      const total = `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      setFormula(monthlySheet, rowNumber, monthColumn, `IF(${count}>0,${total},'Input Bulanan'!${excelColumn}${rowNumber})`, monthly[month] ?? 0);
    }
    setFormula(monthlySheet, rowNumber, 18, `SUM(F${rowNumber}:Q${rowNumber})`, monthly.reduce((sum, amount) => sum + amount, 0));
    const rate = budget > 0 ? monthly.reduce((sum, amount) => sum + amount, 0) / budget : 0;
    setFormula(monthlySheet, rowNumber, 19, `IFERROR(R${rowNumber}/E${rowNumber},0)`, rate);
    setFormula(monthlySheet, rowNumber, 20, `E${rowNumber}-R${rowNumber}`, budget - monthly.reduce((sum, amount) => sum + amount, 0));
  });
  styleRows(monthlySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5),
    percentColumns: [19],
    wrapColumns: [2, 4],
  });
  addFilter(monthlySheet, 20, FIRST_DATA_ROW + categoryRows.length - 1);

  const periodicHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    'Triwulan I (Jan–Mar)', 'Triwulan II (Apr–Jun)', 'Triwulan III (Jul–Sep)', 'Triwulan IV (Okt–Des)',
    'Semester I (Jan–Jun)', 'Semester II (Jul–Des)',
    'Total 1 tahun (Jan–Des)', 'Serapan 1 tahun (%)', 'Sisa anggaran 1 tahun (Rp)',
  ];
  const periodicSheet = createGroupedDataSheet(
    workbook,
    'Rekapitulasi 3-6-12 Bulan',
    'REKAPITULASI REALISASI KEUANGAN BERKALA',
    'Rekap Triwulan (3 bulan), Semester (6 bulan), dan Tahunan (12 bulan). Semua angka ditarik dari Database Bulanan/Realisasi Bulanan.',
    periodicHeaders,
    [20, 34, 10, 24, 20, 19, 19, 19, 19, 19, 19, 20, 15, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'PERHITUNGAN SETIAP 3 BULAN (TRIWULAN)', start: 6, end: 9 },
      { label: 'PERHITUNGAN SETIAP 6 BULAN (SEMESTER)', start: 10, end: 11 },
      { label: 'PERHITUNGAN 1 TAHUN (TAHUNAN)', start: 12, end: 14 },
    ],
  );
  const periodicStartRow = 6;
  const monthlyColumnNames = Array.from({ length: 12 }, (_, month) => String.fromCharCode(70 + month));
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = periodicStartRow + index;
    const sourceRow = FIRST_DATA_ROW + index;
    periodicSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      null, null, null, null, null, null, null, null, null, null,
    ]);
    setFormula(periodicSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
    const quarterRanges = [
      [0, 2], [3, 5], [6, 8], [9, 11],
    ] as const;
    const quarterTotals = quarterRanges.map(([start, end]) =>
      monthly.slice(start, end + 1).reduce((sum, amount) => sum + amount, 0),
    );
    quarterRanges.forEach(([start, end], quarter) => {
      const firstColumn = monthlyColumnNames[start]!;
      const lastColumn = monthlyColumnNames[end]!;
      setFormula(
        periodicSheet,
        rowNumber,
        6 + quarter,
        "SUM('Realisasi Bulanan'!" + firstColumn + sourceRow + ':' + lastColumn + sourceRow + ')',
        quarterTotals[quarter]!,
      );
    });
    const semesterOne = monthly.slice(0, 6).reduce((sum, amount) => sum + amount, 0);
    const semesterTwo = monthly.slice(6, 12).reduce((sum, amount) => sum + amount, 0);
    const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(periodicSheet, rowNumber, 10, 'SUM(F' + rowNumber + ':G' + rowNumber + ')', semesterOne);
    setFormula(periodicSheet, rowNumber, 11, 'SUM(H' + rowNumber + ':I' + rowNumber + ')', semesterTwo);
    setFormula(periodicSheet, rowNumber, 12, 'SUM(F' + rowNumber + ':I' + rowNumber + ')', annualRealized);
    setFormula(periodicSheet, rowNumber, 13, 'IFERROR(L' + rowNumber + '/E' + rowNumber + ',0)', budget > 0 ? annualRealized / budget : 0);
    setFormula(periodicSheet, rowNumber, 14, 'E' + rowNumber + '-L' + rowNumber, budget - annualRealized);
  });
  if (categoryRows.length > 0) {
    const periodicEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(periodicSheet, periodicStartRow, periodicEndRow, {
      formulaColumns: Array.from({ length: 10 }, (_, index) => index + 5),
      currencyColumns: [5, 6, 7, 8, 9, 10, 11, 12, 14],
      percentColumns: [13],
      wrapColumns: [2, 4],
    });
    periodicSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: periodicEndRow, column: 14 },
    };
    const totalRow = periodicEndRow + 1;
    periodicSheet.addRow(['', '', '', 'TOTAL KESELURUHAN', ...Array(10).fill(null)]);
    for (let column = 5; column <= 12; column += 1) {
      const columnName = String.fromCharCode(64 + column);
      const total = column === 5
        ? categoryRows.reduce((sum, row) => sum + row.budget, 0)
        : column === 6 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 3).reduce((a, b) => a + b, 0), 0)
        : column === 7 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(3, 6).reduce((a, b) => a + b, 0), 0)
        : column === 8 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 9).reduce((a, b) => a + b, 0), 0)
        : column === 9 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(9, 12).reduce((a, b) => a + b, 0), 0)
        : column === 10 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 6).reduce((a, b) => a + b, 0), 0)
        : column === 11 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 12).reduce((a, b) => a + b, 0), 0)
        : categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
      setFormula(periodicSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + periodicEndRow + ')', total);
    }
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalRealized = categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
    setFormula(periodicSheet, totalRow, 13, 'IFERROR(L' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(periodicSheet, totalRow, 14, 'E' + totalRow + '-L' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(periodicSheet, totalRow, 14);
  } else {
    periodicSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk direkap.', ...Array(10).fill('')]);
  }

  const monthNames = Array.from({ length: 12 }, (_, month) => formatMonth(month));
  const databaseHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    ...monthNames, 'Total 1 tahun (Rp)', 'Serapan 1 tahun (%)', 'Sisa anggaran (Rp)',
  ];
  const databaseSheet = createGroupedDataSheet(
    workbook,
    'Database Bulanan',
    'DATABASE REALISASI KEUANGAN BULANAN (JANUARI–DESEMBER)',
    'Setiap baris menunjukkan satu kategori dalam satu kegiatan. Nilai bulan, total tahunan, serapan, dan sisa terhubung dengan lembar Realisasi Bulanan.',
    databaseHeaders,
    [20, 34, 10, 24, 21, ...Array(12).fill(15), 20, 16, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'REALISASI PER BULAN', start: 6, end: 17 },
      { label: 'REKAPITULASI TAHUNAN', start: 18, end: 20 },
    ],
  );
  if (categoryRows.length > 0) {
    categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
      const rowNumber = periodicStartRow + index;
      const sourceRow = FIRST_DATA_ROW + index;
      databaseSheet.addRow([
        activity.code, activity.name, activity.fiscalYear, category.name,
        null, ...Array(12).fill(null), null, null, null,
      ]);
      setFormula(databaseSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
      for (let month = 0; month < 12; month += 1) {
        const sourceColumn = String.fromCharCode(70 + month);
        setFormula(databaseSheet, rowNumber, 6 + month, "'Realisasi Bulanan'!" + sourceColumn + sourceRow, monthly[month] ?? 0);
      }
      const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
      setFormula(databaseSheet, rowNumber, 18, "'Realisasi Bulanan'!R" + sourceRow, annualRealized);
      setFormula(databaseSheet, rowNumber, 19, "'Realisasi Bulanan'!S" + sourceRow, budget > 0 ? annualRealized / budget : 0);
      setFormula(databaseSheet, rowNumber, 20, "'Realisasi Bulanan'!T" + sourceRow, budget - annualRealized);
    });
    const databaseEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(databaseSheet, periodicStartRow, databaseEndRow, {
      formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
      currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5).concat([20]),
      percentColumns: [19],
      wrapColumns: [2, 4],
    });
    databaseSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: databaseEndRow, column: 20 },
    };
    const totalRow = databaseEndRow + 1;
    databaseSheet.addRow(['', '', '', 'TOTAL REALISASI PER BULAN', ...Array(16).fill(null)]);
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalMonthly = Array.from({ length: 12 }, (_, month) =>
      categoryRows.reduce((sum, row) => sum + (row.monthly[month] ?? 0), 0),
    );
    const totalRealized = totalMonthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(databaseSheet, totalRow, 5, 'SUM(E' + periodicStartRow + ':E' + databaseEndRow + ')', totalBudget);
    totalMonthly.forEach((amount, month) => {
      const column = 6 + month;
      const columnName = String.fromCharCode(64 + column);
      setFormula(databaseSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + databaseEndRow + ')', amount);
    });
    setFormula(databaseSheet, totalRow, 18, 'SUM(R' + periodicStartRow + ':R' + databaseEndRow + ')', totalRealized);
    setFormula(databaseSheet, totalRow, 19, 'IFERROR(R' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(databaseSheet, totalRow, 20, 'E' + totalRow + '-R' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(databaseSheet, totalRow, 20);
  } else {
    databaseSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk ditampilkan.', ...Array(16).fill('')]);
  }

  if (data.logs?.length) {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Riwayat yang tersedia pada workspace saat file diekspor.',
      ['Waktu', 'Pengguna', 'Aksi', 'Ringkasan', 'ID kegiatan'],
      [22, 24, 24, 70, 24],
    );
    data.logs.forEach((log) => logSheet.addRow([log.occurredAt, log.actor, log.action, log.summary, log.activityId ?? '']));
    styleRows(logSheet, FIRST_DATA_ROW, FIRST_DATA_ROW + data.logs.length - 1, { wrapColumns: [4] });
    addFilter(logSheet, 5, FIRST_DATA_ROW + data.logs.length - 1);
  } else {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Belum ada catatan aktivitas pada workspace saat file diekspor.',
      ['Keterangan'],
      [100],
    );
    logSheet.addRow(['Belum ada riwayat aktivitas yang dapat diekspor.']);
  }

  // Keep currency cells visually consistent and make summary input/result colors easy to identify.
  summary.getCell('B5').numFmt = numberFormat;
  summary.getCell('D5').numFmt = numberFormat;
  summary.getCell('F5').numFmt = currencyFormat;
  summary.getCell('H5').numFmt = currencyFormat;
  summary.getCell('J5').numFmt = currencyFormat;
  summary.getRow(5).height = 30;
  summary.getRow(5).eachCell((cell) => {
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.font = { name: 'Aptos', size: 11, bold: true, color: { argb: palette.greenText } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
  });

  for (const sheet of workbook.worksheets) {
    sheet.views = (sheet.views ?? []).map((view) => ({ ...view, showGridLines: false, zoomScale: view.zoomScale ?? 90 }));
    if (!sheet.properties.tabColor) sheet.properties.tabColor = { argb: palette.blueText };
    sheet.headerFooter = {
      oddFooter: '&LRealiTrack | Laporan anggaran dan realisasi&RHalaman &P dari &N',
    };
  }

  const output = await workbook.xlsx.writeBuffer();
  return new Uint8Array(output);
}
 + trendEndRow + '),0)*24,0))',
      result: '■'.repeat(Math.max(0, Math.round((amount / Math.max(1, ...trendValues)) * 24))),
    };
    summary.getCell(rowNumber, 3).font = { name: 'Aptos', size: 10, bold: true, color: { argb: palette.teal } };
    summary.getCell(rowNumber, 1).font = { name: 'Aptos', size: 9, color: { argb: palette.ink } };
  });
  summary.views = [{ state: 'frozen', ySplit: 8, showGridLines: false, zoomScale: 90 }];
  summary.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };

  const activitySheet = createDataSheet(
    workbook,
    'Data Kegiatan',
    'DATA KEGIATAN',
    'Satu baris untuk setiap kegiatan. Kolom hasil dihitung otomatis dari rincian anggaran, transaksi, dan realisasi bulanan.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Program', 'Sumber dana', 'Unit kerja', 'Lokasi', 'Status', 'Jumlah komponen', 'Pagu', 'Realisasi', 'Sisa', 'Serapan', 'Progres fisik'],
    [20, 10, 36, 34, 18, 22, 26, 14, 15, 18, 18, 18, 13, 14],
  );
  data.activities.forEach((activity, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    const metrics = metricsByActivity.get(activity.id) ?? activityMetrics(activity, categories);
    activitySheet.addRow([activity.code, activity.fiscalYear, activity.name, activity.program, activity.fundingSource, activity.unit, activity.location, activity.status, null, null, null, null, null, null]);
    setFormula(activitySheet, rowNumber, 9, `COUNTIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber})`, activity.items.length);
    setFormula(activitySheet, rowNumber, 10, `SUMIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd})`, metrics.budget);
    setFormula(activitySheet, rowNumber, 11, `SUMIF('Realisasi Bulanan'!$A$${monthlyStart}:$A$${monthlyEnd},A${rowNumber},'Realisasi Bulanan'!$R$${monthlyStart}:$R$${monthlyEnd})`, metrics.realized);
    setFormula(activitySheet, rowNumber, 12, `J${rowNumber}-K${rowNumber}`, metrics.remaining);
    setFormula(activitySheet, rowNumber, 13, `IFERROR(K${rowNumber}/J${rowNumber},0)`, metrics.financialRate / 100);
    setFormula(activitySheet, rowNumber, 14, `IFERROR(AVERAGEIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$Q$${itemStart}:$Q$${itemEnd}),0)`, metrics.physicalRate / 100);
  });
  styleRows(activitySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + data.activities.length - 1), {
    formulaColumns: [9, 10, 11, 12, 13, 14],
    currencyColumns: [10, 11, 12],
    percentColumns: [13, 14],
    wrapColumns: [3, 4, 7],
  });
  addFilter(activitySheet, 14, FIRST_DATA_ROW + data.activities.length - 1);

  const detailSheet = createDataSheet(
    workbook,
    'Rincian Anggaran',
    'RINCIAN ANGGARAN PER KOMPONEN',
    'Pagu, volume realisasi, realisasi pembelian, sisa pagu, dan progres fisik memakai rumus Excel.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Unit kerja', 'Kategori', 'ID komponen', 'Kode barang', 'Nama komponen', 'Spesifikasi', 'Volume rencana', 'Satuan', 'Harga satuan', 'Pagu', 'Volume realisasi', 'Realisasi pembelian', 'Sisa pagu', 'Progres fisik', 'Permasalahan', 'Tindak lanjut'],
    [20, 10, 34, 20, 24, 20, 16, 34, 30, 14, 12, 17, 18, 16, 19, 18, 14, 30, 30],
  );
  items.forEach(({ activity, item }) => {
    const rowNumber = detailSheet.rowCount + 1;
    detailSheet.addRow([
      activity.code, activity.fiscalYear, activity.name, activity.unit,
      categories.find((category) => category.id === item.categoryId)?.name ?? item.categoryId,
      item.id, item.itemCode ?? '', item.name, item.specifications ?? '',
      item.plannedVolume, item.unit, item.unitPrice, null, null, null, null, null,
      item.issueDescription ?? '', item.followUp ?? '',
    ]);
    const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
    const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
    const itemRange = `'Transaksi Pembelian'!$D$${FIRST_DATA_ROW}:$D$${purchaseEnd}`;
    const quantityRange = `'Transaksi Pembelian'!$H$${FIRST_DATA_ROW}:$H$${purchaseEnd}`;
    const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
    const dateCriteria = `${dateRange},">="&DATE($B${rowNumber},1,1),${dateRange},"<"&DATE($B${rowNumber}+1,1,1)`;
    const countFormula = `COUNTIFS(${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`;
    const manualVolume = itemActualVolume(activity, item);
    setFormula(detailSheet, rowNumber, 13, `J${rowNumber}*L${rowNumber}`, itemBudget(item));
    setFormula(detailSheet, rowNumber, 14, `IF(${countFormula}>0,SUMIFS(${quantityRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria}),${manualVolume})`, manualVolume);
    setFormula(detailSheet, rowNumber, 15, `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`, itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 16, `M${rowNumber}-O${rowNumber}`, itemBudget(item) - itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 17, `IFERROR(N${rowNumber}/J${rowNumber},0)`, item.plannedVolume > 0 ? manualVolume / item.plannedVolume : 0);
  });
  styleRows(detailSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + items.length - 1), {
    inputColumns: [8, 9, 10, 11, 12, 18, 19],
    formulaColumns: [13, 14, 15, 16, 17],
    currencyColumns: [12, 13, 15, 16],
    numberColumns: [10, 14],
    percentColumns: [17],
    wrapColumns: [3, 8, 9, 18, 19],
  });
  addFilter(detailSheet, 19, FIRST_DATA_ROW + items.length - 1);

  categories.forEach((category) => {
    const sheetName = uniqueWorksheetName(workbook, 'Rincian ' + (category.short || category.name));
    const categorySheet = createDataSheet(
      workbook,
      sheetName,
      'RINCIAN BELANJA — ' + category.name.toUpperCase(),
      'Rincian transaksi pembelian untuk kategori ini dari seluruh kegiatan pada workspace.',
      ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Tanggal', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total pembelian', 'Penyedia', 'Nomor bukti', 'Komponen anggaran'],
      [20, 34, 10, 15, 32, 30, 12, 12, 18, 20, 26, 20, 34],
    );
    const categoryPurchases = purchases.filter(({ purchase }) => purchase.categoryId === category.id);
    const firstCategoryRow = FIRST_DATA_ROW;
    const categoryRowCapacity = categoryPurchases.length + TRANSACTION_BUFFER_ROWS;
    const categoryEndRow = firstCategoryRow + categoryRowCapacity - 1;
    const escapedCategoryName = category.name.replace(/"/g, '""');
    const categoryRange = `'Transaksi Pembelian'!$C${FIRST_DATA_ROW}:$C${purchaseEnd}`;
    const aggregateIndex = (rowNumber: number) =>
      `AGGREGATE(15,6,(ROW(${categoryRange})-ROW('Transaksi Pembelian'!$C${FIRST_DATA_ROW})+1)/(${categoryRange}="${escapedCategoryName}"),ROWS($A${FIRST_DATA_ROW}:A${rowNumber}))`;
    const masterValue = (column: string, rowNumber: number) =>
      `IFERROR(INDEX('Transaksi Pembelian'!${column}${FIRST_DATA_ROW}:${column}${purchaseEnd},${aggregateIndex(rowNumber)}),"")`;
    for (let index = 0; index < categoryRowCapacity; index += 1) {
      const rowNumber = categorySheet.rowCount + 1;
      const entry = categoryPurchases[index];
      const linkedItem = entry?.activity.items.find((item) => item.id === entry.purchase.budgetItemId);
      const results: Array<string | number | Date> = entry
        ? [
            entry.activity.code, entry.activity.name, entry.activity.fiscalYear,
            excelDate(entry.purchase.purchaseDate), entry.purchase.name, entry.purchase.specification,
            entry.purchase.quantity, linkedItem?.unit ?? entry.purchase.specification,
            entry.purchase.unitPrice, purchaseAmount(entry.purchase), entry.purchase.supplier,
            entry.purchase.reference, linkedItem?.name ?? '',
          ]
        : Array(13).fill('') as string[];
      categorySheet.addRow(Array(13).fill(null));
      const formulas = [
        masterValue('A', rowNumber),
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$C${FIRST_DATA_ROW}:$C${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$B${FIRST_DATA_ROW}:$B${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        masterValue('B', rowNumber), masterValue('F', rowNumber), masterValue('G', rowNumber),
        masterValue('H', rowNumber), masterValue('I', rowNumber), masterValue('J', rowNumber),
        masterValue('K', rowNumber), masterValue('L', rowNumber), masterValue('M', rowNumber),
        masterValue('E', rowNumber),
      ];
      formulas.forEach((formula, columnIndex) => {
        setFormula(categorySheet, rowNumber, columnIndex + 1, formula, results[columnIndex] ?? '');
      });
    }
    styleRows(categorySheet, firstCategoryRow, categoryEndRow, {
      formulaColumns: Array.from({ length: 13 }, (_, index) => index + 1),
      currencyColumns: [9, 10],
      numberColumns: [7],
      dateColumns: [4],
      wrapColumns: [2, 5, 6, 11, 12, 13],
    });
    addFilter(categorySheet, 13, categoryEndRow);
    const totalRow = categoryEndRow + 1;
    categorySheet.addRow(['', '', '', '', 'TOTAL KATEGORI', '', null, '', '', null, '', '', '']);
    const quantityTotal = categoryPurchases.reduce((sum, entry) => sum + entry.purchase.quantity, 0);
    const purchaseTotal = categoryPurchases.reduce((sum, entry) => sum + purchaseAmount(entry.purchase), 0);
    setFormula(categorySheet, totalRow, 7, `SUM(G${firstCategoryRow}:G${categoryEndRow})`, quantityTotal);
    setFormula(categorySheet, totalRow, 10, `SUM(J${firstCategoryRow}:J${categoryEndRow})`, purchaseTotal);
    styleGroupedTotalRow(categorySheet, totalRow, 13);
  });

  const transactionSheet = createDataSheet(
    workbook,
    'Transaksi Pembelian',
    'TRANSAKSI PEMBELIAN',
    `Input transaksi aktual. Baris kuning disiapkan untuk penambahan transaksi; total dihitung otomatis. ${TRANSACTION_BUFFER_ROWS} baris input tambahan tersedia.`,
    ['Kode kegiatan', 'Tanggal', 'Kategori', 'ID komponen', 'Nama komponen', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total', 'Penyedia', 'Nomor bukti', 'Catatan'],
    [20, 14, 22, 20, 30, 30, 30, 12, 12, 18, 18, 26, 20, 30],
  );
  for (let index = 0; index < purchaseRowCount; index += 1) {
    const entry = purchases[index];
    const rowNumber = FIRST_DATA_ROW + index;
    if (entry) {
      const { activity, purchase } = entry;
      const linkedItem = activity.items.find((item) => item.id === purchase.budgetItemId);
      transactionSheet.addRow([
        activity.code, excelDate(purchase.purchaseDate),
        categories.find((category) => category.id === purchase.categoryId)?.name ?? purchase.categoryId,
        purchase.budgetItemId, linkedItem?.name ?? '', purchase.name,
        purchase.specification, purchase.quantity, linkedItem?.unit ?? '', purchase.unitPrice,
        null, purchase.supplier, purchase.reference, purchase.notes,
      ]);
    } else {
      transactionSheet.addRow(Array(14).fill(null));
    }
    if (!entry || entry.purchase.budgetItemId) {
      const itemRange = `'Rincian Anggaran'!$F${itemStart}:$F${itemEnd}`;
      const lookup = (sourceColumn: string) => `IFERROR(INDEX('Rincian Anggaran'!${sourceColumn}${itemStart}:${sourceColumn}${itemEnd},MATCH($D${rowNumber},${itemRange},0)),"")`;
      setFormula(transactionSheet, rowNumber, 3, `IF($D${rowNumber}="","",${lookup('E')})`, entry ? categories.find((category) => category.id === entry.purchase.categoryId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 5, `IF($D${rowNumber}="","",${lookup('H')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 9, `IF($D${rowNumber}="","",${lookup('K')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.unit ?? '' : '');
    }
    setFormula(transactionSheet, rowNumber, 11, `IF(OR(H${rowNumber}="",H${rowNumber}<=0,J${rowNumber}=""),"",H${rowNumber}*J${rowNumber})`, entry ? purchaseAmount(entry.purchase) : '');
  }
  styleRows(transactionSheet, FIRST_DATA_ROW, purchaseEnd, {
    inputColumns: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 12, 13, 14],
    formulaColumns: [11],
    currencyColumns: [10, 11],
    numberColumns: [8],
    dateColumns: [2],
    wrapColumns: [5, 6, 7, 14],
  });
  for (let row = FIRST_DATA_ROW; row <= purchaseEnd; row += 1) {
    transactionSheet.getCell(row, 2).dataValidation = { type: 'date', operator: 'greaterThan', formulae: ['DATE(2000,1,1)'], allowBlank: true };
    transactionSheet.getCell(row, 8).dataValidation = { type: 'decimal', operator: 'greaterThan', formulae: [0], allowBlank: true };
    transactionSheet.getCell(row, 10).dataValidation = { type: 'decimal', operator: 'greaterThanOrEqual', formulae: [0], allowBlank: true };
  }
  addFilter(transactionSheet, 14, purchaseEnd);

  const inputSheet = createDataSheet(
    workbook,
    'Input Bulanan',
    'INPUT REALISASI BULANAN',
    'Nilai manual dari workspace. Jika transaksi pembelian tersedia pada kategori dan bulan yang sama, nilai transaksi akan dipakai oleh Realisasi Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember', 'Catatan'],
    [20, 34, 10, 24, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 28],
  );
  categoryRows.forEach(({ activity, category }) => {
    const fallback = activity.manualMonthlyRealization?.[category.id] ?? activity.monthlyRealization[category.id] ?? Array(12).fill(0);
    inputSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      ...Array.from({ length: 12 }, (_, month) => Number(fallback[month] ?? 0)), '',
    ]);
  });
  styleRows(inputSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    inputColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    wrapColumns: [2, 4],
  });
  addFilter(inputSheet, 17, FIRST_DATA_ROW + categoryRows.length - 1);

  const monthlySheet = createDataSheet(
    workbook,
    'Realisasi Bulanan',
    'REALISASI KEUANGAN BULANAN',
    'Rumus mengutamakan transaksi aktual pada bulan dan kategori terkait; jika tidak ada transaksi, rumus mengambil Input Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Pagu', ...Array.from({ length: 12 }, (_, month) => formatMonth(month)), 'Total setahun', 'Serapan', 'Sisa'],
    [20, 34, 10, 24, 18, ...Array(12).fill(16), 18, 13, 18],
  );
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    monthlySheet.addRow([activity.code, activity.name, activity.fiscalYear, category.name, null, ...Array(12).fill(null), null, null, null]);
    const detailCode = `'Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd}`;
    const detailCategory = `'Rincian Anggaran'!$E$${itemStart}:$E$${itemEnd}`;
    const detailBudget = `'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd}`;
    setFormula(monthlySheet, rowNumber, 5, `SUMIFS(${detailBudget},${detailCode},$A${rowNumber},${detailCategory},$D${rowNumber})`, budget);
    for (let month = 0; month < 12; month += 1) {
      const monthColumn = 6 + month;
      const inputColumn = 5 + month;
      const excelColumn = String.fromCharCode(64 + inputColumn);
      const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
      const categoryRange = `'Transaksi Pembelian'!$C$${FIRST_DATA_ROW}:$C$${purchaseEnd}`;
      const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
      const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
      const startDate = `DATE($C${rowNumber},${month + 1},1)`;
      const endDate = `EDATE(${startDate},1)`;
      const quantityRange = `'Transaksi Pembelian'!$H${FIRST_DATA_ROW}:$H${purchaseEnd}`;
      const count = `COUNTIFS(${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      const total = `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      setFormula(monthlySheet, rowNumber, monthColumn, `IF(${count}>0,${total},'Input Bulanan'!${excelColumn}${rowNumber})`, monthly[month] ?? 0);
    }
    setFormula(monthlySheet, rowNumber, 18, `SUM(F${rowNumber}:Q${rowNumber})`, monthly.reduce((sum, amount) => sum + amount, 0));
    const rate = budget > 0 ? monthly.reduce((sum, amount) => sum + amount, 0) / budget : 0;
    setFormula(monthlySheet, rowNumber, 19, `IFERROR(R${rowNumber}/E${rowNumber},0)`, rate);
    setFormula(monthlySheet, rowNumber, 20, `E${rowNumber}-R${rowNumber}`, budget - monthly.reduce((sum, amount) => sum + amount, 0));
  });
  styleRows(monthlySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5),
    percentColumns: [19],
    wrapColumns: [2, 4],
  });
  addFilter(monthlySheet, 20, FIRST_DATA_ROW + categoryRows.length - 1);

  const periodicHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    'Triwulan I (Jan–Mar)', 'Triwulan II (Apr–Jun)', 'Triwulan III (Jul–Sep)', 'Triwulan IV (Okt–Des)',
    'Semester I (Jan–Jun)', 'Semester II (Jul–Des)',
    'Total 1 tahun (Jan–Des)', 'Serapan 1 tahun (%)', 'Sisa anggaran 1 tahun (Rp)',
  ];
  const periodicSheet = createGroupedDataSheet(
    workbook,
    'Rekapitulasi 3-6-12 Bulan',
    'REKAPITULASI REALISASI KEUANGAN BERKALA',
    'Rekap Triwulan (3 bulan), Semester (6 bulan), dan Tahunan (12 bulan). Semua angka ditarik dari Database Bulanan/Realisasi Bulanan.',
    periodicHeaders,
    [20, 34, 10, 24, 20, 19, 19, 19, 19, 19, 19, 20, 15, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'PERHITUNGAN SETIAP 3 BULAN (TRIWULAN)', start: 6, end: 9 },
      { label: 'PERHITUNGAN SETIAP 6 BULAN (SEMESTER)', start: 10, end: 11 },
      { label: 'PERHITUNGAN 1 TAHUN (TAHUNAN)', start: 12, end: 14 },
    ],
  );
  const periodicStartRow = 6;
  const monthlyColumnNames = Array.from({ length: 12 }, (_, month) => String.fromCharCode(70 + month));
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = periodicStartRow + index;
    const sourceRow = FIRST_DATA_ROW + index;
    periodicSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      null, null, null, null, null, null, null, null, null, null,
    ]);
    setFormula(periodicSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
    const quarterRanges = [
      [0, 2], [3, 5], [6, 8], [9, 11],
    ] as const;
    const quarterTotals = quarterRanges.map(([start, end]) =>
      monthly.slice(start, end + 1).reduce((sum, amount) => sum + amount, 0),
    );
    quarterRanges.forEach(([start, end], quarter) => {
      const firstColumn = monthlyColumnNames[start]!;
      const lastColumn = monthlyColumnNames[end]!;
      setFormula(
        periodicSheet,
        rowNumber,
        6 + quarter,
        "SUM('Realisasi Bulanan'!" + firstColumn + sourceRow + ':' + lastColumn + sourceRow + ')',
        quarterTotals[quarter]!,
      );
    });
    const semesterOne = monthly.slice(0, 6).reduce((sum, amount) => sum + amount, 0);
    const semesterTwo = monthly.slice(6, 12).reduce((sum, amount) => sum + amount, 0);
    const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(periodicSheet, rowNumber, 10, 'SUM(F' + rowNumber + ':G' + rowNumber + ')', semesterOne);
    setFormula(periodicSheet, rowNumber, 11, 'SUM(H' + rowNumber + ':I' + rowNumber + ')', semesterTwo);
    setFormula(periodicSheet, rowNumber, 12, 'SUM(F' + rowNumber + ':I' + rowNumber + ')', annualRealized);
    setFormula(periodicSheet, rowNumber, 13, 'IFERROR(L' + rowNumber + '/E' + rowNumber + ',0)', budget > 0 ? annualRealized / budget : 0);
    setFormula(periodicSheet, rowNumber, 14, 'E' + rowNumber + '-L' + rowNumber, budget - annualRealized);
  });
  if (categoryRows.length > 0) {
    const periodicEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(periodicSheet, periodicStartRow, periodicEndRow, {
      formulaColumns: Array.from({ length: 10 }, (_, index) => index + 5),
      currencyColumns: [5, 6, 7, 8, 9, 10, 11, 12, 14],
      percentColumns: [13],
      wrapColumns: [2, 4],
    });
    periodicSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: periodicEndRow, column: 14 },
    };
    const totalRow = periodicEndRow + 1;
    periodicSheet.addRow(['', '', '', 'TOTAL KESELURUHAN', ...Array(10).fill(null)]);
    for (let column = 5; column <= 12; column += 1) {
      const columnName = String.fromCharCode(64 + column);
      const total = column === 5
        ? categoryRows.reduce((sum, row) => sum + row.budget, 0)
        : column === 6 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 3).reduce((a, b) => a + b, 0), 0)
        : column === 7 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(3, 6).reduce((a, b) => a + b, 0), 0)
        : column === 8 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 9).reduce((a, b) => a + b, 0), 0)
        : column === 9 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(9, 12).reduce((a, b) => a + b, 0), 0)
        : column === 10 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 6).reduce((a, b) => a + b, 0), 0)
        : column === 11 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 12).reduce((a, b) => a + b, 0), 0)
        : categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
      setFormula(periodicSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + periodicEndRow + ')', total);
    }
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalRealized = categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
    setFormula(periodicSheet, totalRow, 13, 'IFERROR(L' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(periodicSheet, totalRow, 14, 'E' + totalRow + '-L' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(periodicSheet, totalRow, 14);
  } else {
    periodicSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk direkap.', ...Array(10).fill('')]);
  }

  const monthNames = Array.from({ length: 12 }, (_, month) => formatMonth(month));
  const databaseHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    ...monthNames, 'Total 1 tahun (Rp)', 'Serapan 1 tahun (%)', 'Sisa anggaran (Rp)',
  ];
  const databaseSheet = createGroupedDataSheet(
    workbook,
    'Database Bulanan',
    'DATABASE REALISASI KEUANGAN BULANAN (JANUARI–DESEMBER)',
    'Setiap baris menunjukkan satu kategori dalam satu kegiatan. Nilai bulan, total tahunan, serapan, dan sisa terhubung dengan lembar Realisasi Bulanan.',
    databaseHeaders,
    [20, 34, 10, 24, 21, ...Array(12).fill(15), 20, 16, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'REALISASI PER BULAN', start: 6, end: 17 },
      { label: 'REKAPITULASI TAHUNAN', start: 18, end: 20 },
    ],
  );
  if (categoryRows.length > 0) {
    categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
      const rowNumber = periodicStartRow + index;
      const sourceRow = FIRST_DATA_ROW + index;
      databaseSheet.addRow([
        activity.code, activity.name, activity.fiscalYear, category.name,
        null, ...Array(12).fill(null), null, null, null,
      ]);
      setFormula(databaseSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
      for (let month = 0; month < 12; month += 1) {
        const sourceColumn = String.fromCharCode(70 + month);
        setFormula(databaseSheet, rowNumber, 6 + month, "'Realisasi Bulanan'!" + sourceColumn + sourceRow, monthly[month] ?? 0);
      }
      const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
      setFormula(databaseSheet, rowNumber, 18, "'Realisasi Bulanan'!R" + sourceRow, annualRealized);
      setFormula(databaseSheet, rowNumber, 19, "'Realisasi Bulanan'!S" + sourceRow, budget > 0 ? annualRealized / budget : 0);
      setFormula(databaseSheet, rowNumber, 20, "'Realisasi Bulanan'!T" + sourceRow, budget - annualRealized);
    });
    const databaseEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(databaseSheet, periodicStartRow, databaseEndRow, {
      formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
      currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5).concat([20]),
      percentColumns: [19],
      wrapColumns: [2, 4],
    });
    databaseSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: databaseEndRow, column: 20 },
    };
    const totalRow = databaseEndRow + 1;
    databaseSheet.addRow(['', '', '', 'TOTAL REALISASI PER BULAN', ...Array(16).fill(null)]);
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalMonthly = Array.from({ length: 12 }, (_, month) =>
      categoryRows.reduce((sum, row) => sum + (row.monthly[month] ?? 0), 0),
    );
    const totalRealized = totalMonthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(databaseSheet, totalRow, 5, 'SUM(E' + periodicStartRow + ':E' + databaseEndRow + ')', totalBudget);
    totalMonthly.forEach((amount, month) => {
      const column = 6 + month;
      const columnName = String.fromCharCode(64 + column);
      setFormula(databaseSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + databaseEndRow + ')', amount);
    });
    setFormula(databaseSheet, totalRow, 18, 'SUM(R' + periodicStartRow + ':R' + databaseEndRow + ')', totalRealized);
    setFormula(databaseSheet, totalRow, 19, 'IFERROR(R' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(databaseSheet, totalRow, 20, 'E' + totalRow + '-R' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(databaseSheet, totalRow, 20);
  } else {
    databaseSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk ditampilkan.', ...Array(16).fill('')]);
  }

  if (data.logs?.length) {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Riwayat yang tersedia pada workspace saat file diekspor.',
      ['Waktu', 'Pengguna', 'Aksi', 'Ringkasan', 'ID kegiatan'],
      [22, 24, 24, 70, 24],
    );
    data.logs.forEach((log) => logSheet.addRow([log.occurredAt, log.actor, log.action, log.summary, log.activityId ?? '']));
    styleRows(logSheet, FIRST_DATA_ROW, FIRST_DATA_ROW + data.logs.length - 1, { wrapColumns: [4] });
    addFilter(logSheet, 5, FIRST_DATA_ROW + data.logs.length - 1);
  } else {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Belum ada catatan aktivitas pada workspace saat file diekspor.',
      ['Keterangan'],
      [100],
    );
    logSheet.addRow(['Belum ada riwayat aktivitas yang dapat diekspor.']);
  }

  // Keep currency cells visually consistent and make summary input/result colors easy to identify.
  summary.getCell('B5').numFmt = numberFormat;
  summary.getCell('D5').numFmt = numberFormat;
  summary.getCell('F5').numFmt = currencyFormat;
  summary.getCell('H5').numFmt = currencyFormat;
  summary.getCell('J5').numFmt = currencyFormat;
  summary.getRow(5).height = 30;
  summary.getRow(5).eachCell((cell) => {
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.font = { name: 'Aptos', size: 11, bold: true, color: { argb: palette.greenText } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
  });

  for (const sheet of workbook.worksheets) {
    sheet.views = (sheet.views ?? []).map((view) => ({ ...view, showGridLines: false, zoomScale: view.zoomScale ?? 90 }));
    if (!sheet.properties.tabColor) sheet.properties.tabColor = { argb: palette.blueText };
    sheet.headerFooter = {
      oddFooter: '&LRealiTrack | Laporan anggaran dan realisasi&RHalaman &P dari &N',
    };
  }

  const output = await workbook.xlsx.writeBuffer();
  return new Uint8Array(output);
}
 + activityEndForLookup + ',MATCH($A' + rowNumber + ',\'Data Kegiatan\'!$A
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Riwayat yang tersedia pada workspace saat file diekspor.',
      ['Waktu', 'Pengguna', 'Aksi', 'Ringkasan', 'ID kegiatan'],
      [22, 24, 24, 70, 24],
    );
    data.logs.forEach((log) => logSheet.addRow([log.occurredAt, log.actor, log.action, log.summary, log.activityId ?? '']));
    styleRows(logSheet, FIRST_DATA_ROW, FIRST_DATA_ROW + data.logs.length - 1, { wrapColumns: [4] });
    addFilter(logSheet, 5, FIRST_DATA_ROW + data.logs.length - 1);
  } else {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Belum ada catatan aktivitas pada workspace saat file diekspor.',
      ['Keterangan'],
      [100],
    );
    logSheet.addRow(['Belum ada riwayat aktivitas yang dapat diekspor.']);
  }

  // Keep currency cells visually consistent and make summary input/result colors easy to identify.
  summary.getCell('B5').numFmt = numberFormat;
  summary.getCell('D5').numFmt = numberFormat;
  summary.getCell('F5').numFmt = currencyFormat;
  summary.getCell('H5').numFmt = currencyFormat;
  summary.getCell('J5').numFmt = currencyFormat;
  summary.getRow(5).height = 30;
  summary.getRow(5).eachCell((cell) => {
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.font = { name: 'Aptos', size: 11, bold: true, color: { argb: palette.greenText } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
  });

  for (const sheet of workbook.worksheets) {
    sheet.views = (sheet.views ?? []).map((view) => ({ ...view, showGridLines: false, zoomScale: view.zoomScale ?? 90 }));
    if (!sheet.properties.tabColor) sheet.properties.tabColor = { argb: palette.blueText };
    sheet.headerFooter = {
      oddFooter: '&LRealiTrack | Laporan anggaran dan realisasi&RHalaman &P dari &N',
    };
  }

  const output = await workbook.xlsx.writeBuffer();
  return new Uint8Array(output);
}
 + trendStartRow + ':$B
  summary.views = [{ state: 'frozen', ySplit: 8, showGridLines: false, zoomScale: 90 }];
  summary.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };

  const activitySheet = createDataSheet(
    workbook,
    'Data Kegiatan',
    'DATA KEGIATAN',
    'Satu baris untuk setiap kegiatan. Kolom hasil dihitung otomatis dari rincian anggaran, transaksi, dan realisasi bulanan.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Program', 'Sumber dana', 'Unit kerja', 'Lokasi', 'Status', 'Jumlah komponen', 'Pagu', 'Realisasi', 'Sisa', 'Serapan', 'Progres fisik'],
    [20, 10, 36, 34, 18, 22, 26, 14, 15, 18, 18, 18, 13, 14],
  );
  data.activities.forEach((activity, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    const metrics = metricsByActivity.get(activity.id) ?? activityMetrics(activity, categories);
    activitySheet.addRow([activity.code, activity.fiscalYear, activity.name, activity.program, activity.fundingSource, activity.unit, activity.location, activity.status, null, null, null, null, null, null]);
    setFormula(activitySheet, rowNumber, 9, `COUNTIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber})`, activity.items.length);
    setFormula(activitySheet, rowNumber, 10, `SUMIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd})`, metrics.budget);
    setFormula(activitySheet, rowNumber, 11, `SUMIF('Realisasi Bulanan'!$A$${monthlyStart}:$A$${monthlyEnd},A${rowNumber},'Realisasi Bulanan'!$R$${monthlyStart}:$R$${monthlyEnd})`, metrics.realized);
    setFormula(activitySheet, rowNumber, 12, `J${rowNumber}-K${rowNumber}`, metrics.remaining);
    setFormula(activitySheet, rowNumber, 13, `IFERROR(K${rowNumber}/J${rowNumber},0)`, metrics.financialRate / 100);
    setFormula(activitySheet, rowNumber, 14, `IFERROR(AVERAGEIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$Q$${itemStart}:$Q$${itemEnd}),0)`, metrics.physicalRate / 100);
  });
  styleRows(activitySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + data.activities.length - 1), {
    formulaColumns: [9, 10, 11, 12, 13, 14],
    currencyColumns: [10, 11, 12],
    percentColumns: [13, 14],
    wrapColumns: [3, 4, 7],
  });
  addFilter(activitySheet, 14, FIRST_DATA_ROW + data.activities.length - 1);

  const detailSheet = createDataSheet(
    workbook,
    'Rincian Anggaran',
    'RINCIAN ANGGARAN PER KOMPONEN',
    'Pagu, volume realisasi, realisasi pembelian, sisa pagu, dan progres fisik memakai rumus Excel.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Unit kerja', 'Kategori', 'ID komponen', 'Kode barang', 'Nama komponen', 'Spesifikasi', 'Volume rencana', 'Satuan', 'Harga satuan', 'Pagu', 'Volume realisasi', 'Realisasi pembelian', 'Sisa pagu', 'Progres fisik', 'Permasalahan', 'Tindak lanjut'],
    [20, 10, 34, 20, 24, 20, 16, 34, 30, 14, 12, 17, 18, 16, 19, 18, 14, 30, 30],
  );
  items.forEach(({ activity, item }) => {
    const rowNumber = detailSheet.rowCount + 1;
    detailSheet.addRow([
      activity.code, activity.fiscalYear, activity.name, activity.unit,
      categories.find((category) => category.id === item.categoryId)?.name ?? item.categoryId,
      item.id, item.itemCode ?? '', item.name, item.specifications ?? '',
      item.plannedVolume, item.unit, item.unitPrice, null, null, null, null, null,
      item.issueDescription ?? '', item.followUp ?? '',
    ]);
    const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
    const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
    const itemRange = `'Transaksi Pembelian'!$D$${FIRST_DATA_ROW}:$D$${purchaseEnd}`;
    const quantityRange = `'Transaksi Pembelian'!$H$${FIRST_DATA_ROW}:$H$${purchaseEnd}`;
    const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
    const dateCriteria = `${dateRange},">="&DATE($B${rowNumber},1,1),${dateRange},"<"&DATE($B${rowNumber}+1,1,1)`;
    const countFormula = `COUNTIFS(${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`;
    const manualVolume = itemActualVolume(activity, item);
    setFormula(detailSheet, rowNumber, 13, `J${rowNumber}*L${rowNumber}`, itemBudget(item));
    setFormula(detailSheet, rowNumber, 14, `IF(${countFormula}>0,SUMIFS(${quantityRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria}),${manualVolume})`, manualVolume);
    setFormula(detailSheet, rowNumber, 15, `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`, itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 16, `M${rowNumber}-O${rowNumber}`, itemBudget(item) - itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 17, `IFERROR(N${rowNumber}/J${rowNumber},0)`, item.plannedVolume > 0 ? manualVolume / item.plannedVolume : 0);
  });
  styleRows(detailSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + items.length - 1), {
    inputColumns: [8, 9, 10, 11, 12, 18, 19],
    formulaColumns: [13, 14, 15, 16, 17],
    currencyColumns: [12, 13, 15, 16],
    numberColumns: [10, 14],
    percentColumns: [17],
    wrapColumns: [3, 8, 9, 18, 19],
  });
  addFilter(detailSheet, 19, FIRST_DATA_ROW + items.length - 1);

  categories.forEach((category) => {
    const sheetName = uniqueWorksheetName(workbook, 'Rincian ' + (category.short || category.name));
    const categorySheet = createDataSheet(
      workbook,
      sheetName,
      'RINCIAN BELANJA — ' + category.name.toUpperCase(),
      'Rincian transaksi pembelian untuk kategori ini dari seluruh kegiatan pada workspace.',
      ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Tanggal', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total pembelian', 'Penyedia', 'Nomor bukti', 'Komponen anggaran'],
      [20, 34, 10, 15, 32, 30, 12, 12, 18, 20, 26, 20, 34],
    );
    const categoryPurchases = purchases.filter(({ purchase }) => purchase.categoryId === category.id);
    const firstCategoryRow = FIRST_DATA_ROW;
    const categoryRowCapacity = categoryPurchases.length + TRANSACTION_BUFFER_ROWS;
    const categoryEndRow = firstCategoryRow + categoryRowCapacity - 1;
    const escapedCategoryName = category.name.replace(/"/g, '""');
    const categoryRange = `'Transaksi Pembelian'!$C${FIRST_DATA_ROW}:$C${purchaseEnd}`;
    const aggregateIndex = (rowNumber: number) =>
      `AGGREGATE(15,6,(ROW(${categoryRange})-ROW('Transaksi Pembelian'!$C${FIRST_DATA_ROW})+1)/(${categoryRange}="${escapedCategoryName}"),ROWS($A${FIRST_DATA_ROW}:A${rowNumber}))`;
    const masterValue = (column: string, rowNumber: number) =>
      `IFERROR(INDEX('Transaksi Pembelian'!${column}${FIRST_DATA_ROW}:${column}${purchaseEnd},${aggregateIndex(rowNumber)}),"")`;
    for (let index = 0; index < categoryRowCapacity; index += 1) {
      const rowNumber = categorySheet.rowCount + 1;
      const entry = categoryPurchases[index];
      const linkedItem = entry?.activity.items.find((item) => item.id === entry.purchase.budgetItemId);
      const results: Array<string | number | Date> = entry
        ? [
            entry.activity.code, entry.activity.name, entry.activity.fiscalYear,
            excelDate(entry.purchase.purchaseDate), entry.purchase.name, entry.purchase.specification,
            entry.purchase.quantity, linkedItem?.unit ?? entry.purchase.specification,
            entry.purchase.unitPrice, purchaseAmount(entry.purchase), entry.purchase.supplier,
            entry.purchase.reference, linkedItem?.name ?? '',
          ]
        : Array(13).fill('') as string[];
      categorySheet.addRow(Array(13).fill(null));
      const formulas = [
        masterValue('A', rowNumber),
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$C${FIRST_DATA_ROW}:$C${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$B${FIRST_DATA_ROW}:$B${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        masterValue('B', rowNumber), masterValue('F', rowNumber), masterValue('G', rowNumber),
        masterValue('H', rowNumber), masterValue('I', rowNumber), masterValue('J', rowNumber),
        masterValue('K', rowNumber), masterValue('L', rowNumber), masterValue('M', rowNumber),
        masterValue('E', rowNumber),
      ];
      formulas.forEach((formula, columnIndex) => {
        setFormula(categorySheet, rowNumber, columnIndex + 1, formula, results[columnIndex] ?? '');
      });
    }
    styleRows(categorySheet, firstCategoryRow, categoryEndRow, {
      formulaColumns: Array.from({ length: 13 }, (_, index) => index + 1),
      currencyColumns: [9, 10],
      numberColumns: [7],
      dateColumns: [4],
      wrapColumns: [2, 5, 6, 11, 12, 13],
    });
    addFilter(categorySheet, 13, categoryEndRow);
    const totalRow = categoryEndRow + 1;
    categorySheet.addRow(['', '', '', '', 'TOTAL KATEGORI', '', null, '', '', null, '', '', '']);
    const quantityTotal = categoryPurchases.reduce((sum, entry) => sum + entry.purchase.quantity, 0);
    const purchaseTotal = categoryPurchases.reduce((sum, entry) => sum + purchaseAmount(entry.purchase), 0);
    setFormula(categorySheet, totalRow, 7, `SUM(G${firstCategoryRow}:G${categoryEndRow})`, quantityTotal);
    setFormula(categorySheet, totalRow, 10, `SUM(J${firstCategoryRow}:J${categoryEndRow})`, purchaseTotal);
    styleGroupedTotalRow(categorySheet, totalRow, 13);
  });

  const transactionSheet = createDataSheet(
    workbook,
    'Transaksi Pembelian',
    'TRANSAKSI PEMBELIAN',
    `Input transaksi aktual. Baris kuning disiapkan untuk penambahan transaksi; total dihitung otomatis. ${TRANSACTION_BUFFER_ROWS} baris input tambahan tersedia.`,
    ['Kode kegiatan', 'Tanggal', 'Kategori', 'ID komponen', 'Nama komponen', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total', 'Penyedia', 'Nomor bukti', 'Catatan'],
    [20, 14, 22, 20, 30, 30, 30, 12, 12, 18, 18, 26, 20, 30],
  );
  for (let index = 0; index < purchaseRowCount; index += 1) {
    const entry = purchases[index];
    const rowNumber = FIRST_DATA_ROW + index;
    if (entry) {
      const { activity, purchase } = entry;
      const linkedItem = activity.items.find((item) => item.id === purchase.budgetItemId);
      transactionSheet.addRow([
        activity.code, excelDate(purchase.purchaseDate),
        categories.find((category) => category.id === purchase.categoryId)?.name ?? purchase.categoryId,
        purchase.budgetItemId, linkedItem?.name ?? '', purchase.name,
        purchase.specification, purchase.quantity, linkedItem?.unit ?? '', purchase.unitPrice,
        null, purchase.supplier, purchase.reference, purchase.notes,
      ]);
    } else {
      transactionSheet.addRow(Array(14).fill(null));
    }
    if (!entry || entry.purchase.budgetItemId) {
      const itemRange = `'Rincian Anggaran'!$F${itemStart}:$F${itemEnd}`;
      const lookup = (sourceColumn: string) => `IFERROR(INDEX('Rincian Anggaran'!${sourceColumn}${itemStart}:${sourceColumn}${itemEnd},MATCH($D${rowNumber},${itemRange},0)),"")`;
      setFormula(transactionSheet, rowNumber, 3, `IF($D${rowNumber}="","",${lookup('E')})`, entry ? categories.find((category) => category.id === entry.purchase.categoryId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 5, `IF($D${rowNumber}="","",${lookup('H')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 9, `IF($D${rowNumber}="","",${lookup('K')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.unit ?? '' : '');
    }
    setFormula(transactionSheet, rowNumber, 11, `IF(OR(H${rowNumber}="",H${rowNumber}<=0,J${rowNumber}=""),"",H${rowNumber}*J${rowNumber})`, entry ? purchaseAmount(entry.purchase) : '');
  }
  styleRows(transactionSheet, FIRST_DATA_ROW, purchaseEnd, {
    inputColumns: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 12, 13, 14],
    formulaColumns: [11],
    currencyColumns: [10, 11],
    numberColumns: [8],
    dateColumns: [2],
    wrapColumns: [5, 6, 7, 14],
  });
  for (let row = FIRST_DATA_ROW; row <= purchaseEnd; row += 1) {
    transactionSheet.getCell(row, 2).dataValidation = { type: 'date', operator: 'greaterThan', formulae: ['DATE(2000,1,1)'], allowBlank: true };
    transactionSheet.getCell(row, 8).dataValidation = { type: 'decimal', operator: 'greaterThan', formulae: [0], allowBlank: true };
    transactionSheet.getCell(row, 10).dataValidation = { type: 'decimal', operator: 'greaterThanOrEqual', formulae: [0], allowBlank: true };
  }
  addFilter(transactionSheet, 14, purchaseEnd);

  const inputSheet = createDataSheet(
    workbook,
    'Input Bulanan',
    'INPUT REALISASI BULANAN',
    'Nilai manual dari workspace. Jika transaksi pembelian tersedia pada kategori dan bulan yang sama, nilai transaksi akan dipakai oleh Realisasi Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember', 'Catatan'],
    [20, 34, 10, 24, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 28],
  );
  categoryRows.forEach(({ activity, category }) => {
    const fallback = activity.manualMonthlyRealization?.[category.id] ?? activity.monthlyRealization[category.id] ?? Array(12).fill(0);
    inputSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      ...Array.from({ length: 12 }, (_, month) => Number(fallback[month] ?? 0)), '',
    ]);
  });
  styleRows(inputSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    inputColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    wrapColumns: [2, 4],
  });
  addFilter(inputSheet, 17, FIRST_DATA_ROW + categoryRows.length - 1);

  const monthlySheet = createDataSheet(
    workbook,
    'Realisasi Bulanan',
    'REALISASI KEUANGAN BULANAN',
    'Rumus mengutamakan transaksi aktual pada bulan dan kategori terkait; jika tidak ada transaksi, rumus mengambil Input Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Pagu', ...Array.from({ length: 12 }, (_, month) => formatMonth(month)), 'Total setahun', 'Serapan', 'Sisa'],
    [20, 34, 10, 24, 18, ...Array(12).fill(16), 18, 13, 18],
  );
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    monthlySheet.addRow([activity.code, activity.name, activity.fiscalYear, category.name, null, ...Array(12).fill(null), null, null, null]);
    const detailCode = `'Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd}`;
    const detailCategory = `'Rincian Anggaran'!$E$${itemStart}:$E$${itemEnd}`;
    const detailBudget = `'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd}`;
    setFormula(monthlySheet, rowNumber, 5, `SUMIFS(${detailBudget},${detailCode},$A${rowNumber},${detailCategory},$D${rowNumber})`, budget);
    for (let month = 0; month < 12; month += 1) {
      const monthColumn = 6 + month;
      const inputColumn = 5 + month;
      const excelColumn = String.fromCharCode(64 + inputColumn);
      const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
      const categoryRange = `'Transaksi Pembelian'!$C$${FIRST_DATA_ROW}:$C$${purchaseEnd}`;
      const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
      const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
      const startDate = `DATE($C${rowNumber},${month + 1},1)`;
      const endDate = `EDATE(${startDate},1)`;
      const quantityRange = `'Transaksi Pembelian'!$H${FIRST_DATA_ROW}:$H${purchaseEnd}`;
      const count = `COUNTIFS(${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      const total = `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      setFormula(monthlySheet, rowNumber, monthColumn, `IF(${count}>0,${total},'Input Bulanan'!${excelColumn}${rowNumber})`, monthly[month] ?? 0);
    }
    setFormula(monthlySheet, rowNumber, 18, `SUM(F${rowNumber}:Q${rowNumber})`, monthly.reduce((sum, amount) => sum + amount, 0));
    const rate = budget > 0 ? monthly.reduce((sum, amount) => sum + amount, 0) / budget : 0;
    setFormula(monthlySheet, rowNumber, 19, `IFERROR(R${rowNumber}/E${rowNumber},0)`, rate);
    setFormula(monthlySheet, rowNumber, 20, `E${rowNumber}-R${rowNumber}`, budget - monthly.reduce((sum, amount) => sum + amount, 0));
  });
  styleRows(monthlySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5),
    percentColumns: [19],
    wrapColumns: [2, 4],
  });
  addFilter(monthlySheet, 20, FIRST_DATA_ROW + categoryRows.length - 1);

  const periodicHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    'Triwulan I (Jan–Mar)', 'Triwulan II (Apr–Jun)', 'Triwulan III (Jul–Sep)', 'Triwulan IV (Okt–Des)',
    'Semester I (Jan–Jun)', 'Semester II (Jul–Des)',
    'Total 1 tahun (Jan–Des)', 'Serapan 1 tahun (%)', 'Sisa anggaran 1 tahun (Rp)',
  ];
  const periodicSheet = createGroupedDataSheet(
    workbook,
    'Rekapitulasi 3-6-12 Bulan',
    'REKAPITULASI REALISASI KEUANGAN BERKALA',
    'Rekap Triwulan (3 bulan), Semester (6 bulan), dan Tahunan (12 bulan). Semua angka ditarik dari Database Bulanan/Realisasi Bulanan.',
    periodicHeaders,
    [20, 34, 10, 24, 20, 19, 19, 19, 19, 19, 19, 20, 15, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'PERHITUNGAN SETIAP 3 BULAN (TRIWULAN)', start: 6, end: 9 },
      { label: 'PERHITUNGAN SETIAP 6 BULAN (SEMESTER)', start: 10, end: 11 },
      { label: 'PERHITUNGAN 1 TAHUN (TAHUNAN)', start: 12, end: 14 },
    ],
  );
  const periodicStartRow = 6;
  const monthlyColumnNames = Array.from({ length: 12 }, (_, month) => String.fromCharCode(70 + month));
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = periodicStartRow + index;
    const sourceRow = FIRST_DATA_ROW + index;
    periodicSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      null, null, null, null, null, null, null, null, null, null,
    ]);
    setFormula(periodicSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
    const quarterRanges = [
      [0, 2], [3, 5], [6, 8], [9, 11],
    ] as const;
    const quarterTotals = quarterRanges.map(([start, end]) =>
      monthly.slice(start, end + 1).reduce((sum, amount) => sum + amount, 0),
    );
    quarterRanges.forEach(([start, end], quarter) => {
      const firstColumn = monthlyColumnNames[start]!;
      const lastColumn = monthlyColumnNames[end]!;
      setFormula(
        periodicSheet,
        rowNumber,
        6 + quarter,
        "SUM('Realisasi Bulanan'!" + firstColumn + sourceRow + ':' + lastColumn + sourceRow + ')',
        quarterTotals[quarter]!,
      );
    });
    const semesterOne = monthly.slice(0, 6).reduce((sum, amount) => sum + amount, 0);
    const semesterTwo = monthly.slice(6, 12).reduce((sum, amount) => sum + amount, 0);
    const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(periodicSheet, rowNumber, 10, 'SUM(F' + rowNumber + ':G' + rowNumber + ')', semesterOne);
    setFormula(periodicSheet, rowNumber, 11, 'SUM(H' + rowNumber + ':I' + rowNumber + ')', semesterTwo);
    setFormula(periodicSheet, rowNumber, 12, 'SUM(F' + rowNumber + ':I' + rowNumber + ')', annualRealized);
    setFormula(periodicSheet, rowNumber, 13, 'IFERROR(L' + rowNumber + '/E' + rowNumber + ',0)', budget > 0 ? annualRealized / budget : 0);
    setFormula(periodicSheet, rowNumber, 14, 'E' + rowNumber + '-L' + rowNumber, budget - annualRealized);
  });
  if (categoryRows.length > 0) {
    const periodicEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(periodicSheet, periodicStartRow, periodicEndRow, {
      formulaColumns: Array.from({ length: 10 }, (_, index) => index + 5),
      currencyColumns: [5, 6, 7, 8, 9, 10, 11, 12, 14],
      percentColumns: [13],
      wrapColumns: [2, 4],
    });
    periodicSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: periodicEndRow, column: 14 },
    };
    const totalRow = periodicEndRow + 1;
    periodicSheet.addRow(['', '', '', 'TOTAL KESELURUHAN', ...Array(10).fill(null)]);
    for (let column = 5; column <= 12; column += 1) {
      const columnName = String.fromCharCode(64 + column);
      const total = column === 5
        ? categoryRows.reduce((sum, row) => sum + row.budget, 0)
        : column === 6 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 3).reduce((a, b) => a + b, 0), 0)
        : column === 7 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(3, 6).reduce((a, b) => a + b, 0), 0)
        : column === 8 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 9).reduce((a, b) => a + b, 0), 0)
        : column === 9 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(9, 12).reduce((a, b) => a + b, 0), 0)
        : column === 10 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 6).reduce((a, b) => a + b, 0), 0)
        : column === 11 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 12).reduce((a, b) => a + b, 0), 0)
        : categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
      setFormula(periodicSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + periodicEndRow + ')', total);
    }
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalRealized = categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
    setFormula(periodicSheet, totalRow, 13, 'IFERROR(L' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(periodicSheet, totalRow, 14, 'E' + totalRow + '-L' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(periodicSheet, totalRow, 14);
  } else {
    periodicSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk direkap.', ...Array(10).fill('')]);
  }

  const monthNames = Array.from({ length: 12 }, (_, month) => formatMonth(month));
  const databaseHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    ...monthNames, 'Total 1 tahun (Rp)', 'Serapan 1 tahun (%)', 'Sisa anggaran (Rp)',
  ];
  const databaseSheet = createGroupedDataSheet(
    workbook,
    'Database Bulanan',
    'DATABASE REALISASI KEUANGAN BULANAN (JANUARI–DESEMBER)',
    'Setiap baris menunjukkan satu kategori dalam satu kegiatan. Nilai bulan, total tahunan, serapan, dan sisa terhubung dengan lembar Realisasi Bulanan.',
    databaseHeaders,
    [20, 34, 10, 24, 21, ...Array(12).fill(15), 20, 16, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'REALISASI PER BULAN', start: 6, end: 17 },
      { label: 'REKAPITULASI TAHUNAN', start: 18, end: 20 },
    ],
  );
  if (categoryRows.length > 0) {
    categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
      const rowNumber = periodicStartRow + index;
      const sourceRow = FIRST_DATA_ROW + index;
      databaseSheet.addRow([
        activity.code, activity.name, activity.fiscalYear, category.name,
        null, ...Array(12).fill(null), null, null, null,
      ]);
      setFormula(databaseSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
      for (let month = 0; month < 12; month += 1) {
        const sourceColumn = String.fromCharCode(70 + month);
        setFormula(databaseSheet, rowNumber, 6 + month, "'Realisasi Bulanan'!" + sourceColumn + sourceRow, monthly[month] ?? 0);
      }
      const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
      setFormula(databaseSheet, rowNumber, 18, "'Realisasi Bulanan'!R" + sourceRow, annualRealized);
      setFormula(databaseSheet, rowNumber, 19, "'Realisasi Bulanan'!S" + sourceRow, budget > 0 ? annualRealized / budget : 0);
      setFormula(databaseSheet, rowNumber, 20, "'Realisasi Bulanan'!T" + sourceRow, budget - annualRealized);
    });
    const databaseEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(databaseSheet, periodicStartRow, databaseEndRow, {
      formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
      currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5).concat([20]),
      percentColumns: [19],
      wrapColumns: [2, 4],
    });
    databaseSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: databaseEndRow, column: 20 },
    };
    const totalRow = databaseEndRow + 1;
    databaseSheet.addRow(['', '', '', 'TOTAL REALISASI PER BULAN', ...Array(16).fill(null)]);
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalMonthly = Array.from({ length: 12 }, (_, month) =>
      categoryRows.reduce((sum, row) => sum + (row.monthly[month] ?? 0), 0),
    );
    const totalRealized = totalMonthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(databaseSheet, totalRow, 5, 'SUM(E' + periodicStartRow + ':E' + databaseEndRow + ')', totalBudget);
    totalMonthly.forEach((amount, month) => {
      const column = 6 + month;
      const columnName = String.fromCharCode(64 + column);
      setFormula(databaseSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + databaseEndRow + ')', amount);
    });
    setFormula(databaseSheet, totalRow, 18, 'SUM(R' + periodicStartRow + ':R' + databaseEndRow + ')', totalRealized);
    setFormula(databaseSheet, totalRow, 19, 'IFERROR(R' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(databaseSheet, totalRow, 20, 'E' + totalRow + '-R' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(databaseSheet, totalRow, 20);
  } else {
    databaseSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk ditampilkan.', ...Array(16).fill('')]);
  }

  if (data.logs?.length) {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Riwayat yang tersedia pada workspace saat file diekspor.',
      ['Waktu', 'Pengguna', 'Aksi', 'Ringkasan', 'ID kegiatan'],
      [22, 24, 24, 70, 24],
    );
    data.logs.forEach((log) => logSheet.addRow([log.occurredAt, log.actor, log.action, log.summary, log.activityId ?? '']));
    styleRows(logSheet, FIRST_DATA_ROW, FIRST_DATA_ROW + data.logs.length - 1, { wrapColumns: [4] });
    addFilter(logSheet, 5, FIRST_DATA_ROW + data.logs.length - 1);
  } else {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Belum ada catatan aktivitas pada workspace saat file diekspor.',
      ['Keterangan'],
      [100],
    );
    logSheet.addRow(['Belum ada riwayat aktivitas yang dapat diekspor.']);
  }

  // Keep currency cells visually consistent and make summary input/result colors easy to identify.
  summary.getCell('B5').numFmt = numberFormat;
  summary.getCell('D5').numFmt = numberFormat;
  summary.getCell('F5').numFmt = currencyFormat;
  summary.getCell('H5').numFmt = currencyFormat;
  summary.getCell('J5').numFmt = currencyFormat;
  summary.getRow(5).height = 30;
  summary.getRow(5).eachCell((cell) => {
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.font = { name: 'Aptos', size: 11, bold: true, color: { argb: palette.greenText } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
  });

  for (const sheet of workbook.worksheets) {
    sheet.views = (sheet.views ?? []).map((view) => ({ ...view, showGridLines: false, zoomScale: view.zoomScale ?? 90 }));
    if (!sheet.properties.tabColor) sheet.properties.tabColor = { argb: palette.blueText };
    sheet.headerFooter = {
      oddFooter: '&LRealiTrack | Laporan anggaran dan realisasi&RHalaman &P dari &N',
    };
  }

  const output = await workbook.xlsx.writeBuffer();
  return new Uint8Array(output);
}
 + trendEndRow + '),0)*24,0))',
      result: '■'.repeat(Math.max(0, Math.round((amount / Math.max(1, ...trendValues)) * 24))),
    };
    summary.getCell(rowNumber, 3).font = { name: 'Aptos', size: 10, bold: true, color: { argb: palette.teal } };
    summary.getCell(rowNumber, 1).font = { name: 'Aptos', size: 9, color: { argb: palette.ink } };
  });
  summary.views = [{ state: 'frozen', ySplit: 8, showGridLines: false, zoomScale: 90 }];
  summary.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };

  const activitySheet = createDataSheet(
    workbook,
    'Data Kegiatan',
    'DATA KEGIATAN',
    'Satu baris untuk setiap kegiatan. Kolom hasil dihitung otomatis dari rincian anggaran, transaksi, dan realisasi bulanan.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Program', 'Sumber dana', 'Unit kerja', 'Lokasi', 'Status', 'Jumlah komponen', 'Pagu', 'Realisasi', 'Sisa', 'Serapan', 'Progres fisik'],
    [20, 10, 36, 34, 18, 22, 26, 14, 15, 18, 18, 18, 13, 14],
  );
  data.activities.forEach((activity, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    const metrics = metricsByActivity.get(activity.id) ?? activityMetrics(activity, categories);
    activitySheet.addRow([activity.code, activity.fiscalYear, activity.name, activity.program, activity.fundingSource, activity.unit, activity.location, activity.status, null, null, null, null, null, null]);
    setFormula(activitySheet, rowNumber, 9, `COUNTIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber})`, activity.items.length);
    setFormula(activitySheet, rowNumber, 10, `SUMIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd})`, metrics.budget);
    setFormula(activitySheet, rowNumber, 11, `SUMIF('Realisasi Bulanan'!$A$${monthlyStart}:$A$${monthlyEnd},A${rowNumber},'Realisasi Bulanan'!$R$${monthlyStart}:$R$${monthlyEnd})`, metrics.realized);
    setFormula(activitySheet, rowNumber, 12, `J${rowNumber}-K${rowNumber}`, metrics.remaining);
    setFormula(activitySheet, rowNumber, 13, `IFERROR(K${rowNumber}/J${rowNumber},0)`, metrics.financialRate / 100);
    setFormula(activitySheet, rowNumber, 14, `IFERROR(AVERAGEIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$Q$${itemStart}:$Q$${itemEnd}),0)`, metrics.physicalRate / 100);
  });
  styleRows(activitySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + data.activities.length - 1), {
    formulaColumns: [9, 10, 11, 12, 13, 14],
    currencyColumns: [10, 11, 12],
    percentColumns: [13, 14],
    wrapColumns: [3, 4, 7],
  });
  addFilter(activitySheet, 14, FIRST_DATA_ROW + data.activities.length - 1);

  const detailSheet = createDataSheet(
    workbook,
    'Rincian Anggaran',
    'RINCIAN ANGGARAN PER KOMPONEN',
    'Pagu, volume realisasi, realisasi pembelian, sisa pagu, dan progres fisik memakai rumus Excel.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Unit kerja', 'Kategori', 'ID komponen', 'Kode barang', 'Nama komponen', 'Spesifikasi', 'Volume rencana', 'Satuan', 'Harga satuan', 'Pagu', 'Volume realisasi', 'Realisasi pembelian', 'Sisa pagu', 'Progres fisik', 'Permasalahan', 'Tindak lanjut'],
    [20, 10, 34, 20, 24, 20, 16, 34, 30, 14, 12, 17, 18, 16, 19, 18, 14, 30, 30],
  );
  items.forEach(({ activity, item }) => {
    const rowNumber = detailSheet.rowCount + 1;
    detailSheet.addRow([
      activity.code, activity.fiscalYear, activity.name, activity.unit,
      categories.find((category) => category.id === item.categoryId)?.name ?? item.categoryId,
      item.id, item.itemCode ?? '', item.name, item.specifications ?? '',
      item.plannedVolume, item.unit, item.unitPrice, null, null, null, null, null,
      item.issueDescription ?? '', item.followUp ?? '',
    ]);
    const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
    const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
    const itemRange = `'Transaksi Pembelian'!$D$${FIRST_DATA_ROW}:$D$${purchaseEnd}`;
    const quantityRange = `'Transaksi Pembelian'!$H$${FIRST_DATA_ROW}:$H$${purchaseEnd}`;
    const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
    const dateCriteria = `${dateRange},">="&DATE($B${rowNumber},1,1),${dateRange},"<"&DATE($B${rowNumber}+1,1,1)`;
    const countFormula = `COUNTIFS(${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`;
    const manualVolume = itemActualVolume(activity, item);
    setFormula(detailSheet, rowNumber, 13, `J${rowNumber}*L${rowNumber}`, itemBudget(item));
    setFormula(detailSheet, rowNumber, 14, `IF(${countFormula}>0,SUMIFS(${quantityRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria}),${manualVolume})`, manualVolume);
    setFormula(detailSheet, rowNumber, 15, `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`, itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 16, `M${rowNumber}-O${rowNumber}`, itemBudget(item) - itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 17, `IFERROR(N${rowNumber}/J${rowNumber},0)`, item.plannedVolume > 0 ? manualVolume / item.plannedVolume : 0);
  });
  styleRows(detailSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + items.length - 1), {
    inputColumns: [8, 9, 10, 11, 12, 18, 19],
    formulaColumns: [13, 14, 15, 16, 17],
    currencyColumns: [12, 13, 15, 16],
    numberColumns: [10, 14],
    percentColumns: [17],
    wrapColumns: [3, 8, 9, 18, 19],
  });
  addFilter(detailSheet, 19, FIRST_DATA_ROW + items.length - 1);

  categories.forEach((category) => {
    const sheetName = uniqueWorksheetName(workbook, 'Rincian ' + (category.short || category.name));
    const categorySheet = createDataSheet(
      workbook,
      sheetName,
      'RINCIAN BELANJA — ' + category.name.toUpperCase(),
      'Rincian transaksi pembelian untuk kategori ini dari seluruh kegiatan pada workspace.',
      ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Tanggal', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total pembelian', 'Penyedia', 'Nomor bukti', 'Komponen anggaran'],
      [20, 34, 10, 15, 32, 30, 12, 12, 18, 20, 26, 20, 34],
    );
    const categoryPurchases = purchases.filter(({ purchase }) => purchase.categoryId === category.id);
    const firstCategoryRow = FIRST_DATA_ROW;
    const categoryRowCapacity = categoryPurchases.length + TRANSACTION_BUFFER_ROWS;
    const categoryEndRow = firstCategoryRow + categoryRowCapacity - 1;
    const escapedCategoryName = category.name.replace(/"/g, '""');
    const categoryRange = `'Transaksi Pembelian'!$C${FIRST_DATA_ROW}:$C${purchaseEnd}`;
    const aggregateIndex = (rowNumber: number) =>
      `AGGREGATE(15,6,(ROW(${categoryRange})-ROW('Transaksi Pembelian'!$C${FIRST_DATA_ROW})+1)/(${categoryRange}="${escapedCategoryName}"),ROWS($A${FIRST_DATA_ROW}:A${rowNumber}))`;
    const masterValue = (column: string, rowNumber: number) =>
      `IFERROR(INDEX('Transaksi Pembelian'!${column}${FIRST_DATA_ROW}:${column}${purchaseEnd},${aggregateIndex(rowNumber)}),"")`;
    for (let index = 0; index < categoryRowCapacity; index += 1) {
      const rowNumber = categorySheet.rowCount + 1;
      const entry = categoryPurchases[index];
      const linkedItem = entry?.activity.items.find((item) => item.id === entry.purchase.budgetItemId);
      const results: Array<string | number | Date> = entry
        ? [
            entry.activity.code, entry.activity.name, entry.activity.fiscalYear,
            excelDate(entry.purchase.purchaseDate), entry.purchase.name, entry.purchase.specification,
            entry.purchase.quantity, linkedItem?.unit ?? entry.purchase.specification,
            entry.purchase.unitPrice, purchaseAmount(entry.purchase), entry.purchase.supplier,
            entry.purchase.reference, linkedItem?.name ?? '',
          ]
        : Array(13).fill('') as string[];
      categorySheet.addRow(Array(13).fill(null));
      const formulas = [
        masterValue('A', rowNumber),
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$C${FIRST_DATA_ROW}:$C${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$B${FIRST_DATA_ROW}:$B${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        masterValue('B', rowNumber), masterValue('F', rowNumber), masterValue('G', rowNumber),
        masterValue('H', rowNumber), masterValue('I', rowNumber), masterValue('J', rowNumber),
        masterValue('K', rowNumber), masterValue('L', rowNumber), masterValue('M', rowNumber),
        masterValue('E', rowNumber),
      ];
      formulas.forEach((formula, columnIndex) => {
        setFormula(categorySheet, rowNumber, columnIndex + 1, formula, results[columnIndex] ?? '');
      });
    }
    styleRows(categorySheet, firstCategoryRow, categoryEndRow, {
      formulaColumns: Array.from({ length: 13 }, (_, index) => index + 1),
      currencyColumns: [9, 10],
      numberColumns: [7],
      dateColumns: [4],
      wrapColumns: [2, 5, 6, 11, 12, 13],
    });
    addFilter(categorySheet, 13, categoryEndRow);
    const totalRow = categoryEndRow + 1;
    categorySheet.addRow(['', '', '', '', 'TOTAL KATEGORI', '', null, '', '', null, '', '', '']);
    const quantityTotal = categoryPurchases.reduce((sum, entry) => sum + entry.purchase.quantity, 0);
    const purchaseTotal = categoryPurchases.reduce((sum, entry) => sum + purchaseAmount(entry.purchase), 0);
    setFormula(categorySheet, totalRow, 7, `SUM(G${firstCategoryRow}:G${categoryEndRow})`, quantityTotal);
    setFormula(categorySheet, totalRow, 10, `SUM(J${firstCategoryRow}:J${categoryEndRow})`, purchaseTotal);
    styleGroupedTotalRow(categorySheet, totalRow, 13);
  });

  const transactionSheet = createDataSheet(
    workbook,
    'Transaksi Pembelian',
    'TRANSAKSI PEMBELIAN',
    `Input transaksi aktual. Baris kuning disiapkan untuk penambahan transaksi; total dihitung otomatis. ${TRANSACTION_BUFFER_ROWS} baris input tambahan tersedia.`,
    ['Kode kegiatan', 'Tanggal', 'Kategori', 'ID komponen', 'Nama komponen', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total', 'Penyedia', 'Nomor bukti', 'Catatan'],
    [20, 14, 22, 20, 30, 30, 30, 12, 12, 18, 18, 26, 20, 30],
  );
  for (let index = 0; index < purchaseRowCount; index += 1) {
    const entry = purchases[index];
    const rowNumber = FIRST_DATA_ROW + index;
    if (entry) {
      const { activity, purchase } = entry;
      const linkedItem = activity.items.find((item) => item.id === purchase.budgetItemId);
      transactionSheet.addRow([
        activity.code, excelDate(purchase.purchaseDate),
        categories.find((category) => category.id === purchase.categoryId)?.name ?? purchase.categoryId,
        purchase.budgetItemId, linkedItem?.name ?? '', purchase.name,
        purchase.specification, purchase.quantity, linkedItem?.unit ?? '', purchase.unitPrice,
        null, purchase.supplier, purchase.reference, purchase.notes,
      ]);
    } else {
      transactionSheet.addRow(Array(14).fill(null));
    }
    if (!entry || entry.purchase.budgetItemId) {
      const itemRange = `'Rincian Anggaran'!$F${itemStart}:$F${itemEnd}`;
      const lookup = (sourceColumn: string) => `IFERROR(INDEX('Rincian Anggaran'!${sourceColumn}${itemStart}:${sourceColumn}${itemEnd},MATCH($D${rowNumber},${itemRange},0)),"")`;
      setFormula(transactionSheet, rowNumber, 3, `IF($D${rowNumber}="","",${lookup('E')})`, entry ? categories.find((category) => category.id === entry.purchase.categoryId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 5, `IF($D${rowNumber}="","",${lookup('H')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 9, `IF($D${rowNumber}="","",${lookup('K')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.unit ?? '' : '');
    }
    setFormula(transactionSheet, rowNumber, 11, `IF(OR(H${rowNumber}="",H${rowNumber}<=0,J${rowNumber}=""),"",H${rowNumber}*J${rowNumber})`, entry ? purchaseAmount(entry.purchase) : '');
  }
  styleRows(transactionSheet, FIRST_DATA_ROW, purchaseEnd, {
    inputColumns: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 12, 13, 14],
    formulaColumns: [11],
    currencyColumns: [10, 11],
    numberColumns: [8],
    dateColumns: [2],
    wrapColumns: [5, 6, 7, 14],
  });
  for (let row = FIRST_DATA_ROW; row <= purchaseEnd; row += 1) {
    transactionSheet.getCell(row, 2).dataValidation = { type: 'date', operator: 'greaterThan', formulae: ['DATE(2000,1,1)'], allowBlank: true };
    transactionSheet.getCell(row, 8).dataValidation = { type: 'decimal', operator: 'greaterThan', formulae: [0], allowBlank: true };
    transactionSheet.getCell(row, 10).dataValidation = { type: 'decimal', operator: 'greaterThanOrEqual', formulae: [0], allowBlank: true };
  }
  addFilter(transactionSheet, 14, purchaseEnd);

  const inputSheet = createDataSheet(
    workbook,
    'Input Bulanan',
    'INPUT REALISASI BULANAN',
    'Nilai manual dari workspace. Jika transaksi pembelian tersedia pada kategori dan bulan yang sama, nilai transaksi akan dipakai oleh Realisasi Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember', 'Catatan'],
    [20, 34, 10, 24, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 28],
  );
  categoryRows.forEach(({ activity, category }) => {
    const fallback = activity.manualMonthlyRealization?.[category.id] ?? activity.monthlyRealization[category.id] ?? Array(12).fill(0);
    inputSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      ...Array.from({ length: 12 }, (_, month) => Number(fallback[month] ?? 0)), '',
    ]);
  });
  styleRows(inputSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    inputColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    wrapColumns: [2, 4],
  });
  addFilter(inputSheet, 17, FIRST_DATA_ROW + categoryRows.length - 1);

  const monthlySheet = createDataSheet(
    workbook,
    'Realisasi Bulanan',
    'REALISASI KEUANGAN BULANAN',
    'Rumus mengutamakan transaksi aktual pada bulan dan kategori terkait; jika tidak ada transaksi, rumus mengambil Input Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Pagu', ...Array.from({ length: 12 }, (_, month) => formatMonth(month)), 'Total setahun', 'Serapan', 'Sisa'],
    [20, 34, 10, 24, 18, ...Array(12).fill(16), 18, 13, 18],
  );
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    monthlySheet.addRow([activity.code, activity.name, activity.fiscalYear, category.name, null, ...Array(12).fill(null), null, null, null]);
    const detailCode = `'Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd}`;
    const detailCategory = `'Rincian Anggaran'!$E$${itemStart}:$E$${itemEnd}`;
    const detailBudget = `'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd}`;
    setFormula(monthlySheet, rowNumber, 5, `SUMIFS(${detailBudget},${detailCode},$A${rowNumber},${detailCategory},$D${rowNumber})`, budget);
    for (let month = 0; month < 12; month += 1) {
      const monthColumn = 6 + month;
      const inputColumn = 5 + month;
      const excelColumn = String.fromCharCode(64 + inputColumn);
      const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
      const categoryRange = `'Transaksi Pembelian'!$C$${FIRST_DATA_ROW}:$C$${purchaseEnd}`;
      const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
      const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
      const startDate = `DATE($C${rowNumber},${month + 1},1)`;
      const endDate = `EDATE(${startDate},1)`;
      const quantityRange = `'Transaksi Pembelian'!$H${FIRST_DATA_ROW}:$H${purchaseEnd}`;
      const count = `COUNTIFS(${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      const total = `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      setFormula(monthlySheet, rowNumber, monthColumn, `IF(${count}>0,${total},'Input Bulanan'!${excelColumn}${rowNumber})`, monthly[month] ?? 0);
    }
    setFormula(monthlySheet, rowNumber, 18, `SUM(F${rowNumber}:Q${rowNumber})`, monthly.reduce((sum, amount) => sum + amount, 0));
    const rate = budget > 0 ? monthly.reduce((sum, amount) => sum + amount, 0) / budget : 0;
    setFormula(monthlySheet, rowNumber, 19, `IFERROR(R${rowNumber}/E${rowNumber},0)`, rate);
    setFormula(monthlySheet, rowNumber, 20, `E${rowNumber}-R${rowNumber}`, budget - monthly.reduce((sum, amount) => sum + amount, 0));
  });
  styleRows(monthlySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5),
    percentColumns: [19],
    wrapColumns: [2, 4],
  });
  addFilter(monthlySheet, 20, FIRST_DATA_ROW + categoryRows.length - 1);

  const periodicHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    'Triwulan I (Jan–Mar)', 'Triwulan II (Apr–Jun)', 'Triwulan III (Jul–Sep)', 'Triwulan IV (Okt–Des)',
    'Semester I (Jan–Jun)', 'Semester II (Jul–Des)',
    'Total 1 tahun (Jan–Des)', 'Serapan 1 tahun (%)', 'Sisa anggaran 1 tahun (Rp)',
  ];
  const periodicSheet = createGroupedDataSheet(
    workbook,
    'Rekapitulasi 3-6-12 Bulan',
    'REKAPITULASI REALISASI KEUANGAN BERKALA',
    'Rekap Triwulan (3 bulan), Semester (6 bulan), dan Tahunan (12 bulan). Semua angka ditarik dari Database Bulanan/Realisasi Bulanan.',
    periodicHeaders,
    [20, 34, 10, 24, 20, 19, 19, 19, 19, 19, 19, 20, 15, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'PERHITUNGAN SETIAP 3 BULAN (TRIWULAN)', start: 6, end: 9 },
      { label: 'PERHITUNGAN SETIAP 6 BULAN (SEMESTER)', start: 10, end: 11 },
      { label: 'PERHITUNGAN 1 TAHUN (TAHUNAN)', start: 12, end: 14 },
    ],
  );
  const periodicStartRow = 6;
  const monthlyColumnNames = Array.from({ length: 12 }, (_, month) => String.fromCharCode(70 + month));
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = periodicStartRow + index;
    const sourceRow = FIRST_DATA_ROW + index;
    periodicSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      null, null, null, null, null, null, null, null, null, null,
    ]);
    setFormula(periodicSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
    const quarterRanges = [
      [0, 2], [3, 5], [6, 8], [9, 11],
    ] as const;
    const quarterTotals = quarterRanges.map(([start, end]) =>
      monthly.slice(start, end + 1).reduce((sum, amount) => sum + amount, 0),
    );
    quarterRanges.forEach(([start, end], quarter) => {
      const firstColumn = monthlyColumnNames[start]!;
      const lastColumn = monthlyColumnNames[end]!;
      setFormula(
        periodicSheet,
        rowNumber,
        6 + quarter,
        "SUM('Realisasi Bulanan'!" + firstColumn + sourceRow + ':' + lastColumn + sourceRow + ')',
        quarterTotals[quarter]!,
      );
    });
    const semesterOne = monthly.slice(0, 6).reduce((sum, amount) => sum + amount, 0);
    const semesterTwo = monthly.slice(6, 12).reduce((sum, amount) => sum + amount, 0);
    const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(periodicSheet, rowNumber, 10, 'SUM(F' + rowNumber + ':G' + rowNumber + ')', semesterOne);
    setFormula(periodicSheet, rowNumber, 11, 'SUM(H' + rowNumber + ':I' + rowNumber + ')', semesterTwo);
    setFormula(periodicSheet, rowNumber, 12, 'SUM(F' + rowNumber + ':I' + rowNumber + ')', annualRealized);
    setFormula(periodicSheet, rowNumber, 13, 'IFERROR(L' + rowNumber + '/E' + rowNumber + ',0)', budget > 0 ? annualRealized / budget : 0);
    setFormula(periodicSheet, rowNumber, 14, 'E' + rowNumber + '-L' + rowNumber, budget - annualRealized);
  });
  if (categoryRows.length > 0) {
    const periodicEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(periodicSheet, periodicStartRow, periodicEndRow, {
      formulaColumns: Array.from({ length: 10 }, (_, index) => index + 5),
      currencyColumns: [5, 6, 7, 8, 9, 10, 11, 12, 14],
      percentColumns: [13],
      wrapColumns: [2, 4],
    });
    periodicSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: periodicEndRow, column: 14 },
    };
    const totalRow = periodicEndRow + 1;
    periodicSheet.addRow(['', '', '', 'TOTAL KESELURUHAN', ...Array(10).fill(null)]);
    for (let column = 5; column <= 12; column += 1) {
      const columnName = String.fromCharCode(64 + column);
      const total = column === 5
        ? categoryRows.reduce((sum, row) => sum + row.budget, 0)
        : column === 6 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 3).reduce((a, b) => a + b, 0), 0)
        : column === 7 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(3, 6).reduce((a, b) => a + b, 0), 0)
        : column === 8 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 9).reduce((a, b) => a + b, 0), 0)
        : column === 9 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(9, 12).reduce((a, b) => a + b, 0), 0)
        : column === 10 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 6).reduce((a, b) => a + b, 0), 0)
        : column === 11 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 12).reduce((a, b) => a + b, 0), 0)
        : categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
      setFormula(periodicSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + periodicEndRow + ')', total);
    }
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalRealized = categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
    setFormula(periodicSheet, totalRow, 13, 'IFERROR(L' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(periodicSheet, totalRow, 14, 'E' + totalRow + '-L' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(periodicSheet, totalRow, 14);
  } else {
    periodicSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk direkap.', ...Array(10).fill('')]);
  }

  const monthNames = Array.from({ length: 12 }, (_, month) => formatMonth(month));
  const databaseHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    ...monthNames, 'Total 1 tahun (Rp)', 'Serapan 1 tahun (%)', 'Sisa anggaran (Rp)',
  ];
  const databaseSheet = createGroupedDataSheet(
    workbook,
    'Database Bulanan',
    'DATABASE REALISASI KEUANGAN BULANAN (JANUARI–DESEMBER)',
    'Setiap baris menunjukkan satu kategori dalam satu kegiatan. Nilai bulan, total tahunan, serapan, dan sisa terhubung dengan lembar Realisasi Bulanan.',
    databaseHeaders,
    [20, 34, 10, 24, 21, ...Array(12).fill(15), 20, 16, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'REALISASI PER BULAN', start: 6, end: 17 },
      { label: 'REKAPITULASI TAHUNAN', start: 18, end: 20 },
    ],
  );
  if (categoryRows.length > 0) {
    categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
      const rowNumber = periodicStartRow + index;
      const sourceRow = FIRST_DATA_ROW + index;
      databaseSheet.addRow([
        activity.code, activity.name, activity.fiscalYear, category.name,
        null, ...Array(12).fill(null), null, null, null,
      ]);
      setFormula(databaseSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
      for (let month = 0; month < 12; month += 1) {
        const sourceColumn = String.fromCharCode(70 + month);
        setFormula(databaseSheet, rowNumber, 6 + month, "'Realisasi Bulanan'!" + sourceColumn + sourceRow, monthly[month] ?? 0);
      }
      const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
      setFormula(databaseSheet, rowNumber, 18, "'Realisasi Bulanan'!R" + sourceRow, annualRealized);
      setFormula(databaseSheet, rowNumber, 19, "'Realisasi Bulanan'!S" + sourceRow, budget > 0 ? annualRealized / budget : 0);
      setFormula(databaseSheet, rowNumber, 20, "'Realisasi Bulanan'!T" + sourceRow, budget - annualRealized);
    });
    const databaseEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(databaseSheet, periodicStartRow, databaseEndRow, {
      formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
      currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5).concat([20]),
      percentColumns: [19],
      wrapColumns: [2, 4],
    });
    databaseSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: databaseEndRow, column: 20 },
    };
    const totalRow = databaseEndRow + 1;
    databaseSheet.addRow(['', '', '', 'TOTAL REALISASI PER BULAN', ...Array(16).fill(null)]);
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalMonthly = Array.from({ length: 12 }, (_, month) =>
      categoryRows.reduce((sum, row) => sum + (row.monthly[month] ?? 0), 0),
    );
    const totalRealized = totalMonthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(databaseSheet, totalRow, 5, 'SUM(E' + periodicStartRow + ':E' + databaseEndRow + ')', totalBudget);
    totalMonthly.forEach((amount, month) => {
      const column = 6 + month;
      const columnName = String.fromCharCode(64 + column);
      setFormula(databaseSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + databaseEndRow + ')', amount);
    });
    setFormula(databaseSheet, totalRow, 18, 'SUM(R' + periodicStartRow + ':R' + databaseEndRow + ')', totalRealized);
    setFormula(databaseSheet, totalRow, 19, 'IFERROR(R' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(databaseSheet, totalRow, 20, 'E' + totalRow + '-R' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(databaseSheet, totalRow, 20);
  } else {
    databaseSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk ditampilkan.', ...Array(16).fill('')]);
  }

  if (data.logs?.length) {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Riwayat yang tersedia pada workspace saat file diekspor.',
      ['Waktu', 'Pengguna', 'Aksi', 'Ringkasan', 'ID kegiatan'],
      [22, 24, 24, 70, 24],
    );
    data.logs.forEach((log) => logSheet.addRow([log.occurredAt, log.actor, log.action, log.summary, log.activityId ?? '']));
    styleRows(logSheet, FIRST_DATA_ROW, FIRST_DATA_ROW + data.logs.length - 1, { wrapColumns: [4] });
    addFilter(logSheet, 5, FIRST_DATA_ROW + data.logs.length - 1);
  } else {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Belum ada catatan aktivitas pada workspace saat file diekspor.',
      ['Keterangan'],
      [100],
    );
    logSheet.addRow(['Belum ada riwayat aktivitas yang dapat diekspor.']);
  }

  // Keep currency cells visually consistent and make summary input/result colors easy to identify.
  summary.getCell('B5').numFmt = numberFormat;
  summary.getCell('D5').numFmt = numberFormat;
  summary.getCell('F5').numFmt = currencyFormat;
  summary.getCell('H5').numFmt = currencyFormat;
  summary.getCell('J5').numFmt = currencyFormat;
  summary.getRow(5).height = 30;
  summary.getRow(5).eachCell((cell) => {
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.font = { name: 'Aptos', size: 11, bold: true, color: { argb: palette.greenText } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
  });

  for (const sheet of workbook.worksheets) {
    sheet.views = (sheet.views ?? []).map((view) => ({ ...view, showGridLines: false, zoomScale: view.zoomScale ?? 90 }));
    if (!sheet.properties.tabColor) sheet.properties.tabColor = { argb: palette.blueText };
    sheet.headerFooter = {
      oddFooter: '&LRealiTrack | Laporan anggaran dan realisasi&RHalaman &P dari &N',
    };
  }

  const output = await workbook.xlsx.writeBuffer();
  return new Uint8Array(output);
}
 + FIRST_DATA_ROW + ':$A
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Riwayat yang tersedia pada workspace saat file diekspor.',
      ['Waktu', 'Pengguna', 'Aksi', 'Ringkasan', 'ID kegiatan'],
      [22, 24, 24, 70, 24],
    );
    data.logs.forEach((log) => logSheet.addRow([log.occurredAt, log.actor, log.action, log.summary, log.activityId ?? '']));
    styleRows(logSheet, FIRST_DATA_ROW, FIRST_DATA_ROW + data.logs.length - 1, { wrapColumns: [4] });
    addFilter(logSheet, 5, FIRST_DATA_ROW + data.logs.length - 1);
  } else {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Belum ada catatan aktivitas pada workspace saat file diekspor.',
      ['Keterangan'],
      [100],
    );
    logSheet.addRow(['Belum ada riwayat aktivitas yang dapat diekspor.']);
  }

  // Keep currency cells visually consistent and make summary input/result colors easy to identify.
  summary.getCell('B5').numFmt = numberFormat;
  summary.getCell('D5').numFmt = numberFormat;
  summary.getCell('F5').numFmt = currencyFormat;
  summary.getCell('H5').numFmt = currencyFormat;
  summary.getCell('J5').numFmt = currencyFormat;
  summary.getRow(5).height = 30;
  summary.getRow(5).eachCell((cell) => {
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.font = { name: 'Aptos', size: 11, bold: true, color: { argb: palette.greenText } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
  });

  for (const sheet of workbook.worksheets) {
    sheet.views = (sheet.views ?? []).map((view) => ({ ...view, showGridLines: false, zoomScale: view.zoomScale ?? 90 }));
    if (!sheet.properties.tabColor) sheet.properties.tabColor = { argb: palette.blueText };
    sheet.headerFooter = {
      oddFooter: '&LRealiTrack | Laporan anggaran dan realisasi&RHalaman &P dari &N',
    };
  }

  const output = await workbook.xlsx.writeBuffer();
  return new Uint8Array(output);
}
 + trendStartRow + ':$B
  summary.views = [{ state: 'frozen', ySplit: 8, showGridLines: false, zoomScale: 90 }];
  summary.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };

  const activitySheet = createDataSheet(
    workbook,
    'Data Kegiatan',
    'DATA KEGIATAN',
    'Satu baris untuk setiap kegiatan. Kolom hasil dihitung otomatis dari rincian anggaran, transaksi, dan realisasi bulanan.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Program', 'Sumber dana', 'Unit kerja', 'Lokasi', 'Status', 'Jumlah komponen', 'Pagu', 'Realisasi', 'Sisa', 'Serapan', 'Progres fisik'],
    [20, 10, 36, 34, 18, 22, 26, 14, 15, 18, 18, 18, 13, 14],
  );
  data.activities.forEach((activity, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    const metrics = metricsByActivity.get(activity.id) ?? activityMetrics(activity, categories);
    activitySheet.addRow([activity.code, activity.fiscalYear, activity.name, activity.program, activity.fundingSource, activity.unit, activity.location, activity.status, null, null, null, null, null, null]);
    setFormula(activitySheet, rowNumber, 9, `COUNTIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber})`, activity.items.length);
    setFormula(activitySheet, rowNumber, 10, `SUMIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd})`, metrics.budget);
    setFormula(activitySheet, rowNumber, 11, `SUMIF('Realisasi Bulanan'!$A$${monthlyStart}:$A$${monthlyEnd},A${rowNumber},'Realisasi Bulanan'!$R$${monthlyStart}:$R$${monthlyEnd})`, metrics.realized);
    setFormula(activitySheet, rowNumber, 12, `J${rowNumber}-K${rowNumber}`, metrics.remaining);
    setFormula(activitySheet, rowNumber, 13, `IFERROR(K${rowNumber}/J${rowNumber},0)`, metrics.financialRate / 100);
    setFormula(activitySheet, rowNumber, 14, `IFERROR(AVERAGEIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$Q$${itemStart}:$Q$${itemEnd}),0)`, metrics.physicalRate / 100);
  });
  styleRows(activitySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + data.activities.length - 1), {
    formulaColumns: [9, 10, 11, 12, 13, 14],
    currencyColumns: [10, 11, 12],
    percentColumns: [13, 14],
    wrapColumns: [3, 4, 7],
  });
  addFilter(activitySheet, 14, FIRST_DATA_ROW + data.activities.length - 1);

  const detailSheet = createDataSheet(
    workbook,
    'Rincian Anggaran',
    'RINCIAN ANGGARAN PER KOMPONEN',
    'Pagu, volume realisasi, realisasi pembelian, sisa pagu, dan progres fisik memakai rumus Excel.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Unit kerja', 'Kategori', 'ID komponen', 'Kode barang', 'Nama komponen', 'Spesifikasi', 'Volume rencana', 'Satuan', 'Harga satuan', 'Pagu', 'Volume realisasi', 'Realisasi pembelian', 'Sisa pagu', 'Progres fisik', 'Permasalahan', 'Tindak lanjut'],
    [20, 10, 34, 20, 24, 20, 16, 34, 30, 14, 12, 17, 18, 16, 19, 18, 14, 30, 30],
  );
  items.forEach(({ activity, item }) => {
    const rowNumber = detailSheet.rowCount + 1;
    detailSheet.addRow([
      activity.code, activity.fiscalYear, activity.name, activity.unit,
      categories.find((category) => category.id === item.categoryId)?.name ?? item.categoryId,
      item.id, item.itemCode ?? '', item.name, item.specifications ?? '',
      item.plannedVolume, item.unit, item.unitPrice, null, null, null, null, null,
      item.issueDescription ?? '', item.followUp ?? '',
    ]);
    const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
    const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
    const itemRange = `'Transaksi Pembelian'!$D$${FIRST_DATA_ROW}:$D$${purchaseEnd}`;
    const quantityRange = `'Transaksi Pembelian'!$H$${FIRST_DATA_ROW}:$H$${purchaseEnd}`;
    const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
    const dateCriteria = `${dateRange},">="&DATE($B${rowNumber},1,1),${dateRange},"<"&DATE($B${rowNumber}+1,1,1)`;
    const countFormula = `COUNTIFS(${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`;
    const manualVolume = itemActualVolume(activity, item);
    setFormula(detailSheet, rowNumber, 13, `J${rowNumber}*L${rowNumber}`, itemBudget(item));
    setFormula(detailSheet, rowNumber, 14, `IF(${countFormula}>0,SUMIFS(${quantityRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria}),${manualVolume})`, manualVolume);
    setFormula(detailSheet, rowNumber, 15, `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`, itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 16, `M${rowNumber}-O${rowNumber}`, itemBudget(item) - itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 17, `IFERROR(N${rowNumber}/J${rowNumber},0)`, item.plannedVolume > 0 ? manualVolume / item.plannedVolume : 0);
  });
  styleRows(detailSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + items.length - 1), {
    inputColumns: [8, 9, 10, 11, 12, 18, 19],
    formulaColumns: [13, 14, 15, 16, 17],
    currencyColumns: [12, 13, 15, 16],
    numberColumns: [10, 14],
    percentColumns: [17],
    wrapColumns: [3, 8, 9, 18, 19],
  });
  addFilter(detailSheet, 19, FIRST_DATA_ROW + items.length - 1);

  categories.forEach((category) => {
    const sheetName = uniqueWorksheetName(workbook, 'Rincian ' + (category.short || category.name));
    const categorySheet = createDataSheet(
      workbook,
      sheetName,
      'RINCIAN BELANJA — ' + category.name.toUpperCase(),
      'Rincian transaksi pembelian untuk kategori ini dari seluruh kegiatan pada workspace.',
      ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Tanggal', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total pembelian', 'Penyedia', 'Nomor bukti', 'Komponen anggaran'],
      [20, 34, 10, 15, 32, 30, 12, 12, 18, 20, 26, 20, 34],
    );
    const categoryPurchases = purchases.filter(({ purchase }) => purchase.categoryId === category.id);
    const firstCategoryRow = FIRST_DATA_ROW;
    const categoryRowCapacity = categoryPurchases.length + TRANSACTION_BUFFER_ROWS;
    const categoryEndRow = firstCategoryRow + categoryRowCapacity - 1;
    const escapedCategoryName = category.name.replace(/"/g, '""');
    const categoryRange = `'Transaksi Pembelian'!$C${FIRST_DATA_ROW}:$C${purchaseEnd}`;
    const aggregateIndex = (rowNumber: number) =>
      `AGGREGATE(15,6,(ROW(${categoryRange})-ROW('Transaksi Pembelian'!$C${FIRST_DATA_ROW})+1)/(${categoryRange}="${escapedCategoryName}"),ROWS($A${FIRST_DATA_ROW}:A${rowNumber}))`;
    const masterValue = (column: string, rowNumber: number) =>
      `IFERROR(INDEX('Transaksi Pembelian'!${column}${FIRST_DATA_ROW}:${column}${purchaseEnd},${aggregateIndex(rowNumber)}),"")`;
    for (let index = 0; index < categoryRowCapacity; index += 1) {
      const rowNumber = categorySheet.rowCount + 1;
      const entry = categoryPurchases[index];
      const linkedItem = entry?.activity.items.find((item) => item.id === entry.purchase.budgetItemId);
      const results: Array<string | number | Date> = entry
        ? [
            entry.activity.code, entry.activity.name, entry.activity.fiscalYear,
            excelDate(entry.purchase.purchaseDate), entry.purchase.name, entry.purchase.specification,
            entry.purchase.quantity, linkedItem?.unit ?? entry.purchase.specification,
            entry.purchase.unitPrice, purchaseAmount(entry.purchase), entry.purchase.supplier,
            entry.purchase.reference, linkedItem?.name ?? '',
          ]
        : Array(13).fill('') as string[];
      categorySheet.addRow(Array(13).fill(null));
      const formulas = [
        masterValue('A', rowNumber),
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$C${FIRST_DATA_ROW}:$C${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$B${FIRST_DATA_ROW}:$B${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        masterValue('B', rowNumber), masterValue('F', rowNumber), masterValue('G', rowNumber),
        masterValue('H', rowNumber), masterValue('I', rowNumber), masterValue('J', rowNumber),
        masterValue('K', rowNumber), masterValue('L', rowNumber), masterValue('M', rowNumber),
        masterValue('E', rowNumber),
      ];
      formulas.forEach((formula, columnIndex) => {
        setFormula(categorySheet, rowNumber, columnIndex + 1, formula, results[columnIndex] ?? '');
      });
    }
    styleRows(categorySheet, firstCategoryRow, categoryEndRow, {
      formulaColumns: Array.from({ length: 13 }, (_, index) => index + 1),
      currencyColumns: [9, 10],
      numberColumns: [7],
      dateColumns: [4],
      wrapColumns: [2, 5, 6, 11, 12, 13],
    });
    addFilter(categorySheet, 13, categoryEndRow);
    const totalRow = categoryEndRow + 1;
    categorySheet.addRow(['', '', '', '', 'TOTAL KATEGORI', '', null, '', '', null, '', '', '']);
    const quantityTotal = categoryPurchases.reduce((sum, entry) => sum + entry.purchase.quantity, 0);
    const purchaseTotal = categoryPurchases.reduce((sum, entry) => sum + purchaseAmount(entry.purchase), 0);
    setFormula(categorySheet, totalRow, 7, `SUM(G${firstCategoryRow}:G${categoryEndRow})`, quantityTotal);
    setFormula(categorySheet, totalRow, 10, `SUM(J${firstCategoryRow}:J${categoryEndRow})`, purchaseTotal);
    styleGroupedTotalRow(categorySheet, totalRow, 13);
  });

  const transactionSheet = createDataSheet(
    workbook,
    'Transaksi Pembelian',
    'TRANSAKSI PEMBELIAN',
    `Input transaksi aktual. Baris kuning disiapkan untuk penambahan transaksi; total dihitung otomatis. ${TRANSACTION_BUFFER_ROWS} baris input tambahan tersedia.`,
    ['Kode kegiatan', 'Tanggal', 'Kategori', 'ID komponen', 'Nama komponen', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total', 'Penyedia', 'Nomor bukti', 'Catatan'],
    [20, 14, 22, 20, 30, 30, 30, 12, 12, 18, 18, 26, 20, 30],
  );
  for (let index = 0; index < purchaseRowCount; index += 1) {
    const entry = purchases[index];
    const rowNumber = FIRST_DATA_ROW + index;
    if (entry) {
      const { activity, purchase } = entry;
      const linkedItem = activity.items.find((item) => item.id === purchase.budgetItemId);
      transactionSheet.addRow([
        activity.code, excelDate(purchase.purchaseDate),
        categories.find((category) => category.id === purchase.categoryId)?.name ?? purchase.categoryId,
        purchase.budgetItemId, linkedItem?.name ?? '', purchase.name,
        purchase.specification, purchase.quantity, linkedItem?.unit ?? '', purchase.unitPrice,
        null, purchase.supplier, purchase.reference, purchase.notes,
      ]);
    } else {
      transactionSheet.addRow(Array(14).fill(null));
    }
    if (!entry || entry.purchase.budgetItemId) {
      const itemRange = `'Rincian Anggaran'!$F${itemStart}:$F${itemEnd}`;
      const lookup = (sourceColumn: string) => `IFERROR(INDEX('Rincian Anggaran'!${sourceColumn}${itemStart}:${sourceColumn}${itemEnd},MATCH($D${rowNumber},${itemRange},0)),"")`;
      setFormula(transactionSheet, rowNumber, 3, `IF($D${rowNumber}="","",${lookup('E')})`, entry ? categories.find((category) => category.id === entry.purchase.categoryId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 5, `IF($D${rowNumber}="","",${lookup('H')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 9, `IF($D${rowNumber}="","",${lookup('K')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.unit ?? '' : '');
    }
    setFormula(transactionSheet, rowNumber, 11, `IF(OR(H${rowNumber}="",H${rowNumber}<=0,J${rowNumber}=""),"",H${rowNumber}*J${rowNumber})`, entry ? purchaseAmount(entry.purchase) : '');
  }
  styleRows(transactionSheet, FIRST_DATA_ROW, purchaseEnd, {
    inputColumns: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 12, 13, 14],
    formulaColumns: [11],
    currencyColumns: [10, 11],
    numberColumns: [8],
    dateColumns: [2],
    wrapColumns: [5, 6, 7, 14],
  });
  for (let row = FIRST_DATA_ROW; row <= purchaseEnd; row += 1) {
    transactionSheet.getCell(row, 2).dataValidation = { type: 'date', operator: 'greaterThan', formulae: ['DATE(2000,1,1)'], allowBlank: true };
    transactionSheet.getCell(row, 8).dataValidation = { type: 'decimal', operator: 'greaterThan', formulae: [0], allowBlank: true };
    transactionSheet.getCell(row, 10).dataValidation = { type: 'decimal', operator: 'greaterThanOrEqual', formulae: [0], allowBlank: true };
  }
  addFilter(transactionSheet, 14, purchaseEnd);

  const inputSheet = createDataSheet(
    workbook,
    'Input Bulanan',
    'INPUT REALISASI BULANAN',
    'Nilai manual dari workspace. Jika transaksi pembelian tersedia pada kategori dan bulan yang sama, nilai transaksi akan dipakai oleh Realisasi Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember', 'Catatan'],
    [20, 34, 10, 24, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 28],
  );
  categoryRows.forEach(({ activity, category }) => {
    const fallback = activity.manualMonthlyRealization?.[category.id] ?? activity.monthlyRealization[category.id] ?? Array(12).fill(0);
    inputSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      ...Array.from({ length: 12 }, (_, month) => Number(fallback[month] ?? 0)), '',
    ]);
  });
  styleRows(inputSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    inputColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    wrapColumns: [2, 4],
  });
  addFilter(inputSheet, 17, FIRST_DATA_ROW + categoryRows.length - 1);

  const monthlySheet = createDataSheet(
    workbook,
    'Realisasi Bulanan',
    'REALISASI KEUANGAN BULANAN',
    'Rumus mengutamakan transaksi aktual pada bulan dan kategori terkait; jika tidak ada transaksi, rumus mengambil Input Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Pagu', ...Array.from({ length: 12 }, (_, month) => formatMonth(month)), 'Total setahun', 'Serapan', 'Sisa'],
    [20, 34, 10, 24, 18, ...Array(12).fill(16), 18, 13, 18],
  );
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    monthlySheet.addRow([activity.code, activity.name, activity.fiscalYear, category.name, null, ...Array(12).fill(null), null, null, null]);
    const detailCode = `'Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd}`;
    const detailCategory = `'Rincian Anggaran'!$E$${itemStart}:$E$${itemEnd}`;
    const detailBudget = `'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd}`;
    setFormula(monthlySheet, rowNumber, 5, `SUMIFS(${detailBudget},${detailCode},$A${rowNumber},${detailCategory},$D${rowNumber})`, budget);
    for (let month = 0; month < 12; month += 1) {
      const monthColumn = 6 + month;
      const inputColumn = 5 + month;
      const excelColumn = String.fromCharCode(64 + inputColumn);
      const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
      const categoryRange = `'Transaksi Pembelian'!$C$${FIRST_DATA_ROW}:$C$${purchaseEnd}`;
      const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
      const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
      const startDate = `DATE($C${rowNumber},${month + 1},1)`;
      const endDate = `EDATE(${startDate},1)`;
      const quantityRange = `'Transaksi Pembelian'!$H${FIRST_DATA_ROW}:$H${purchaseEnd}`;
      const count = `COUNTIFS(${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      const total = `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      setFormula(monthlySheet, rowNumber, monthColumn, `IF(${count}>0,${total},'Input Bulanan'!${excelColumn}${rowNumber})`, monthly[month] ?? 0);
    }
    setFormula(monthlySheet, rowNumber, 18, `SUM(F${rowNumber}:Q${rowNumber})`, monthly.reduce((sum, amount) => sum + amount, 0));
    const rate = budget > 0 ? monthly.reduce((sum, amount) => sum + amount, 0) / budget : 0;
    setFormula(monthlySheet, rowNumber, 19, `IFERROR(R${rowNumber}/E${rowNumber},0)`, rate);
    setFormula(monthlySheet, rowNumber, 20, `E${rowNumber}-R${rowNumber}`, budget - monthly.reduce((sum, amount) => sum + amount, 0));
  });
  styleRows(monthlySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5),
    percentColumns: [19],
    wrapColumns: [2, 4],
  });
  addFilter(monthlySheet, 20, FIRST_DATA_ROW + categoryRows.length - 1);

  const periodicHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    'Triwulan I (Jan–Mar)', 'Triwulan II (Apr–Jun)', 'Triwulan III (Jul–Sep)', 'Triwulan IV (Okt–Des)',
    'Semester I (Jan–Jun)', 'Semester II (Jul–Des)',
    'Total 1 tahun (Jan–Des)', 'Serapan 1 tahun (%)', 'Sisa anggaran 1 tahun (Rp)',
  ];
  const periodicSheet = createGroupedDataSheet(
    workbook,
    'Rekapitulasi 3-6-12 Bulan',
    'REKAPITULASI REALISASI KEUANGAN BERKALA',
    'Rekap Triwulan (3 bulan), Semester (6 bulan), dan Tahunan (12 bulan). Semua angka ditarik dari Database Bulanan/Realisasi Bulanan.',
    periodicHeaders,
    [20, 34, 10, 24, 20, 19, 19, 19, 19, 19, 19, 20, 15, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'PERHITUNGAN SETIAP 3 BULAN (TRIWULAN)', start: 6, end: 9 },
      { label: 'PERHITUNGAN SETIAP 6 BULAN (SEMESTER)', start: 10, end: 11 },
      { label: 'PERHITUNGAN 1 TAHUN (TAHUNAN)', start: 12, end: 14 },
    ],
  );
  const periodicStartRow = 6;
  const monthlyColumnNames = Array.from({ length: 12 }, (_, month) => String.fromCharCode(70 + month));
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = periodicStartRow + index;
    const sourceRow = FIRST_DATA_ROW + index;
    periodicSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      null, null, null, null, null, null, null, null, null, null,
    ]);
    setFormula(periodicSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
    const quarterRanges = [
      [0, 2], [3, 5], [6, 8], [9, 11],
    ] as const;
    const quarterTotals = quarterRanges.map(([start, end]) =>
      monthly.slice(start, end + 1).reduce((sum, amount) => sum + amount, 0),
    );
    quarterRanges.forEach(([start, end], quarter) => {
      const firstColumn = monthlyColumnNames[start]!;
      const lastColumn = monthlyColumnNames[end]!;
      setFormula(
        periodicSheet,
        rowNumber,
        6 + quarter,
        "SUM('Realisasi Bulanan'!" + firstColumn + sourceRow + ':' + lastColumn + sourceRow + ')',
        quarterTotals[quarter]!,
      );
    });
    const semesterOne = monthly.slice(0, 6).reduce((sum, amount) => sum + amount, 0);
    const semesterTwo = monthly.slice(6, 12).reduce((sum, amount) => sum + amount, 0);
    const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(periodicSheet, rowNumber, 10, 'SUM(F' + rowNumber + ':G' + rowNumber + ')', semesterOne);
    setFormula(periodicSheet, rowNumber, 11, 'SUM(H' + rowNumber + ':I' + rowNumber + ')', semesterTwo);
    setFormula(periodicSheet, rowNumber, 12, 'SUM(F' + rowNumber + ':I' + rowNumber + ')', annualRealized);
    setFormula(periodicSheet, rowNumber, 13, 'IFERROR(L' + rowNumber + '/E' + rowNumber + ',0)', budget > 0 ? annualRealized / budget : 0);
    setFormula(periodicSheet, rowNumber, 14, 'E' + rowNumber + '-L' + rowNumber, budget - annualRealized);
  });
  if (categoryRows.length > 0) {
    const periodicEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(periodicSheet, periodicStartRow, periodicEndRow, {
      formulaColumns: Array.from({ length: 10 }, (_, index) => index + 5),
      currencyColumns: [5, 6, 7, 8, 9, 10, 11, 12, 14],
      percentColumns: [13],
      wrapColumns: [2, 4],
    });
    periodicSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: periodicEndRow, column: 14 },
    };
    const totalRow = periodicEndRow + 1;
    periodicSheet.addRow(['', '', '', 'TOTAL KESELURUHAN', ...Array(10).fill(null)]);
    for (let column = 5; column <= 12; column += 1) {
      const columnName = String.fromCharCode(64 + column);
      const total = column === 5
        ? categoryRows.reduce((sum, row) => sum + row.budget, 0)
        : column === 6 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 3).reduce((a, b) => a + b, 0), 0)
        : column === 7 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(3, 6).reduce((a, b) => a + b, 0), 0)
        : column === 8 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 9).reduce((a, b) => a + b, 0), 0)
        : column === 9 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(9, 12).reduce((a, b) => a + b, 0), 0)
        : column === 10 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 6).reduce((a, b) => a + b, 0), 0)
        : column === 11 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 12).reduce((a, b) => a + b, 0), 0)
        : categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
      setFormula(periodicSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + periodicEndRow + ')', total);
    }
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalRealized = categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
    setFormula(periodicSheet, totalRow, 13, 'IFERROR(L' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(periodicSheet, totalRow, 14, 'E' + totalRow + '-L' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(periodicSheet, totalRow, 14);
  } else {
    periodicSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk direkap.', ...Array(10).fill('')]);
  }

  const monthNames = Array.from({ length: 12 }, (_, month) => formatMonth(month));
  const databaseHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    ...monthNames, 'Total 1 tahun (Rp)', 'Serapan 1 tahun (%)', 'Sisa anggaran (Rp)',
  ];
  const databaseSheet = createGroupedDataSheet(
    workbook,
    'Database Bulanan',
    'DATABASE REALISASI KEUANGAN BULANAN (JANUARI–DESEMBER)',
    'Setiap baris menunjukkan satu kategori dalam satu kegiatan. Nilai bulan, total tahunan, serapan, dan sisa terhubung dengan lembar Realisasi Bulanan.',
    databaseHeaders,
    [20, 34, 10, 24, 21, ...Array(12).fill(15), 20, 16, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'REALISASI PER BULAN', start: 6, end: 17 },
      { label: 'REKAPITULASI TAHUNAN', start: 18, end: 20 },
    ],
  );
  if (categoryRows.length > 0) {
    categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
      const rowNumber = periodicStartRow + index;
      const sourceRow = FIRST_DATA_ROW + index;
      databaseSheet.addRow([
        activity.code, activity.name, activity.fiscalYear, category.name,
        null, ...Array(12).fill(null), null, null, null,
      ]);
      setFormula(databaseSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
      for (let month = 0; month < 12; month += 1) {
        const sourceColumn = String.fromCharCode(70 + month);
        setFormula(databaseSheet, rowNumber, 6 + month, "'Realisasi Bulanan'!" + sourceColumn + sourceRow, monthly[month] ?? 0);
      }
      const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
      setFormula(databaseSheet, rowNumber, 18, "'Realisasi Bulanan'!R" + sourceRow, annualRealized);
      setFormula(databaseSheet, rowNumber, 19, "'Realisasi Bulanan'!S" + sourceRow, budget > 0 ? annualRealized / budget : 0);
      setFormula(databaseSheet, rowNumber, 20, "'Realisasi Bulanan'!T" + sourceRow, budget - annualRealized);
    });
    const databaseEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(databaseSheet, periodicStartRow, databaseEndRow, {
      formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
      currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5).concat([20]),
      percentColumns: [19],
      wrapColumns: [2, 4],
    });
    databaseSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: databaseEndRow, column: 20 },
    };
    const totalRow = databaseEndRow + 1;
    databaseSheet.addRow(['', '', '', 'TOTAL REALISASI PER BULAN', ...Array(16).fill(null)]);
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalMonthly = Array.from({ length: 12 }, (_, month) =>
      categoryRows.reduce((sum, row) => sum + (row.monthly[month] ?? 0), 0),
    );
    const totalRealized = totalMonthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(databaseSheet, totalRow, 5, 'SUM(E' + periodicStartRow + ':E' + databaseEndRow + ')', totalBudget);
    totalMonthly.forEach((amount, month) => {
      const column = 6 + month;
      const columnName = String.fromCharCode(64 + column);
      setFormula(databaseSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + databaseEndRow + ')', amount);
    });
    setFormula(databaseSheet, totalRow, 18, 'SUM(R' + periodicStartRow + ':R' + databaseEndRow + ')', totalRealized);
    setFormula(databaseSheet, totalRow, 19, 'IFERROR(R' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(databaseSheet, totalRow, 20, 'E' + totalRow + '-R' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(databaseSheet, totalRow, 20);
  } else {
    databaseSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk ditampilkan.', ...Array(16).fill('')]);
  }

  if (data.logs?.length) {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Riwayat yang tersedia pada workspace saat file diekspor.',
      ['Waktu', 'Pengguna', 'Aksi', 'Ringkasan', 'ID kegiatan'],
      [22, 24, 24, 70, 24],
    );
    data.logs.forEach((log) => logSheet.addRow([log.occurredAt, log.actor, log.action, log.summary, log.activityId ?? '']));
    styleRows(logSheet, FIRST_DATA_ROW, FIRST_DATA_ROW + data.logs.length - 1, { wrapColumns: [4] });
    addFilter(logSheet, 5, FIRST_DATA_ROW + data.logs.length - 1);
  } else {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Belum ada catatan aktivitas pada workspace saat file diekspor.',
      ['Keterangan'],
      [100],
    );
    logSheet.addRow(['Belum ada riwayat aktivitas yang dapat diekspor.']);
  }

  // Keep currency cells visually consistent and make summary input/result colors easy to identify.
  summary.getCell('B5').numFmt = numberFormat;
  summary.getCell('D5').numFmt = numberFormat;
  summary.getCell('F5').numFmt = currencyFormat;
  summary.getCell('H5').numFmt = currencyFormat;
  summary.getCell('J5').numFmt = currencyFormat;
  summary.getRow(5).height = 30;
  summary.getRow(5).eachCell((cell) => {
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.font = { name: 'Aptos', size: 11, bold: true, color: { argb: palette.greenText } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
  });

  for (const sheet of workbook.worksheets) {
    sheet.views = (sheet.views ?? []).map((view) => ({ ...view, showGridLines: false, zoomScale: view.zoomScale ?? 90 }));
    if (!sheet.properties.tabColor) sheet.properties.tabColor = { argb: palette.blueText };
    sheet.headerFooter = {
      oddFooter: '&LRealiTrack | Laporan anggaran dan realisasi&RHalaman &P dari &N',
    };
  }

  const output = await workbook.xlsx.writeBuffer();
  return new Uint8Array(output);
}
 + trendEndRow + '),0)*24,0))',
      result: '■'.repeat(Math.max(0, Math.round((amount / Math.max(1, ...trendValues)) * 24))),
    };
    summary.getCell(rowNumber, 3).font = { name: 'Aptos', size: 10, bold: true, color: { argb: palette.teal } };
    summary.getCell(rowNumber, 1).font = { name: 'Aptos', size: 9, color: { argb: palette.ink } };
  });
  summary.views = [{ state: 'frozen', ySplit: 8, showGridLines: false, zoomScale: 90 }];
  summary.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };

  const activitySheet = createDataSheet(
    workbook,
    'Data Kegiatan',
    'DATA KEGIATAN',
    'Satu baris untuk setiap kegiatan. Kolom hasil dihitung otomatis dari rincian anggaran, transaksi, dan realisasi bulanan.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Program', 'Sumber dana', 'Unit kerja', 'Lokasi', 'Status', 'Jumlah komponen', 'Pagu', 'Realisasi', 'Sisa', 'Serapan', 'Progres fisik'],
    [20, 10, 36, 34, 18, 22, 26, 14, 15, 18, 18, 18, 13, 14],
  );
  data.activities.forEach((activity, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    const metrics = metricsByActivity.get(activity.id) ?? activityMetrics(activity, categories);
    activitySheet.addRow([activity.code, activity.fiscalYear, activity.name, activity.program, activity.fundingSource, activity.unit, activity.location, activity.status, null, null, null, null, null, null]);
    setFormula(activitySheet, rowNumber, 9, `COUNTIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber})`, activity.items.length);
    setFormula(activitySheet, rowNumber, 10, `SUMIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd})`, metrics.budget);
    setFormula(activitySheet, rowNumber, 11, `SUMIF('Realisasi Bulanan'!$A$${monthlyStart}:$A$${monthlyEnd},A${rowNumber},'Realisasi Bulanan'!$R$${monthlyStart}:$R$${monthlyEnd})`, metrics.realized);
    setFormula(activitySheet, rowNumber, 12, `J${rowNumber}-K${rowNumber}`, metrics.remaining);
    setFormula(activitySheet, rowNumber, 13, `IFERROR(K${rowNumber}/J${rowNumber},0)`, metrics.financialRate / 100);
    setFormula(activitySheet, rowNumber, 14, `IFERROR(AVERAGEIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$Q$${itemStart}:$Q$${itemEnd}),0)`, metrics.physicalRate / 100);
  });
  styleRows(activitySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + data.activities.length - 1), {
    formulaColumns: [9, 10, 11, 12, 13, 14],
    currencyColumns: [10, 11, 12],
    percentColumns: [13, 14],
    wrapColumns: [3, 4, 7],
  });
  addFilter(activitySheet, 14, FIRST_DATA_ROW + data.activities.length - 1);

  const detailSheet = createDataSheet(
    workbook,
    'Rincian Anggaran',
    'RINCIAN ANGGARAN PER KOMPONEN',
    'Pagu, volume realisasi, realisasi pembelian, sisa pagu, dan progres fisik memakai rumus Excel.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Unit kerja', 'Kategori', 'ID komponen', 'Kode barang', 'Nama komponen', 'Spesifikasi', 'Volume rencana', 'Satuan', 'Harga satuan', 'Pagu', 'Volume realisasi', 'Realisasi pembelian', 'Sisa pagu', 'Progres fisik', 'Permasalahan', 'Tindak lanjut'],
    [20, 10, 34, 20, 24, 20, 16, 34, 30, 14, 12, 17, 18, 16, 19, 18, 14, 30, 30],
  );
  items.forEach(({ activity, item }) => {
    const rowNumber = detailSheet.rowCount + 1;
    detailSheet.addRow([
      activity.code, activity.fiscalYear, activity.name, activity.unit,
      categories.find((category) => category.id === item.categoryId)?.name ?? item.categoryId,
      item.id, item.itemCode ?? '', item.name, item.specifications ?? '',
      item.plannedVolume, item.unit, item.unitPrice, null, null, null, null, null,
      item.issueDescription ?? '', item.followUp ?? '',
    ]);
    const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
    const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
    const itemRange = `'Transaksi Pembelian'!$D$${FIRST_DATA_ROW}:$D$${purchaseEnd}`;
    const quantityRange = `'Transaksi Pembelian'!$H$${FIRST_DATA_ROW}:$H$${purchaseEnd}`;
    const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
    const dateCriteria = `${dateRange},">="&DATE($B${rowNumber},1,1),${dateRange},"<"&DATE($B${rowNumber}+1,1,1)`;
    const countFormula = `COUNTIFS(${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`;
    const manualVolume = itemActualVolume(activity, item);
    setFormula(detailSheet, rowNumber, 13, `J${rowNumber}*L${rowNumber}`, itemBudget(item));
    setFormula(detailSheet, rowNumber, 14, `IF(${countFormula}>0,SUMIFS(${quantityRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria}),${manualVolume})`, manualVolume);
    setFormula(detailSheet, rowNumber, 15, `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`, itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 16, `M${rowNumber}-O${rowNumber}`, itemBudget(item) - itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 17, `IFERROR(N${rowNumber}/J${rowNumber},0)`, item.plannedVolume > 0 ? manualVolume / item.plannedVolume : 0);
  });
  styleRows(detailSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + items.length - 1), {
    inputColumns: [8, 9, 10, 11, 12, 18, 19],
    formulaColumns: [13, 14, 15, 16, 17],
    currencyColumns: [12, 13, 15, 16],
    numberColumns: [10, 14],
    percentColumns: [17],
    wrapColumns: [3, 8, 9, 18, 19],
  });
  addFilter(detailSheet, 19, FIRST_DATA_ROW + items.length - 1);

  categories.forEach((category) => {
    const sheetName = uniqueWorksheetName(workbook, 'Rincian ' + (category.short || category.name));
    const categorySheet = createDataSheet(
      workbook,
      sheetName,
      'RINCIAN BELANJA — ' + category.name.toUpperCase(),
      'Rincian transaksi pembelian untuk kategori ini dari seluruh kegiatan pada workspace.',
      ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Tanggal', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total pembelian', 'Penyedia', 'Nomor bukti', 'Komponen anggaran'],
      [20, 34, 10, 15, 32, 30, 12, 12, 18, 20, 26, 20, 34],
    );
    const categoryPurchases = purchases.filter(({ purchase }) => purchase.categoryId === category.id);
    const firstCategoryRow = FIRST_DATA_ROW;
    const categoryRowCapacity = categoryPurchases.length + TRANSACTION_BUFFER_ROWS;
    const categoryEndRow = firstCategoryRow + categoryRowCapacity - 1;
    const escapedCategoryName = category.name.replace(/"/g, '""');
    const categoryRange = `'Transaksi Pembelian'!$C${FIRST_DATA_ROW}:$C${purchaseEnd}`;
    const aggregateIndex = (rowNumber: number) =>
      `AGGREGATE(15,6,(ROW(${categoryRange})-ROW('Transaksi Pembelian'!$C${FIRST_DATA_ROW})+1)/(${categoryRange}="${escapedCategoryName}"),ROWS($A${FIRST_DATA_ROW}:A${rowNumber}))`;
    const masterValue = (column: string, rowNumber: number) =>
      `IFERROR(INDEX('Transaksi Pembelian'!${column}${FIRST_DATA_ROW}:${column}${purchaseEnd},${aggregateIndex(rowNumber)}),"")`;
    for (let index = 0; index < categoryRowCapacity; index += 1) {
      const rowNumber = categorySheet.rowCount + 1;
      const entry = categoryPurchases[index];
      const linkedItem = entry?.activity.items.find((item) => item.id === entry.purchase.budgetItemId);
      const results: Array<string | number | Date> = entry
        ? [
            entry.activity.code, entry.activity.name, entry.activity.fiscalYear,
            excelDate(entry.purchase.purchaseDate), entry.purchase.name, entry.purchase.specification,
            entry.purchase.quantity, linkedItem?.unit ?? entry.purchase.specification,
            entry.purchase.unitPrice, purchaseAmount(entry.purchase), entry.purchase.supplier,
            entry.purchase.reference, linkedItem?.name ?? '',
          ]
        : Array(13).fill('') as string[];
      categorySheet.addRow(Array(13).fill(null));
      const formulas = [
        masterValue('A', rowNumber),
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$C${FIRST_DATA_ROW}:$C${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$B${FIRST_DATA_ROW}:$B${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        masterValue('B', rowNumber), masterValue('F', rowNumber), masterValue('G', rowNumber),
        masterValue('H', rowNumber), masterValue('I', rowNumber), masterValue('J', rowNumber),
        masterValue('K', rowNumber), masterValue('L', rowNumber), masterValue('M', rowNumber),
        masterValue('E', rowNumber),
      ];
      formulas.forEach((formula, columnIndex) => {
        setFormula(categorySheet, rowNumber, columnIndex + 1, formula, results[columnIndex] ?? '');
      });
    }
    styleRows(categorySheet, firstCategoryRow, categoryEndRow, {
      formulaColumns: Array.from({ length: 13 }, (_, index) => index + 1),
      currencyColumns: [9, 10],
      numberColumns: [7],
      dateColumns: [4],
      wrapColumns: [2, 5, 6, 11, 12, 13],
    });
    addFilter(categorySheet, 13, categoryEndRow);
    const totalRow = categoryEndRow + 1;
    categorySheet.addRow(['', '', '', '', 'TOTAL KATEGORI', '', null, '', '', null, '', '', '']);
    const quantityTotal = categoryPurchases.reduce((sum, entry) => sum + entry.purchase.quantity, 0);
    const purchaseTotal = categoryPurchases.reduce((sum, entry) => sum + purchaseAmount(entry.purchase), 0);
    setFormula(categorySheet, totalRow, 7, `SUM(G${firstCategoryRow}:G${categoryEndRow})`, quantityTotal);
    setFormula(categorySheet, totalRow, 10, `SUM(J${firstCategoryRow}:J${categoryEndRow})`, purchaseTotal);
    styleGroupedTotalRow(categorySheet, totalRow, 13);
  });

  const transactionSheet = createDataSheet(
    workbook,
    'Transaksi Pembelian',
    'TRANSAKSI PEMBELIAN',
    `Input transaksi aktual. Baris kuning disiapkan untuk penambahan transaksi; total dihitung otomatis. ${TRANSACTION_BUFFER_ROWS} baris input tambahan tersedia.`,
    ['Kode kegiatan', 'Tanggal', 'Kategori', 'ID komponen', 'Nama komponen', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total', 'Penyedia', 'Nomor bukti', 'Catatan'],
    [20, 14, 22, 20, 30, 30, 30, 12, 12, 18, 18, 26, 20, 30],
  );
  for (let index = 0; index < purchaseRowCount; index += 1) {
    const entry = purchases[index];
    const rowNumber = FIRST_DATA_ROW + index;
    if (entry) {
      const { activity, purchase } = entry;
      const linkedItem = activity.items.find((item) => item.id === purchase.budgetItemId);
      transactionSheet.addRow([
        activity.code, excelDate(purchase.purchaseDate),
        categories.find((category) => category.id === purchase.categoryId)?.name ?? purchase.categoryId,
        purchase.budgetItemId, linkedItem?.name ?? '', purchase.name,
        purchase.specification, purchase.quantity, linkedItem?.unit ?? '', purchase.unitPrice,
        null, purchase.supplier, purchase.reference, purchase.notes,
      ]);
    } else {
      transactionSheet.addRow(Array(14).fill(null));
    }
    if (!entry || entry.purchase.budgetItemId) {
      const itemRange = `'Rincian Anggaran'!$F${itemStart}:$F${itemEnd}`;
      const lookup = (sourceColumn: string) => `IFERROR(INDEX('Rincian Anggaran'!${sourceColumn}${itemStart}:${sourceColumn}${itemEnd},MATCH($D${rowNumber},${itemRange},0)),"")`;
      setFormula(transactionSheet, rowNumber, 3, `IF($D${rowNumber}="","",${lookup('E')})`, entry ? categories.find((category) => category.id === entry.purchase.categoryId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 5, `IF($D${rowNumber}="","",${lookup('H')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 9, `IF($D${rowNumber}="","",${lookup('K')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.unit ?? '' : '');
    }
    setFormula(transactionSheet, rowNumber, 11, `IF(OR(H${rowNumber}="",H${rowNumber}<=0,J${rowNumber}=""),"",H${rowNumber}*J${rowNumber})`, entry ? purchaseAmount(entry.purchase) : '');
  }
  styleRows(transactionSheet, FIRST_DATA_ROW, purchaseEnd, {
    inputColumns: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 12, 13, 14],
    formulaColumns: [11],
    currencyColumns: [10, 11],
    numberColumns: [8],
    dateColumns: [2],
    wrapColumns: [5, 6, 7, 14],
  });
  for (let row = FIRST_DATA_ROW; row <= purchaseEnd; row += 1) {
    transactionSheet.getCell(row, 2).dataValidation = { type: 'date', operator: 'greaterThan', formulae: ['DATE(2000,1,1)'], allowBlank: true };
    transactionSheet.getCell(row, 8).dataValidation = { type: 'decimal', operator: 'greaterThan', formulae: [0], allowBlank: true };
    transactionSheet.getCell(row, 10).dataValidation = { type: 'decimal', operator: 'greaterThanOrEqual', formulae: [0], allowBlank: true };
  }
  addFilter(transactionSheet, 14, purchaseEnd);

  const inputSheet = createDataSheet(
    workbook,
    'Input Bulanan',
    'INPUT REALISASI BULANAN',
    'Nilai manual dari workspace. Jika transaksi pembelian tersedia pada kategori dan bulan yang sama, nilai transaksi akan dipakai oleh Realisasi Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember', 'Catatan'],
    [20, 34, 10, 24, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 28],
  );
  categoryRows.forEach(({ activity, category }) => {
    const fallback = activity.manualMonthlyRealization?.[category.id] ?? activity.monthlyRealization[category.id] ?? Array(12).fill(0);
    inputSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      ...Array.from({ length: 12 }, (_, month) => Number(fallback[month] ?? 0)), '',
    ]);
  });
  styleRows(inputSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    inputColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    wrapColumns: [2, 4],
  });
  addFilter(inputSheet, 17, FIRST_DATA_ROW + categoryRows.length - 1);

  const monthlySheet = createDataSheet(
    workbook,
    'Realisasi Bulanan',
    'REALISASI KEUANGAN BULANAN',
    'Rumus mengutamakan transaksi aktual pada bulan dan kategori terkait; jika tidak ada transaksi, rumus mengambil Input Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Pagu', ...Array.from({ length: 12 }, (_, month) => formatMonth(month)), 'Total setahun', 'Serapan', 'Sisa'],
    [20, 34, 10, 24, 18, ...Array(12).fill(16), 18, 13, 18],
  );
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    monthlySheet.addRow([activity.code, activity.name, activity.fiscalYear, category.name, null, ...Array(12).fill(null), null, null, null]);
    const detailCode = `'Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd}`;
    const detailCategory = `'Rincian Anggaran'!$E$${itemStart}:$E$${itemEnd}`;
    const detailBudget = `'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd}`;
    setFormula(monthlySheet, rowNumber, 5, `SUMIFS(${detailBudget},${detailCode},$A${rowNumber},${detailCategory},$D${rowNumber})`, budget);
    for (let month = 0; month < 12; month += 1) {
      const monthColumn = 6 + month;
      const inputColumn = 5 + month;
      const excelColumn = String.fromCharCode(64 + inputColumn);
      const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
      const categoryRange = `'Transaksi Pembelian'!$C$${FIRST_DATA_ROW}:$C$${purchaseEnd}`;
      const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
      const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
      const startDate = `DATE($C${rowNumber},${month + 1},1)`;
      const endDate = `EDATE(${startDate},1)`;
      const quantityRange = `'Transaksi Pembelian'!$H${FIRST_DATA_ROW}:$H${purchaseEnd}`;
      const count = `COUNTIFS(${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      const total = `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      setFormula(monthlySheet, rowNumber, monthColumn, `IF(${count}>0,${total},'Input Bulanan'!${excelColumn}${rowNumber})`, monthly[month] ?? 0);
    }
    setFormula(monthlySheet, rowNumber, 18, `SUM(F${rowNumber}:Q${rowNumber})`, monthly.reduce((sum, amount) => sum + amount, 0));
    const rate = budget > 0 ? monthly.reduce((sum, amount) => sum + amount, 0) / budget : 0;
    setFormula(monthlySheet, rowNumber, 19, `IFERROR(R${rowNumber}/E${rowNumber},0)`, rate);
    setFormula(monthlySheet, rowNumber, 20, `E${rowNumber}-R${rowNumber}`, budget - monthly.reduce((sum, amount) => sum + amount, 0));
  });
  styleRows(monthlySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5),
    percentColumns: [19],
    wrapColumns: [2, 4],
  });
  addFilter(monthlySheet, 20, FIRST_DATA_ROW + categoryRows.length - 1);

  const periodicHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    'Triwulan I (Jan–Mar)', 'Triwulan II (Apr–Jun)', 'Triwulan III (Jul–Sep)', 'Triwulan IV (Okt–Des)',
    'Semester I (Jan–Jun)', 'Semester II (Jul–Des)',
    'Total 1 tahun (Jan–Des)', 'Serapan 1 tahun (%)', 'Sisa anggaran 1 tahun (Rp)',
  ];
  const periodicSheet = createGroupedDataSheet(
    workbook,
    'Rekapitulasi 3-6-12 Bulan',
    'REKAPITULASI REALISASI KEUANGAN BERKALA',
    'Rekap Triwulan (3 bulan), Semester (6 bulan), dan Tahunan (12 bulan). Semua angka ditarik dari Database Bulanan/Realisasi Bulanan.',
    periodicHeaders,
    [20, 34, 10, 24, 20, 19, 19, 19, 19, 19, 19, 20, 15, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'PERHITUNGAN SETIAP 3 BULAN (TRIWULAN)', start: 6, end: 9 },
      { label: 'PERHITUNGAN SETIAP 6 BULAN (SEMESTER)', start: 10, end: 11 },
      { label: 'PERHITUNGAN 1 TAHUN (TAHUNAN)', start: 12, end: 14 },
    ],
  );
  const periodicStartRow = 6;
  const monthlyColumnNames = Array.from({ length: 12 }, (_, month) => String.fromCharCode(70 + month));
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = periodicStartRow + index;
    const sourceRow = FIRST_DATA_ROW + index;
    periodicSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      null, null, null, null, null, null, null, null, null, null,
    ]);
    setFormula(periodicSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
    const quarterRanges = [
      [0, 2], [3, 5], [6, 8], [9, 11],
    ] as const;
    const quarterTotals = quarterRanges.map(([start, end]) =>
      monthly.slice(start, end + 1).reduce((sum, amount) => sum + amount, 0),
    );
    quarterRanges.forEach(([start, end], quarter) => {
      const firstColumn = monthlyColumnNames[start]!;
      const lastColumn = monthlyColumnNames[end]!;
      setFormula(
        periodicSheet,
        rowNumber,
        6 + quarter,
        "SUM('Realisasi Bulanan'!" + firstColumn + sourceRow + ':' + lastColumn + sourceRow + ')',
        quarterTotals[quarter]!,
      );
    });
    const semesterOne = monthly.slice(0, 6).reduce((sum, amount) => sum + amount, 0);
    const semesterTwo = monthly.slice(6, 12).reduce((sum, amount) => sum + amount, 0);
    const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(periodicSheet, rowNumber, 10, 'SUM(F' + rowNumber + ':G' + rowNumber + ')', semesterOne);
    setFormula(periodicSheet, rowNumber, 11, 'SUM(H' + rowNumber + ':I' + rowNumber + ')', semesterTwo);
    setFormula(periodicSheet, rowNumber, 12, 'SUM(F' + rowNumber + ':I' + rowNumber + ')', annualRealized);
    setFormula(periodicSheet, rowNumber, 13, 'IFERROR(L' + rowNumber + '/E' + rowNumber + ',0)', budget > 0 ? annualRealized / budget : 0);
    setFormula(periodicSheet, rowNumber, 14, 'E' + rowNumber + '-L' + rowNumber, budget - annualRealized);
  });
  if (categoryRows.length > 0) {
    const periodicEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(periodicSheet, periodicStartRow, periodicEndRow, {
      formulaColumns: Array.from({ length: 10 }, (_, index) => index + 5),
      currencyColumns: [5, 6, 7, 8, 9, 10, 11, 12, 14],
      percentColumns: [13],
      wrapColumns: [2, 4],
    });
    periodicSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: periodicEndRow, column: 14 },
    };
    const totalRow = periodicEndRow + 1;
    periodicSheet.addRow(['', '', '', 'TOTAL KESELURUHAN', ...Array(10).fill(null)]);
    for (let column = 5; column <= 12; column += 1) {
      const columnName = String.fromCharCode(64 + column);
      const total = column === 5
        ? categoryRows.reduce((sum, row) => sum + row.budget, 0)
        : column === 6 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 3).reduce((a, b) => a + b, 0), 0)
        : column === 7 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(3, 6).reduce((a, b) => a + b, 0), 0)
        : column === 8 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 9).reduce((a, b) => a + b, 0), 0)
        : column === 9 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(9, 12).reduce((a, b) => a + b, 0), 0)
        : column === 10 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 6).reduce((a, b) => a + b, 0), 0)
        : column === 11 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 12).reduce((a, b) => a + b, 0), 0)
        : categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
      setFormula(periodicSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + periodicEndRow + ')', total);
    }
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalRealized = categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
    setFormula(periodicSheet, totalRow, 13, 'IFERROR(L' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(periodicSheet, totalRow, 14, 'E' + totalRow + '-L' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(periodicSheet, totalRow, 14);
  } else {
    periodicSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk direkap.', ...Array(10).fill('')]);
  }

  const monthNames = Array.from({ length: 12 }, (_, month) => formatMonth(month));
  const databaseHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    ...monthNames, 'Total 1 tahun (Rp)', 'Serapan 1 tahun (%)', 'Sisa anggaran (Rp)',
  ];
  const databaseSheet = createGroupedDataSheet(
    workbook,
    'Database Bulanan',
    'DATABASE REALISASI KEUANGAN BULANAN (JANUARI–DESEMBER)',
    'Setiap baris menunjukkan satu kategori dalam satu kegiatan. Nilai bulan, total tahunan, serapan, dan sisa terhubung dengan lembar Realisasi Bulanan.',
    databaseHeaders,
    [20, 34, 10, 24, 21, ...Array(12).fill(15), 20, 16, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'REALISASI PER BULAN', start: 6, end: 17 },
      { label: 'REKAPITULASI TAHUNAN', start: 18, end: 20 },
    ],
  );
  if (categoryRows.length > 0) {
    categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
      const rowNumber = periodicStartRow + index;
      const sourceRow = FIRST_DATA_ROW + index;
      databaseSheet.addRow([
        activity.code, activity.name, activity.fiscalYear, category.name,
        null, ...Array(12).fill(null), null, null, null,
      ]);
      setFormula(databaseSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
      for (let month = 0; month < 12; month += 1) {
        const sourceColumn = String.fromCharCode(70 + month);
        setFormula(databaseSheet, rowNumber, 6 + month, "'Realisasi Bulanan'!" + sourceColumn + sourceRow, monthly[month] ?? 0);
      }
      const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
      setFormula(databaseSheet, rowNumber, 18, "'Realisasi Bulanan'!R" + sourceRow, annualRealized);
      setFormula(databaseSheet, rowNumber, 19, "'Realisasi Bulanan'!S" + sourceRow, budget > 0 ? annualRealized / budget : 0);
      setFormula(databaseSheet, rowNumber, 20, "'Realisasi Bulanan'!T" + sourceRow, budget - annualRealized);
    });
    const databaseEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(databaseSheet, periodicStartRow, databaseEndRow, {
      formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
      currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5).concat([20]),
      percentColumns: [19],
      wrapColumns: [2, 4],
    });
    databaseSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: databaseEndRow, column: 20 },
    };
    const totalRow = databaseEndRow + 1;
    databaseSheet.addRow(['', '', '', 'TOTAL REALISASI PER BULAN', ...Array(16).fill(null)]);
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalMonthly = Array.from({ length: 12 }, (_, month) =>
      categoryRows.reduce((sum, row) => sum + (row.monthly[month] ?? 0), 0),
    );
    const totalRealized = totalMonthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(databaseSheet, totalRow, 5, 'SUM(E' + periodicStartRow + ':E' + databaseEndRow + ')', totalBudget);
    totalMonthly.forEach((amount, month) => {
      const column = 6 + month;
      const columnName = String.fromCharCode(64 + column);
      setFormula(databaseSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + databaseEndRow + ')', amount);
    });
    setFormula(databaseSheet, totalRow, 18, 'SUM(R' + periodicStartRow + ':R' + databaseEndRow + ')', totalRealized);
    setFormula(databaseSheet, totalRow, 19, 'IFERROR(R' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(databaseSheet, totalRow, 20, 'E' + totalRow + '-R' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(databaseSheet, totalRow, 20);
  } else {
    databaseSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk ditampilkan.', ...Array(16).fill('')]);
  }

  if (data.logs?.length) {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Riwayat yang tersedia pada workspace saat file diekspor.',
      ['Waktu', 'Pengguna', 'Aksi', 'Ringkasan', 'ID kegiatan'],
      [22, 24, 24, 70, 24],
    );
    data.logs.forEach((log) => logSheet.addRow([log.occurredAt, log.actor, log.action, log.summary, log.activityId ?? '']));
    styleRows(logSheet, FIRST_DATA_ROW, FIRST_DATA_ROW + data.logs.length - 1, { wrapColumns: [4] });
    addFilter(logSheet, 5, FIRST_DATA_ROW + data.logs.length - 1);
  } else {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Belum ada catatan aktivitas pada workspace saat file diekspor.',
      ['Keterangan'],
      [100],
    );
    logSheet.addRow(['Belum ada riwayat aktivitas yang dapat diekspor.']);
  }

  // Keep currency cells visually consistent and make summary input/result colors easy to identify.
  summary.getCell('B5').numFmt = numberFormat;
  summary.getCell('D5').numFmt = numberFormat;
  summary.getCell('F5').numFmt = currencyFormat;
  summary.getCell('H5').numFmt = currencyFormat;
  summary.getCell('J5').numFmt = currencyFormat;
  summary.getRow(5).height = 30;
  summary.getRow(5).eachCell((cell) => {
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.font = { name: 'Aptos', size: 11, bold: true, color: { argb: palette.greenText } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
  });

  for (const sheet of workbook.worksheets) {
    sheet.views = (sheet.views ?? []).map((view) => ({ ...view, showGridLines: false, zoomScale: view.zoomScale ?? 90 }));
    if (!sheet.properties.tabColor) sheet.properties.tabColor = { argb: palette.blueText };
    sheet.headerFooter = {
      oddFooter: '&LRealiTrack | Laporan anggaran dan realisasi&RHalaman &P dari &N',
    };
  }

  const output = await workbook.xlsx.writeBuffer();
  return new Uint8Array(output);
}
 + activityEndForLookup + ',0)),""))';
    const activityYearFormula = 'IF($A' + rowNumber + '="","",IFERROR(INDEX(\'Data Kegiatan\'!$B
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Riwayat yang tersedia pada workspace saat file diekspor.',
      ['Waktu', 'Pengguna', 'Aksi', 'Ringkasan', 'ID kegiatan'],
      [22, 24, 24, 70, 24],
    );
    data.logs.forEach((log) => logSheet.addRow([log.occurredAt, log.actor, log.action, log.summary, log.activityId ?? '']));
    styleRows(logSheet, FIRST_DATA_ROW, FIRST_DATA_ROW + data.logs.length - 1, { wrapColumns: [4] });
    addFilter(logSheet, 5, FIRST_DATA_ROW + data.logs.length - 1);
  } else {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Belum ada catatan aktivitas pada workspace saat file diekspor.',
      ['Keterangan'],
      [100],
    );
    logSheet.addRow(['Belum ada riwayat aktivitas yang dapat diekspor.']);
  }

  // Keep currency cells visually consistent and make summary input/result colors easy to identify.
  summary.getCell('B5').numFmt = numberFormat;
  summary.getCell('D5').numFmt = numberFormat;
  summary.getCell('F5').numFmt = currencyFormat;
  summary.getCell('H5').numFmt = currencyFormat;
  summary.getCell('J5').numFmt = currencyFormat;
  summary.getRow(5).height = 30;
  summary.getRow(5).eachCell((cell) => {
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.font = { name: 'Aptos', size: 11, bold: true, color: { argb: palette.greenText } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
  });

  for (const sheet of workbook.worksheets) {
    sheet.views = (sheet.views ?? []).map((view) => ({ ...view, showGridLines: false, zoomScale: view.zoomScale ?? 90 }));
    if (!sheet.properties.tabColor) sheet.properties.tabColor = { argb: palette.blueText };
    sheet.headerFooter = {
      oddFooter: '&LRealiTrack | Laporan anggaran dan realisasi&RHalaman &P dari &N',
    };
  }

  const output = await workbook.xlsx.writeBuffer();
  return new Uint8Array(output);
}
 + trendStartRow + ':$B
  summary.views = [{ state: 'frozen', ySplit: 8, showGridLines: false, zoomScale: 90 }];
  summary.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };

  const activitySheet = createDataSheet(
    workbook,
    'Data Kegiatan',
    'DATA KEGIATAN',
    'Satu baris untuk setiap kegiatan. Kolom hasil dihitung otomatis dari rincian anggaran, transaksi, dan realisasi bulanan.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Program', 'Sumber dana', 'Unit kerja', 'Lokasi', 'Status', 'Jumlah komponen', 'Pagu', 'Realisasi', 'Sisa', 'Serapan', 'Progres fisik'],
    [20, 10, 36, 34, 18, 22, 26, 14, 15, 18, 18, 18, 13, 14],
  );
  data.activities.forEach((activity, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    const metrics = metricsByActivity.get(activity.id) ?? activityMetrics(activity, categories);
    activitySheet.addRow([activity.code, activity.fiscalYear, activity.name, activity.program, activity.fundingSource, activity.unit, activity.location, activity.status, null, null, null, null, null, null]);
    setFormula(activitySheet, rowNumber, 9, `COUNTIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber})`, activity.items.length);
    setFormula(activitySheet, rowNumber, 10, `SUMIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd})`, metrics.budget);
    setFormula(activitySheet, rowNumber, 11, `SUMIF('Realisasi Bulanan'!$A$${monthlyStart}:$A$${monthlyEnd},A${rowNumber},'Realisasi Bulanan'!$R$${monthlyStart}:$R$${monthlyEnd})`, metrics.realized);
    setFormula(activitySheet, rowNumber, 12, `J${rowNumber}-K${rowNumber}`, metrics.remaining);
    setFormula(activitySheet, rowNumber, 13, `IFERROR(K${rowNumber}/J${rowNumber},0)`, metrics.financialRate / 100);
    setFormula(activitySheet, rowNumber, 14, `IFERROR(AVERAGEIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$Q$${itemStart}:$Q$${itemEnd}),0)`, metrics.physicalRate / 100);
  });
  styleRows(activitySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + data.activities.length - 1), {
    formulaColumns: [9, 10, 11, 12, 13, 14],
    currencyColumns: [10, 11, 12],
    percentColumns: [13, 14],
    wrapColumns: [3, 4, 7],
  });
  addFilter(activitySheet, 14, FIRST_DATA_ROW + data.activities.length - 1);

  const detailSheet = createDataSheet(
    workbook,
    'Rincian Anggaran',
    'RINCIAN ANGGARAN PER KOMPONEN',
    'Pagu, volume realisasi, realisasi pembelian, sisa pagu, dan progres fisik memakai rumus Excel.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Unit kerja', 'Kategori', 'ID komponen', 'Kode barang', 'Nama komponen', 'Spesifikasi', 'Volume rencana', 'Satuan', 'Harga satuan', 'Pagu', 'Volume realisasi', 'Realisasi pembelian', 'Sisa pagu', 'Progres fisik', 'Permasalahan', 'Tindak lanjut'],
    [20, 10, 34, 20, 24, 20, 16, 34, 30, 14, 12, 17, 18, 16, 19, 18, 14, 30, 30],
  );
  items.forEach(({ activity, item }) => {
    const rowNumber = detailSheet.rowCount + 1;
    detailSheet.addRow([
      activity.code, activity.fiscalYear, activity.name, activity.unit,
      categories.find((category) => category.id === item.categoryId)?.name ?? item.categoryId,
      item.id, item.itemCode ?? '', item.name, item.specifications ?? '',
      item.plannedVolume, item.unit, item.unitPrice, null, null, null, null, null,
      item.issueDescription ?? '', item.followUp ?? '',
    ]);
    const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
    const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
    const itemRange = `'Transaksi Pembelian'!$D$${FIRST_DATA_ROW}:$D$${purchaseEnd}`;
    const quantityRange = `'Transaksi Pembelian'!$H$${FIRST_DATA_ROW}:$H$${purchaseEnd}`;
    const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
    const dateCriteria = `${dateRange},">="&DATE($B${rowNumber},1,1),${dateRange},"<"&DATE($B${rowNumber}+1,1,1)`;
    const countFormula = `COUNTIFS(${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`;
    const manualVolume = itemActualVolume(activity, item);
    setFormula(detailSheet, rowNumber, 13, `J${rowNumber}*L${rowNumber}`, itemBudget(item));
    setFormula(detailSheet, rowNumber, 14, `IF(${countFormula}>0,SUMIFS(${quantityRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria}),${manualVolume})`, manualVolume);
    setFormula(detailSheet, rowNumber, 15, `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`, itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 16, `M${rowNumber}-O${rowNumber}`, itemBudget(item) - itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 17, `IFERROR(N${rowNumber}/J${rowNumber},0)`, item.plannedVolume > 0 ? manualVolume / item.plannedVolume : 0);
  });
  styleRows(detailSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + items.length - 1), {
    inputColumns: [8, 9, 10, 11, 12, 18, 19],
    formulaColumns: [13, 14, 15, 16, 17],
    currencyColumns: [12, 13, 15, 16],
    numberColumns: [10, 14],
    percentColumns: [17],
    wrapColumns: [3, 8, 9, 18, 19],
  });
  addFilter(detailSheet, 19, FIRST_DATA_ROW + items.length - 1);

  categories.forEach((category) => {
    const sheetName = uniqueWorksheetName(workbook, 'Rincian ' + (category.short || category.name));
    const categorySheet = createDataSheet(
      workbook,
      sheetName,
      'RINCIAN BELANJA — ' + category.name.toUpperCase(),
      'Rincian transaksi pembelian untuk kategori ini dari seluruh kegiatan pada workspace.',
      ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Tanggal', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total pembelian', 'Penyedia', 'Nomor bukti', 'Komponen anggaran'],
      [20, 34, 10, 15, 32, 30, 12, 12, 18, 20, 26, 20, 34],
    );
    const categoryPurchases = purchases.filter(({ purchase }) => purchase.categoryId === category.id);
    const firstCategoryRow = FIRST_DATA_ROW;
    const categoryRowCapacity = categoryPurchases.length + TRANSACTION_BUFFER_ROWS;
    const categoryEndRow = firstCategoryRow + categoryRowCapacity - 1;
    const escapedCategoryName = category.name.replace(/"/g, '""');
    const categoryRange = `'Transaksi Pembelian'!$C${FIRST_DATA_ROW}:$C${purchaseEnd}`;
    const aggregateIndex = (rowNumber: number) =>
      `AGGREGATE(15,6,(ROW(${categoryRange})-ROW('Transaksi Pembelian'!$C${FIRST_DATA_ROW})+1)/(${categoryRange}="${escapedCategoryName}"),ROWS($A${FIRST_DATA_ROW}:A${rowNumber}))`;
    const masterValue = (column: string, rowNumber: number) =>
      `IFERROR(INDEX('Transaksi Pembelian'!${column}${FIRST_DATA_ROW}:${column}${purchaseEnd},${aggregateIndex(rowNumber)}),"")`;
    for (let index = 0; index < categoryRowCapacity; index += 1) {
      const rowNumber = categorySheet.rowCount + 1;
      const entry = categoryPurchases[index];
      const linkedItem = entry?.activity.items.find((item) => item.id === entry.purchase.budgetItemId);
      const results: Array<string | number | Date> = entry
        ? [
            entry.activity.code, entry.activity.name, entry.activity.fiscalYear,
            excelDate(entry.purchase.purchaseDate), entry.purchase.name, entry.purchase.specification,
            entry.purchase.quantity, linkedItem?.unit ?? entry.purchase.specification,
            entry.purchase.unitPrice, purchaseAmount(entry.purchase), entry.purchase.supplier,
            entry.purchase.reference, linkedItem?.name ?? '',
          ]
        : Array(13).fill('') as string[];
      categorySheet.addRow(Array(13).fill(null));
      const formulas = [
        masterValue('A', rowNumber),
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$C${FIRST_DATA_ROW}:$C${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$B${FIRST_DATA_ROW}:$B${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        masterValue('B', rowNumber), masterValue('F', rowNumber), masterValue('G', rowNumber),
        masterValue('H', rowNumber), masterValue('I', rowNumber), masterValue('J', rowNumber),
        masterValue('K', rowNumber), masterValue('L', rowNumber), masterValue('M', rowNumber),
        masterValue('E', rowNumber),
      ];
      formulas.forEach((formula, columnIndex) => {
        setFormula(categorySheet, rowNumber, columnIndex + 1, formula, results[columnIndex] ?? '');
      });
    }
    styleRows(categorySheet, firstCategoryRow, categoryEndRow, {
      formulaColumns: Array.from({ length: 13 }, (_, index) => index + 1),
      currencyColumns: [9, 10],
      numberColumns: [7],
      dateColumns: [4],
      wrapColumns: [2, 5, 6, 11, 12, 13],
    });
    addFilter(categorySheet, 13, categoryEndRow);
    const totalRow = categoryEndRow + 1;
    categorySheet.addRow(['', '', '', '', 'TOTAL KATEGORI', '', null, '', '', null, '', '', '']);
    const quantityTotal = categoryPurchases.reduce((sum, entry) => sum + entry.purchase.quantity, 0);
    const purchaseTotal = categoryPurchases.reduce((sum, entry) => sum + purchaseAmount(entry.purchase), 0);
    setFormula(categorySheet, totalRow, 7, `SUM(G${firstCategoryRow}:G${categoryEndRow})`, quantityTotal);
    setFormula(categorySheet, totalRow, 10, `SUM(J${firstCategoryRow}:J${categoryEndRow})`, purchaseTotal);
    styleGroupedTotalRow(categorySheet, totalRow, 13);
  });

  const transactionSheet = createDataSheet(
    workbook,
    'Transaksi Pembelian',
    'TRANSAKSI PEMBELIAN',
    `Input transaksi aktual. Baris kuning disiapkan untuk penambahan transaksi; total dihitung otomatis. ${TRANSACTION_BUFFER_ROWS} baris input tambahan tersedia.`,
    ['Kode kegiatan', 'Tanggal', 'Kategori', 'ID komponen', 'Nama komponen', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total', 'Penyedia', 'Nomor bukti', 'Catatan'],
    [20, 14, 22, 20, 30, 30, 30, 12, 12, 18, 18, 26, 20, 30],
  );
  for (let index = 0; index < purchaseRowCount; index += 1) {
    const entry = purchases[index];
    const rowNumber = FIRST_DATA_ROW + index;
    if (entry) {
      const { activity, purchase } = entry;
      const linkedItem = activity.items.find((item) => item.id === purchase.budgetItemId);
      transactionSheet.addRow([
        activity.code, excelDate(purchase.purchaseDate),
        categories.find((category) => category.id === purchase.categoryId)?.name ?? purchase.categoryId,
        purchase.budgetItemId, linkedItem?.name ?? '', purchase.name,
        purchase.specification, purchase.quantity, linkedItem?.unit ?? '', purchase.unitPrice,
        null, purchase.supplier, purchase.reference, purchase.notes,
      ]);
    } else {
      transactionSheet.addRow(Array(14).fill(null));
    }
    if (!entry || entry.purchase.budgetItemId) {
      const itemRange = `'Rincian Anggaran'!$F${itemStart}:$F${itemEnd}`;
      const lookup = (sourceColumn: string) => `IFERROR(INDEX('Rincian Anggaran'!${sourceColumn}${itemStart}:${sourceColumn}${itemEnd},MATCH($D${rowNumber},${itemRange},0)),"")`;
      setFormula(transactionSheet, rowNumber, 3, `IF($D${rowNumber}="","",${lookup('E')})`, entry ? categories.find((category) => category.id === entry.purchase.categoryId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 5, `IF($D${rowNumber}="","",${lookup('H')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 9, `IF($D${rowNumber}="","",${lookup('K')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.unit ?? '' : '');
    }
    setFormula(transactionSheet, rowNumber, 11, `IF(OR(H${rowNumber}="",H${rowNumber}<=0,J${rowNumber}=""),"",H${rowNumber}*J${rowNumber})`, entry ? purchaseAmount(entry.purchase) : '');
  }
  styleRows(transactionSheet, FIRST_DATA_ROW, purchaseEnd, {
    inputColumns: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 12, 13, 14],
    formulaColumns: [11],
    currencyColumns: [10, 11],
    numberColumns: [8],
    dateColumns: [2],
    wrapColumns: [5, 6, 7, 14],
  });
  for (let row = FIRST_DATA_ROW; row <= purchaseEnd; row += 1) {
    transactionSheet.getCell(row, 2).dataValidation = { type: 'date', operator: 'greaterThan', formulae: ['DATE(2000,1,1)'], allowBlank: true };
    transactionSheet.getCell(row, 8).dataValidation = { type: 'decimal', operator: 'greaterThan', formulae: [0], allowBlank: true };
    transactionSheet.getCell(row, 10).dataValidation = { type: 'decimal', operator: 'greaterThanOrEqual', formulae: [0], allowBlank: true };
  }
  addFilter(transactionSheet, 14, purchaseEnd);

  const inputSheet = createDataSheet(
    workbook,
    'Input Bulanan',
    'INPUT REALISASI BULANAN',
    'Nilai manual dari workspace. Jika transaksi pembelian tersedia pada kategori dan bulan yang sama, nilai transaksi akan dipakai oleh Realisasi Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember', 'Catatan'],
    [20, 34, 10, 24, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 28],
  );
  categoryRows.forEach(({ activity, category }) => {
    const fallback = activity.manualMonthlyRealization?.[category.id] ?? activity.monthlyRealization[category.id] ?? Array(12).fill(0);
    inputSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      ...Array.from({ length: 12 }, (_, month) => Number(fallback[month] ?? 0)), '',
    ]);
  });
  styleRows(inputSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    inputColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    wrapColumns: [2, 4],
  });
  addFilter(inputSheet, 17, FIRST_DATA_ROW + categoryRows.length - 1);

  const monthlySheet = createDataSheet(
    workbook,
    'Realisasi Bulanan',
    'REALISASI KEUANGAN BULANAN',
    'Rumus mengutamakan transaksi aktual pada bulan dan kategori terkait; jika tidak ada transaksi, rumus mengambil Input Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Pagu', ...Array.from({ length: 12 }, (_, month) => formatMonth(month)), 'Total setahun', 'Serapan', 'Sisa'],
    [20, 34, 10, 24, 18, ...Array(12).fill(16), 18, 13, 18],
  );
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    monthlySheet.addRow([activity.code, activity.name, activity.fiscalYear, category.name, null, ...Array(12).fill(null), null, null, null]);
    const detailCode = `'Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd}`;
    const detailCategory = `'Rincian Anggaran'!$E$${itemStart}:$E$${itemEnd}`;
    const detailBudget = `'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd}`;
    setFormula(monthlySheet, rowNumber, 5, `SUMIFS(${detailBudget},${detailCode},$A${rowNumber},${detailCategory},$D${rowNumber})`, budget);
    for (let month = 0; month < 12; month += 1) {
      const monthColumn = 6 + month;
      const inputColumn = 5 + month;
      const excelColumn = String.fromCharCode(64 + inputColumn);
      const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
      const categoryRange = `'Transaksi Pembelian'!$C$${FIRST_DATA_ROW}:$C$${purchaseEnd}`;
      const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
      const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
      const startDate = `DATE($C${rowNumber},${month + 1},1)`;
      const endDate = `EDATE(${startDate},1)`;
      const quantityRange = `'Transaksi Pembelian'!$H${FIRST_DATA_ROW}:$H${purchaseEnd}`;
      const count = `COUNTIFS(${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      const total = `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      setFormula(monthlySheet, rowNumber, monthColumn, `IF(${count}>0,${total},'Input Bulanan'!${excelColumn}${rowNumber})`, monthly[month] ?? 0);
    }
    setFormula(monthlySheet, rowNumber, 18, `SUM(F${rowNumber}:Q${rowNumber})`, monthly.reduce((sum, amount) => sum + amount, 0));
    const rate = budget > 0 ? monthly.reduce((sum, amount) => sum + amount, 0) / budget : 0;
    setFormula(monthlySheet, rowNumber, 19, `IFERROR(R${rowNumber}/E${rowNumber},0)`, rate);
    setFormula(monthlySheet, rowNumber, 20, `E${rowNumber}-R${rowNumber}`, budget - monthly.reduce((sum, amount) => sum + amount, 0));
  });
  styleRows(monthlySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5),
    percentColumns: [19],
    wrapColumns: [2, 4],
  });
  addFilter(monthlySheet, 20, FIRST_DATA_ROW + categoryRows.length - 1);

  const periodicHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    'Triwulan I (Jan–Mar)', 'Triwulan II (Apr–Jun)', 'Triwulan III (Jul–Sep)', 'Triwulan IV (Okt–Des)',
    'Semester I (Jan–Jun)', 'Semester II (Jul–Des)',
    'Total 1 tahun (Jan–Des)', 'Serapan 1 tahun (%)', 'Sisa anggaran 1 tahun (Rp)',
  ];
  const periodicSheet = createGroupedDataSheet(
    workbook,
    'Rekapitulasi 3-6-12 Bulan',
    'REKAPITULASI REALISASI KEUANGAN BERKALA',
    'Rekap Triwulan (3 bulan), Semester (6 bulan), dan Tahunan (12 bulan). Semua angka ditarik dari Database Bulanan/Realisasi Bulanan.',
    periodicHeaders,
    [20, 34, 10, 24, 20, 19, 19, 19, 19, 19, 19, 20, 15, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'PERHITUNGAN SETIAP 3 BULAN (TRIWULAN)', start: 6, end: 9 },
      { label: 'PERHITUNGAN SETIAP 6 BULAN (SEMESTER)', start: 10, end: 11 },
      { label: 'PERHITUNGAN 1 TAHUN (TAHUNAN)', start: 12, end: 14 },
    ],
  );
  const periodicStartRow = 6;
  const monthlyColumnNames = Array.from({ length: 12 }, (_, month) => String.fromCharCode(70 + month));
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = periodicStartRow + index;
    const sourceRow = FIRST_DATA_ROW + index;
    periodicSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      null, null, null, null, null, null, null, null, null, null,
    ]);
    setFormula(periodicSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
    const quarterRanges = [
      [0, 2], [3, 5], [6, 8], [9, 11],
    ] as const;
    const quarterTotals = quarterRanges.map(([start, end]) =>
      monthly.slice(start, end + 1).reduce((sum, amount) => sum + amount, 0),
    );
    quarterRanges.forEach(([start, end], quarter) => {
      const firstColumn = monthlyColumnNames[start]!;
      const lastColumn = monthlyColumnNames[end]!;
      setFormula(
        periodicSheet,
        rowNumber,
        6 + quarter,
        "SUM('Realisasi Bulanan'!" + firstColumn + sourceRow + ':' + lastColumn + sourceRow + ')',
        quarterTotals[quarter]!,
      );
    });
    const semesterOne = monthly.slice(0, 6).reduce((sum, amount) => sum + amount, 0);
    const semesterTwo = monthly.slice(6, 12).reduce((sum, amount) => sum + amount, 0);
    const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(periodicSheet, rowNumber, 10, 'SUM(F' + rowNumber + ':G' + rowNumber + ')', semesterOne);
    setFormula(periodicSheet, rowNumber, 11, 'SUM(H' + rowNumber + ':I' + rowNumber + ')', semesterTwo);
    setFormula(periodicSheet, rowNumber, 12, 'SUM(F' + rowNumber + ':I' + rowNumber + ')', annualRealized);
    setFormula(periodicSheet, rowNumber, 13, 'IFERROR(L' + rowNumber + '/E' + rowNumber + ',0)', budget > 0 ? annualRealized / budget : 0);
    setFormula(periodicSheet, rowNumber, 14, 'E' + rowNumber + '-L' + rowNumber, budget - annualRealized);
  });
  if (categoryRows.length > 0) {
    const periodicEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(periodicSheet, periodicStartRow, periodicEndRow, {
      formulaColumns: Array.from({ length: 10 }, (_, index) => index + 5),
      currencyColumns: [5, 6, 7, 8, 9, 10, 11, 12, 14],
      percentColumns: [13],
      wrapColumns: [2, 4],
    });
    periodicSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: periodicEndRow, column: 14 },
    };
    const totalRow = periodicEndRow + 1;
    periodicSheet.addRow(['', '', '', 'TOTAL KESELURUHAN', ...Array(10).fill(null)]);
    for (let column = 5; column <= 12; column += 1) {
      const columnName = String.fromCharCode(64 + column);
      const total = column === 5
        ? categoryRows.reduce((sum, row) => sum + row.budget, 0)
        : column === 6 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 3).reduce((a, b) => a + b, 0), 0)
        : column === 7 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(3, 6).reduce((a, b) => a + b, 0), 0)
        : column === 8 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 9).reduce((a, b) => a + b, 0), 0)
        : column === 9 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(9, 12).reduce((a, b) => a + b, 0), 0)
        : column === 10 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 6).reduce((a, b) => a + b, 0), 0)
        : column === 11 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 12).reduce((a, b) => a + b, 0), 0)
        : categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
      setFormula(periodicSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + periodicEndRow + ')', total);
    }
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalRealized = categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
    setFormula(periodicSheet, totalRow, 13, 'IFERROR(L' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(periodicSheet, totalRow, 14, 'E' + totalRow + '-L' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(periodicSheet, totalRow, 14);
  } else {
    periodicSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk direkap.', ...Array(10).fill('')]);
  }

  const monthNames = Array.from({ length: 12 }, (_, month) => formatMonth(month));
  const databaseHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    ...monthNames, 'Total 1 tahun (Rp)', 'Serapan 1 tahun (%)', 'Sisa anggaran (Rp)',
  ];
  const databaseSheet = createGroupedDataSheet(
    workbook,
    'Database Bulanan',
    'DATABASE REALISASI KEUANGAN BULANAN (JANUARI–DESEMBER)',
    'Setiap baris menunjukkan satu kategori dalam satu kegiatan. Nilai bulan, total tahunan, serapan, dan sisa terhubung dengan lembar Realisasi Bulanan.',
    databaseHeaders,
    [20, 34, 10, 24, 21, ...Array(12).fill(15), 20, 16, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'REALISASI PER BULAN', start: 6, end: 17 },
      { label: 'REKAPITULASI TAHUNAN', start: 18, end: 20 },
    ],
  );
  if (categoryRows.length > 0) {
    categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
      const rowNumber = periodicStartRow + index;
      const sourceRow = FIRST_DATA_ROW + index;
      databaseSheet.addRow([
        activity.code, activity.name, activity.fiscalYear, category.name,
        null, ...Array(12).fill(null), null, null, null,
      ]);
      setFormula(databaseSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
      for (let month = 0; month < 12; month += 1) {
        const sourceColumn = String.fromCharCode(70 + month);
        setFormula(databaseSheet, rowNumber, 6 + month, "'Realisasi Bulanan'!" + sourceColumn + sourceRow, monthly[month] ?? 0);
      }
      const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
      setFormula(databaseSheet, rowNumber, 18, "'Realisasi Bulanan'!R" + sourceRow, annualRealized);
      setFormula(databaseSheet, rowNumber, 19, "'Realisasi Bulanan'!S" + sourceRow, budget > 0 ? annualRealized / budget : 0);
      setFormula(databaseSheet, rowNumber, 20, "'Realisasi Bulanan'!T" + sourceRow, budget - annualRealized);
    });
    const databaseEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(databaseSheet, periodicStartRow, databaseEndRow, {
      formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
      currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5).concat([20]),
      percentColumns: [19],
      wrapColumns: [2, 4],
    });
    databaseSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: databaseEndRow, column: 20 },
    };
    const totalRow = databaseEndRow + 1;
    databaseSheet.addRow(['', '', '', 'TOTAL REALISASI PER BULAN', ...Array(16).fill(null)]);
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalMonthly = Array.from({ length: 12 }, (_, month) =>
      categoryRows.reduce((sum, row) => sum + (row.monthly[month] ?? 0), 0),
    );
    const totalRealized = totalMonthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(databaseSheet, totalRow, 5, 'SUM(E' + periodicStartRow + ':E' + databaseEndRow + ')', totalBudget);
    totalMonthly.forEach((amount, month) => {
      const column = 6 + month;
      const columnName = String.fromCharCode(64 + column);
      setFormula(databaseSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + databaseEndRow + ')', amount);
    });
    setFormula(databaseSheet, totalRow, 18, 'SUM(R' + periodicStartRow + ':R' + databaseEndRow + ')', totalRealized);
    setFormula(databaseSheet, totalRow, 19, 'IFERROR(R' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(databaseSheet, totalRow, 20, 'E' + totalRow + '-R' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(databaseSheet, totalRow, 20);
  } else {
    databaseSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk ditampilkan.', ...Array(16).fill('')]);
  }

  if (data.logs?.length) {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Riwayat yang tersedia pada workspace saat file diekspor.',
      ['Waktu', 'Pengguna', 'Aksi', 'Ringkasan', 'ID kegiatan'],
      [22, 24, 24, 70, 24],
    );
    data.logs.forEach((log) => logSheet.addRow([log.occurredAt, log.actor, log.action, log.summary, log.activityId ?? '']));
    styleRows(logSheet, FIRST_DATA_ROW, FIRST_DATA_ROW + data.logs.length - 1, { wrapColumns: [4] });
    addFilter(logSheet, 5, FIRST_DATA_ROW + data.logs.length - 1);
  } else {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Belum ada catatan aktivitas pada workspace saat file diekspor.',
      ['Keterangan'],
      [100],
    );
    logSheet.addRow(['Belum ada riwayat aktivitas yang dapat diekspor.']);
  }

  // Keep currency cells visually consistent and make summary input/result colors easy to identify.
  summary.getCell('B5').numFmt = numberFormat;
  summary.getCell('D5').numFmt = numberFormat;
  summary.getCell('F5').numFmt = currencyFormat;
  summary.getCell('H5').numFmt = currencyFormat;
  summary.getCell('J5').numFmt = currencyFormat;
  summary.getRow(5).height = 30;
  summary.getRow(5).eachCell((cell) => {
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.font = { name: 'Aptos', size: 11, bold: true, color: { argb: palette.greenText } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
  });

  for (const sheet of workbook.worksheets) {
    sheet.views = (sheet.views ?? []).map((view) => ({ ...view, showGridLines: false, zoomScale: view.zoomScale ?? 90 }));
    if (!sheet.properties.tabColor) sheet.properties.tabColor = { argb: palette.blueText };
    sheet.headerFooter = {
      oddFooter: '&LRealiTrack | Laporan anggaran dan realisasi&RHalaman &P dari &N',
    };
  }

  const output = await workbook.xlsx.writeBuffer();
  return new Uint8Array(output);
}
 + trendEndRow + '),0)*24,0))',
      result: '■'.repeat(Math.max(0, Math.round((amount / Math.max(1, ...trendValues)) * 24))),
    };
    summary.getCell(rowNumber, 3).font = { name: 'Aptos', size: 10, bold: true, color: { argb: palette.teal } };
    summary.getCell(rowNumber, 1).font = { name: 'Aptos', size: 9, color: { argb: palette.ink } };
  });
  summary.views = [{ state: 'frozen', ySplit: 8, showGridLines: false, zoomScale: 90 }];
  summary.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };

  const activitySheet = createDataSheet(
    workbook,
    'Data Kegiatan',
    'DATA KEGIATAN',
    'Satu baris untuk setiap kegiatan. Kolom hasil dihitung otomatis dari rincian anggaran, transaksi, dan realisasi bulanan.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Program', 'Sumber dana', 'Unit kerja', 'Lokasi', 'Status', 'Jumlah komponen', 'Pagu', 'Realisasi', 'Sisa', 'Serapan', 'Progres fisik'],
    [20, 10, 36, 34, 18, 22, 26, 14, 15, 18, 18, 18, 13, 14],
  );
  data.activities.forEach((activity, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    const metrics = metricsByActivity.get(activity.id) ?? activityMetrics(activity, categories);
    activitySheet.addRow([activity.code, activity.fiscalYear, activity.name, activity.program, activity.fundingSource, activity.unit, activity.location, activity.status, null, null, null, null, null, null]);
    setFormula(activitySheet, rowNumber, 9, `COUNTIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber})`, activity.items.length);
    setFormula(activitySheet, rowNumber, 10, `SUMIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd})`, metrics.budget);
    setFormula(activitySheet, rowNumber, 11, `SUMIF('Realisasi Bulanan'!$A$${monthlyStart}:$A$${monthlyEnd},A${rowNumber},'Realisasi Bulanan'!$R$${monthlyStart}:$R$${monthlyEnd})`, metrics.realized);
    setFormula(activitySheet, rowNumber, 12, `J${rowNumber}-K${rowNumber}`, metrics.remaining);
    setFormula(activitySheet, rowNumber, 13, `IFERROR(K${rowNumber}/J${rowNumber},0)`, metrics.financialRate / 100);
    setFormula(activitySheet, rowNumber, 14, `IFERROR(AVERAGEIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$Q$${itemStart}:$Q$${itemEnd}),0)`, metrics.physicalRate / 100);
  });
  styleRows(activitySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + data.activities.length - 1), {
    formulaColumns: [9, 10, 11, 12, 13, 14],
    currencyColumns: [10, 11, 12],
    percentColumns: [13, 14],
    wrapColumns: [3, 4, 7],
  });
  addFilter(activitySheet, 14, FIRST_DATA_ROW + data.activities.length - 1);

  const detailSheet = createDataSheet(
    workbook,
    'Rincian Anggaran',
    'RINCIAN ANGGARAN PER KOMPONEN',
    'Pagu, volume realisasi, realisasi pembelian, sisa pagu, dan progres fisik memakai rumus Excel.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Unit kerja', 'Kategori', 'ID komponen', 'Kode barang', 'Nama komponen', 'Spesifikasi', 'Volume rencana', 'Satuan', 'Harga satuan', 'Pagu', 'Volume realisasi', 'Realisasi pembelian', 'Sisa pagu', 'Progres fisik', 'Permasalahan', 'Tindak lanjut'],
    [20, 10, 34, 20, 24, 20, 16, 34, 30, 14, 12, 17, 18, 16, 19, 18, 14, 30, 30],
  );
  items.forEach(({ activity, item }) => {
    const rowNumber = detailSheet.rowCount + 1;
    detailSheet.addRow([
      activity.code, activity.fiscalYear, activity.name, activity.unit,
      categories.find((category) => category.id === item.categoryId)?.name ?? item.categoryId,
      item.id, item.itemCode ?? '', item.name, item.specifications ?? '',
      item.plannedVolume, item.unit, item.unitPrice, null, null, null, null, null,
      item.issueDescription ?? '', item.followUp ?? '',
    ]);
    const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
    const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
    const itemRange = `'Transaksi Pembelian'!$D$${FIRST_DATA_ROW}:$D$${purchaseEnd}`;
    const quantityRange = `'Transaksi Pembelian'!$H$${FIRST_DATA_ROW}:$H$${purchaseEnd}`;
    const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
    const dateCriteria = `${dateRange},">="&DATE($B${rowNumber},1,1),${dateRange},"<"&DATE($B${rowNumber}+1,1,1)`;
    const countFormula = `COUNTIFS(${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`;
    const manualVolume = itemActualVolume(activity, item);
    setFormula(detailSheet, rowNumber, 13, `J${rowNumber}*L${rowNumber}`, itemBudget(item));
    setFormula(detailSheet, rowNumber, 14, `IF(${countFormula}>0,SUMIFS(${quantityRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria}),${manualVolume})`, manualVolume);
    setFormula(detailSheet, rowNumber, 15, `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`, itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 16, `M${rowNumber}-O${rowNumber}`, itemBudget(item) - itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 17, `IFERROR(N${rowNumber}/J${rowNumber},0)`, item.plannedVolume > 0 ? manualVolume / item.plannedVolume : 0);
  });
  styleRows(detailSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + items.length - 1), {
    inputColumns: [8, 9, 10, 11, 12, 18, 19],
    formulaColumns: [13, 14, 15, 16, 17],
    currencyColumns: [12, 13, 15, 16],
    numberColumns: [10, 14],
    percentColumns: [17],
    wrapColumns: [3, 8, 9, 18, 19],
  });
  addFilter(detailSheet, 19, FIRST_DATA_ROW + items.length - 1);

  categories.forEach((category) => {
    const sheetName = uniqueWorksheetName(workbook, 'Rincian ' + (category.short || category.name));
    const categorySheet = createDataSheet(
      workbook,
      sheetName,
      'RINCIAN BELANJA — ' + category.name.toUpperCase(),
      'Rincian transaksi pembelian untuk kategori ini dari seluruh kegiatan pada workspace.',
      ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Tanggal', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total pembelian', 'Penyedia', 'Nomor bukti', 'Komponen anggaran'],
      [20, 34, 10, 15, 32, 30, 12, 12, 18, 20, 26, 20, 34],
    );
    const categoryPurchases = purchases.filter(({ purchase }) => purchase.categoryId === category.id);
    const firstCategoryRow = FIRST_DATA_ROW;
    const categoryRowCapacity = categoryPurchases.length + TRANSACTION_BUFFER_ROWS;
    const categoryEndRow = firstCategoryRow + categoryRowCapacity - 1;
    const escapedCategoryName = category.name.replace(/"/g, '""');
    const categoryRange = `'Transaksi Pembelian'!$C${FIRST_DATA_ROW}:$C${purchaseEnd}`;
    const aggregateIndex = (rowNumber: number) =>
      `AGGREGATE(15,6,(ROW(${categoryRange})-ROW('Transaksi Pembelian'!$C${FIRST_DATA_ROW})+1)/(${categoryRange}="${escapedCategoryName}"),ROWS($A${FIRST_DATA_ROW}:A${rowNumber}))`;
    const masterValue = (column: string, rowNumber: number) =>
      `IFERROR(INDEX('Transaksi Pembelian'!${column}${FIRST_DATA_ROW}:${column}${purchaseEnd},${aggregateIndex(rowNumber)}),"")`;
    for (let index = 0; index < categoryRowCapacity; index += 1) {
      const rowNumber = categorySheet.rowCount + 1;
      const entry = categoryPurchases[index];
      const linkedItem = entry?.activity.items.find((item) => item.id === entry.purchase.budgetItemId);
      const results: Array<string | number | Date> = entry
        ? [
            entry.activity.code, entry.activity.name, entry.activity.fiscalYear,
            excelDate(entry.purchase.purchaseDate), entry.purchase.name, entry.purchase.specification,
            entry.purchase.quantity, linkedItem?.unit ?? entry.purchase.specification,
            entry.purchase.unitPrice, purchaseAmount(entry.purchase), entry.purchase.supplier,
            entry.purchase.reference, linkedItem?.name ?? '',
          ]
        : Array(13).fill('') as string[];
      categorySheet.addRow(Array(13).fill(null));
      const formulas = [
        masterValue('A', rowNumber),
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$C${FIRST_DATA_ROW}:$C${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$B${FIRST_DATA_ROW}:$B${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        masterValue('B', rowNumber), masterValue('F', rowNumber), masterValue('G', rowNumber),
        masterValue('H', rowNumber), masterValue('I', rowNumber), masterValue('J', rowNumber),
        masterValue('K', rowNumber), masterValue('L', rowNumber), masterValue('M', rowNumber),
        masterValue('E', rowNumber),
      ];
      formulas.forEach((formula, columnIndex) => {
        setFormula(categorySheet, rowNumber, columnIndex + 1, formula, results[columnIndex] ?? '');
      });
    }
    styleRows(categorySheet, firstCategoryRow, categoryEndRow, {
      formulaColumns: Array.from({ length: 13 }, (_, index) => index + 1),
      currencyColumns: [9, 10],
      numberColumns: [7],
      dateColumns: [4],
      wrapColumns: [2, 5, 6, 11, 12, 13],
    });
    addFilter(categorySheet, 13, categoryEndRow);
    const totalRow = categoryEndRow + 1;
    categorySheet.addRow(['', '', '', '', 'TOTAL KATEGORI', '', null, '', '', null, '', '', '']);
    const quantityTotal = categoryPurchases.reduce((sum, entry) => sum + entry.purchase.quantity, 0);
    const purchaseTotal = categoryPurchases.reduce((sum, entry) => sum + purchaseAmount(entry.purchase), 0);
    setFormula(categorySheet, totalRow, 7, `SUM(G${firstCategoryRow}:G${categoryEndRow})`, quantityTotal);
    setFormula(categorySheet, totalRow, 10, `SUM(J${firstCategoryRow}:J${categoryEndRow})`, purchaseTotal);
    styleGroupedTotalRow(categorySheet, totalRow, 13);
  });

  const transactionSheet = createDataSheet(
    workbook,
    'Transaksi Pembelian',
    'TRANSAKSI PEMBELIAN',
    `Input transaksi aktual. Baris kuning disiapkan untuk penambahan transaksi; total dihitung otomatis. ${TRANSACTION_BUFFER_ROWS} baris input tambahan tersedia.`,
    ['Kode kegiatan', 'Tanggal', 'Kategori', 'ID komponen', 'Nama komponen', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total', 'Penyedia', 'Nomor bukti', 'Catatan'],
    [20, 14, 22, 20, 30, 30, 30, 12, 12, 18, 18, 26, 20, 30],
  );
  for (let index = 0; index < purchaseRowCount; index += 1) {
    const entry = purchases[index];
    const rowNumber = FIRST_DATA_ROW + index;
    if (entry) {
      const { activity, purchase } = entry;
      const linkedItem = activity.items.find((item) => item.id === purchase.budgetItemId);
      transactionSheet.addRow([
        activity.code, excelDate(purchase.purchaseDate),
        categories.find((category) => category.id === purchase.categoryId)?.name ?? purchase.categoryId,
        purchase.budgetItemId, linkedItem?.name ?? '', purchase.name,
        purchase.specification, purchase.quantity, linkedItem?.unit ?? '', purchase.unitPrice,
        null, purchase.supplier, purchase.reference, purchase.notes,
      ]);
    } else {
      transactionSheet.addRow(Array(14).fill(null));
    }
    if (!entry || entry.purchase.budgetItemId) {
      const itemRange = `'Rincian Anggaran'!$F${itemStart}:$F${itemEnd}`;
      const lookup = (sourceColumn: string) => `IFERROR(INDEX('Rincian Anggaran'!${sourceColumn}${itemStart}:${sourceColumn}${itemEnd},MATCH($D${rowNumber},${itemRange},0)),"")`;
      setFormula(transactionSheet, rowNumber, 3, `IF($D${rowNumber}="","",${lookup('E')})`, entry ? categories.find((category) => category.id === entry.purchase.categoryId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 5, `IF($D${rowNumber}="","",${lookup('H')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 9, `IF($D${rowNumber}="","",${lookup('K')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.unit ?? '' : '');
    }
    setFormula(transactionSheet, rowNumber, 11, `IF(OR(H${rowNumber}="",H${rowNumber}<=0,J${rowNumber}=""),"",H${rowNumber}*J${rowNumber})`, entry ? purchaseAmount(entry.purchase) : '');
  }
  styleRows(transactionSheet, FIRST_DATA_ROW, purchaseEnd, {
    inputColumns: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 12, 13, 14],
    formulaColumns: [11],
    currencyColumns: [10, 11],
    numberColumns: [8],
    dateColumns: [2],
    wrapColumns: [5, 6, 7, 14],
  });
  for (let row = FIRST_DATA_ROW; row <= purchaseEnd; row += 1) {
    transactionSheet.getCell(row, 2).dataValidation = { type: 'date', operator: 'greaterThan', formulae: ['DATE(2000,1,1)'], allowBlank: true };
    transactionSheet.getCell(row, 8).dataValidation = { type: 'decimal', operator: 'greaterThan', formulae: [0], allowBlank: true };
    transactionSheet.getCell(row, 10).dataValidation = { type: 'decimal', operator: 'greaterThanOrEqual', formulae: [0], allowBlank: true };
  }
  addFilter(transactionSheet, 14, purchaseEnd);

  const inputSheet = createDataSheet(
    workbook,
    'Input Bulanan',
    'INPUT REALISASI BULANAN',
    'Nilai manual dari workspace. Jika transaksi pembelian tersedia pada kategori dan bulan yang sama, nilai transaksi akan dipakai oleh Realisasi Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember', 'Catatan'],
    [20, 34, 10, 24, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 28],
  );
  categoryRows.forEach(({ activity, category }) => {
    const fallback = activity.manualMonthlyRealization?.[category.id] ?? activity.monthlyRealization[category.id] ?? Array(12).fill(0);
    inputSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      ...Array.from({ length: 12 }, (_, month) => Number(fallback[month] ?? 0)), '',
    ]);
  });
  styleRows(inputSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    inputColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    wrapColumns: [2, 4],
  });
  addFilter(inputSheet, 17, FIRST_DATA_ROW + categoryRows.length - 1);

  const monthlySheet = createDataSheet(
    workbook,
    'Realisasi Bulanan',
    'REALISASI KEUANGAN BULANAN',
    'Rumus mengutamakan transaksi aktual pada bulan dan kategori terkait; jika tidak ada transaksi, rumus mengambil Input Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Pagu', ...Array.from({ length: 12 }, (_, month) => formatMonth(month)), 'Total setahun', 'Serapan', 'Sisa'],
    [20, 34, 10, 24, 18, ...Array(12).fill(16), 18, 13, 18],
  );
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    monthlySheet.addRow([activity.code, activity.name, activity.fiscalYear, category.name, null, ...Array(12).fill(null), null, null, null]);
    const detailCode = `'Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd}`;
    const detailCategory = `'Rincian Anggaran'!$E$${itemStart}:$E$${itemEnd}`;
    const detailBudget = `'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd}`;
    setFormula(monthlySheet, rowNumber, 5, `SUMIFS(${detailBudget},${detailCode},$A${rowNumber},${detailCategory},$D${rowNumber})`, budget);
    for (let month = 0; month < 12; month += 1) {
      const monthColumn = 6 + month;
      const inputColumn = 5 + month;
      const excelColumn = String.fromCharCode(64 + inputColumn);
      const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
      const categoryRange = `'Transaksi Pembelian'!$C$${FIRST_DATA_ROW}:$C$${purchaseEnd}`;
      const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
      const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
      const startDate = `DATE($C${rowNumber},${month + 1},1)`;
      const endDate = `EDATE(${startDate},1)`;
      const quantityRange = `'Transaksi Pembelian'!$H${FIRST_DATA_ROW}:$H${purchaseEnd}`;
      const count = `COUNTIFS(${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      const total = `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      setFormula(monthlySheet, rowNumber, monthColumn, `IF(${count}>0,${total},'Input Bulanan'!${excelColumn}${rowNumber})`, monthly[month] ?? 0);
    }
    setFormula(monthlySheet, rowNumber, 18, `SUM(F${rowNumber}:Q${rowNumber})`, monthly.reduce((sum, amount) => sum + amount, 0));
    const rate = budget > 0 ? monthly.reduce((sum, amount) => sum + amount, 0) / budget : 0;
    setFormula(monthlySheet, rowNumber, 19, `IFERROR(R${rowNumber}/E${rowNumber},0)`, rate);
    setFormula(monthlySheet, rowNumber, 20, `E${rowNumber}-R${rowNumber}`, budget - monthly.reduce((sum, amount) => sum + amount, 0));
  });
  styleRows(monthlySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5),
    percentColumns: [19],
    wrapColumns: [2, 4],
  });
  addFilter(monthlySheet, 20, FIRST_DATA_ROW + categoryRows.length - 1);

  const periodicHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    'Triwulan I (Jan–Mar)', 'Triwulan II (Apr–Jun)', 'Triwulan III (Jul–Sep)', 'Triwulan IV (Okt–Des)',
    'Semester I (Jan–Jun)', 'Semester II (Jul–Des)',
    'Total 1 tahun (Jan–Des)', 'Serapan 1 tahun (%)', 'Sisa anggaran 1 tahun (Rp)',
  ];
  const periodicSheet = createGroupedDataSheet(
    workbook,
    'Rekapitulasi 3-6-12 Bulan',
    'REKAPITULASI REALISASI KEUANGAN BERKALA',
    'Rekap Triwulan (3 bulan), Semester (6 bulan), dan Tahunan (12 bulan). Semua angka ditarik dari Database Bulanan/Realisasi Bulanan.',
    periodicHeaders,
    [20, 34, 10, 24, 20, 19, 19, 19, 19, 19, 19, 20, 15, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'PERHITUNGAN SETIAP 3 BULAN (TRIWULAN)', start: 6, end: 9 },
      { label: 'PERHITUNGAN SETIAP 6 BULAN (SEMESTER)', start: 10, end: 11 },
      { label: 'PERHITUNGAN 1 TAHUN (TAHUNAN)', start: 12, end: 14 },
    ],
  );
  const periodicStartRow = 6;
  const monthlyColumnNames = Array.from({ length: 12 }, (_, month) => String.fromCharCode(70 + month));
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = periodicStartRow + index;
    const sourceRow = FIRST_DATA_ROW + index;
    periodicSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      null, null, null, null, null, null, null, null, null, null,
    ]);
    setFormula(periodicSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
    const quarterRanges = [
      [0, 2], [3, 5], [6, 8], [9, 11],
    ] as const;
    const quarterTotals = quarterRanges.map(([start, end]) =>
      monthly.slice(start, end + 1).reduce((sum, amount) => sum + amount, 0),
    );
    quarterRanges.forEach(([start, end], quarter) => {
      const firstColumn = monthlyColumnNames[start]!;
      const lastColumn = monthlyColumnNames[end]!;
      setFormula(
        periodicSheet,
        rowNumber,
        6 + quarter,
        "SUM('Realisasi Bulanan'!" + firstColumn + sourceRow + ':' + lastColumn + sourceRow + ')',
        quarterTotals[quarter]!,
      );
    });
    const semesterOne = monthly.slice(0, 6).reduce((sum, amount) => sum + amount, 0);
    const semesterTwo = monthly.slice(6, 12).reduce((sum, amount) => sum + amount, 0);
    const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(periodicSheet, rowNumber, 10, 'SUM(F' + rowNumber + ':G' + rowNumber + ')', semesterOne);
    setFormula(periodicSheet, rowNumber, 11, 'SUM(H' + rowNumber + ':I' + rowNumber + ')', semesterTwo);
    setFormula(periodicSheet, rowNumber, 12, 'SUM(F' + rowNumber + ':I' + rowNumber + ')', annualRealized);
    setFormula(periodicSheet, rowNumber, 13, 'IFERROR(L' + rowNumber + '/E' + rowNumber + ',0)', budget > 0 ? annualRealized / budget : 0);
    setFormula(periodicSheet, rowNumber, 14, 'E' + rowNumber + '-L' + rowNumber, budget - annualRealized);
  });
  if (categoryRows.length > 0) {
    const periodicEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(periodicSheet, periodicStartRow, periodicEndRow, {
      formulaColumns: Array.from({ length: 10 }, (_, index) => index + 5),
      currencyColumns: [5, 6, 7, 8, 9, 10, 11, 12, 14],
      percentColumns: [13],
      wrapColumns: [2, 4],
    });
    periodicSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: periodicEndRow, column: 14 },
    };
    const totalRow = periodicEndRow + 1;
    periodicSheet.addRow(['', '', '', 'TOTAL KESELURUHAN', ...Array(10).fill(null)]);
    for (let column = 5; column <= 12; column += 1) {
      const columnName = String.fromCharCode(64 + column);
      const total = column === 5
        ? categoryRows.reduce((sum, row) => sum + row.budget, 0)
        : column === 6 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 3).reduce((a, b) => a + b, 0), 0)
        : column === 7 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(3, 6).reduce((a, b) => a + b, 0), 0)
        : column === 8 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 9).reduce((a, b) => a + b, 0), 0)
        : column === 9 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(9, 12).reduce((a, b) => a + b, 0), 0)
        : column === 10 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 6).reduce((a, b) => a + b, 0), 0)
        : column === 11 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 12).reduce((a, b) => a + b, 0), 0)
        : categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
      setFormula(periodicSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + periodicEndRow + ')', total);
    }
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalRealized = categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
    setFormula(periodicSheet, totalRow, 13, 'IFERROR(L' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(periodicSheet, totalRow, 14, 'E' + totalRow + '-L' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(periodicSheet, totalRow, 14);
  } else {
    periodicSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk direkap.', ...Array(10).fill('')]);
  }

  const monthNames = Array.from({ length: 12 }, (_, month) => formatMonth(month));
  const databaseHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    ...monthNames, 'Total 1 tahun (Rp)', 'Serapan 1 tahun (%)', 'Sisa anggaran (Rp)',
  ];
  const databaseSheet = createGroupedDataSheet(
    workbook,
    'Database Bulanan',
    'DATABASE REALISASI KEUANGAN BULANAN (JANUARI–DESEMBER)',
    'Setiap baris menunjukkan satu kategori dalam satu kegiatan. Nilai bulan, total tahunan, serapan, dan sisa terhubung dengan lembar Realisasi Bulanan.',
    databaseHeaders,
    [20, 34, 10, 24, 21, ...Array(12).fill(15), 20, 16, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'REALISASI PER BULAN', start: 6, end: 17 },
      { label: 'REKAPITULASI TAHUNAN', start: 18, end: 20 },
    ],
  );
  if (categoryRows.length > 0) {
    categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
      const rowNumber = periodicStartRow + index;
      const sourceRow = FIRST_DATA_ROW + index;
      databaseSheet.addRow([
        activity.code, activity.name, activity.fiscalYear, category.name,
        null, ...Array(12).fill(null), null, null, null,
      ]);
      setFormula(databaseSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
      for (let month = 0; month < 12; month += 1) {
        const sourceColumn = String.fromCharCode(70 + month);
        setFormula(databaseSheet, rowNumber, 6 + month, "'Realisasi Bulanan'!" + sourceColumn + sourceRow, monthly[month] ?? 0);
      }
      const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
      setFormula(databaseSheet, rowNumber, 18, "'Realisasi Bulanan'!R" + sourceRow, annualRealized);
      setFormula(databaseSheet, rowNumber, 19, "'Realisasi Bulanan'!S" + sourceRow, budget > 0 ? annualRealized / budget : 0);
      setFormula(databaseSheet, rowNumber, 20, "'Realisasi Bulanan'!T" + sourceRow, budget - annualRealized);
    });
    const databaseEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(databaseSheet, periodicStartRow, databaseEndRow, {
      formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
      currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5).concat([20]),
      percentColumns: [19],
      wrapColumns: [2, 4],
    });
    databaseSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: databaseEndRow, column: 20 },
    };
    const totalRow = databaseEndRow + 1;
    databaseSheet.addRow(['', '', '', 'TOTAL REALISASI PER BULAN', ...Array(16).fill(null)]);
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalMonthly = Array.from({ length: 12 }, (_, month) =>
      categoryRows.reduce((sum, row) => sum + (row.monthly[month] ?? 0), 0),
    );
    const totalRealized = totalMonthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(databaseSheet, totalRow, 5, 'SUM(E' + periodicStartRow + ':E' + databaseEndRow + ')', totalBudget);
    totalMonthly.forEach((amount, month) => {
      const column = 6 + month;
      const columnName = String.fromCharCode(64 + column);
      setFormula(databaseSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + databaseEndRow + ')', amount);
    });
    setFormula(databaseSheet, totalRow, 18, 'SUM(R' + periodicStartRow + ':R' + databaseEndRow + ')', totalRealized);
    setFormula(databaseSheet, totalRow, 19, 'IFERROR(R' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(databaseSheet, totalRow, 20, 'E' + totalRow + '-R' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(databaseSheet, totalRow, 20);
  } else {
    databaseSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk ditampilkan.', ...Array(16).fill('')]);
  }

  if (data.logs?.length) {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Riwayat yang tersedia pada workspace saat file diekspor.',
      ['Waktu', 'Pengguna', 'Aksi', 'Ringkasan', 'ID kegiatan'],
      [22, 24, 24, 70, 24],
    );
    data.logs.forEach((log) => logSheet.addRow([log.occurredAt, log.actor, log.action, log.summary, log.activityId ?? '']));
    styleRows(logSheet, FIRST_DATA_ROW, FIRST_DATA_ROW + data.logs.length - 1, { wrapColumns: [4] });
    addFilter(logSheet, 5, FIRST_DATA_ROW + data.logs.length - 1);
  } else {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Belum ada catatan aktivitas pada workspace saat file diekspor.',
      ['Keterangan'],
      [100],
    );
    logSheet.addRow(['Belum ada riwayat aktivitas yang dapat diekspor.']);
  }

  // Keep currency cells visually consistent and make summary input/result colors easy to identify.
  summary.getCell('B5').numFmt = numberFormat;
  summary.getCell('D5').numFmt = numberFormat;
  summary.getCell('F5').numFmt = currencyFormat;
  summary.getCell('H5').numFmt = currencyFormat;
  summary.getCell('J5').numFmt = currencyFormat;
  summary.getRow(5).height = 30;
  summary.getRow(5).eachCell((cell) => {
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.font = { name: 'Aptos', size: 11, bold: true, color: { argb: palette.greenText } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
  });

  for (const sheet of workbook.worksheets) {
    sheet.views = (sheet.views ?? []).map((view) => ({ ...view, showGridLines: false, zoomScale: view.zoomScale ?? 90 }));
    if (!sheet.properties.tabColor) sheet.properties.tabColor = { argb: palette.blueText };
    sheet.headerFooter = {
      oddFooter: '&LRealiTrack | Laporan anggaran dan realisasi&RHalaman &P dari &N',
    };
  }

  const output = await workbook.xlsx.writeBuffer();
  return new Uint8Array(output);
}
 + FIRST_DATA_ROW + ':$B
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Riwayat yang tersedia pada workspace saat file diekspor.',
      ['Waktu', 'Pengguna', 'Aksi', 'Ringkasan', 'ID kegiatan'],
      [22, 24, 24, 70, 24],
    );
    data.logs.forEach((log) => logSheet.addRow([log.occurredAt, log.actor, log.action, log.summary, log.activityId ?? '']));
    styleRows(logSheet, FIRST_DATA_ROW, FIRST_DATA_ROW + data.logs.length - 1, { wrapColumns: [4] });
    addFilter(logSheet, 5, FIRST_DATA_ROW + data.logs.length - 1);
  } else {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Belum ada catatan aktivitas pada workspace saat file diekspor.',
      ['Keterangan'],
      [100],
    );
    logSheet.addRow(['Belum ada riwayat aktivitas yang dapat diekspor.']);
  }

  // Keep currency cells visually consistent and make summary input/result colors easy to identify.
  summary.getCell('B5').numFmt = numberFormat;
  summary.getCell('D5').numFmt = numberFormat;
  summary.getCell('F5').numFmt = currencyFormat;
  summary.getCell('H5').numFmt = currencyFormat;
  summary.getCell('J5').numFmt = currencyFormat;
  summary.getRow(5).height = 30;
  summary.getRow(5).eachCell((cell) => {
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.font = { name: 'Aptos', size: 11, bold: true, color: { argb: palette.greenText } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
  });

  for (const sheet of workbook.worksheets) {
    sheet.views = (sheet.views ?? []).map((view) => ({ ...view, showGridLines: false, zoomScale: view.zoomScale ?? 90 }));
    if (!sheet.properties.tabColor) sheet.properties.tabColor = { argb: palette.blueText };
    sheet.headerFooter = {
      oddFooter: '&LRealiTrack | Laporan anggaran dan realisasi&RHalaman &P dari &N',
    };
  }

  const output = await workbook.xlsx.writeBuffer();
  return new Uint8Array(output);
}
 + trendStartRow + ':$B
  summary.views = [{ state: 'frozen', ySplit: 8, showGridLines: false, zoomScale: 90 }];
  summary.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };

  const activitySheet = createDataSheet(
    workbook,
    'Data Kegiatan',
    'DATA KEGIATAN',
    'Satu baris untuk setiap kegiatan. Kolom hasil dihitung otomatis dari rincian anggaran, transaksi, dan realisasi bulanan.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Program', 'Sumber dana', 'Unit kerja', 'Lokasi', 'Status', 'Jumlah komponen', 'Pagu', 'Realisasi', 'Sisa', 'Serapan', 'Progres fisik'],
    [20, 10, 36, 34, 18, 22, 26, 14, 15, 18, 18, 18, 13, 14],
  );
  data.activities.forEach((activity, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    const metrics = metricsByActivity.get(activity.id) ?? activityMetrics(activity, categories);
    activitySheet.addRow([activity.code, activity.fiscalYear, activity.name, activity.program, activity.fundingSource, activity.unit, activity.location, activity.status, null, null, null, null, null, null]);
    setFormula(activitySheet, rowNumber, 9, `COUNTIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber})`, activity.items.length);
    setFormula(activitySheet, rowNumber, 10, `SUMIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd})`, metrics.budget);
    setFormula(activitySheet, rowNumber, 11, `SUMIF('Realisasi Bulanan'!$A$${monthlyStart}:$A$${monthlyEnd},A${rowNumber},'Realisasi Bulanan'!$R$${monthlyStart}:$R$${monthlyEnd})`, metrics.realized);
    setFormula(activitySheet, rowNumber, 12, `J${rowNumber}-K${rowNumber}`, metrics.remaining);
    setFormula(activitySheet, rowNumber, 13, `IFERROR(K${rowNumber}/J${rowNumber},0)`, metrics.financialRate / 100);
    setFormula(activitySheet, rowNumber, 14, `IFERROR(AVERAGEIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$Q$${itemStart}:$Q$${itemEnd}),0)`, metrics.physicalRate / 100);
  });
  styleRows(activitySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + data.activities.length - 1), {
    formulaColumns: [9, 10, 11, 12, 13, 14],
    currencyColumns: [10, 11, 12],
    percentColumns: [13, 14],
    wrapColumns: [3, 4, 7],
  });
  addFilter(activitySheet, 14, FIRST_DATA_ROW + data.activities.length - 1);

  const detailSheet = createDataSheet(
    workbook,
    'Rincian Anggaran',
    'RINCIAN ANGGARAN PER KOMPONEN',
    'Pagu, volume realisasi, realisasi pembelian, sisa pagu, dan progres fisik memakai rumus Excel.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Unit kerja', 'Kategori', 'ID komponen', 'Kode barang', 'Nama komponen', 'Spesifikasi', 'Volume rencana', 'Satuan', 'Harga satuan', 'Pagu', 'Volume realisasi', 'Realisasi pembelian', 'Sisa pagu', 'Progres fisik', 'Permasalahan', 'Tindak lanjut'],
    [20, 10, 34, 20, 24, 20, 16, 34, 30, 14, 12, 17, 18, 16, 19, 18, 14, 30, 30],
  );
  items.forEach(({ activity, item }) => {
    const rowNumber = detailSheet.rowCount + 1;
    detailSheet.addRow([
      activity.code, activity.fiscalYear, activity.name, activity.unit,
      categories.find((category) => category.id === item.categoryId)?.name ?? item.categoryId,
      item.id, item.itemCode ?? '', item.name, item.specifications ?? '',
      item.plannedVolume, item.unit, item.unitPrice, null, null, null, null, null,
      item.issueDescription ?? '', item.followUp ?? '',
    ]);
    const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
    const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
    const itemRange = `'Transaksi Pembelian'!$D$${FIRST_DATA_ROW}:$D$${purchaseEnd}`;
    const quantityRange = `'Transaksi Pembelian'!$H$${FIRST_DATA_ROW}:$H$${purchaseEnd}`;
    const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
    const dateCriteria = `${dateRange},">="&DATE($B${rowNumber},1,1),${dateRange},"<"&DATE($B${rowNumber}+1,1,1)`;
    const countFormula = `COUNTIFS(${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`;
    const manualVolume = itemActualVolume(activity, item);
    setFormula(detailSheet, rowNumber, 13, `J${rowNumber}*L${rowNumber}`, itemBudget(item));
    setFormula(detailSheet, rowNumber, 14, `IF(${countFormula}>0,SUMIFS(${quantityRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria}),${manualVolume})`, manualVolume);
    setFormula(detailSheet, rowNumber, 15, `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`, itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 16, `M${rowNumber}-O${rowNumber}`, itemBudget(item) - itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 17, `IFERROR(N${rowNumber}/J${rowNumber},0)`, item.plannedVolume > 0 ? manualVolume / item.plannedVolume : 0);
  });
  styleRows(detailSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + items.length - 1), {
    inputColumns: [8, 9, 10, 11, 12, 18, 19],
    formulaColumns: [13, 14, 15, 16, 17],
    currencyColumns: [12, 13, 15, 16],
    numberColumns: [10, 14],
    percentColumns: [17],
    wrapColumns: [3, 8, 9, 18, 19],
  });
  addFilter(detailSheet, 19, FIRST_DATA_ROW + items.length - 1);

  categories.forEach((category) => {
    const sheetName = uniqueWorksheetName(workbook, 'Rincian ' + (category.short || category.name));
    const categorySheet = createDataSheet(
      workbook,
      sheetName,
      'RINCIAN BELANJA — ' + category.name.toUpperCase(),
      'Rincian transaksi pembelian untuk kategori ini dari seluruh kegiatan pada workspace.',
      ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Tanggal', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total pembelian', 'Penyedia', 'Nomor bukti', 'Komponen anggaran'],
      [20, 34, 10, 15, 32, 30, 12, 12, 18, 20, 26, 20, 34],
    );
    const categoryPurchases = purchases.filter(({ purchase }) => purchase.categoryId === category.id);
    const firstCategoryRow = FIRST_DATA_ROW;
    const categoryRowCapacity = categoryPurchases.length + TRANSACTION_BUFFER_ROWS;
    const categoryEndRow = firstCategoryRow + categoryRowCapacity - 1;
    const escapedCategoryName = category.name.replace(/"/g, '""');
    const categoryRange = `'Transaksi Pembelian'!$C${FIRST_DATA_ROW}:$C${purchaseEnd}`;
    const aggregateIndex = (rowNumber: number) =>
      `AGGREGATE(15,6,(ROW(${categoryRange})-ROW('Transaksi Pembelian'!$C${FIRST_DATA_ROW})+1)/(${categoryRange}="${escapedCategoryName}"),ROWS($A${FIRST_DATA_ROW}:A${rowNumber}))`;
    const masterValue = (column: string, rowNumber: number) =>
      `IFERROR(INDEX('Transaksi Pembelian'!${column}${FIRST_DATA_ROW}:${column}${purchaseEnd},${aggregateIndex(rowNumber)}),"")`;
    for (let index = 0; index < categoryRowCapacity; index += 1) {
      const rowNumber = categorySheet.rowCount + 1;
      const entry = categoryPurchases[index];
      const linkedItem = entry?.activity.items.find((item) => item.id === entry.purchase.budgetItemId);
      const results: Array<string | number | Date> = entry
        ? [
            entry.activity.code, entry.activity.name, entry.activity.fiscalYear,
            excelDate(entry.purchase.purchaseDate), entry.purchase.name, entry.purchase.specification,
            entry.purchase.quantity, linkedItem?.unit ?? entry.purchase.specification,
            entry.purchase.unitPrice, purchaseAmount(entry.purchase), entry.purchase.supplier,
            entry.purchase.reference, linkedItem?.name ?? '',
          ]
        : Array(13).fill('') as string[];
      categorySheet.addRow(Array(13).fill(null));
      const formulas = [
        masterValue('A', rowNumber),
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$C${FIRST_DATA_ROW}:$C${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$B${FIRST_DATA_ROW}:$B${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        masterValue('B', rowNumber), masterValue('F', rowNumber), masterValue('G', rowNumber),
        masterValue('H', rowNumber), masterValue('I', rowNumber), masterValue('J', rowNumber),
        masterValue('K', rowNumber), masterValue('L', rowNumber), masterValue('M', rowNumber),
        masterValue('E', rowNumber),
      ];
      formulas.forEach((formula, columnIndex) => {
        setFormula(categorySheet, rowNumber, columnIndex + 1, formula, results[columnIndex] ?? '');
      });
    }
    styleRows(categorySheet, firstCategoryRow, categoryEndRow, {
      formulaColumns: Array.from({ length: 13 }, (_, index) => index + 1),
      currencyColumns: [9, 10],
      numberColumns: [7],
      dateColumns: [4],
      wrapColumns: [2, 5, 6, 11, 12, 13],
    });
    addFilter(categorySheet, 13, categoryEndRow);
    const totalRow = categoryEndRow + 1;
    categorySheet.addRow(['', '', '', '', 'TOTAL KATEGORI', '', null, '', '', null, '', '', '']);
    const quantityTotal = categoryPurchases.reduce((sum, entry) => sum + entry.purchase.quantity, 0);
    const purchaseTotal = categoryPurchases.reduce((sum, entry) => sum + purchaseAmount(entry.purchase), 0);
    setFormula(categorySheet, totalRow, 7, `SUM(G${firstCategoryRow}:G${categoryEndRow})`, quantityTotal);
    setFormula(categorySheet, totalRow, 10, `SUM(J${firstCategoryRow}:J${categoryEndRow})`, purchaseTotal);
    styleGroupedTotalRow(categorySheet, totalRow, 13);
  });

  const transactionSheet = createDataSheet(
    workbook,
    'Transaksi Pembelian',
    'TRANSAKSI PEMBELIAN',
    `Input transaksi aktual. Baris kuning disiapkan untuk penambahan transaksi; total dihitung otomatis. ${TRANSACTION_BUFFER_ROWS} baris input tambahan tersedia.`,
    ['Kode kegiatan', 'Tanggal', 'Kategori', 'ID komponen', 'Nama komponen', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total', 'Penyedia', 'Nomor bukti', 'Catatan'],
    [20, 14, 22, 20, 30, 30, 30, 12, 12, 18, 18, 26, 20, 30],
  );
  for (let index = 0; index < purchaseRowCount; index += 1) {
    const entry = purchases[index];
    const rowNumber = FIRST_DATA_ROW + index;
    if (entry) {
      const { activity, purchase } = entry;
      const linkedItem = activity.items.find((item) => item.id === purchase.budgetItemId);
      transactionSheet.addRow([
        activity.code, excelDate(purchase.purchaseDate),
        categories.find((category) => category.id === purchase.categoryId)?.name ?? purchase.categoryId,
        purchase.budgetItemId, linkedItem?.name ?? '', purchase.name,
        purchase.specification, purchase.quantity, linkedItem?.unit ?? '', purchase.unitPrice,
        null, purchase.supplier, purchase.reference, purchase.notes,
      ]);
    } else {
      transactionSheet.addRow(Array(14).fill(null));
    }
    if (!entry || entry.purchase.budgetItemId) {
      const itemRange = `'Rincian Anggaran'!$F${itemStart}:$F${itemEnd}`;
      const lookup = (sourceColumn: string) => `IFERROR(INDEX('Rincian Anggaran'!${sourceColumn}${itemStart}:${sourceColumn}${itemEnd},MATCH($D${rowNumber},${itemRange},0)),"")`;
      setFormula(transactionSheet, rowNumber, 3, `IF($D${rowNumber}="","",${lookup('E')})`, entry ? categories.find((category) => category.id === entry.purchase.categoryId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 5, `IF($D${rowNumber}="","",${lookup('H')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 9, `IF($D${rowNumber}="","",${lookup('K')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.unit ?? '' : '');
    }
    setFormula(transactionSheet, rowNumber, 11, `IF(OR(H${rowNumber}="",H${rowNumber}<=0,J${rowNumber}=""),"",H${rowNumber}*J${rowNumber})`, entry ? purchaseAmount(entry.purchase) : '');
  }
  styleRows(transactionSheet, FIRST_DATA_ROW, purchaseEnd, {
    inputColumns: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 12, 13, 14],
    formulaColumns: [11],
    currencyColumns: [10, 11],
    numberColumns: [8],
    dateColumns: [2],
    wrapColumns: [5, 6, 7, 14],
  });
  for (let row = FIRST_DATA_ROW; row <= purchaseEnd; row += 1) {
    transactionSheet.getCell(row, 2).dataValidation = { type: 'date', operator: 'greaterThan', formulae: ['DATE(2000,1,1)'], allowBlank: true };
    transactionSheet.getCell(row, 8).dataValidation = { type: 'decimal', operator: 'greaterThan', formulae: [0], allowBlank: true };
    transactionSheet.getCell(row, 10).dataValidation = { type: 'decimal', operator: 'greaterThanOrEqual', formulae: [0], allowBlank: true };
  }
  addFilter(transactionSheet, 14, purchaseEnd);

  const inputSheet = createDataSheet(
    workbook,
    'Input Bulanan',
    'INPUT REALISASI BULANAN',
    'Nilai manual dari workspace. Jika transaksi pembelian tersedia pada kategori dan bulan yang sama, nilai transaksi akan dipakai oleh Realisasi Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember', 'Catatan'],
    [20, 34, 10, 24, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 28],
  );
  categoryRows.forEach(({ activity, category }) => {
    const fallback = activity.manualMonthlyRealization?.[category.id] ?? activity.monthlyRealization[category.id] ?? Array(12).fill(0);
    inputSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      ...Array.from({ length: 12 }, (_, month) => Number(fallback[month] ?? 0)), '',
    ]);
  });
  styleRows(inputSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    inputColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    wrapColumns: [2, 4],
  });
  addFilter(inputSheet, 17, FIRST_DATA_ROW + categoryRows.length - 1);

  const monthlySheet = createDataSheet(
    workbook,
    'Realisasi Bulanan',
    'REALISASI KEUANGAN BULANAN',
    'Rumus mengutamakan transaksi aktual pada bulan dan kategori terkait; jika tidak ada transaksi, rumus mengambil Input Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Pagu', ...Array.from({ length: 12 }, (_, month) => formatMonth(month)), 'Total setahun', 'Serapan', 'Sisa'],
    [20, 34, 10, 24, 18, ...Array(12).fill(16), 18, 13, 18],
  );
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    monthlySheet.addRow([activity.code, activity.name, activity.fiscalYear, category.name, null, ...Array(12).fill(null), null, null, null]);
    const detailCode = `'Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd}`;
    const detailCategory = `'Rincian Anggaran'!$E$${itemStart}:$E$${itemEnd}`;
    const detailBudget = `'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd}`;
    setFormula(monthlySheet, rowNumber, 5, `SUMIFS(${detailBudget},${detailCode},$A${rowNumber},${detailCategory},$D${rowNumber})`, budget);
    for (let month = 0; month < 12; month += 1) {
      const monthColumn = 6 + month;
      const inputColumn = 5 + month;
      const excelColumn = String.fromCharCode(64 + inputColumn);
      const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
      const categoryRange = `'Transaksi Pembelian'!$C$${FIRST_DATA_ROW}:$C$${purchaseEnd}`;
      const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
      const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
      const startDate = `DATE($C${rowNumber},${month + 1},1)`;
      const endDate = `EDATE(${startDate},1)`;
      const quantityRange = `'Transaksi Pembelian'!$H${FIRST_DATA_ROW}:$H${purchaseEnd}`;
      const count = `COUNTIFS(${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      const total = `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      setFormula(monthlySheet, rowNumber, monthColumn, `IF(${count}>0,${total},'Input Bulanan'!${excelColumn}${rowNumber})`, monthly[month] ?? 0);
    }
    setFormula(monthlySheet, rowNumber, 18, `SUM(F${rowNumber}:Q${rowNumber})`, monthly.reduce((sum, amount) => sum + amount, 0));
    const rate = budget > 0 ? monthly.reduce((sum, amount) => sum + amount, 0) / budget : 0;
    setFormula(monthlySheet, rowNumber, 19, `IFERROR(R${rowNumber}/E${rowNumber},0)`, rate);
    setFormula(monthlySheet, rowNumber, 20, `E${rowNumber}-R${rowNumber}`, budget - monthly.reduce((sum, amount) => sum + amount, 0));
  });
  styleRows(monthlySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5),
    percentColumns: [19],
    wrapColumns: [2, 4],
  });
  addFilter(monthlySheet, 20, FIRST_DATA_ROW + categoryRows.length - 1);

  const periodicHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    'Triwulan I (Jan–Mar)', 'Triwulan II (Apr–Jun)', 'Triwulan III (Jul–Sep)', 'Triwulan IV (Okt–Des)',
    'Semester I (Jan–Jun)', 'Semester II (Jul–Des)',
    'Total 1 tahun (Jan–Des)', 'Serapan 1 tahun (%)', 'Sisa anggaran 1 tahun (Rp)',
  ];
  const periodicSheet = createGroupedDataSheet(
    workbook,
    'Rekapitulasi 3-6-12 Bulan',
    'REKAPITULASI REALISASI KEUANGAN BERKALA',
    'Rekap Triwulan (3 bulan), Semester (6 bulan), dan Tahunan (12 bulan). Semua angka ditarik dari Database Bulanan/Realisasi Bulanan.',
    periodicHeaders,
    [20, 34, 10, 24, 20, 19, 19, 19, 19, 19, 19, 20, 15, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'PERHITUNGAN SETIAP 3 BULAN (TRIWULAN)', start: 6, end: 9 },
      { label: 'PERHITUNGAN SETIAP 6 BULAN (SEMESTER)', start: 10, end: 11 },
      { label: 'PERHITUNGAN 1 TAHUN (TAHUNAN)', start: 12, end: 14 },
    ],
  );
  const periodicStartRow = 6;
  const monthlyColumnNames = Array.from({ length: 12 }, (_, month) => String.fromCharCode(70 + month));
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = periodicStartRow + index;
    const sourceRow = FIRST_DATA_ROW + index;
    periodicSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      null, null, null, null, null, null, null, null, null, null,
    ]);
    setFormula(periodicSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
    const quarterRanges = [
      [0, 2], [3, 5], [6, 8], [9, 11],
    ] as const;
    const quarterTotals = quarterRanges.map(([start, end]) =>
      monthly.slice(start, end + 1).reduce((sum, amount) => sum + amount, 0),
    );
    quarterRanges.forEach(([start, end], quarter) => {
      const firstColumn = monthlyColumnNames[start]!;
      const lastColumn = monthlyColumnNames[end]!;
      setFormula(
        periodicSheet,
        rowNumber,
        6 + quarter,
        "SUM('Realisasi Bulanan'!" + firstColumn + sourceRow + ':' + lastColumn + sourceRow + ')',
        quarterTotals[quarter]!,
      );
    });
    const semesterOne = monthly.slice(0, 6).reduce((sum, amount) => sum + amount, 0);
    const semesterTwo = monthly.slice(6, 12).reduce((sum, amount) => sum + amount, 0);
    const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(periodicSheet, rowNumber, 10, 'SUM(F' + rowNumber + ':G' + rowNumber + ')', semesterOne);
    setFormula(periodicSheet, rowNumber, 11, 'SUM(H' + rowNumber + ':I' + rowNumber + ')', semesterTwo);
    setFormula(periodicSheet, rowNumber, 12, 'SUM(F' + rowNumber + ':I' + rowNumber + ')', annualRealized);
    setFormula(periodicSheet, rowNumber, 13, 'IFERROR(L' + rowNumber + '/E' + rowNumber + ',0)', budget > 0 ? annualRealized / budget : 0);
    setFormula(periodicSheet, rowNumber, 14, 'E' + rowNumber + '-L' + rowNumber, budget - annualRealized);
  });
  if (categoryRows.length > 0) {
    const periodicEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(periodicSheet, periodicStartRow, periodicEndRow, {
      formulaColumns: Array.from({ length: 10 }, (_, index) => index + 5),
      currencyColumns: [5, 6, 7, 8, 9, 10, 11, 12, 14],
      percentColumns: [13],
      wrapColumns: [2, 4],
    });
    periodicSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: periodicEndRow, column: 14 },
    };
    const totalRow = periodicEndRow + 1;
    periodicSheet.addRow(['', '', '', 'TOTAL KESELURUHAN', ...Array(10).fill(null)]);
    for (let column = 5; column <= 12; column += 1) {
      const columnName = String.fromCharCode(64 + column);
      const total = column === 5
        ? categoryRows.reduce((sum, row) => sum + row.budget, 0)
        : column === 6 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 3).reduce((a, b) => a + b, 0), 0)
        : column === 7 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(3, 6).reduce((a, b) => a + b, 0), 0)
        : column === 8 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 9).reduce((a, b) => a + b, 0), 0)
        : column === 9 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(9, 12).reduce((a, b) => a + b, 0), 0)
        : column === 10 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 6).reduce((a, b) => a + b, 0), 0)
        : column === 11 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 12).reduce((a, b) => a + b, 0), 0)
        : categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
      setFormula(periodicSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + periodicEndRow + ')', total);
    }
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalRealized = categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
    setFormula(periodicSheet, totalRow, 13, 'IFERROR(L' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(periodicSheet, totalRow, 14, 'E' + totalRow + '-L' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(periodicSheet, totalRow, 14);
  } else {
    periodicSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk direkap.', ...Array(10).fill('')]);
  }

  const monthNames = Array.from({ length: 12 }, (_, month) => formatMonth(month));
  const databaseHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    ...monthNames, 'Total 1 tahun (Rp)', 'Serapan 1 tahun (%)', 'Sisa anggaran (Rp)',
  ];
  const databaseSheet = createGroupedDataSheet(
    workbook,
    'Database Bulanan',
    'DATABASE REALISASI KEUANGAN BULANAN (JANUARI–DESEMBER)',
    'Setiap baris menunjukkan satu kategori dalam satu kegiatan. Nilai bulan, total tahunan, serapan, dan sisa terhubung dengan lembar Realisasi Bulanan.',
    databaseHeaders,
    [20, 34, 10, 24, 21, ...Array(12).fill(15), 20, 16, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'REALISASI PER BULAN', start: 6, end: 17 },
      { label: 'REKAPITULASI TAHUNAN', start: 18, end: 20 },
    ],
  );
  if (categoryRows.length > 0) {
    categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
      const rowNumber = periodicStartRow + index;
      const sourceRow = FIRST_DATA_ROW + index;
      databaseSheet.addRow([
        activity.code, activity.name, activity.fiscalYear, category.name,
        null, ...Array(12).fill(null), null, null, null,
      ]);
      setFormula(databaseSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
      for (let month = 0; month < 12; month += 1) {
        const sourceColumn = String.fromCharCode(70 + month);
        setFormula(databaseSheet, rowNumber, 6 + month, "'Realisasi Bulanan'!" + sourceColumn + sourceRow, monthly[month] ?? 0);
      }
      const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
      setFormula(databaseSheet, rowNumber, 18, "'Realisasi Bulanan'!R" + sourceRow, annualRealized);
      setFormula(databaseSheet, rowNumber, 19, "'Realisasi Bulanan'!S" + sourceRow, budget > 0 ? annualRealized / budget : 0);
      setFormula(databaseSheet, rowNumber, 20, "'Realisasi Bulanan'!T" + sourceRow, budget - annualRealized);
    });
    const databaseEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(databaseSheet, periodicStartRow, databaseEndRow, {
      formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
      currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5).concat([20]),
      percentColumns: [19],
      wrapColumns: [2, 4],
    });
    databaseSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: databaseEndRow, column: 20 },
    };
    const totalRow = databaseEndRow + 1;
    databaseSheet.addRow(['', '', '', 'TOTAL REALISASI PER BULAN', ...Array(16).fill(null)]);
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalMonthly = Array.from({ length: 12 }, (_, month) =>
      categoryRows.reduce((sum, row) => sum + (row.monthly[month] ?? 0), 0),
    );
    const totalRealized = totalMonthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(databaseSheet, totalRow, 5, 'SUM(E' + periodicStartRow + ':E' + databaseEndRow + ')', totalBudget);
    totalMonthly.forEach((amount, month) => {
      const column = 6 + month;
      const columnName = String.fromCharCode(64 + column);
      setFormula(databaseSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + databaseEndRow + ')', amount);
    });
    setFormula(databaseSheet, totalRow, 18, 'SUM(R' + periodicStartRow + ':R' + databaseEndRow + ')', totalRealized);
    setFormula(databaseSheet, totalRow, 19, 'IFERROR(R' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(databaseSheet, totalRow, 20, 'E' + totalRow + '-R' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(databaseSheet, totalRow, 20);
  } else {
    databaseSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk ditampilkan.', ...Array(16).fill('')]);
  }

  if (data.logs?.length) {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Riwayat yang tersedia pada workspace saat file diekspor.',
      ['Waktu', 'Pengguna', 'Aksi', 'Ringkasan', 'ID kegiatan'],
      [22, 24, 24, 70, 24],
    );
    data.logs.forEach((log) => logSheet.addRow([log.occurredAt, log.actor, log.action, log.summary, log.activityId ?? '']));
    styleRows(logSheet, FIRST_DATA_ROW, FIRST_DATA_ROW + data.logs.length - 1, { wrapColumns: [4] });
    addFilter(logSheet, 5, FIRST_DATA_ROW + data.logs.length - 1);
  } else {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Belum ada catatan aktivitas pada workspace saat file diekspor.',
      ['Keterangan'],
      [100],
    );
    logSheet.addRow(['Belum ada riwayat aktivitas yang dapat diekspor.']);
  }

  // Keep currency cells visually consistent and make summary input/result colors easy to identify.
  summary.getCell('B5').numFmt = numberFormat;
  summary.getCell('D5').numFmt = numberFormat;
  summary.getCell('F5').numFmt = currencyFormat;
  summary.getCell('H5').numFmt = currencyFormat;
  summary.getCell('J5').numFmt = currencyFormat;
  summary.getRow(5).height = 30;
  summary.getRow(5).eachCell((cell) => {
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.font = { name: 'Aptos', size: 11, bold: true, color: { argb: palette.greenText } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
  });

  for (const sheet of workbook.worksheets) {
    sheet.views = (sheet.views ?? []).map((view) => ({ ...view, showGridLines: false, zoomScale: view.zoomScale ?? 90 }));
    if (!sheet.properties.tabColor) sheet.properties.tabColor = { argb: palette.blueText };
    sheet.headerFooter = {
      oddFooter: '&LRealiTrack | Laporan anggaran dan realisasi&RHalaman &P dari &N',
    };
  }

  const output = await workbook.xlsx.writeBuffer();
  return new Uint8Array(output);
}
 + trendEndRow + '),0)*24,0))',
      result: '■'.repeat(Math.max(0, Math.round((amount / Math.max(1, ...trendValues)) * 24))),
    };
    summary.getCell(rowNumber, 3).font = { name: 'Aptos', size: 10, bold: true, color: { argb: palette.teal } };
    summary.getCell(rowNumber, 1).font = { name: 'Aptos', size: 9, color: { argb: palette.ink } };
  });
  summary.views = [{ state: 'frozen', ySplit: 8, showGridLines: false, zoomScale: 90 }];
  summary.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };

  const activitySheet = createDataSheet(
    workbook,
    'Data Kegiatan',
    'DATA KEGIATAN',
    'Satu baris untuk setiap kegiatan. Kolom hasil dihitung otomatis dari rincian anggaran, transaksi, dan realisasi bulanan.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Program', 'Sumber dana', 'Unit kerja', 'Lokasi', 'Status', 'Jumlah komponen', 'Pagu', 'Realisasi', 'Sisa', 'Serapan', 'Progres fisik'],
    [20, 10, 36, 34, 18, 22, 26, 14, 15, 18, 18, 18, 13, 14],
  );
  data.activities.forEach((activity, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    const metrics = metricsByActivity.get(activity.id) ?? activityMetrics(activity, categories);
    activitySheet.addRow([activity.code, activity.fiscalYear, activity.name, activity.program, activity.fundingSource, activity.unit, activity.location, activity.status, null, null, null, null, null, null]);
    setFormula(activitySheet, rowNumber, 9, `COUNTIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber})`, activity.items.length);
    setFormula(activitySheet, rowNumber, 10, `SUMIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd})`, metrics.budget);
    setFormula(activitySheet, rowNumber, 11, `SUMIF('Realisasi Bulanan'!$A$${monthlyStart}:$A$${monthlyEnd},A${rowNumber},'Realisasi Bulanan'!$R$${monthlyStart}:$R$${monthlyEnd})`, metrics.realized);
    setFormula(activitySheet, rowNumber, 12, `J${rowNumber}-K${rowNumber}`, metrics.remaining);
    setFormula(activitySheet, rowNumber, 13, `IFERROR(K${rowNumber}/J${rowNumber},0)`, metrics.financialRate / 100);
    setFormula(activitySheet, rowNumber, 14, `IFERROR(AVERAGEIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$Q$${itemStart}:$Q$${itemEnd}),0)`, metrics.physicalRate / 100);
  });
  styleRows(activitySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + data.activities.length - 1), {
    formulaColumns: [9, 10, 11, 12, 13, 14],
    currencyColumns: [10, 11, 12],
    percentColumns: [13, 14],
    wrapColumns: [3, 4, 7],
  });
  addFilter(activitySheet, 14, FIRST_DATA_ROW + data.activities.length - 1);

  const detailSheet = createDataSheet(
    workbook,
    'Rincian Anggaran',
    'RINCIAN ANGGARAN PER KOMPONEN',
    'Pagu, volume realisasi, realisasi pembelian, sisa pagu, dan progres fisik memakai rumus Excel.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Unit kerja', 'Kategori', 'ID komponen', 'Kode barang', 'Nama komponen', 'Spesifikasi', 'Volume rencana', 'Satuan', 'Harga satuan', 'Pagu', 'Volume realisasi', 'Realisasi pembelian', 'Sisa pagu', 'Progres fisik', 'Permasalahan', 'Tindak lanjut'],
    [20, 10, 34, 20, 24, 20, 16, 34, 30, 14, 12, 17, 18, 16, 19, 18, 14, 30, 30],
  );
  items.forEach(({ activity, item }) => {
    const rowNumber = detailSheet.rowCount + 1;
    detailSheet.addRow([
      activity.code, activity.fiscalYear, activity.name, activity.unit,
      categories.find((category) => category.id === item.categoryId)?.name ?? item.categoryId,
      item.id, item.itemCode ?? '', item.name, item.specifications ?? '',
      item.plannedVolume, item.unit, item.unitPrice, null, null, null, null, null,
      item.issueDescription ?? '', item.followUp ?? '',
    ]);
    const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
    const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
    const itemRange = `'Transaksi Pembelian'!$D$${FIRST_DATA_ROW}:$D$${purchaseEnd}`;
    const quantityRange = `'Transaksi Pembelian'!$H$${FIRST_DATA_ROW}:$H$${purchaseEnd}`;
    const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
    const dateCriteria = `${dateRange},">="&DATE($B${rowNumber},1,1),${dateRange},"<"&DATE($B${rowNumber}+1,1,1)`;
    const countFormula = `COUNTIFS(${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`;
    const manualVolume = itemActualVolume(activity, item);
    setFormula(detailSheet, rowNumber, 13, `J${rowNumber}*L${rowNumber}`, itemBudget(item));
    setFormula(detailSheet, rowNumber, 14, `IF(${countFormula}>0,SUMIFS(${quantityRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria}),${manualVolume})`, manualVolume);
    setFormula(detailSheet, rowNumber, 15, `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`, itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 16, `M${rowNumber}-O${rowNumber}`, itemBudget(item) - itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 17, `IFERROR(N${rowNumber}/J${rowNumber},0)`, item.plannedVolume > 0 ? manualVolume / item.plannedVolume : 0);
  });
  styleRows(detailSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + items.length - 1), {
    inputColumns: [8, 9, 10, 11, 12, 18, 19],
    formulaColumns: [13, 14, 15, 16, 17],
    currencyColumns: [12, 13, 15, 16],
    numberColumns: [10, 14],
    percentColumns: [17],
    wrapColumns: [3, 8, 9, 18, 19],
  });
  addFilter(detailSheet, 19, FIRST_DATA_ROW + items.length - 1);

  categories.forEach((category) => {
    const sheetName = uniqueWorksheetName(workbook, 'Rincian ' + (category.short || category.name));
    const categorySheet = createDataSheet(
      workbook,
      sheetName,
      'RINCIAN BELANJA — ' + category.name.toUpperCase(),
      'Rincian transaksi pembelian untuk kategori ini dari seluruh kegiatan pada workspace.',
      ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Tanggal', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total pembelian', 'Penyedia', 'Nomor bukti', 'Komponen anggaran'],
      [20, 34, 10, 15, 32, 30, 12, 12, 18, 20, 26, 20, 34],
    );
    const categoryPurchases = purchases.filter(({ purchase }) => purchase.categoryId === category.id);
    const firstCategoryRow = FIRST_DATA_ROW;
    const categoryRowCapacity = categoryPurchases.length + TRANSACTION_BUFFER_ROWS;
    const categoryEndRow = firstCategoryRow + categoryRowCapacity - 1;
    const escapedCategoryName = category.name.replace(/"/g, '""');
    const categoryRange = `'Transaksi Pembelian'!$C${FIRST_DATA_ROW}:$C${purchaseEnd}`;
    const aggregateIndex = (rowNumber: number) =>
      `AGGREGATE(15,6,(ROW(${categoryRange})-ROW('Transaksi Pembelian'!$C${FIRST_DATA_ROW})+1)/(${categoryRange}="${escapedCategoryName}"),ROWS($A${FIRST_DATA_ROW}:A${rowNumber}))`;
    const masterValue = (column: string, rowNumber: number) =>
      `IFERROR(INDEX('Transaksi Pembelian'!${column}${FIRST_DATA_ROW}:${column}${purchaseEnd},${aggregateIndex(rowNumber)}),"")`;
    for (let index = 0; index < categoryRowCapacity; index += 1) {
      const rowNumber = categorySheet.rowCount + 1;
      const entry = categoryPurchases[index];
      const linkedItem = entry?.activity.items.find((item) => item.id === entry.purchase.budgetItemId);
      const results: Array<string | number | Date> = entry
        ? [
            entry.activity.code, entry.activity.name, entry.activity.fiscalYear,
            excelDate(entry.purchase.purchaseDate), entry.purchase.name, entry.purchase.specification,
            entry.purchase.quantity, linkedItem?.unit ?? entry.purchase.specification,
            entry.purchase.unitPrice, purchaseAmount(entry.purchase), entry.purchase.supplier,
            entry.purchase.reference, linkedItem?.name ?? '',
          ]
        : Array(13).fill('') as string[];
      categorySheet.addRow(Array(13).fill(null));
      const formulas = [
        masterValue('A', rowNumber),
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$C${FIRST_DATA_ROW}:$C${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$B${FIRST_DATA_ROW}:$B${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        masterValue('B', rowNumber), masterValue('F', rowNumber), masterValue('G', rowNumber),
        masterValue('H', rowNumber), masterValue('I', rowNumber), masterValue('J', rowNumber),
        masterValue('K', rowNumber), masterValue('L', rowNumber), masterValue('M', rowNumber),
        masterValue('E', rowNumber),
      ];
      formulas.forEach((formula, columnIndex) => {
        setFormula(categorySheet, rowNumber, columnIndex + 1, formula, results[columnIndex] ?? '');
      });
    }
    styleRows(categorySheet, firstCategoryRow, categoryEndRow, {
      formulaColumns: Array.from({ length: 13 }, (_, index) => index + 1),
      currencyColumns: [9, 10],
      numberColumns: [7],
      dateColumns: [4],
      wrapColumns: [2, 5, 6, 11, 12, 13],
    });
    addFilter(categorySheet, 13, categoryEndRow);
    const totalRow = categoryEndRow + 1;
    categorySheet.addRow(['', '', '', '', 'TOTAL KATEGORI', '', null, '', '', null, '', '', '']);
    const quantityTotal = categoryPurchases.reduce((sum, entry) => sum + entry.purchase.quantity, 0);
    const purchaseTotal = categoryPurchases.reduce((sum, entry) => sum + purchaseAmount(entry.purchase), 0);
    setFormula(categorySheet, totalRow, 7, `SUM(G${firstCategoryRow}:G${categoryEndRow})`, quantityTotal);
    setFormula(categorySheet, totalRow, 10, `SUM(J${firstCategoryRow}:J${categoryEndRow})`, purchaseTotal);
    styleGroupedTotalRow(categorySheet, totalRow, 13);
  });

  const transactionSheet = createDataSheet(
    workbook,
    'Transaksi Pembelian',
    'TRANSAKSI PEMBELIAN',
    `Input transaksi aktual. Baris kuning disiapkan untuk penambahan transaksi; total dihitung otomatis. ${TRANSACTION_BUFFER_ROWS} baris input tambahan tersedia.`,
    ['Kode kegiatan', 'Tanggal', 'Kategori', 'ID komponen', 'Nama komponen', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total', 'Penyedia', 'Nomor bukti', 'Catatan'],
    [20, 14, 22, 20, 30, 30, 30, 12, 12, 18, 18, 26, 20, 30],
  );
  for (let index = 0; index < purchaseRowCount; index += 1) {
    const entry = purchases[index];
    const rowNumber = FIRST_DATA_ROW + index;
    if (entry) {
      const { activity, purchase } = entry;
      const linkedItem = activity.items.find((item) => item.id === purchase.budgetItemId);
      transactionSheet.addRow([
        activity.code, excelDate(purchase.purchaseDate),
        categories.find((category) => category.id === purchase.categoryId)?.name ?? purchase.categoryId,
        purchase.budgetItemId, linkedItem?.name ?? '', purchase.name,
        purchase.specification, purchase.quantity, linkedItem?.unit ?? '', purchase.unitPrice,
        null, purchase.supplier, purchase.reference, purchase.notes,
      ]);
    } else {
      transactionSheet.addRow(Array(14).fill(null));
    }
    if (!entry || entry.purchase.budgetItemId) {
      const itemRange = `'Rincian Anggaran'!$F${itemStart}:$F${itemEnd}`;
      const lookup = (sourceColumn: string) => `IFERROR(INDEX('Rincian Anggaran'!${sourceColumn}${itemStart}:${sourceColumn}${itemEnd},MATCH($D${rowNumber},${itemRange},0)),"")`;
      setFormula(transactionSheet, rowNumber, 3, `IF($D${rowNumber}="","",${lookup('E')})`, entry ? categories.find((category) => category.id === entry.purchase.categoryId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 5, `IF($D${rowNumber}="","",${lookup('H')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 9, `IF($D${rowNumber}="","",${lookup('K')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.unit ?? '' : '');
    }
    setFormula(transactionSheet, rowNumber, 11, `IF(OR(H${rowNumber}="",H${rowNumber}<=0,J${rowNumber}=""),"",H${rowNumber}*J${rowNumber})`, entry ? purchaseAmount(entry.purchase) : '');
  }
  styleRows(transactionSheet, FIRST_DATA_ROW, purchaseEnd, {
    inputColumns: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 12, 13, 14],
    formulaColumns: [11],
    currencyColumns: [10, 11],
    numberColumns: [8],
    dateColumns: [2],
    wrapColumns: [5, 6, 7, 14],
  });
  for (let row = FIRST_DATA_ROW; row <= purchaseEnd; row += 1) {
    transactionSheet.getCell(row, 2).dataValidation = { type: 'date', operator: 'greaterThan', formulae: ['DATE(2000,1,1)'], allowBlank: true };
    transactionSheet.getCell(row, 8).dataValidation = { type: 'decimal', operator: 'greaterThan', formulae: [0], allowBlank: true };
    transactionSheet.getCell(row, 10).dataValidation = { type: 'decimal', operator: 'greaterThanOrEqual', formulae: [0], allowBlank: true };
  }
  addFilter(transactionSheet, 14, purchaseEnd);

  const inputSheet = createDataSheet(
    workbook,
    'Input Bulanan',
    'INPUT REALISASI BULANAN',
    'Nilai manual dari workspace. Jika transaksi pembelian tersedia pada kategori dan bulan yang sama, nilai transaksi akan dipakai oleh Realisasi Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember', 'Catatan'],
    [20, 34, 10, 24, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 28],
  );
  categoryRows.forEach(({ activity, category }) => {
    const fallback = activity.manualMonthlyRealization?.[category.id] ?? activity.monthlyRealization[category.id] ?? Array(12).fill(0);
    inputSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      ...Array.from({ length: 12 }, (_, month) => Number(fallback[month] ?? 0)), '',
    ]);
  });
  styleRows(inputSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    inputColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    wrapColumns: [2, 4],
  });
  addFilter(inputSheet, 17, FIRST_DATA_ROW + categoryRows.length - 1);

  const monthlySheet = createDataSheet(
    workbook,
    'Realisasi Bulanan',
    'REALISASI KEUANGAN BULANAN',
    'Rumus mengutamakan transaksi aktual pada bulan dan kategori terkait; jika tidak ada transaksi, rumus mengambil Input Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Pagu', ...Array.from({ length: 12 }, (_, month) => formatMonth(month)), 'Total setahun', 'Serapan', 'Sisa'],
    [20, 34, 10, 24, 18, ...Array(12).fill(16), 18, 13, 18],
  );
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    monthlySheet.addRow([activity.code, activity.name, activity.fiscalYear, category.name, null, ...Array(12).fill(null), null, null, null]);
    const detailCode = `'Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd}`;
    const detailCategory = `'Rincian Anggaran'!$E$${itemStart}:$E$${itemEnd}`;
    const detailBudget = `'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd}`;
    setFormula(monthlySheet, rowNumber, 5, `SUMIFS(${detailBudget},${detailCode},$A${rowNumber},${detailCategory},$D${rowNumber})`, budget);
    for (let month = 0; month < 12; month += 1) {
      const monthColumn = 6 + month;
      const inputColumn = 5 + month;
      const excelColumn = String.fromCharCode(64 + inputColumn);
      const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
      const categoryRange = `'Transaksi Pembelian'!$C$${FIRST_DATA_ROW}:$C$${purchaseEnd}`;
      const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
      const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
      const startDate = `DATE($C${rowNumber},${month + 1},1)`;
      const endDate = `EDATE(${startDate},1)`;
      const quantityRange = `'Transaksi Pembelian'!$H${FIRST_DATA_ROW}:$H${purchaseEnd}`;
      const count = `COUNTIFS(${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      const total = `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      setFormula(monthlySheet, rowNumber, monthColumn, `IF(${count}>0,${total},'Input Bulanan'!${excelColumn}${rowNumber})`, monthly[month] ?? 0);
    }
    setFormula(monthlySheet, rowNumber, 18, `SUM(F${rowNumber}:Q${rowNumber})`, monthly.reduce((sum, amount) => sum + amount, 0));
    const rate = budget > 0 ? monthly.reduce((sum, amount) => sum + amount, 0) / budget : 0;
    setFormula(monthlySheet, rowNumber, 19, `IFERROR(R${rowNumber}/E${rowNumber},0)`, rate);
    setFormula(monthlySheet, rowNumber, 20, `E${rowNumber}-R${rowNumber}`, budget - monthly.reduce((sum, amount) => sum + amount, 0));
  });
  styleRows(monthlySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5),
    percentColumns: [19],
    wrapColumns: [2, 4],
  });
  addFilter(monthlySheet, 20, FIRST_DATA_ROW + categoryRows.length - 1);

  const periodicHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    'Triwulan I (Jan–Mar)', 'Triwulan II (Apr–Jun)', 'Triwulan III (Jul–Sep)', 'Triwulan IV (Okt–Des)',
    'Semester I (Jan–Jun)', 'Semester II (Jul–Des)',
    'Total 1 tahun (Jan–Des)', 'Serapan 1 tahun (%)', 'Sisa anggaran 1 tahun (Rp)',
  ];
  const periodicSheet = createGroupedDataSheet(
    workbook,
    'Rekapitulasi 3-6-12 Bulan',
    'REKAPITULASI REALISASI KEUANGAN BERKALA',
    'Rekap Triwulan (3 bulan), Semester (6 bulan), dan Tahunan (12 bulan). Semua angka ditarik dari Database Bulanan/Realisasi Bulanan.',
    periodicHeaders,
    [20, 34, 10, 24, 20, 19, 19, 19, 19, 19, 19, 20, 15, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'PERHITUNGAN SETIAP 3 BULAN (TRIWULAN)', start: 6, end: 9 },
      { label: 'PERHITUNGAN SETIAP 6 BULAN (SEMESTER)', start: 10, end: 11 },
      { label: 'PERHITUNGAN 1 TAHUN (TAHUNAN)', start: 12, end: 14 },
    ],
  );
  const periodicStartRow = 6;
  const monthlyColumnNames = Array.from({ length: 12 }, (_, month) => String.fromCharCode(70 + month));
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = periodicStartRow + index;
    const sourceRow = FIRST_DATA_ROW + index;
    periodicSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      null, null, null, null, null, null, null, null, null, null,
    ]);
    setFormula(periodicSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
    const quarterRanges = [
      [0, 2], [3, 5], [6, 8], [9, 11],
    ] as const;
    const quarterTotals = quarterRanges.map(([start, end]) =>
      monthly.slice(start, end + 1).reduce((sum, amount) => sum + amount, 0),
    );
    quarterRanges.forEach(([start, end], quarter) => {
      const firstColumn = monthlyColumnNames[start]!;
      const lastColumn = monthlyColumnNames[end]!;
      setFormula(
        periodicSheet,
        rowNumber,
        6 + quarter,
        "SUM('Realisasi Bulanan'!" + firstColumn + sourceRow + ':' + lastColumn + sourceRow + ')',
        quarterTotals[quarter]!,
      );
    });
    const semesterOne = monthly.slice(0, 6).reduce((sum, amount) => sum + amount, 0);
    const semesterTwo = monthly.slice(6, 12).reduce((sum, amount) => sum + amount, 0);
    const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(periodicSheet, rowNumber, 10, 'SUM(F' + rowNumber + ':G' + rowNumber + ')', semesterOne);
    setFormula(periodicSheet, rowNumber, 11, 'SUM(H' + rowNumber + ':I' + rowNumber + ')', semesterTwo);
    setFormula(periodicSheet, rowNumber, 12, 'SUM(F' + rowNumber + ':I' + rowNumber + ')', annualRealized);
    setFormula(periodicSheet, rowNumber, 13, 'IFERROR(L' + rowNumber + '/E' + rowNumber + ',0)', budget > 0 ? annualRealized / budget : 0);
    setFormula(periodicSheet, rowNumber, 14, 'E' + rowNumber + '-L' + rowNumber, budget - annualRealized);
  });
  if (categoryRows.length > 0) {
    const periodicEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(periodicSheet, periodicStartRow, periodicEndRow, {
      formulaColumns: Array.from({ length: 10 }, (_, index) => index + 5),
      currencyColumns: [5, 6, 7, 8, 9, 10, 11, 12, 14],
      percentColumns: [13],
      wrapColumns: [2, 4],
    });
    periodicSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: periodicEndRow, column: 14 },
    };
    const totalRow = periodicEndRow + 1;
    periodicSheet.addRow(['', '', '', 'TOTAL KESELURUHAN', ...Array(10).fill(null)]);
    for (let column = 5; column <= 12; column += 1) {
      const columnName = String.fromCharCode(64 + column);
      const total = column === 5
        ? categoryRows.reduce((sum, row) => sum + row.budget, 0)
        : column === 6 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 3).reduce((a, b) => a + b, 0), 0)
        : column === 7 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(3, 6).reduce((a, b) => a + b, 0), 0)
        : column === 8 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 9).reduce((a, b) => a + b, 0), 0)
        : column === 9 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(9, 12).reduce((a, b) => a + b, 0), 0)
        : column === 10 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 6).reduce((a, b) => a + b, 0), 0)
        : column === 11 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 12).reduce((a, b) => a + b, 0), 0)
        : categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
      setFormula(periodicSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + periodicEndRow + ')', total);
    }
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalRealized = categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
    setFormula(periodicSheet, totalRow, 13, 'IFERROR(L' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(periodicSheet, totalRow, 14, 'E' + totalRow + '-L' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(periodicSheet, totalRow, 14);
  } else {
    periodicSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk direkap.', ...Array(10).fill('')]);
  }

  const monthNames = Array.from({ length: 12 }, (_, month) => formatMonth(month));
  const databaseHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    ...monthNames, 'Total 1 tahun (Rp)', 'Serapan 1 tahun (%)', 'Sisa anggaran (Rp)',
  ];
  const databaseSheet = createGroupedDataSheet(
    workbook,
    'Database Bulanan',
    'DATABASE REALISASI KEUANGAN BULANAN (JANUARI–DESEMBER)',
    'Setiap baris menunjukkan satu kategori dalam satu kegiatan. Nilai bulan, total tahunan, serapan, dan sisa terhubung dengan lembar Realisasi Bulanan.',
    databaseHeaders,
    [20, 34, 10, 24, 21, ...Array(12).fill(15), 20, 16, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'REALISASI PER BULAN', start: 6, end: 17 },
      { label: 'REKAPITULASI TAHUNAN', start: 18, end: 20 },
    ],
  );
  if (categoryRows.length > 0) {
    categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
      const rowNumber = periodicStartRow + index;
      const sourceRow = FIRST_DATA_ROW + index;
      databaseSheet.addRow([
        activity.code, activity.name, activity.fiscalYear, category.name,
        null, ...Array(12).fill(null), null, null, null,
      ]);
      setFormula(databaseSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
      for (let month = 0; month < 12; month += 1) {
        const sourceColumn = String.fromCharCode(70 + month);
        setFormula(databaseSheet, rowNumber, 6 + month, "'Realisasi Bulanan'!" + sourceColumn + sourceRow, monthly[month] ?? 0);
      }
      const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
      setFormula(databaseSheet, rowNumber, 18, "'Realisasi Bulanan'!R" + sourceRow, annualRealized);
      setFormula(databaseSheet, rowNumber, 19, "'Realisasi Bulanan'!S" + sourceRow, budget > 0 ? annualRealized / budget : 0);
      setFormula(databaseSheet, rowNumber, 20, "'Realisasi Bulanan'!T" + sourceRow, budget - annualRealized);
    });
    const databaseEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(databaseSheet, periodicStartRow, databaseEndRow, {
      formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
      currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5).concat([20]),
      percentColumns: [19],
      wrapColumns: [2, 4],
    });
    databaseSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: databaseEndRow, column: 20 },
    };
    const totalRow = databaseEndRow + 1;
    databaseSheet.addRow(['', '', '', 'TOTAL REALISASI PER BULAN', ...Array(16).fill(null)]);
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalMonthly = Array.from({ length: 12 }, (_, month) =>
      categoryRows.reduce((sum, row) => sum + (row.monthly[month] ?? 0), 0),
    );
    const totalRealized = totalMonthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(databaseSheet, totalRow, 5, 'SUM(E' + periodicStartRow + ':E' + databaseEndRow + ')', totalBudget);
    totalMonthly.forEach((amount, month) => {
      const column = 6 + month;
      const columnName = String.fromCharCode(64 + column);
      setFormula(databaseSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + databaseEndRow + ')', amount);
    });
    setFormula(databaseSheet, totalRow, 18, 'SUM(R' + periodicStartRow + ':R' + databaseEndRow + ')', totalRealized);
    setFormula(databaseSheet, totalRow, 19, 'IFERROR(R' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(databaseSheet, totalRow, 20, 'E' + totalRow + '-R' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(databaseSheet, totalRow, 20);
  } else {
    databaseSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk ditampilkan.', ...Array(16).fill('')]);
  }

  if (data.logs?.length) {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Riwayat yang tersedia pada workspace saat file diekspor.',
      ['Waktu', 'Pengguna', 'Aksi', 'Ringkasan', 'ID kegiatan'],
      [22, 24, 24, 70, 24],
    );
    data.logs.forEach((log) => logSheet.addRow([log.occurredAt, log.actor, log.action, log.summary, log.activityId ?? '']));
    styleRows(logSheet, FIRST_DATA_ROW, FIRST_DATA_ROW + data.logs.length - 1, { wrapColumns: [4] });
    addFilter(logSheet, 5, FIRST_DATA_ROW + data.logs.length - 1);
  } else {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Belum ada catatan aktivitas pada workspace saat file diekspor.',
      ['Keterangan'],
      [100],
    );
    logSheet.addRow(['Belum ada riwayat aktivitas yang dapat diekspor.']);
  }

  // Keep currency cells visually consistent and make summary input/result colors easy to identify.
  summary.getCell('B5').numFmt = numberFormat;
  summary.getCell('D5').numFmt = numberFormat;
  summary.getCell('F5').numFmt = currencyFormat;
  summary.getCell('H5').numFmt = currencyFormat;
  summary.getCell('J5').numFmt = currencyFormat;
  summary.getRow(5).height = 30;
  summary.getRow(5).eachCell((cell) => {
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.font = { name: 'Aptos', size: 11, bold: true, color: { argb: palette.greenText } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
  });

  for (const sheet of workbook.worksheets) {
    sheet.views = (sheet.views ?? []).map((view) => ({ ...view, showGridLines: false, zoomScale: view.zoomScale ?? 90 }));
    if (!sheet.properties.tabColor) sheet.properties.tabColor = { argb: palette.blueText };
    sheet.headerFooter = {
      oddFooter: '&LRealiTrack | Laporan anggaran dan realisasi&RHalaman &P dari &N',
    };
  }

  const output = await workbook.xlsx.writeBuffer();
  return new Uint8Array(output);
}
 + activityEndForLookup + ',MATCH($A' + rowNumber + ',\'Data Kegiatan\'!$A
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Riwayat yang tersedia pada workspace saat file diekspor.',
      ['Waktu', 'Pengguna', 'Aksi', 'Ringkasan', 'ID kegiatan'],
      [22, 24, 24, 70, 24],
    );
    data.logs.forEach((log) => logSheet.addRow([log.occurredAt, log.actor, log.action, log.summary, log.activityId ?? '']));
    styleRows(logSheet, FIRST_DATA_ROW, FIRST_DATA_ROW + data.logs.length - 1, { wrapColumns: [4] });
    addFilter(logSheet, 5, FIRST_DATA_ROW + data.logs.length - 1);
  } else {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Belum ada catatan aktivitas pada workspace saat file diekspor.',
      ['Keterangan'],
      [100],
    );
    logSheet.addRow(['Belum ada riwayat aktivitas yang dapat diekspor.']);
  }

  // Keep currency cells visually consistent and make summary input/result colors easy to identify.
  summary.getCell('B5').numFmt = numberFormat;
  summary.getCell('D5').numFmt = numberFormat;
  summary.getCell('F5').numFmt = currencyFormat;
  summary.getCell('H5').numFmt = currencyFormat;
  summary.getCell('J5').numFmt = currencyFormat;
  summary.getRow(5).height = 30;
  summary.getRow(5).eachCell((cell) => {
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.font = { name: 'Aptos', size: 11, bold: true, color: { argb: palette.greenText } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
  });

  for (const sheet of workbook.worksheets) {
    sheet.views = (sheet.views ?? []).map((view) => ({ ...view, showGridLines: false, zoomScale: view.zoomScale ?? 90 }));
    if (!sheet.properties.tabColor) sheet.properties.tabColor = { argb: palette.blueText };
    sheet.headerFooter = {
      oddFooter: '&LRealiTrack | Laporan anggaran dan realisasi&RHalaman &P dari &N',
    };
  }

  const output = await workbook.xlsx.writeBuffer();
  return new Uint8Array(output);
}
 + trendStartRow + ':$B
  summary.views = [{ state: 'frozen', ySplit: 8, showGridLines: false, zoomScale: 90 }];
  summary.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };

  const activitySheet = createDataSheet(
    workbook,
    'Data Kegiatan',
    'DATA KEGIATAN',
    'Satu baris untuk setiap kegiatan. Kolom hasil dihitung otomatis dari rincian anggaran, transaksi, dan realisasi bulanan.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Program', 'Sumber dana', 'Unit kerja', 'Lokasi', 'Status', 'Jumlah komponen', 'Pagu', 'Realisasi', 'Sisa', 'Serapan', 'Progres fisik'],
    [20, 10, 36, 34, 18, 22, 26, 14, 15, 18, 18, 18, 13, 14],
  );
  data.activities.forEach((activity, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    const metrics = metricsByActivity.get(activity.id) ?? activityMetrics(activity, categories);
    activitySheet.addRow([activity.code, activity.fiscalYear, activity.name, activity.program, activity.fundingSource, activity.unit, activity.location, activity.status, null, null, null, null, null, null]);
    setFormula(activitySheet, rowNumber, 9, `COUNTIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber})`, activity.items.length);
    setFormula(activitySheet, rowNumber, 10, `SUMIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd})`, metrics.budget);
    setFormula(activitySheet, rowNumber, 11, `SUMIF('Realisasi Bulanan'!$A$${monthlyStart}:$A$${monthlyEnd},A${rowNumber},'Realisasi Bulanan'!$R$${monthlyStart}:$R$${monthlyEnd})`, metrics.realized);
    setFormula(activitySheet, rowNumber, 12, `J${rowNumber}-K${rowNumber}`, metrics.remaining);
    setFormula(activitySheet, rowNumber, 13, `IFERROR(K${rowNumber}/J${rowNumber},0)`, metrics.financialRate / 100);
    setFormula(activitySheet, rowNumber, 14, `IFERROR(AVERAGEIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$Q$${itemStart}:$Q$${itemEnd}),0)`, metrics.physicalRate / 100);
  });
  styleRows(activitySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + data.activities.length - 1), {
    formulaColumns: [9, 10, 11, 12, 13, 14],
    currencyColumns: [10, 11, 12],
    percentColumns: [13, 14],
    wrapColumns: [3, 4, 7],
  });
  addFilter(activitySheet, 14, FIRST_DATA_ROW + data.activities.length - 1);

  const detailSheet = createDataSheet(
    workbook,
    'Rincian Anggaran',
    'RINCIAN ANGGARAN PER KOMPONEN',
    'Pagu, volume realisasi, realisasi pembelian, sisa pagu, dan progres fisik memakai rumus Excel.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Unit kerja', 'Kategori', 'ID komponen', 'Kode barang', 'Nama komponen', 'Spesifikasi', 'Volume rencana', 'Satuan', 'Harga satuan', 'Pagu', 'Volume realisasi', 'Realisasi pembelian', 'Sisa pagu', 'Progres fisik', 'Permasalahan', 'Tindak lanjut'],
    [20, 10, 34, 20, 24, 20, 16, 34, 30, 14, 12, 17, 18, 16, 19, 18, 14, 30, 30],
  );
  items.forEach(({ activity, item }) => {
    const rowNumber = detailSheet.rowCount + 1;
    detailSheet.addRow([
      activity.code, activity.fiscalYear, activity.name, activity.unit,
      categories.find((category) => category.id === item.categoryId)?.name ?? item.categoryId,
      item.id, item.itemCode ?? '', item.name, item.specifications ?? '',
      item.plannedVolume, item.unit, item.unitPrice, null, null, null, null, null,
      item.issueDescription ?? '', item.followUp ?? '',
    ]);
    const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
    const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
    const itemRange = `'Transaksi Pembelian'!$D$${FIRST_DATA_ROW}:$D$${purchaseEnd}`;
    const quantityRange = `'Transaksi Pembelian'!$H$${FIRST_DATA_ROW}:$H$${purchaseEnd}`;
    const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
    const dateCriteria = `${dateRange},">="&DATE($B${rowNumber},1,1),${dateRange},"<"&DATE($B${rowNumber}+1,1,1)`;
    const countFormula = `COUNTIFS(${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`;
    const manualVolume = itemActualVolume(activity, item);
    setFormula(detailSheet, rowNumber, 13, `J${rowNumber}*L${rowNumber}`, itemBudget(item));
    setFormula(detailSheet, rowNumber, 14, `IF(${countFormula}>0,SUMIFS(${quantityRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria}),${manualVolume})`, manualVolume);
    setFormula(detailSheet, rowNumber, 15, `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`, itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 16, `M${rowNumber}-O${rowNumber}`, itemBudget(item) - itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 17, `IFERROR(N${rowNumber}/J${rowNumber},0)`, item.plannedVolume > 0 ? manualVolume / item.plannedVolume : 0);
  });
  styleRows(detailSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + items.length - 1), {
    inputColumns: [8, 9, 10, 11, 12, 18, 19],
    formulaColumns: [13, 14, 15, 16, 17],
    currencyColumns: [12, 13, 15, 16],
    numberColumns: [10, 14],
    percentColumns: [17],
    wrapColumns: [3, 8, 9, 18, 19],
  });
  addFilter(detailSheet, 19, FIRST_DATA_ROW + items.length - 1);

  categories.forEach((category) => {
    const sheetName = uniqueWorksheetName(workbook, 'Rincian ' + (category.short || category.name));
    const categorySheet = createDataSheet(
      workbook,
      sheetName,
      'RINCIAN BELANJA — ' + category.name.toUpperCase(),
      'Rincian transaksi pembelian untuk kategori ini dari seluruh kegiatan pada workspace.',
      ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Tanggal', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total pembelian', 'Penyedia', 'Nomor bukti', 'Komponen anggaran'],
      [20, 34, 10, 15, 32, 30, 12, 12, 18, 20, 26, 20, 34],
    );
    const categoryPurchases = purchases.filter(({ purchase }) => purchase.categoryId === category.id);
    const firstCategoryRow = FIRST_DATA_ROW;
    const categoryRowCapacity = categoryPurchases.length + TRANSACTION_BUFFER_ROWS;
    const categoryEndRow = firstCategoryRow + categoryRowCapacity - 1;
    const escapedCategoryName = category.name.replace(/"/g, '""');
    const categoryRange = `'Transaksi Pembelian'!$C${FIRST_DATA_ROW}:$C${purchaseEnd}`;
    const aggregateIndex = (rowNumber: number) =>
      `AGGREGATE(15,6,(ROW(${categoryRange})-ROW('Transaksi Pembelian'!$C${FIRST_DATA_ROW})+1)/(${categoryRange}="${escapedCategoryName}"),ROWS($A${FIRST_DATA_ROW}:A${rowNumber}))`;
    const masterValue = (column: string, rowNumber: number) =>
      `IFERROR(INDEX('Transaksi Pembelian'!${column}${FIRST_DATA_ROW}:${column}${purchaseEnd},${aggregateIndex(rowNumber)}),"")`;
    for (let index = 0; index < categoryRowCapacity; index += 1) {
      const rowNumber = categorySheet.rowCount + 1;
      const entry = categoryPurchases[index];
      const linkedItem = entry?.activity.items.find((item) => item.id === entry.purchase.budgetItemId);
      const results: Array<string | number | Date> = entry
        ? [
            entry.activity.code, entry.activity.name, entry.activity.fiscalYear,
            excelDate(entry.purchase.purchaseDate), entry.purchase.name, entry.purchase.specification,
            entry.purchase.quantity, linkedItem?.unit ?? entry.purchase.specification,
            entry.purchase.unitPrice, purchaseAmount(entry.purchase), entry.purchase.supplier,
            entry.purchase.reference, linkedItem?.name ?? '',
          ]
        : Array(13).fill('') as string[];
      categorySheet.addRow(Array(13).fill(null));
      const formulas = [
        masterValue('A', rowNumber),
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$C${FIRST_DATA_ROW}:$C${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$B${FIRST_DATA_ROW}:$B${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        masterValue('B', rowNumber), masterValue('F', rowNumber), masterValue('G', rowNumber),
        masterValue('H', rowNumber), masterValue('I', rowNumber), masterValue('J', rowNumber),
        masterValue('K', rowNumber), masterValue('L', rowNumber), masterValue('M', rowNumber),
        masterValue('E', rowNumber),
      ];
      formulas.forEach((formula, columnIndex) => {
        setFormula(categorySheet, rowNumber, columnIndex + 1, formula, results[columnIndex] ?? '');
      });
    }
    styleRows(categorySheet, firstCategoryRow, categoryEndRow, {
      formulaColumns: Array.from({ length: 13 }, (_, index) => index + 1),
      currencyColumns: [9, 10],
      numberColumns: [7],
      dateColumns: [4],
      wrapColumns: [2, 5, 6, 11, 12, 13],
    });
    addFilter(categorySheet, 13, categoryEndRow);
    const totalRow = categoryEndRow + 1;
    categorySheet.addRow(['', '', '', '', 'TOTAL KATEGORI', '', null, '', '', null, '', '', '']);
    const quantityTotal = categoryPurchases.reduce((sum, entry) => sum + entry.purchase.quantity, 0);
    const purchaseTotal = categoryPurchases.reduce((sum, entry) => sum + purchaseAmount(entry.purchase), 0);
    setFormula(categorySheet, totalRow, 7, `SUM(G${firstCategoryRow}:G${categoryEndRow})`, quantityTotal);
    setFormula(categorySheet, totalRow, 10, `SUM(J${firstCategoryRow}:J${categoryEndRow})`, purchaseTotal);
    styleGroupedTotalRow(categorySheet, totalRow, 13);
  });

  const transactionSheet = createDataSheet(
    workbook,
    'Transaksi Pembelian',
    'TRANSAKSI PEMBELIAN',
    `Input transaksi aktual. Baris kuning disiapkan untuk penambahan transaksi; total dihitung otomatis. ${TRANSACTION_BUFFER_ROWS} baris input tambahan tersedia.`,
    ['Kode kegiatan', 'Tanggal', 'Kategori', 'ID komponen', 'Nama komponen', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total', 'Penyedia', 'Nomor bukti', 'Catatan'],
    [20, 14, 22, 20, 30, 30, 30, 12, 12, 18, 18, 26, 20, 30],
  );
  for (let index = 0; index < purchaseRowCount; index += 1) {
    const entry = purchases[index];
    const rowNumber = FIRST_DATA_ROW + index;
    if (entry) {
      const { activity, purchase } = entry;
      const linkedItem = activity.items.find((item) => item.id === purchase.budgetItemId);
      transactionSheet.addRow([
        activity.code, excelDate(purchase.purchaseDate),
        categories.find((category) => category.id === purchase.categoryId)?.name ?? purchase.categoryId,
        purchase.budgetItemId, linkedItem?.name ?? '', purchase.name,
        purchase.specification, purchase.quantity, linkedItem?.unit ?? '', purchase.unitPrice,
        null, purchase.supplier, purchase.reference, purchase.notes,
      ]);
    } else {
      transactionSheet.addRow(Array(14).fill(null));
    }
    if (!entry || entry.purchase.budgetItemId) {
      const itemRange = `'Rincian Anggaran'!$F${itemStart}:$F${itemEnd}`;
      const lookup = (sourceColumn: string) => `IFERROR(INDEX('Rincian Anggaran'!${sourceColumn}${itemStart}:${sourceColumn}${itemEnd},MATCH($D${rowNumber},${itemRange},0)),"")`;
      setFormula(transactionSheet, rowNumber, 3, `IF($D${rowNumber}="","",${lookup('E')})`, entry ? categories.find((category) => category.id === entry.purchase.categoryId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 5, `IF($D${rowNumber}="","",${lookup('H')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 9, `IF($D${rowNumber}="","",${lookup('K')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.unit ?? '' : '');
    }
    setFormula(transactionSheet, rowNumber, 11, `IF(OR(H${rowNumber}="",H${rowNumber}<=0,J${rowNumber}=""),"",H${rowNumber}*J${rowNumber})`, entry ? purchaseAmount(entry.purchase) : '');
  }
  styleRows(transactionSheet, FIRST_DATA_ROW, purchaseEnd, {
    inputColumns: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 12, 13, 14],
    formulaColumns: [11],
    currencyColumns: [10, 11],
    numberColumns: [8],
    dateColumns: [2],
    wrapColumns: [5, 6, 7, 14],
  });
  for (let row = FIRST_DATA_ROW; row <= purchaseEnd; row += 1) {
    transactionSheet.getCell(row, 2).dataValidation = { type: 'date', operator: 'greaterThan', formulae: ['DATE(2000,1,1)'], allowBlank: true };
    transactionSheet.getCell(row, 8).dataValidation = { type: 'decimal', operator: 'greaterThan', formulae: [0], allowBlank: true };
    transactionSheet.getCell(row, 10).dataValidation = { type: 'decimal', operator: 'greaterThanOrEqual', formulae: [0], allowBlank: true };
  }
  addFilter(transactionSheet, 14, purchaseEnd);

  const inputSheet = createDataSheet(
    workbook,
    'Input Bulanan',
    'INPUT REALISASI BULANAN',
    'Nilai manual dari workspace. Jika transaksi pembelian tersedia pada kategori dan bulan yang sama, nilai transaksi akan dipakai oleh Realisasi Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember', 'Catatan'],
    [20, 34, 10, 24, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 28],
  );
  categoryRows.forEach(({ activity, category }) => {
    const fallback = activity.manualMonthlyRealization?.[category.id] ?? activity.monthlyRealization[category.id] ?? Array(12).fill(0);
    inputSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      ...Array.from({ length: 12 }, (_, month) => Number(fallback[month] ?? 0)), '',
    ]);
  });
  styleRows(inputSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    inputColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    wrapColumns: [2, 4],
  });
  addFilter(inputSheet, 17, FIRST_DATA_ROW + categoryRows.length - 1);

  const monthlySheet = createDataSheet(
    workbook,
    'Realisasi Bulanan',
    'REALISASI KEUANGAN BULANAN',
    'Rumus mengutamakan transaksi aktual pada bulan dan kategori terkait; jika tidak ada transaksi, rumus mengambil Input Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Pagu', ...Array.from({ length: 12 }, (_, month) => formatMonth(month)), 'Total setahun', 'Serapan', 'Sisa'],
    [20, 34, 10, 24, 18, ...Array(12).fill(16), 18, 13, 18],
  );
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    monthlySheet.addRow([activity.code, activity.name, activity.fiscalYear, category.name, null, ...Array(12).fill(null), null, null, null]);
    const detailCode = `'Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd}`;
    const detailCategory = `'Rincian Anggaran'!$E$${itemStart}:$E$${itemEnd}`;
    const detailBudget = `'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd}`;
    setFormula(monthlySheet, rowNumber, 5, `SUMIFS(${detailBudget},${detailCode},$A${rowNumber},${detailCategory},$D${rowNumber})`, budget);
    for (let month = 0; month < 12; month += 1) {
      const monthColumn = 6 + month;
      const inputColumn = 5 + month;
      const excelColumn = String.fromCharCode(64 + inputColumn);
      const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
      const categoryRange = `'Transaksi Pembelian'!$C$${FIRST_DATA_ROW}:$C$${purchaseEnd}`;
      const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
      const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
      const startDate = `DATE($C${rowNumber},${month + 1},1)`;
      const endDate = `EDATE(${startDate},1)`;
      const quantityRange = `'Transaksi Pembelian'!$H${FIRST_DATA_ROW}:$H${purchaseEnd}`;
      const count = `COUNTIFS(${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      const total = `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      setFormula(monthlySheet, rowNumber, monthColumn, `IF(${count}>0,${total},'Input Bulanan'!${excelColumn}${rowNumber})`, monthly[month] ?? 0);
    }
    setFormula(monthlySheet, rowNumber, 18, `SUM(F${rowNumber}:Q${rowNumber})`, monthly.reduce((sum, amount) => sum + amount, 0));
    const rate = budget > 0 ? monthly.reduce((sum, amount) => sum + amount, 0) / budget : 0;
    setFormula(monthlySheet, rowNumber, 19, `IFERROR(R${rowNumber}/E${rowNumber},0)`, rate);
    setFormula(monthlySheet, rowNumber, 20, `E${rowNumber}-R${rowNumber}`, budget - monthly.reduce((sum, amount) => sum + amount, 0));
  });
  styleRows(monthlySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5),
    percentColumns: [19],
    wrapColumns: [2, 4],
  });
  addFilter(monthlySheet, 20, FIRST_DATA_ROW + categoryRows.length - 1);

  const periodicHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    'Triwulan I (Jan–Mar)', 'Triwulan II (Apr–Jun)', 'Triwulan III (Jul–Sep)', 'Triwulan IV (Okt–Des)',
    'Semester I (Jan–Jun)', 'Semester II (Jul–Des)',
    'Total 1 tahun (Jan–Des)', 'Serapan 1 tahun (%)', 'Sisa anggaran 1 tahun (Rp)',
  ];
  const periodicSheet = createGroupedDataSheet(
    workbook,
    'Rekapitulasi 3-6-12 Bulan',
    'REKAPITULASI REALISASI KEUANGAN BERKALA',
    'Rekap Triwulan (3 bulan), Semester (6 bulan), dan Tahunan (12 bulan). Semua angka ditarik dari Database Bulanan/Realisasi Bulanan.',
    periodicHeaders,
    [20, 34, 10, 24, 20, 19, 19, 19, 19, 19, 19, 20, 15, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'PERHITUNGAN SETIAP 3 BULAN (TRIWULAN)', start: 6, end: 9 },
      { label: 'PERHITUNGAN SETIAP 6 BULAN (SEMESTER)', start: 10, end: 11 },
      { label: 'PERHITUNGAN 1 TAHUN (TAHUNAN)', start: 12, end: 14 },
    ],
  );
  const periodicStartRow = 6;
  const monthlyColumnNames = Array.from({ length: 12 }, (_, month) => String.fromCharCode(70 + month));
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = periodicStartRow + index;
    const sourceRow = FIRST_DATA_ROW + index;
    periodicSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      null, null, null, null, null, null, null, null, null, null,
    ]);
    setFormula(periodicSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
    const quarterRanges = [
      [0, 2], [3, 5], [6, 8], [9, 11],
    ] as const;
    const quarterTotals = quarterRanges.map(([start, end]) =>
      monthly.slice(start, end + 1).reduce((sum, amount) => sum + amount, 0),
    );
    quarterRanges.forEach(([start, end], quarter) => {
      const firstColumn = monthlyColumnNames[start]!;
      const lastColumn = monthlyColumnNames[end]!;
      setFormula(
        periodicSheet,
        rowNumber,
        6 + quarter,
        "SUM('Realisasi Bulanan'!" + firstColumn + sourceRow + ':' + lastColumn + sourceRow + ')',
        quarterTotals[quarter]!,
      );
    });
    const semesterOne = monthly.slice(0, 6).reduce((sum, amount) => sum + amount, 0);
    const semesterTwo = monthly.slice(6, 12).reduce((sum, amount) => sum + amount, 0);
    const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(periodicSheet, rowNumber, 10, 'SUM(F' + rowNumber + ':G' + rowNumber + ')', semesterOne);
    setFormula(periodicSheet, rowNumber, 11, 'SUM(H' + rowNumber + ':I' + rowNumber + ')', semesterTwo);
    setFormula(periodicSheet, rowNumber, 12, 'SUM(F' + rowNumber + ':I' + rowNumber + ')', annualRealized);
    setFormula(periodicSheet, rowNumber, 13, 'IFERROR(L' + rowNumber + '/E' + rowNumber + ',0)', budget > 0 ? annualRealized / budget : 0);
    setFormula(periodicSheet, rowNumber, 14, 'E' + rowNumber + '-L' + rowNumber, budget - annualRealized);
  });
  if (categoryRows.length > 0) {
    const periodicEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(periodicSheet, periodicStartRow, periodicEndRow, {
      formulaColumns: Array.from({ length: 10 }, (_, index) => index + 5),
      currencyColumns: [5, 6, 7, 8, 9, 10, 11, 12, 14],
      percentColumns: [13],
      wrapColumns: [2, 4],
    });
    periodicSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: periodicEndRow, column: 14 },
    };
    const totalRow = periodicEndRow + 1;
    periodicSheet.addRow(['', '', '', 'TOTAL KESELURUHAN', ...Array(10).fill(null)]);
    for (let column = 5; column <= 12; column += 1) {
      const columnName = String.fromCharCode(64 + column);
      const total = column === 5
        ? categoryRows.reduce((sum, row) => sum + row.budget, 0)
        : column === 6 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 3).reduce((a, b) => a + b, 0), 0)
        : column === 7 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(3, 6).reduce((a, b) => a + b, 0), 0)
        : column === 8 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 9).reduce((a, b) => a + b, 0), 0)
        : column === 9 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(9, 12).reduce((a, b) => a + b, 0), 0)
        : column === 10 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 6).reduce((a, b) => a + b, 0), 0)
        : column === 11 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 12).reduce((a, b) => a + b, 0), 0)
        : categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
      setFormula(periodicSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + periodicEndRow + ')', total);
    }
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalRealized = categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
    setFormula(periodicSheet, totalRow, 13, 'IFERROR(L' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(periodicSheet, totalRow, 14, 'E' + totalRow + '-L' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(periodicSheet, totalRow, 14);
  } else {
    periodicSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk direkap.', ...Array(10).fill('')]);
  }

  const monthNames = Array.from({ length: 12 }, (_, month) => formatMonth(month));
  const databaseHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    ...monthNames, 'Total 1 tahun (Rp)', 'Serapan 1 tahun (%)', 'Sisa anggaran (Rp)',
  ];
  const databaseSheet = createGroupedDataSheet(
    workbook,
    'Database Bulanan',
    'DATABASE REALISASI KEUANGAN BULANAN (JANUARI–DESEMBER)',
    'Setiap baris menunjukkan satu kategori dalam satu kegiatan. Nilai bulan, total tahunan, serapan, dan sisa terhubung dengan lembar Realisasi Bulanan.',
    databaseHeaders,
    [20, 34, 10, 24, 21, ...Array(12).fill(15), 20, 16, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'REALISASI PER BULAN', start: 6, end: 17 },
      { label: 'REKAPITULASI TAHUNAN', start: 18, end: 20 },
    ],
  );
  if (categoryRows.length > 0) {
    categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
      const rowNumber = periodicStartRow + index;
      const sourceRow = FIRST_DATA_ROW + index;
      databaseSheet.addRow([
        activity.code, activity.name, activity.fiscalYear, category.name,
        null, ...Array(12).fill(null), null, null, null,
      ]);
      setFormula(databaseSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
      for (let month = 0; month < 12; month += 1) {
        const sourceColumn = String.fromCharCode(70 + month);
        setFormula(databaseSheet, rowNumber, 6 + month, "'Realisasi Bulanan'!" + sourceColumn + sourceRow, monthly[month] ?? 0);
      }
      const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
      setFormula(databaseSheet, rowNumber, 18, "'Realisasi Bulanan'!R" + sourceRow, annualRealized);
      setFormula(databaseSheet, rowNumber, 19, "'Realisasi Bulanan'!S" + sourceRow, budget > 0 ? annualRealized / budget : 0);
      setFormula(databaseSheet, rowNumber, 20, "'Realisasi Bulanan'!T" + sourceRow, budget - annualRealized);
    });
    const databaseEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(databaseSheet, periodicStartRow, databaseEndRow, {
      formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
      currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5).concat([20]),
      percentColumns: [19],
      wrapColumns: [2, 4],
    });
    databaseSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: databaseEndRow, column: 20 },
    };
    const totalRow = databaseEndRow + 1;
    databaseSheet.addRow(['', '', '', 'TOTAL REALISASI PER BULAN', ...Array(16).fill(null)]);
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalMonthly = Array.from({ length: 12 }, (_, month) =>
      categoryRows.reduce((sum, row) => sum + (row.monthly[month] ?? 0), 0),
    );
    const totalRealized = totalMonthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(databaseSheet, totalRow, 5, 'SUM(E' + periodicStartRow + ':E' + databaseEndRow + ')', totalBudget);
    totalMonthly.forEach((amount, month) => {
      const column = 6 + month;
      const columnName = String.fromCharCode(64 + column);
      setFormula(databaseSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + databaseEndRow + ')', amount);
    });
    setFormula(databaseSheet, totalRow, 18, 'SUM(R' + periodicStartRow + ':R' + databaseEndRow + ')', totalRealized);
    setFormula(databaseSheet, totalRow, 19, 'IFERROR(R' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(databaseSheet, totalRow, 20, 'E' + totalRow + '-R' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(databaseSheet, totalRow, 20);
  } else {
    databaseSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk ditampilkan.', ...Array(16).fill('')]);
  }

  if (data.logs?.length) {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Riwayat yang tersedia pada workspace saat file diekspor.',
      ['Waktu', 'Pengguna', 'Aksi', 'Ringkasan', 'ID kegiatan'],
      [22, 24, 24, 70, 24],
    );
    data.logs.forEach((log) => logSheet.addRow([log.occurredAt, log.actor, log.action, log.summary, log.activityId ?? '']));
    styleRows(logSheet, FIRST_DATA_ROW, FIRST_DATA_ROW + data.logs.length - 1, { wrapColumns: [4] });
    addFilter(logSheet, 5, FIRST_DATA_ROW + data.logs.length - 1);
  } else {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Belum ada catatan aktivitas pada workspace saat file diekspor.',
      ['Keterangan'],
      [100],
    );
    logSheet.addRow(['Belum ada riwayat aktivitas yang dapat diekspor.']);
  }

  // Keep currency cells visually consistent and make summary input/result colors easy to identify.
  summary.getCell('B5').numFmt = numberFormat;
  summary.getCell('D5').numFmt = numberFormat;
  summary.getCell('F5').numFmt = currencyFormat;
  summary.getCell('H5').numFmt = currencyFormat;
  summary.getCell('J5').numFmt = currencyFormat;
  summary.getRow(5).height = 30;
  summary.getRow(5).eachCell((cell) => {
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.font = { name: 'Aptos', size: 11, bold: true, color: { argb: palette.greenText } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
  });

  for (const sheet of workbook.worksheets) {
    sheet.views = (sheet.views ?? []).map((view) => ({ ...view, showGridLines: false, zoomScale: view.zoomScale ?? 90 }));
    if (!sheet.properties.tabColor) sheet.properties.tabColor = { argb: palette.blueText };
    sheet.headerFooter = {
      oddFooter: '&LRealiTrack | Laporan anggaran dan realisasi&RHalaman &P dari &N',
    };
  }

  const output = await workbook.xlsx.writeBuffer();
  return new Uint8Array(output);
}
 + trendEndRow + '),0)*24,0))',
      result: '■'.repeat(Math.max(0, Math.round((amount / Math.max(1, ...trendValues)) * 24))),
    };
    summary.getCell(rowNumber, 3).font = { name: 'Aptos', size: 10, bold: true, color: { argb: palette.teal } };
    summary.getCell(rowNumber, 1).font = { name: 'Aptos', size: 9, color: { argb: palette.ink } };
  });
  summary.views = [{ state: 'frozen', ySplit: 8, showGridLines: false, zoomScale: 90 }];
  summary.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };

  const activitySheet = createDataSheet(
    workbook,
    'Data Kegiatan',
    'DATA KEGIATAN',
    'Satu baris untuk setiap kegiatan. Kolom hasil dihitung otomatis dari rincian anggaran, transaksi, dan realisasi bulanan.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Program', 'Sumber dana', 'Unit kerja', 'Lokasi', 'Status', 'Jumlah komponen', 'Pagu', 'Realisasi', 'Sisa', 'Serapan', 'Progres fisik'],
    [20, 10, 36, 34, 18, 22, 26, 14, 15, 18, 18, 18, 13, 14],
  );
  data.activities.forEach((activity, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    const metrics = metricsByActivity.get(activity.id) ?? activityMetrics(activity, categories);
    activitySheet.addRow([activity.code, activity.fiscalYear, activity.name, activity.program, activity.fundingSource, activity.unit, activity.location, activity.status, null, null, null, null, null, null]);
    setFormula(activitySheet, rowNumber, 9, `COUNTIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber})`, activity.items.length);
    setFormula(activitySheet, rowNumber, 10, `SUMIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd})`, metrics.budget);
    setFormula(activitySheet, rowNumber, 11, `SUMIF('Realisasi Bulanan'!$A$${monthlyStart}:$A$${monthlyEnd},A${rowNumber},'Realisasi Bulanan'!$R$${monthlyStart}:$R$${monthlyEnd})`, metrics.realized);
    setFormula(activitySheet, rowNumber, 12, `J${rowNumber}-K${rowNumber}`, metrics.remaining);
    setFormula(activitySheet, rowNumber, 13, `IFERROR(K${rowNumber}/J${rowNumber},0)`, metrics.financialRate / 100);
    setFormula(activitySheet, rowNumber, 14, `IFERROR(AVERAGEIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$Q$${itemStart}:$Q$${itemEnd}),0)`, metrics.physicalRate / 100);
  });
  styleRows(activitySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + data.activities.length - 1), {
    formulaColumns: [9, 10, 11, 12, 13, 14],
    currencyColumns: [10, 11, 12],
    percentColumns: [13, 14],
    wrapColumns: [3, 4, 7],
  });
  addFilter(activitySheet, 14, FIRST_DATA_ROW + data.activities.length - 1);

  const detailSheet = createDataSheet(
    workbook,
    'Rincian Anggaran',
    'RINCIAN ANGGARAN PER KOMPONEN',
    'Pagu, volume realisasi, realisasi pembelian, sisa pagu, dan progres fisik memakai rumus Excel.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Unit kerja', 'Kategori', 'ID komponen', 'Kode barang', 'Nama komponen', 'Spesifikasi', 'Volume rencana', 'Satuan', 'Harga satuan', 'Pagu', 'Volume realisasi', 'Realisasi pembelian', 'Sisa pagu', 'Progres fisik', 'Permasalahan', 'Tindak lanjut'],
    [20, 10, 34, 20, 24, 20, 16, 34, 30, 14, 12, 17, 18, 16, 19, 18, 14, 30, 30],
  );
  items.forEach(({ activity, item }) => {
    const rowNumber = detailSheet.rowCount + 1;
    detailSheet.addRow([
      activity.code, activity.fiscalYear, activity.name, activity.unit,
      categories.find((category) => category.id === item.categoryId)?.name ?? item.categoryId,
      item.id, item.itemCode ?? '', item.name, item.specifications ?? '',
      item.plannedVolume, item.unit, item.unitPrice, null, null, null, null, null,
      item.issueDescription ?? '', item.followUp ?? '',
    ]);
    const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
    const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
    const itemRange = `'Transaksi Pembelian'!$D$${FIRST_DATA_ROW}:$D$${purchaseEnd}`;
    const quantityRange = `'Transaksi Pembelian'!$H$${FIRST_DATA_ROW}:$H$${purchaseEnd}`;
    const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
    const dateCriteria = `${dateRange},">="&DATE($B${rowNumber},1,1),${dateRange},"<"&DATE($B${rowNumber}+1,1,1)`;
    const countFormula = `COUNTIFS(${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`;
    const manualVolume = itemActualVolume(activity, item);
    setFormula(detailSheet, rowNumber, 13, `J${rowNumber}*L${rowNumber}`, itemBudget(item));
    setFormula(detailSheet, rowNumber, 14, `IF(${countFormula}>0,SUMIFS(${quantityRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria}),${manualVolume})`, manualVolume);
    setFormula(detailSheet, rowNumber, 15, `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`, itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 16, `M${rowNumber}-O${rowNumber}`, itemBudget(item) - itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 17, `IFERROR(N${rowNumber}/J${rowNumber},0)`, item.plannedVolume > 0 ? manualVolume / item.plannedVolume : 0);
  });
  styleRows(detailSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + items.length - 1), {
    inputColumns: [8, 9, 10, 11, 12, 18, 19],
    formulaColumns: [13, 14, 15, 16, 17],
    currencyColumns: [12, 13, 15, 16],
    numberColumns: [10, 14],
    percentColumns: [17],
    wrapColumns: [3, 8, 9, 18, 19],
  });
  addFilter(detailSheet, 19, FIRST_DATA_ROW + items.length - 1);

  categories.forEach((category) => {
    const sheetName = uniqueWorksheetName(workbook, 'Rincian ' + (category.short || category.name));
    const categorySheet = createDataSheet(
      workbook,
      sheetName,
      'RINCIAN BELANJA — ' + category.name.toUpperCase(),
      'Rincian transaksi pembelian untuk kategori ini dari seluruh kegiatan pada workspace.',
      ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Tanggal', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total pembelian', 'Penyedia', 'Nomor bukti', 'Komponen anggaran'],
      [20, 34, 10, 15, 32, 30, 12, 12, 18, 20, 26, 20, 34],
    );
    const categoryPurchases = purchases.filter(({ purchase }) => purchase.categoryId === category.id);
    const firstCategoryRow = FIRST_DATA_ROW;
    const categoryRowCapacity = categoryPurchases.length + TRANSACTION_BUFFER_ROWS;
    const categoryEndRow = firstCategoryRow + categoryRowCapacity - 1;
    const escapedCategoryName = category.name.replace(/"/g, '""');
    const categoryRange = `'Transaksi Pembelian'!$C${FIRST_DATA_ROW}:$C${purchaseEnd}`;
    const aggregateIndex = (rowNumber: number) =>
      `AGGREGATE(15,6,(ROW(${categoryRange})-ROW('Transaksi Pembelian'!$C${FIRST_DATA_ROW})+1)/(${categoryRange}="${escapedCategoryName}"),ROWS($A${FIRST_DATA_ROW}:A${rowNumber}))`;
    const masterValue = (column: string, rowNumber: number) =>
      `IFERROR(INDEX('Transaksi Pembelian'!${column}${FIRST_DATA_ROW}:${column}${purchaseEnd},${aggregateIndex(rowNumber)}),"")`;
    for (let index = 0; index < categoryRowCapacity; index += 1) {
      const rowNumber = categorySheet.rowCount + 1;
      const entry = categoryPurchases[index];
      const linkedItem = entry?.activity.items.find((item) => item.id === entry.purchase.budgetItemId);
      const results: Array<string | number | Date> = entry
        ? [
            entry.activity.code, entry.activity.name, entry.activity.fiscalYear,
            excelDate(entry.purchase.purchaseDate), entry.purchase.name, entry.purchase.specification,
            entry.purchase.quantity, linkedItem?.unit ?? entry.purchase.specification,
            entry.purchase.unitPrice, purchaseAmount(entry.purchase), entry.purchase.supplier,
            entry.purchase.reference, linkedItem?.name ?? '',
          ]
        : Array(13).fill('') as string[];
      categorySheet.addRow(Array(13).fill(null));
      const formulas = [
        masterValue('A', rowNumber),
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$C${FIRST_DATA_ROW}:$C${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$B${FIRST_DATA_ROW}:$B${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        masterValue('B', rowNumber), masterValue('F', rowNumber), masterValue('G', rowNumber),
        masterValue('H', rowNumber), masterValue('I', rowNumber), masterValue('J', rowNumber),
        masterValue('K', rowNumber), masterValue('L', rowNumber), masterValue('M', rowNumber),
        masterValue('E', rowNumber),
      ];
      formulas.forEach((formula, columnIndex) => {
        setFormula(categorySheet, rowNumber, columnIndex + 1, formula, results[columnIndex] ?? '');
      });
    }
    styleRows(categorySheet, firstCategoryRow, categoryEndRow, {
      formulaColumns: Array.from({ length: 13 }, (_, index) => index + 1),
      currencyColumns: [9, 10],
      numberColumns: [7],
      dateColumns: [4],
      wrapColumns: [2, 5, 6, 11, 12, 13],
    });
    addFilter(categorySheet, 13, categoryEndRow);
    const totalRow = categoryEndRow + 1;
    categorySheet.addRow(['', '', '', '', 'TOTAL KATEGORI', '', null, '', '', null, '', '', '']);
    const quantityTotal = categoryPurchases.reduce((sum, entry) => sum + entry.purchase.quantity, 0);
    const purchaseTotal = categoryPurchases.reduce((sum, entry) => sum + purchaseAmount(entry.purchase), 0);
    setFormula(categorySheet, totalRow, 7, `SUM(G${firstCategoryRow}:G${categoryEndRow})`, quantityTotal);
    setFormula(categorySheet, totalRow, 10, `SUM(J${firstCategoryRow}:J${categoryEndRow})`, purchaseTotal);
    styleGroupedTotalRow(categorySheet, totalRow, 13);
  });

  const transactionSheet = createDataSheet(
    workbook,
    'Transaksi Pembelian',
    'TRANSAKSI PEMBELIAN',
    `Input transaksi aktual. Baris kuning disiapkan untuk penambahan transaksi; total dihitung otomatis. ${TRANSACTION_BUFFER_ROWS} baris input tambahan tersedia.`,
    ['Kode kegiatan', 'Tanggal', 'Kategori', 'ID komponen', 'Nama komponen', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total', 'Penyedia', 'Nomor bukti', 'Catatan'],
    [20, 14, 22, 20, 30, 30, 30, 12, 12, 18, 18, 26, 20, 30],
  );
  for (let index = 0; index < purchaseRowCount; index += 1) {
    const entry = purchases[index];
    const rowNumber = FIRST_DATA_ROW + index;
    if (entry) {
      const { activity, purchase } = entry;
      const linkedItem = activity.items.find((item) => item.id === purchase.budgetItemId);
      transactionSheet.addRow([
        activity.code, excelDate(purchase.purchaseDate),
        categories.find((category) => category.id === purchase.categoryId)?.name ?? purchase.categoryId,
        purchase.budgetItemId, linkedItem?.name ?? '', purchase.name,
        purchase.specification, purchase.quantity, linkedItem?.unit ?? '', purchase.unitPrice,
        null, purchase.supplier, purchase.reference, purchase.notes,
      ]);
    } else {
      transactionSheet.addRow(Array(14).fill(null));
    }
    if (!entry || entry.purchase.budgetItemId) {
      const itemRange = `'Rincian Anggaran'!$F${itemStart}:$F${itemEnd}`;
      const lookup = (sourceColumn: string) => `IFERROR(INDEX('Rincian Anggaran'!${sourceColumn}${itemStart}:${sourceColumn}${itemEnd},MATCH($D${rowNumber},${itemRange},0)),"")`;
      setFormula(transactionSheet, rowNumber, 3, `IF($D${rowNumber}="","",${lookup('E')})`, entry ? categories.find((category) => category.id === entry.purchase.categoryId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 5, `IF($D${rowNumber}="","",${lookup('H')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 9, `IF($D${rowNumber}="","",${lookup('K')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.unit ?? '' : '');
    }
    setFormula(transactionSheet, rowNumber, 11, `IF(OR(H${rowNumber}="",H${rowNumber}<=0,J${rowNumber}=""),"",H${rowNumber}*J${rowNumber})`, entry ? purchaseAmount(entry.purchase) : '');
  }
  styleRows(transactionSheet, FIRST_DATA_ROW, purchaseEnd, {
    inputColumns: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 12, 13, 14],
    formulaColumns: [11],
    currencyColumns: [10, 11],
    numberColumns: [8],
    dateColumns: [2],
    wrapColumns: [5, 6, 7, 14],
  });
  for (let row = FIRST_DATA_ROW; row <= purchaseEnd; row += 1) {
    transactionSheet.getCell(row, 2).dataValidation = { type: 'date', operator: 'greaterThan', formulae: ['DATE(2000,1,1)'], allowBlank: true };
    transactionSheet.getCell(row, 8).dataValidation = { type: 'decimal', operator: 'greaterThan', formulae: [0], allowBlank: true };
    transactionSheet.getCell(row, 10).dataValidation = { type: 'decimal', operator: 'greaterThanOrEqual', formulae: [0], allowBlank: true };
  }
  addFilter(transactionSheet, 14, purchaseEnd);

  const inputSheet = createDataSheet(
    workbook,
    'Input Bulanan',
    'INPUT REALISASI BULANAN',
    'Nilai manual dari workspace. Jika transaksi pembelian tersedia pada kategori dan bulan yang sama, nilai transaksi akan dipakai oleh Realisasi Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember', 'Catatan'],
    [20, 34, 10, 24, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 28],
  );
  categoryRows.forEach(({ activity, category }) => {
    const fallback = activity.manualMonthlyRealization?.[category.id] ?? activity.monthlyRealization[category.id] ?? Array(12).fill(0);
    inputSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      ...Array.from({ length: 12 }, (_, month) => Number(fallback[month] ?? 0)), '',
    ]);
  });
  styleRows(inputSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    inputColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    wrapColumns: [2, 4],
  });
  addFilter(inputSheet, 17, FIRST_DATA_ROW + categoryRows.length - 1);

  const monthlySheet = createDataSheet(
    workbook,
    'Realisasi Bulanan',
    'REALISASI KEUANGAN BULANAN',
    'Rumus mengutamakan transaksi aktual pada bulan dan kategori terkait; jika tidak ada transaksi, rumus mengambil Input Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Pagu', ...Array.from({ length: 12 }, (_, month) => formatMonth(month)), 'Total setahun', 'Serapan', 'Sisa'],
    [20, 34, 10, 24, 18, ...Array(12).fill(16), 18, 13, 18],
  );
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    monthlySheet.addRow([activity.code, activity.name, activity.fiscalYear, category.name, null, ...Array(12).fill(null), null, null, null]);
    const detailCode = `'Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd}`;
    const detailCategory = `'Rincian Anggaran'!$E$${itemStart}:$E$${itemEnd}`;
    const detailBudget = `'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd}`;
    setFormula(monthlySheet, rowNumber, 5, `SUMIFS(${detailBudget},${detailCode},$A${rowNumber},${detailCategory},$D${rowNumber})`, budget);
    for (let month = 0; month < 12; month += 1) {
      const monthColumn = 6 + month;
      const inputColumn = 5 + month;
      const excelColumn = String.fromCharCode(64 + inputColumn);
      const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
      const categoryRange = `'Transaksi Pembelian'!$C$${FIRST_DATA_ROW}:$C$${purchaseEnd}`;
      const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
      const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
      const startDate = `DATE($C${rowNumber},${month + 1},1)`;
      const endDate = `EDATE(${startDate},1)`;
      const quantityRange = `'Transaksi Pembelian'!$H${FIRST_DATA_ROW}:$H${purchaseEnd}`;
      const count = `COUNTIFS(${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      const total = `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      setFormula(monthlySheet, rowNumber, monthColumn, `IF(${count}>0,${total},'Input Bulanan'!${excelColumn}${rowNumber})`, monthly[month] ?? 0);
    }
    setFormula(monthlySheet, rowNumber, 18, `SUM(F${rowNumber}:Q${rowNumber})`, monthly.reduce((sum, amount) => sum + amount, 0));
    const rate = budget > 0 ? monthly.reduce((sum, amount) => sum + amount, 0) / budget : 0;
    setFormula(monthlySheet, rowNumber, 19, `IFERROR(R${rowNumber}/E${rowNumber},0)`, rate);
    setFormula(monthlySheet, rowNumber, 20, `E${rowNumber}-R${rowNumber}`, budget - monthly.reduce((sum, amount) => sum + amount, 0));
  });
  styleRows(monthlySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5),
    percentColumns: [19],
    wrapColumns: [2, 4],
  });
  addFilter(monthlySheet, 20, FIRST_DATA_ROW + categoryRows.length - 1);

  const periodicHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    'Triwulan I (Jan–Mar)', 'Triwulan II (Apr–Jun)', 'Triwulan III (Jul–Sep)', 'Triwulan IV (Okt–Des)',
    'Semester I (Jan–Jun)', 'Semester II (Jul–Des)',
    'Total 1 tahun (Jan–Des)', 'Serapan 1 tahun (%)', 'Sisa anggaran 1 tahun (Rp)',
  ];
  const periodicSheet = createGroupedDataSheet(
    workbook,
    'Rekapitulasi 3-6-12 Bulan',
    'REKAPITULASI REALISASI KEUANGAN BERKALA',
    'Rekap Triwulan (3 bulan), Semester (6 bulan), dan Tahunan (12 bulan). Semua angka ditarik dari Database Bulanan/Realisasi Bulanan.',
    periodicHeaders,
    [20, 34, 10, 24, 20, 19, 19, 19, 19, 19, 19, 20, 15, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'PERHITUNGAN SETIAP 3 BULAN (TRIWULAN)', start: 6, end: 9 },
      { label: 'PERHITUNGAN SETIAP 6 BULAN (SEMESTER)', start: 10, end: 11 },
      { label: 'PERHITUNGAN 1 TAHUN (TAHUNAN)', start: 12, end: 14 },
    ],
  );
  const periodicStartRow = 6;
  const monthlyColumnNames = Array.from({ length: 12 }, (_, month) => String.fromCharCode(70 + month));
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = periodicStartRow + index;
    const sourceRow = FIRST_DATA_ROW + index;
    periodicSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      null, null, null, null, null, null, null, null, null, null,
    ]);
    setFormula(periodicSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
    const quarterRanges = [
      [0, 2], [3, 5], [6, 8], [9, 11],
    ] as const;
    const quarterTotals = quarterRanges.map(([start, end]) =>
      monthly.slice(start, end + 1).reduce((sum, amount) => sum + amount, 0),
    );
    quarterRanges.forEach(([start, end], quarter) => {
      const firstColumn = monthlyColumnNames[start]!;
      const lastColumn = monthlyColumnNames[end]!;
      setFormula(
        periodicSheet,
        rowNumber,
        6 + quarter,
        "SUM('Realisasi Bulanan'!" + firstColumn + sourceRow + ':' + lastColumn + sourceRow + ')',
        quarterTotals[quarter]!,
      );
    });
    const semesterOne = monthly.slice(0, 6).reduce((sum, amount) => sum + amount, 0);
    const semesterTwo = monthly.slice(6, 12).reduce((sum, amount) => sum + amount, 0);
    const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(periodicSheet, rowNumber, 10, 'SUM(F' + rowNumber + ':G' + rowNumber + ')', semesterOne);
    setFormula(periodicSheet, rowNumber, 11, 'SUM(H' + rowNumber + ':I' + rowNumber + ')', semesterTwo);
    setFormula(periodicSheet, rowNumber, 12, 'SUM(F' + rowNumber + ':I' + rowNumber + ')', annualRealized);
    setFormula(periodicSheet, rowNumber, 13, 'IFERROR(L' + rowNumber + '/E' + rowNumber + ',0)', budget > 0 ? annualRealized / budget : 0);
    setFormula(periodicSheet, rowNumber, 14, 'E' + rowNumber + '-L' + rowNumber, budget - annualRealized);
  });
  if (categoryRows.length > 0) {
    const periodicEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(periodicSheet, periodicStartRow, periodicEndRow, {
      formulaColumns: Array.from({ length: 10 }, (_, index) => index + 5),
      currencyColumns: [5, 6, 7, 8, 9, 10, 11, 12, 14],
      percentColumns: [13],
      wrapColumns: [2, 4],
    });
    periodicSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: periodicEndRow, column: 14 },
    };
    const totalRow = periodicEndRow + 1;
    periodicSheet.addRow(['', '', '', 'TOTAL KESELURUHAN', ...Array(10).fill(null)]);
    for (let column = 5; column <= 12; column += 1) {
      const columnName = String.fromCharCode(64 + column);
      const total = column === 5
        ? categoryRows.reduce((sum, row) => sum + row.budget, 0)
        : column === 6 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 3).reduce((a, b) => a + b, 0), 0)
        : column === 7 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(3, 6).reduce((a, b) => a + b, 0), 0)
        : column === 8 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 9).reduce((a, b) => a + b, 0), 0)
        : column === 9 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(9, 12).reduce((a, b) => a + b, 0), 0)
        : column === 10 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 6).reduce((a, b) => a + b, 0), 0)
        : column === 11 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 12).reduce((a, b) => a + b, 0), 0)
        : categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
      setFormula(periodicSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + periodicEndRow + ')', total);
    }
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalRealized = categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
    setFormula(periodicSheet, totalRow, 13, 'IFERROR(L' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(periodicSheet, totalRow, 14, 'E' + totalRow + '-L' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(periodicSheet, totalRow, 14);
  } else {
    periodicSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk direkap.', ...Array(10).fill('')]);
  }

  const monthNames = Array.from({ length: 12 }, (_, month) => formatMonth(month));
  const databaseHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    ...monthNames, 'Total 1 tahun (Rp)', 'Serapan 1 tahun (%)', 'Sisa anggaran (Rp)',
  ];
  const databaseSheet = createGroupedDataSheet(
    workbook,
    'Database Bulanan',
    'DATABASE REALISASI KEUANGAN BULANAN (JANUARI–DESEMBER)',
    'Setiap baris menunjukkan satu kategori dalam satu kegiatan. Nilai bulan, total tahunan, serapan, dan sisa terhubung dengan lembar Realisasi Bulanan.',
    databaseHeaders,
    [20, 34, 10, 24, 21, ...Array(12).fill(15), 20, 16, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'REALISASI PER BULAN', start: 6, end: 17 },
      { label: 'REKAPITULASI TAHUNAN', start: 18, end: 20 },
    ],
  );
  if (categoryRows.length > 0) {
    categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
      const rowNumber = periodicStartRow + index;
      const sourceRow = FIRST_DATA_ROW + index;
      databaseSheet.addRow([
        activity.code, activity.name, activity.fiscalYear, category.name,
        null, ...Array(12).fill(null), null, null, null,
      ]);
      setFormula(databaseSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
      for (let month = 0; month < 12; month += 1) {
        const sourceColumn = String.fromCharCode(70 + month);
        setFormula(databaseSheet, rowNumber, 6 + month, "'Realisasi Bulanan'!" + sourceColumn + sourceRow, monthly[month] ?? 0);
      }
      const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
      setFormula(databaseSheet, rowNumber, 18, "'Realisasi Bulanan'!R" + sourceRow, annualRealized);
      setFormula(databaseSheet, rowNumber, 19, "'Realisasi Bulanan'!S" + sourceRow, budget > 0 ? annualRealized / budget : 0);
      setFormula(databaseSheet, rowNumber, 20, "'Realisasi Bulanan'!T" + sourceRow, budget - annualRealized);
    });
    const databaseEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(databaseSheet, periodicStartRow, databaseEndRow, {
      formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
      currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5).concat([20]),
      percentColumns: [19],
      wrapColumns: [2, 4],
    });
    databaseSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: databaseEndRow, column: 20 },
    };
    const totalRow = databaseEndRow + 1;
    databaseSheet.addRow(['', '', '', 'TOTAL REALISASI PER BULAN', ...Array(16).fill(null)]);
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalMonthly = Array.from({ length: 12 }, (_, month) =>
      categoryRows.reduce((sum, row) => sum + (row.monthly[month] ?? 0), 0),
    );
    const totalRealized = totalMonthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(databaseSheet, totalRow, 5, 'SUM(E' + periodicStartRow + ':E' + databaseEndRow + ')', totalBudget);
    totalMonthly.forEach((amount, month) => {
      const column = 6 + month;
      const columnName = String.fromCharCode(64 + column);
      setFormula(databaseSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + databaseEndRow + ')', amount);
    });
    setFormula(databaseSheet, totalRow, 18, 'SUM(R' + periodicStartRow + ':R' + databaseEndRow + ')', totalRealized);
    setFormula(databaseSheet, totalRow, 19, 'IFERROR(R' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(databaseSheet, totalRow, 20, 'E' + totalRow + '-R' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(databaseSheet, totalRow, 20);
  } else {
    databaseSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk ditampilkan.', ...Array(16).fill('')]);
  }

  if (data.logs?.length) {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Riwayat yang tersedia pada workspace saat file diekspor.',
      ['Waktu', 'Pengguna', 'Aksi', 'Ringkasan', 'ID kegiatan'],
      [22, 24, 24, 70, 24],
    );
    data.logs.forEach((log) => logSheet.addRow([log.occurredAt, log.actor, log.action, log.summary, log.activityId ?? '']));
    styleRows(logSheet, FIRST_DATA_ROW, FIRST_DATA_ROW + data.logs.length - 1, { wrapColumns: [4] });
    addFilter(logSheet, 5, FIRST_DATA_ROW + data.logs.length - 1);
  } else {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Belum ada catatan aktivitas pada workspace saat file diekspor.',
      ['Keterangan'],
      [100],
    );
    logSheet.addRow(['Belum ada riwayat aktivitas yang dapat diekspor.']);
  }

  // Keep currency cells visually consistent and make summary input/result colors easy to identify.
  summary.getCell('B5').numFmt = numberFormat;
  summary.getCell('D5').numFmt = numberFormat;
  summary.getCell('F5').numFmt = currencyFormat;
  summary.getCell('H5').numFmt = currencyFormat;
  summary.getCell('J5').numFmt = currencyFormat;
  summary.getRow(5).height = 30;
  summary.getRow(5).eachCell((cell) => {
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.font = { name: 'Aptos', size: 11, bold: true, color: { argb: palette.greenText } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
  });

  for (const sheet of workbook.worksheets) {
    sheet.views = (sheet.views ?? []).map((view) => ({ ...view, showGridLines: false, zoomScale: view.zoomScale ?? 90 }));
    if (!sheet.properties.tabColor) sheet.properties.tabColor = { argb: palette.blueText };
    sheet.headerFooter = {
      oddFooter: '&LRealiTrack | Laporan anggaran dan realisasi&RHalaman &P dari &N',
    };
  }

  const output = await workbook.xlsx.writeBuffer();
  return new Uint8Array(output);
}
 + FIRST_DATA_ROW + ':$A
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Riwayat yang tersedia pada workspace saat file diekspor.',
      ['Waktu', 'Pengguna', 'Aksi', 'Ringkasan', 'ID kegiatan'],
      [22, 24, 24, 70, 24],
    );
    data.logs.forEach((log) => logSheet.addRow([log.occurredAt, log.actor, log.action, log.summary, log.activityId ?? '']));
    styleRows(logSheet, FIRST_DATA_ROW, FIRST_DATA_ROW + data.logs.length - 1, { wrapColumns: [4] });
    addFilter(logSheet, 5, FIRST_DATA_ROW + data.logs.length - 1);
  } else {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Belum ada catatan aktivitas pada workspace saat file diekspor.',
      ['Keterangan'],
      [100],
    );
    logSheet.addRow(['Belum ada riwayat aktivitas yang dapat diekspor.']);
  }

  // Keep currency cells visually consistent and make summary input/result colors easy to identify.
  summary.getCell('B5').numFmt = numberFormat;
  summary.getCell('D5').numFmt = numberFormat;
  summary.getCell('F5').numFmt = currencyFormat;
  summary.getCell('H5').numFmt = currencyFormat;
  summary.getCell('J5').numFmt = currencyFormat;
  summary.getRow(5).height = 30;
  summary.getRow(5).eachCell((cell) => {
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.font = { name: 'Aptos', size: 11, bold: true, color: { argb: palette.greenText } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
  });

  for (const sheet of workbook.worksheets) {
    sheet.views = (sheet.views ?? []).map((view) => ({ ...view, showGridLines: false, zoomScale: view.zoomScale ?? 90 }));
    if (!sheet.properties.tabColor) sheet.properties.tabColor = { argb: palette.blueText };
    sheet.headerFooter = {
      oddFooter: '&LRealiTrack | Laporan anggaran dan realisasi&RHalaman &P dari &N',
    };
  }

  const output = await workbook.xlsx.writeBuffer();
  return new Uint8Array(output);
}
 + trendStartRow + ':$B
  summary.views = [{ state: 'frozen', ySplit: 8, showGridLines: false, zoomScale: 90 }];
  summary.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };

  const activitySheet = createDataSheet(
    workbook,
    'Data Kegiatan',
    'DATA KEGIATAN',
    'Satu baris untuk setiap kegiatan. Kolom hasil dihitung otomatis dari rincian anggaran, transaksi, dan realisasi bulanan.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Program', 'Sumber dana', 'Unit kerja', 'Lokasi', 'Status', 'Jumlah komponen', 'Pagu', 'Realisasi', 'Sisa', 'Serapan', 'Progres fisik'],
    [20, 10, 36, 34, 18, 22, 26, 14, 15, 18, 18, 18, 13, 14],
  );
  data.activities.forEach((activity, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    const metrics = metricsByActivity.get(activity.id) ?? activityMetrics(activity, categories);
    activitySheet.addRow([activity.code, activity.fiscalYear, activity.name, activity.program, activity.fundingSource, activity.unit, activity.location, activity.status, null, null, null, null, null, null]);
    setFormula(activitySheet, rowNumber, 9, `COUNTIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber})`, activity.items.length);
    setFormula(activitySheet, rowNumber, 10, `SUMIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd})`, metrics.budget);
    setFormula(activitySheet, rowNumber, 11, `SUMIF('Realisasi Bulanan'!$A$${monthlyStart}:$A$${monthlyEnd},A${rowNumber},'Realisasi Bulanan'!$R$${monthlyStart}:$R$${monthlyEnd})`, metrics.realized);
    setFormula(activitySheet, rowNumber, 12, `J${rowNumber}-K${rowNumber}`, metrics.remaining);
    setFormula(activitySheet, rowNumber, 13, `IFERROR(K${rowNumber}/J${rowNumber},0)`, metrics.financialRate / 100);
    setFormula(activitySheet, rowNumber, 14, `IFERROR(AVERAGEIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$Q$${itemStart}:$Q$${itemEnd}),0)`, metrics.physicalRate / 100);
  });
  styleRows(activitySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + data.activities.length - 1), {
    formulaColumns: [9, 10, 11, 12, 13, 14],
    currencyColumns: [10, 11, 12],
    percentColumns: [13, 14],
    wrapColumns: [3, 4, 7],
  });
  addFilter(activitySheet, 14, FIRST_DATA_ROW + data.activities.length - 1);

  const detailSheet = createDataSheet(
    workbook,
    'Rincian Anggaran',
    'RINCIAN ANGGARAN PER KOMPONEN',
    'Pagu, volume realisasi, realisasi pembelian, sisa pagu, dan progres fisik memakai rumus Excel.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Unit kerja', 'Kategori', 'ID komponen', 'Kode barang', 'Nama komponen', 'Spesifikasi', 'Volume rencana', 'Satuan', 'Harga satuan', 'Pagu', 'Volume realisasi', 'Realisasi pembelian', 'Sisa pagu', 'Progres fisik', 'Permasalahan', 'Tindak lanjut'],
    [20, 10, 34, 20, 24, 20, 16, 34, 30, 14, 12, 17, 18, 16, 19, 18, 14, 30, 30],
  );
  items.forEach(({ activity, item }) => {
    const rowNumber = detailSheet.rowCount + 1;
    detailSheet.addRow([
      activity.code, activity.fiscalYear, activity.name, activity.unit,
      categories.find((category) => category.id === item.categoryId)?.name ?? item.categoryId,
      item.id, item.itemCode ?? '', item.name, item.specifications ?? '',
      item.plannedVolume, item.unit, item.unitPrice, null, null, null, null, null,
      item.issueDescription ?? '', item.followUp ?? '',
    ]);
    const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
    const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
    const itemRange = `'Transaksi Pembelian'!$D$${FIRST_DATA_ROW}:$D$${purchaseEnd}`;
    const quantityRange = `'Transaksi Pembelian'!$H$${FIRST_DATA_ROW}:$H$${purchaseEnd}`;
    const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
    const dateCriteria = `${dateRange},">="&DATE($B${rowNumber},1,1),${dateRange},"<"&DATE($B${rowNumber}+1,1,1)`;
    const countFormula = `COUNTIFS(${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`;
    const manualVolume = itemActualVolume(activity, item);
    setFormula(detailSheet, rowNumber, 13, `J${rowNumber}*L${rowNumber}`, itemBudget(item));
    setFormula(detailSheet, rowNumber, 14, `IF(${countFormula}>0,SUMIFS(${quantityRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria}),${manualVolume})`, manualVolume);
    setFormula(detailSheet, rowNumber, 15, `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`, itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 16, `M${rowNumber}-O${rowNumber}`, itemBudget(item) - itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 17, `IFERROR(N${rowNumber}/J${rowNumber},0)`, item.plannedVolume > 0 ? manualVolume / item.plannedVolume : 0);
  });
  styleRows(detailSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + items.length - 1), {
    inputColumns: [8, 9, 10, 11, 12, 18, 19],
    formulaColumns: [13, 14, 15, 16, 17],
    currencyColumns: [12, 13, 15, 16],
    numberColumns: [10, 14],
    percentColumns: [17],
    wrapColumns: [3, 8, 9, 18, 19],
  });
  addFilter(detailSheet, 19, FIRST_DATA_ROW + items.length - 1);

  categories.forEach((category) => {
    const sheetName = uniqueWorksheetName(workbook, 'Rincian ' + (category.short || category.name));
    const categorySheet = createDataSheet(
      workbook,
      sheetName,
      'RINCIAN BELANJA — ' + category.name.toUpperCase(),
      'Rincian transaksi pembelian untuk kategori ini dari seluruh kegiatan pada workspace.',
      ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Tanggal', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total pembelian', 'Penyedia', 'Nomor bukti', 'Komponen anggaran'],
      [20, 34, 10, 15, 32, 30, 12, 12, 18, 20, 26, 20, 34],
    );
    const categoryPurchases = purchases.filter(({ purchase }) => purchase.categoryId === category.id);
    const firstCategoryRow = FIRST_DATA_ROW;
    const categoryRowCapacity = categoryPurchases.length + TRANSACTION_BUFFER_ROWS;
    const categoryEndRow = firstCategoryRow + categoryRowCapacity - 1;
    const escapedCategoryName = category.name.replace(/"/g, '""');
    const categoryRange = `'Transaksi Pembelian'!$C${FIRST_DATA_ROW}:$C${purchaseEnd}`;
    const aggregateIndex = (rowNumber: number) =>
      `AGGREGATE(15,6,(ROW(${categoryRange})-ROW('Transaksi Pembelian'!$C${FIRST_DATA_ROW})+1)/(${categoryRange}="${escapedCategoryName}"),ROWS($A${FIRST_DATA_ROW}:A${rowNumber}))`;
    const masterValue = (column: string, rowNumber: number) =>
      `IFERROR(INDEX('Transaksi Pembelian'!${column}${FIRST_DATA_ROW}:${column}${purchaseEnd},${aggregateIndex(rowNumber)}),"")`;
    for (let index = 0; index < categoryRowCapacity; index += 1) {
      const rowNumber = categorySheet.rowCount + 1;
      const entry = categoryPurchases[index];
      const linkedItem = entry?.activity.items.find((item) => item.id === entry.purchase.budgetItemId);
      const results: Array<string | number | Date> = entry
        ? [
            entry.activity.code, entry.activity.name, entry.activity.fiscalYear,
            excelDate(entry.purchase.purchaseDate), entry.purchase.name, entry.purchase.specification,
            entry.purchase.quantity, linkedItem?.unit ?? entry.purchase.specification,
            entry.purchase.unitPrice, purchaseAmount(entry.purchase), entry.purchase.supplier,
            entry.purchase.reference, linkedItem?.name ?? '',
          ]
        : Array(13).fill('') as string[];
      categorySheet.addRow(Array(13).fill(null));
      const formulas = [
        masterValue('A', rowNumber),
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$C${FIRST_DATA_ROW}:$C${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$B${FIRST_DATA_ROW}:$B${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        masterValue('B', rowNumber), masterValue('F', rowNumber), masterValue('G', rowNumber),
        masterValue('H', rowNumber), masterValue('I', rowNumber), masterValue('J', rowNumber),
        masterValue('K', rowNumber), masterValue('L', rowNumber), masterValue('M', rowNumber),
        masterValue('E', rowNumber),
      ];
      formulas.forEach((formula, columnIndex) => {
        setFormula(categorySheet, rowNumber, columnIndex + 1, formula, results[columnIndex] ?? '');
      });
    }
    styleRows(categorySheet, firstCategoryRow, categoryEndRow, {
      formulaColumns: Array.from({ length: 13 }, (_, index) => index + 1),
      currencyColumns: [9, 10],
      numberColumns: [7],
      dateColumns: [4],
      wrapColumns: [2, 5, 6, 11, 12, 13],
    });
    addFilter(categorySheet, 13, categoryEndRow);
    const totalRow = categoryEndRow + 1;
    categorySheet.addRow(['', '', '', '', 'TOTAL KATEGORI', '', null, '', '', null, '', '', '']);
    const quantityTotal = categoryPurchases.reduce((sum, entry) => sum + entry.purchase.quantity, 0);
    const purchaseTotal = categoryPurchases.reduce((sum, entry) => sum + purchaseAmount(entry.purchase), 0);
    setFormula(categorySheet, totalRow, 7, `SUM(G${firstCategoryRow}:G${categoryEndRow})`, quantityTotal);
    setFormula(categorySheet, totalRow, 10, `SUM(J${firstCategoryRow}:J${categoryEndRow})`, purchaseTotal);
    styleGroupedTotalRow(categorySheet, totalRow, 13);
  });

  const transactionSheet = createDataSheet(
    workbook,
    'Transaksi Pembelian',
    'TRANSAKSI PEMBELIAN',
    `Input transaksi aktual. Baris kuning disiapkan untuk penambahan transaksi; total dihitung otomatis. ${TRANSACTION_BUFFER_ROWS} baris input tambahan tersedia.`,
    ['Kode kegiatan', 'Tanggal', 'Kategori', 'ID komponen', 'Nama komponen', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total', 'Penyedia', 'Nomor bukti', 'Catatan'],
    [20, 14, 22, 20, 30, 30, 30, 12, 12, 18, 18, 26, 20, 30],
  );
  for (let index = 0; index < purchaseRowCount; index += 1) {
    const entry = purchases[index];
    const rowNumber = FIRST_DATA_ROW + index;
    if (entry) {
      const { activity, purchase } = entry;
      const linkedItem = activity.items.find((item) => item.id === purchase.budgetItemId);
      transactionSheet.addRow([
        activity.code, excelDate(purchase.purchaseDate),
        categories.find((category) => category.id === purchase.categoryId)?.name ?? purchase.categoryId,
        purchase.budgetItemId, linkedItem?.name ?? '', purchase.name,
        purchase.specification, purchase.quantity, linkedItem?.unit ?? '', purchase.unitPrice,
        null, purchase.supplier, purchase.reference, purchase.notes,
      ]);
    } else {
      transactionSheet.addRow(Array(14).fill(null));
    }
    if (!entry || entry.purchase.budgetItemId) {
      const itemRange = `'Rincian Anggaran'!$F${itemStart}:$F${itemEnd}`;
      const lookup = (sourceColumn: string) => `IFERROR(INDEX('Rincian Anggaran'!${sourceColumn}${itemStart}:${sourceColumn}${itemEnd},MATCH($D${rowNumber},${itemRange},0)),"")`;
      setFormula(transactionSheet, rowNumber, 3, `IF($D${rowNumber}="","",${lookup('E')})`, entry ? categories.find((category) => category.id === entry.purchase.categoryId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 5, `IF($D${rowNumber}="","",${lookup('H')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 9, `IF($D${rowNumber}="","",${lookup('K')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.unit ?? '' : '');
    }
    setFormula(transactionSheet, rowNumber, 11, `IF(OR(H${rowNumber}="",H${rowNumber}<=0,J${rowNumber}=""),"",H${rowNumber}*J${rowNumber})`, entry ? purchaseAmount(entry.purchase) : '');
  }
  styleRows(transactionSheet, FIRST_DATA_ROW, purchaseEnd, {
    inputColumns: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 12, 13, 14],
    formulaColumns: [11],
    currencyColumns: [10, 11],
    numberColumns: [8],
    dateColumns: [2],
    wrapColumns: [5, 6, 7, 14],
  });
  for (let row = FIRST_DATA_ROW; row <= purchaseEnd; row += 1) {
    transactionSheet.getCell(row, 2).dataValidation = { type: 'date', operator: 'greaterThan', formulae: ['DATE(2000,1,1)'], allowBlank: true };
    transactionSheet.getCell(row, 8).dataValidation = { type: 'decimal', operator: 'greaterThan', formulae: [0], allowBlank: true };
    transactionSheet.getCell(row, 10).dataValidation = { type: 'decimal', operator: 'greaterThanOrEqual', formulae: [0], allowBlank: true };
  }
  addFilter(transactionSheet, 14, purchaseEnd);

  const inputSheet = createDataSheet(
    workbook,
    'Input Bulanan',
    'INPUT REALISASI BULANAN',
    'Nilai manual dari workspace. Jika transaksi pembelian tersedia pada kategori dan bulan yang sama, nilai transaksi akan dipakai oleh Realisasi Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember', 'Catatan'],
    [20, 34, 10, 24, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 28],
  );
  categoryRows.forEach(({ activity, category }) => {
    const fallback = activity.manualMonthlyRealization?.[category.id] ?? activity.monthlyRealization[category.id] ?? Array(12).fill(0);
    inputSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      ...Array.from({ length: 12 }, (_, month) => Number(fallback[month] ?? 0)), '',
    ]);
  });
  styleRows(inputSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    inputColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    wrapColumns: [2, 4],
  });
  addFilter(inputSheet, 17, FIRST_DATA_ROW + categoryRows.length - 1);

  const monthlySheet = createDataSheet(
    workbook,
    'Realisasi Bulanan',
    'REALISASI KEUANGAN BULANAN',
    'Rumus mengutamakan transaksi aktual pada bulan dan kategori terkait; jika tidak ada transaksi, rumus mengambil Input Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Pagu', ...Array.from({ length: 12 }, (_, month) => formatMonth(month)), 'Total setahun', 'Serapan', 'Sisa'],
    [20, 34, 10, 24, 18, ...Array(12).fill(16), 18, 13, 18],
  );
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    monthlySheet.addRow([activity.code, activity.name, activity.fiscalYear, category.name, null, ...Array(12).fill(null), null, null, null]);
    const detailCode = `'Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd}`;
    const detailCategory = `'Rincian Anggaran'!$E$${itemStart}:$E$${itemEnd}`;
    const detailBudget = `'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd}`;
    setFormula(monthlySheet, rowNumber, 5, `SUMIFS(${detailBudget},${detailCode},$A${rowNumber},${detailCategory},$D${rowNumber})`, budget);
    for (let month = 0; month < 12; month += 1) {
      const monthColumn = 6 + month;
      const inputColumn = 5 + month;
      const excelColumn = String.fromCharCode(64 + inputColumn);
      const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
      const categoryRange = `'Transaksi Pembelian'!$C$${FIRST_DATA_ROW}:$C$${purchaseEnd}`;
      const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
      const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
      const startDate = `DATE($C${rowNumber},${month + 1},1)`;
      const endDate = `EDATE(${startDate},1)`;
      const quantityRange = `'Transaksi Pembelian'!$H${FIRST_DATA_ROW}:$H${purchaseEnd}`;
      const count = `COUNTIFS(${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      const total = `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      setFormula(monthlySheet, rowNumber, monthColumn, `IF(${count}>0,${total},'Input Bulanan'!${excelColumn}${rowNumber})`, monthly[month] ?? 0);
    }
    setFormula(monthlySheet, rowNumber, 18, `SUM(F${rowNumber}:Q${rowNumber})`, monthly.reduce((sum, amount) => sum + amount, 0));
    const rate = budget > 0 ? monthly.reduce((sum, amount) => sum + amount, 0) / budget : 0;
    setFormula(monthlySheet, rowNumber, 19, `IFERROR(R${rowNumber}/E${rowNumber},0)`, rate);
    setFormula(monthlySheet, rowNumber, 20, `E${rowNumber}-R${rowNumber}`, budget - monthly.reduce((sum, amount) => sum + amount, 0));
  });
  styleRows(monthlySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5),
    percentColumns: [19],
    wrapColumns: [2, 4],
  });
  addFilter(monthlySheet, 20, FIRST_DATA_ROW + categoryRows.length - 1);

  const periodicHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    'Triwulan I (Jan–Mar)', 'Triwulan II (Apr–Jun)', 'Triwulan III (Jul–Sep)', 'Triwulan IV (Okt–Des)',
    'Semester I (Jan–Jun)', 'Semester II (Jul–Des)',
    'Total 1 tahun (Jan–Des)', 'Serapan 1 tahun (%)', 'Sisa anggaran 1 tahun (Rp)',
  ];
  const periodicSheet = createGroupedDataSheet(
    workbook,
    'Rekapitulasi 3-6-12 Bulan',
    'REKAPITULASI REALISASI KEUANGAN BERKALA',
    'Rekap Triwulan (3 bulan), Semester (6 bulan), dan Tahunan (12 bulan). Semua angka ditarik dari Database Bulanan/Realisasi Bulanan.',
    periodicHeaders,
    [20, 34, 10, 24, 20, 19, 19, 19, 19, 19, 19, 20, 15, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'PERHITUNGAN SETIAP 3 BULAN (TRIWULAN)', start: 6, end: 9 },
      { label: 'PERHITUNGAN SETIAP 6 BULAN (SEMESTER)', start: 10, end: 11 },
      { label: 'PERHITUNGAN 1 TAHUN (TAHUNAN)', start: 12, end: 14 },
    ],
  );
  const periodicStartRow = 6;
  const monthlyColumnNames = Array.from({ length: 12 }, (_, month) => String.fromCharCode(70 + month));
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = periodicStartRow + index;
    const sourceRow = FIRST_DATA_ROW + index;
    periodicSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      null, null, null, null, null, null, null, null, null, null,
    ]);
    setFormula(periodicSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
    const quarterRanges = [
      [0, 2], [3, 5], [6, 8], [9, 11],
    ] as const;
    const quarterTotals = quarterRanges.map(([start, end]) =>
      monthly.slice(start, end + 1).reduce((sum, amount) => sum + amount, 0),
    );
    quarterRanges.forEach(([start, end], quarter) => {
      const firstColumn = monthlyColumnNames[start]!;
      const lastColumn = monthlyColumnNames[end]!;
      setFormula(
        periodicSheet,
        rowNumber,
        6 + quarter,
        "SUM('Realisasi Bulanan'!" + firstColumn + sourceRow + ':' + lastColumn + sourceRow + ')',
        quarterTotals[quarter]!,
      );
    });
    const semesterOne = monthly.slice(0, 6).reduce((sum, amount) => sum + amount, 0);
    const semesterTwo = monthly.slice(6, 12).reduce((sum, amount) => sum + amount, 0);
    const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(periodicSheet, rowNumber, 10, 'SUM(F' + rowNumber + ':G' + rowNumber + ')', semesterOne);
    setFormula(periodicSheet, rowNumber, 11, 'SUM(H' + rowNumber + ':I' + rowNumber + ')', semesterTwo);
    setFormula(periodicSheet, rowNumber, 12, 'SUM(F' + rowNumber + ':I' + rowNumber + ')', annualRealized);
    setFormula(periodicSheet, rowNumber, 13, 'IFERROR(L' + rowNumber + '/E' + rowNumber + ',0)', budget > 0 ? annualRealized / budget : 0);
    setFormula(periodicSheet, rowNumber, 14, 'E' + rowNumber + '-L' + rowNumber, budget - annualRealized);
  });
  if (categoryRows.length > 0) {
    const periodicEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(periodicSheet, periodicStartRow, periodicEndRow, {
      formulaColumns: Array.from({ length: 10 }, (_, index) => index + 5),
      currencyColumns: [5, 6, 7, 8, 9, 10, 11, 12, 14],
      percentColumns: [13],
      wrapColumns: [2, 4],
    });
    periodicSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: periodicEndRow, column: 14 },
    };
    const totalRow = periodicEndRow + 1;
    periodicSheet.addRow(['', '', '', 'TOTAL KESELURUHAN', ...Array(10).fill(null)]);
    for (let column = 5; column <= 12; column += 1) {
      const columnName = String.fromCharCode(64 + column);
      const total = column === 5
        ? categoryRows.reduce((sum, row) => sum + row.budget, 0)
        : column === 6 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 3).reduce((a, b) => a + b, 0), 0)
        : column === 7 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(3, 6).reduce((a, b) => a + b, 0), 0)
        : column === 8 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 9).reduce((a, b) => a + b, 0), 0)
        : column === 9 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(9, 12).reduce((a, b) => a + b, 0), 0)
        : column === 10 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 6).reduce((a, b) => a + b, 0), 0)
        : column === 11 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 12).reduce((a, b) => a + b, 0), 0)
        : categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
      setFormula(periodicSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + periodicEndRow + ')', total);
    }
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalRealized = categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
    setFormula(periodicSheet, totalRow, 13, 'IFERROR(L' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(periodicSheet, totalRow, 14, 'E' + totalRow + '-L' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(periodicSheet, totalRow, 14);
  } else {
    periodicSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk direkap.', ...Array(10).fill('')]);
  }

  const monthNames = Array.from({ length: 12 }, (_, month) => formatMonth(month));
  const databaseHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    ...monthNames, 'Total 1 tahun (Rp)', 'Serapan 1 tahun (%)', 'Sisa anggaran (Rp)',
  ];
  const databaseSheet = createGroupedDataSheet(
    workbook,
    'Database Bulanan',
    'DATABASE REALISASI KEUANGAN BULANAN (JANUARI–DESEMBER)',
    'Setiap baris menunjukkan satu kategori dalam satu kegiatan. Nilai bulan, total tahunan, serapan, dan sisa terhubung dengan lembar Realisasi Bulanan.',
    databaseHeaders,
    [20, 34, 10, 24, 21, ...Array(12).fill(15), 20, 16, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'REALISASI PER BULAN', start: 6, end: 17 },
      { label: 'REKAPITULASI TAHUNAN', start: 18, end: 20 },
    ],
  );
  if (categoryRows.length > 0) {
    categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
      const rowNumber = periodicStartRow + index;
      const sourceRow = FIRST_DATA_ROW + index;
      databaseSheet.addRow([
        activity.code, activity.name, activity.fiscalYear, category.name,
        null, ...Array(12).fill(null), null, null, null,
      ]);
      setFormula(databaseSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
      for (let month = 0; month < 12; month += 1) {
        const sourceColumn = String.fromCharCode(70 + month);
        setFormula(databaseSheet, rowNumber, 6 + month, "'Realisasi Bulanan'!" + sourceColumn + sourceRow, monthly[month] ?? 0);
      }
      const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
      setFormula(databaseSheet, rowNumber, 18, "'Realisasi Bulanan'!R" + sourceRow, annualRealized);
      setFormula(databaseSheet, rowNumber, 19, "'Realisasi Bulanan'!S" + sourceRow, budget > 0 ? annualRealized / budget : 0);
      setFormula(databaseSheet, rowNumber, 20, "'Realisasi Bulanan'!T" + sourceRow, budget - annualRealized);
    });
    const databaseEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(databaseSheet, periodicStartRow, databaseEndRow, {
      formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
      currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5).concat([20]),
      percentColumns: [19],
      wrapColumns: [2, 4],
    });
    databaseSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: databaseEndRow, column: 20 },
    };
    const totalRow = databaseEndRow + 1;
    databaseSheet.addRow(['', '', '', 'TOTAL REALISASI PER BULAN', ...Array(16).fill(null)]);
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalMonthly = Array.from({ length: 12 }, (_, month) =>
      categoryRows.reduce((sum, row) => sum + (row.monthly[month] ?? 0), 0),
    );
    const totalRealized = totalMonthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(databaseSheet, totalRow, 5, 'SUM(E' + periodicStartRow + ':E' + databaseEndRow + ')', totalBudget);
    totalMonthly.forEach((amount, month) => {
      const column = 6 + month;
      const columnName = String.fromCharCode(64 + column);
      setFormula(databaseSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + databaseEndRow + ')', amount);
    });
    setFormula(databaseSheet, totalRow, 18, 'SUM(R' + periodicStartRow + ':R' + databaseEndRow + ')', totalRealized);
    setFormula(databaseSheet, totalRow, 19, 'IFERROR(R' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(databaseSheet, totalRow, 20, 'E' + totalRow + '-R' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(databaseSheet, totalRow, 20);
  } else {
    databaseSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk ditampilkan.', ...Array(16).fill('')]);
  }

  if (data.logs?.length) {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Riwayat yang tersedia pada workspace saat file diekspor.',
      ['Waktu', 'Pengguna', 'Aksi', 'Ringkasan', 'ID kegiatan'],
      [22, 24, 24, 70, 24],
    );
    data.logs.forEach((log) => logSheet.addRow([log.occurredAt, log.actor, log.action, log.summary, log.activityId ?? '']));
    styleRows(logSheet, FIRST_DATA_ROW, FIRST_DATA_ROW + data.logs.length - 1, { wrapColumns: [4] });
    addFilter(logSheet, 5, FIRST_DATA_ROW + data.logs.length - 1);
  } else {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Belum ada catatan aktivitas pada workspace saat file diekspor.',
      ['Keterangan'],
      [100],
    );
    logSheet.addRow(['Belum ada riwayat aktivitas yang dapat diekspor.']);
  }

  // Keep currency cells visually consistent and make summary input/result colors easy to identify.
  summary.getCell('B5').numFmt = numberFormat;
  summary.getCell('D5').numFmt = numberFormat;
  summary.getCell('F5').numFmt = currencyFormat;
  summary.getCell('H5').numFmt = currencyFormat;
  summary.getCell('J5').numFmt = currencyFormat;
  summary.getRow(5).height = 30;
  summary.getRow(5).eachCell((cell) => {
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.font = { name: 'Aptos', size: 11, bold: true, color: { argb: palette.greenText } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
  });

  for (const sheet of workbook.worksheets) {
    sheet.views = (sheet.views ?? []).map((view) => ({ ...view, showGridLines: false, zoomScale: view.zoomScale ?? 90 }));
    if (!sheet.properties.tabColor) sheet.properties.tabColor = { argb: palette.blueText };
    sheet.headerFooter = {
      oddFooter: '&LRealiTrack | Laporan anggaran dan realisasi&RHalaman &P dari &N',
    };
  }

  const output = await workbook.xlsx.writeBuffer();
  return new Uint8Array(output);
}
 + trendEndRow + '),0)*24,0))',
      result: '■'.repeat(Math.max(0, Math.round((amount / Math.max(1, ...trendValues)) * 24))),
    };
    summary.getCell(rowNumber, 3).font = { name: 'Aptos', size: 10, bold: true, color: { argb: palette.teal } };
    summary.getCell(rowNumber, 1).font = { name: 'Aptos', size: 9, color: { argb: palette.ink } };
  });
  summary.views = [{ state: 'frozen', ySplit: 8, showGridLines: false, zoomScale: 90 }];
  summary.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };

  const activitySheet = createDataSheet(
    workbook,
    'Data Kegiatan',
    'DATA KEGIATAN',
    'Satu baris untuk setiap kegiatan. Kolom hasil dihitung otomatis dari rincian anggaran, transaksi, dan realisasi bulanan.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Program', 'Sumber dana', 'Unit kerja', 'Lokasi', 'Status', 'Jumlah komponen', 'Pagu', 'Realisasi', 'Sisa', 'Serapan', 'Progres fisik'],
    [20, 10, 36, 34, 18, 22, 26, 14, 15, 18, 18, 18, 13, 14],
  );
  data.activities.forEach((activity, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    const metrics = metricsByActivity.get(activity.id) ?? activityMetrics(activity, categories);
    activitySheet.addRow([activity.code, activity.fiscalYear, activity.name, activity.program, activity.fundingSource, activity.unit, activity.location, activity.status, null, null, null, null, null, null]);
    setFormula(activitySheet, rowNumber, 9, `COUNTIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber})`, activity.items.length);
    setFormula(activitySheet, rowNumber, 10, `SUMIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd})`, metrics.budget);
    setFormula(activitySheet, rowNumber, 11, `SUMIF('Realisasi Bulanan'!$A$${monthlyStart}:$A$${monthlyEnd},A${rowNumber},'Realisasi Bulanan'!$R$${monthlyStart}:$R$${monthlyEnd})`, metrics.realized);
    setFormula(activitySheet, rowNumber, 12, `J${rowNumber}-K${rowNumber}`, metrics.remaining);
    setFormula(activitySheet, rowNumber, 13, `IFERROR(K${rowNumber}/J${rowNumber},0)`, metrics.financialRate / 100);
    setFormula(activitySheet, rowNumber, 14, `IFERROR(AVERAGEIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$Q$${itemStart}:$Q$${itemEnd}),0)`, metrics.physicalRate / 100);
  });
  styleRows(activitySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + data.activities.length - 1), {
    formulaColumns: [9, 10, 11, 12, 13, 14],
    currencyColumns: [10, 11, 12],
    percentColumns: [13, 14],
    wrapColumns: [3, 4, 7],
  });
  addFilter(activitySheet, 14, FIRST_DATA_ROW + data.activities.length - 1);

  const detailSheet = createDataSheet(
    workbook,
    'Rincian Anggaran',
    'RINCIAN ANGGARAN PER KOMPONEN',
    'Pagu, volume realisasi, realisasi pembelian, sisa pagu, dan progres fisik memakai rumus Excel.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Unit kerja', 'Kategori', 'ID komponen', 'Kode barang', 'Nama komponen', 'Spesifikasi', 'Volume rencana', 'Satuan', 'Harga satuan', 'Pagu', 'Volume realisasi', 'Realisasi pembelian', 'Sisa pagu', 'Progres fisik', 'Permasalahan', 'Tindak lanjut'],
    [20, 10, 34, 20, 24, 20, 16, 34, 30, 14, 12, 17, 18, 16, 19, 18, 14, 30, 30],
  );
  items.forEach(({ activity, item }) => {
    const rowNumber = detailSheet.rowCount + 1;
    detailSheet.addRow([
      activity.code, activity.fiscalYear, activity.name, activity.unit,
      categories.find((category) => category.id === item.categoryId)?.name ?? item.categoryId,
      item.id, item.itemCode ?? '', item.name, item.specifications ?? '',
      item.plannedVolume, item.unit, item.unitPrice, null, null, null, null, null,
      item.issueDescription ?? '', item.followUp ?? '',
    ]);
    const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
    const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
    const itemRange = `'Transaksi Pembelian'!$D$${FIRST_DATA_ROW}:$D$${purchaseEnd}`;
    const quantityRange = `'Transaksi Pembelian'!$H$${FIRST_DATA_ROW}:$H$${purchaseEnd}`;
    const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
    const dateCriteria = `${dateRange},">="&DATE($B${rowNumber},1,1),${dateRange},"<"&DATE($B${rowNumber}+1,1,1)`;
    const countFormula = `COUNTIFS(${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`;
    const manualVolume = itemActualVolume(activity, item);
    setFormula(detailSheet, rowNumber, 13, `J${rowNumber}*L${rowNumber}`, itemBudget(item));
    setFormula(detailSheet, rowNumber, 14, `IF(${countFormula}>0,SUMIFS(${quantityRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria}),${manualVolume})`, manualVolume);
    setFormula(detailSheet, rowNumber, 15, `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`, itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 16, `M${rowNumber}-O${rowNumber}`, itemBudget(item) - itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 17, `IFERROR(N${rowNumber}/J${rowNumber},0)`, item.plannedVolume > 0 ? manualVolume / item.plannedVolume : 0);
  });
  styleRows(detailSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + items.length - 1), {
    inputColumns: [8, 9, 10, 11, 12, 18, 19],
    formulaColumns: [13, 14, 15, 16, 17],
    currencyColumns: [12, 13, 15, 16],
    numberColumns: [10, 14],
    percentColumns: [17],
    wrapColumns: [3, 8, 9, 18, 19],
  });
  addFilter(detailSheet, 19, FIRST_DATA_ROW + items.length - 1);

  categories.forEach((category) => {
    const sheetName = uniqueWorksheetName(workbook, 'Rincian ' + (category.short || category.name));
    const categorySheet = createDataSheet(
      workbook,
      sheetName,
      'RINCIAN BELANJA — ' + category.name.toUpperCase(),
      'Rincian transaksi pembelian untuk kategori ini dari seluruh kegiatan pada workspace.',
      ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Tanggal', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total pembelian', 'Penyedia', 'Nomor bukti', 'Komponen anggaran'],
      [20, 34, 10, 15, 32, 30, 12, 12, 18, 20, 26, 20, 34],
    );
    const categoryPurchases = purchases.filter(({ purchase }) => purchase.categoryId === category.id);
    const firstCategoryRow = FIRST_DATA_ROW;
    const categoryRowCapacity = categoryPurchases.length + TRANSACTION_BUFFER_ROWS;
    const categoryEndRow = firstCategoryRow + categoryRowCapacity - 1;
    const escapedCategoryName = category.name.replace(/"/g, '""');
    const categoryRange = `'Transaksi Pembelian'!$C${FIRST_DATA_ROW}:$C${purchaseEnd}`;
    const aggregateIndex = (rowNumber: number) =>
      `AGGREGATE(15,6,(ROW(${categoryRange})-ROW('Transaksi Pembelian'!$C${FIRST_DATA_ROW})+1)/(${categoryRange}="${escapedCategoryName}"),ROWS($A${FIRST_DATA_ROW}:A${rowNumber}))`;
    const masterValue = (column: string, rowNumber: number) =>
      `IFERROR(INDEX('Transaksi Pembelian'!${column}${FIRST_DATA_ROW}:${column}${purchaseEnd},${aggregateIndex(rowNumber)}),"")`;
    for (let index = 0; index < categoryRowCapacity; index += 1) {
      const rowNumber = categorySheet.rowCount + 1;
      const entry = categoryPurchases[index];
      const linkedItem = entry?.activity.items.find((item) => item.id === entry.purchase.budgetItemId);
      const results: Array<string | number | Date> = entry
        ? [
            entry.activity.code, entry.activity.name, entry.activity.fiscalYear,
            excelDate(entry.purchase.purchaseDate), entry.purchase.name, entry.purchase.specification,
            entry.purchase.quantity, linkedItem?.unit ?? entry.purchase.specification,
            entry.purchase.unitPrice, purchaseAmount(entry.purchase), entry.purchase.supplier,
            entry.purchase.reference, linkedItem?.name ?? '',
          ]
        : Array(13).fill('') as string[];
      categorySheet.addRow(Array(13).fill(null));
      const formulas = [
        masterValue('A', rowNumber),
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$C${FIRST_DATA_ROW}:$C${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$B${FIRST_DATA_ROW}:$B${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        masterValue('B', rowNumber), masterValue('F', rowNumber), masterValue('G', rowNumber),
        masterValue('H', rowNumber), masterValue('I', rowNumber), masterValue('J', rowNumber),
        masterValue('K', rowNumber), masterValue('L', rowNumber), masterValue('M', rowNumber),
        masterValue('E', rowNumber),
      ];
      formulas.forEach((formula, columnIndex) => {
        setFormula(categorySheet, rowNumber, columnIndex + 1, formula, results[columnIndex] ?? '');
      });
    }
    styleRows(categorySheet, firstCategoryRow, categoryEndRow, {
      formulaColumns: Array.from({ length: 13 }, (_, index) => index + 1),
      currencyColumns: [9, 10],
      numberColumns: [7],
      dateColumns: [4],
      wrapColumns: [2, 5, 6, 11, 12, 13],
    });
    addFilter(categorySheet, 13, categoryEndRow);
    const totalRow = categoryEndRow + 1;
    categorySheet.addRow(['', '', '', '', 'TOTAL KATEGORI', '', null, '', '', null, '', '', '']);
    const quantityTotal = categoryPurchases.reduce((sum, entry) => sum + entry.purchase.quantity, 0);
    const purchaseTotal = categoryPurchases.reduce((sum, entry) => sum + purchaseAmount(entry.purchase), 0);
    setFormula(categorySheet, totalRow, 7, `SUM(G${firstCategoryRow}:G${categoryEndRow})`, quantityTotal);
    setFormula(categorySheet, totalRow, 10, `SUM(J${firstCategoryRow}:J${categoryEndRow})`, purchaseTotal);
    styleGroupedTotalRow(categorySheet, totalRow, 13);
  });

  const transactionSheet = createDataSheet(
    workbook,
    'Transaksi Pembelian',
    'TRANSAKSI PEMBELIAN',
    `Input transaksi aktual. Baris kuning disiapkan untuk penambahan transaksi; total dihitung otomatis. ${TRANSACTION_BUFFER_ROWS} baris input tambahan tersedia.`,
    ['Kode kegiatan', 'Tanggal', 'Kategori', 'ID komponen', 'Nama komponen', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total', 'Penyedia', 'Nomor bukti', 'Catatan'],
    [20, 14, 22, 20, 30, 30, 30, 12, 12, 18, 18, 26, 20, 30],
  );
  for (let index = 0; index < purchaseRowCount; index += 1) {
    const entry = purchases[index];
    const rowNumber = FIRST_DATA_ROW + index;
    if (entry) {
      const { activity, purchase } = entry;
      const linkedItem = activity.items.find((item) => item.id === purchase.budgetItemId);
      transactionSheet.addRow([
        activity.code, excelDate(purchase.purchaseDate),
        categories.find((category) => category.id === purchase.categoryId)?.name ?? purchase.categoryId,
        purchase.budgetItemId, linkedItem?.name ?? '', purchase.name,
        purchase.specification, purchase.quantity, linkedItem?.unit ?? '', purchase.unitPrice,
        null, purchase.supplier, purchase.reference, purchase.notes,
      ]);
    } else {
      transactionSheet.addRow(Array(14).fill(null));
    }
    if (!entry || entry.purchase.budgetItemId) {
      const itemRange = `'Rincian Anggaran'!$F${itemStart}:$F${itemEnd}`;
      const lookup = (sourceColumn: string) => `IFERROR(INDEX('Rincian Anggaran'!${sourceColumn}${itemStart}:${sourceColumn}${itemEnd},MATCH($D${rowNumber},${itemRange},0)),"")`;
      setFormula(transactionSheet, rowNumber, 3, `IF($D${rowNumber}="","",${lookup('E')})`, entry ? categories.find((category) => category.id === entry.purchase.categoryId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 5, `IF($D${rowNumber}="","",${lookup('H')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 9, `IF($D${rowNumber}="","",${lookup('K')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.unit ?? '' : '');
    }
    setFormula(transactionSheet, rowNumber, 11, `IF(OR(H${rowNumber}="",H${rowNumber}<=0,J${rowNumber}=""),"",H${rowNumber}*J${rowNumber})`, entry ? purchaseAmount(entry.purchase) : '');
  }
  styleRows(transactionSheet, FIRST_DATA_ROW, purchaseEnd, {
    inputColumns: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 12, 13, 14],
    formulaColumns: [11],
    currencyColumns: [10, 11],
    numberColumns: [8],
    dateColumns: [2],
    wrapColumns: [5, 6, 7, 14],
  });
  for (let row = FIRST_DATA_ROW; row <= purchaseEnd; row += 1) {
    transactionSheet.getCell(row, 2).dataValidation = { type: 'date', operator: 'greaterThan', formulae: ['DATE(2000,1,1)'], allowBlank: true };
    transactionSheet.getCell(row, 8).dataValidation = { type: 'decimal', operator: 'greaterThan', formulae: [0], allowBlank: true };
    transactionSheet.getCell(row, 10).dataValidation = { type: 'decimal', operator: 'greaterThanOrEqual', formulae: [0], allowBlank: true };
  }
  addFilter(transactionSheet, 14, purchaseEnd);

  const inputSheet = createDataSheet(
    workbook,
    'Input Bulanan',
    'INPUT REALISASI BULANAN',
    'Nilai manual dari workspace. Jika transaksi pembelian tersedia pada kategori dan bulan yang sama, nilai transaksi akan dipakai oleh Realisasi Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember', 'Catatan'],
    [20, 34, 10, 24, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 28],
  );
  categoryRows.forEach(({ activity, category }) => {
    const fallback = activity.manualMonthlyRealization?.[category.id] ?? activity.monthlyRealization[category.id] ?? Array(12).fill(0);
    inputSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      ...Array.from({ length: 12 }, (_, month) => Number(fallback[month] ?? 0)), '',
    ]);
  });
  styleRows(inputSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    inputColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    wrapColumns: [2, 4],
  });
  addFilter(inputSheet, 17, FIRST_DATA_ROW + categoryRows.length - 1);

  const monthlySheet = createDataSheet(
    workbook,
    'Realisasi Bulanan',
    'REALISASI KEUANGAN BULANAN',
    'Rumus mengutamakan transaksi aktual pada bulan dan kategori terkait; jika tidak ada transaksi, rumus mengambil Input Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Pagu', ...Array.from({ length: 12 }, (_, month) => formatMonth(month)), 'Total setahun', 'Serapan', 'Sisa'],
    [20, 34, 10, 24, 18, ...Array(12).fill(16), 18, 13, 18],
  );
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    monthlySheet.addRow([activity.code, activity.name, activity.fiscalYear, category.name, null, ...Array(12).fill(null), null, null, null]);
    const detailCode = `'Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd}`;
    const detailCategory = `'Rincian Anggaran'!$E$${itemStart}:$E$${itemEnd}`;
    const detailBudget = `'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd}`;
    setFormula(monthlySheet, rowNumber, 5, `SUMIFS(${detailBudget},${detailCode},$A${rowNumber},${detailCategory},$D${rowNumber})`, budget);
    for (let month = 0; month < 12; month += 1) {
      const monthColumn = 6 + month;
      const inputColumn = 5 + month;
      const excelColumn = String.fromCharCode(64 + inputColumn);
      const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
      const categoryRange = `'Transaksi Pembelian'!$C$${FIRST_DATA_ROW}:$C$${purchaseEnd}`;
      const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
      const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
      const startDate = `DATE($C${rowNumber},${month + 1},1)`;
      const endDate = `EDATE(${startDate},1)`;
      const quantityRange = `'Transaksi Pembelian'!$H${FIRST_DATA_ROW}:$H${purchaseEnd}`;
      const count = `COUNTIFS(${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      const total = `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      setFormula(monthlySheet, rowNumber, monthColumn, `IF(${count}>0,${total},'Input Bulanan'!${excelColumn}${rowNumber})`, monthly[month] ?? 0);
    }
    setFormula(monthlySheet, rowNumber, 18, `SUM(F${rowNumber}:Q${rowNumber})`, monthly.reduce((sum, amount) => sum + amount, 0));
    const rate = budget > 0 ? monthly.reduce((sum, amount) => sum + amount, 0) / budget : 0;
    setFormula(monthlySheet, rowNumber, 19, `IFERROR(R${rowNumber}/E${rowNumber},0)`, rate);
    setFormula(monthlySheet, rowNumber, 20, `E${rowNumber}-R${rowNumber}`, budget - monthly.reduce((sum, amount) => sum + amount, 0));
  });
  styleRows(monthlySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5),
    percentColumns: [19],
    wrapColumns: [2, 4],
  });
  addFilter(monthlySheet, 20, FIRST_DATA_ROW + categoryRows.length - 1);

  const periodicHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    'Triwulan I (Jan–Mar)', 'Triwulan II (Apr–Jun)', 'Triwulan III (Jul–Sep)', 'Triwulan IV (Okt–Des)',
    'Semester I (Jan–Jun)', 'Semester II (Jul–Des)',
    'Total 1 tahun (Jan–Des)', 'Serapan 1 tahun (%)', 'Sisa anggaran 1 tahun (Rp)',
  ];
  const periodicSheet = createGroupedDataSheet(
    workbook,
    'Rekapitulasi 3-6-12 Bulan',
    'REKAPITULASI REALISASI KEUANGAN BERKALA',
    'Rekap Triwulan (3 bulan), Semester (6 bulan), dan Tahunan (12 bulan). Semua angka ditarik dari Database Bulanan/Realisasi Bulanan.',
    periodicHeaders,
    [20, 34, 10, 24, 20, 19, 19, 19, 19, 19, 19, 20, 15, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'PERHITUNGAN SETIAP 3 BULAN (TRIWULAN)', start: 6, end: 9 },
      { label: 'PERHITUNGAN SETIAP 6 BULAN (SEMESTER)', start: 10, end: 11 },
      { label: 'PERHITUNGAN 1 TAHUN (TAHUNAN)', start: 12, end: 14 },
    ],
  );
  const periodicStartRow = 6;
  const monthlyColumnNames = Array.from({ length: 12 }, (_, month) => String.fromCharCode(70 + month));
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = periodicStartRow + index;
    const sourceRow = FIRST_DATA_ROW + index;
    periodicSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      null, null, null, null, null, null, null, null, null, null,
    ]);
    setFormula(periodicSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
    const quarterRanges = [
      [0, 2], [3, 5], [6, 8], [9, 11],
    ] as const;
    const quarterTotals = quarterRanges.map(([start, end]) =>
      monthly.slice(start, end + 1).reduce((sum, amount) => sum + amount, 0),
    );
    quarterRanges.forEach(([start, end], quarter) => {
      const firstColumn = monthlyColumnNames[start]!;
      const lastColumn = monthlyColumnNames[end]!;
      setFormula(
        periodicSheet,
        rowNumber,
        6 + quarter,
        "SUM('Realisasi Bulanan'!" + firstColumn + sourceRow + ':' + lastColumn + sourceRow + ')',
        quarterTotals[quarter]!,
      );
    });
    const semesterOne = monthly.slice(0, 6).reduce((sum, amount) => sum + amount, 0);
    const semesterTwo = monthly.slice(6, 12).reduce((sum, amount) => sum + amount, 0);
    const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(periodicSheet, rowNumber, 10, 'SUM(F' + rowNumber + ':G' + rowNumber + ')', semesterOne);
    setFormula(periodicSheet, rowNumber, 11, 'SUM(H' + rowNumber + ':I' + rowNumber + ')', semesterTwo);
    setFormula(periodicSheet, rowNumber, 12, 'SUM(F' + rowNumber + ':I' + rowNumber + ')', annualRealized);
    setFormula(periodicSheet, rowNumber, 13, 'IFERROR(L' + rowNumber + '/E' + rowNumber + ',0)', budget > 0 ? annualRealized / budget : 0);
    setFormula(periodicSheet, rowNumber, 14, 'E' + rowNumber + '-L' + rowNumber, budget - annualRealized);
  });
  if (categoryRows.length > 0) {
    const periodicEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(periodicSheet, periodicStartRow, periodicEndRow, {
      formulaColumns: Array.from({ length: 10 }, (_, index) => index + 5),
      currencyColumns: [5, 6, 7, 8, 9, 10, 11, 12, 14],
      percentColumns: [13],
      wrapColumns: [2, 4],
    });
    periodicSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: periodicEndRow, column: 14 },
    };
    const totalRow = periodicEndRow + 1;
    periodicSheet.addRow(['', '', '', 'TOTAL KESELURUHAN', ...Array(10).fill(null)]);
    for (let column = 5; column <= 12; column += 1) {
      const columnName = String.fromCharCode(64 + column);
      const total = column === 5
        ? categoryRows.reduce((sum, row) => sum + row.budget, 0)
        : column === 6 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 3).reduce((a, b) => a + b, 0), 0)
        : column === 7 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(3, 6).reduce((a, b) => a + b, 0), 0)
        : column === 8 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 9).reduce((a, b) => a + b, 0), 0)
        : column === 9 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(9, 12).reduce((a, b) => a + b, 0), 0)
        : column === 10 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 6).reduce((a, b) => a + b, 0), 0)
        : column === 11 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 12).reduce((a, b) => a + b, 0), 0)
        : categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
      setFormula(periodicSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + periodicEndRow + ')', total);
    }
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalRealized = categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
    setFormula(periodicSheet, totalRow, 13, 'IFERROR(L' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(periodicSheet, totalRow, 14, 'E' + totalRow + '-L' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(periodicSheet, totalRow, 14);
  } else {
    periodicSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk direkap.', ...Array(10).fill('')]);
  }

  const monthNames = Array.from({ length: 12 }, (_, month) => formatMonth(month));
  const databaseHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    ...monthNames, 'Total 1 tahun (Rp)', 'Serapan 1 tahun (%)', 'Sisa anggaran (Rp)',
  ];
  const databaseSheet = createGroupedDataSheet(
    workbook,
    'Database Bulanan',
    'DATABASE REALISASI KEUANGAN BULANAN (JANUARI–DESEMBER)',
    'Setiap baris menunjukkan satu kategori dalam satu kegiatan. Nilai bulan, total tahunan, serapan, dan sisa terhubung dengan lembar Realisasi Bulanan.',
    databaseHeaders,
    [20, 34, 10, 24, 21, ...Array(12).fill(15), 20, 16, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'REALISASI PER BULAN', start: 6, end: 17 },
      { label: 'REKAPITULASI TAHUNAN', start: 18, end: 20 },
    ],
  );
  if (categoryRows.length > 0) {
    categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
      const rowNumber = periodicStartRow + index;
      const sourceRow = FIRST_DATA_ROW + index;
      databaseSheet.addRow([
        activity.code, activity.name, activity.fiscalYear, category.name,
        null, ...Array(12).fill(null), null, null, null,
      ]);
      setFormula(databaseSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
      for (let month = 0; month < 12; month += 1) {
        const sourceColumn = String.fromCharCode(70 + month);
        setFormula(databaseSheet, rowNumber, 6 + month, "'Realisasi Bulanan'!" + sourceColumn + sourceRow, monthly[month] ?? 0);
      }
      const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
      setFormula(databaseSheet, rowNumber, 18, "'Realisasi Bulanan'!R" + sourceRow, annualRealized);
      setFormula(databaseSheet, rowNumber, 19, "'Realisasi Bulanan'!S" + sourceRow, budget > 0 ? annualRealized / budget : 0);
      setFormula(databaseSheet, rowNumber, 20, "'Realisasi Bulanan'!T" + sourceRow, budget - annualRealized);
    });
    const databaseEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(databaseSheet, periodicStartRow, databaseEndRow, {
      formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
      currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5).concat([20]),
      percentColumns: [19],
      wrapColumns: [2, 4],
    });
    databaseSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: databaseEndRow, column: 20 },
    };
    const totalRow = databaseEndRow + 1;
    databaseSheet.addRow(['', '', '', 'TOTAL REALISASI PER BULAN', ...Array(16).fill(null)]);
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalMonthly = Array.from({ length: 12 }, (_, month) =>
      categoryRows.reduce((sum, row) => sum + (row.monthly[month] ?? 0), 0),
    );
    const totalRealized = totalMonthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(databaseSheet, totalRow, 5, 'SUM(E' + periodicStartRow + ':E' + databaseEndRow + ')', totalBudget);
    totalMonthly.forEach((amount, month) => {
      const column = 6 + month;
      const columnName = String.fromCharCode(64 + column);
      setFormula(databaseSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + databaseEndRow + ')', amount);
    });
    setFormula(databaseSheet, totalRow, 18, 'SUM(R' + periodicStartRow + ':R' + databaseEndRow + ')', totalRealized);
    setFormula(databaseSheet, totalRow, 19, 'IFERROR(R' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(databaseSheet, totalRow, 20, 'E' + totalRow + '-R' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(databaseSheet, totalRow, 20);
  } else {
    databaseSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk ditampilkan.', ...Array(16).fill('')]);
  }

  if (data.logs?.length) {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Riwayat yang tersedia pada workspace saat file diekspor.',
      ['Waktu', 'Pengguna', 'Aksi', 'Ringkasan', 'ID kegiatan'],
      [22, 24, 24, 70, 24],
    );
    data.logs.forEach((log) => logSheet.addRow([log.occurredAt, log.actor, log.action, log.summary, log.activityId ?? '']));
    styleRows(logSheet, FIRST_DATA_ROW, FIRST_DATA_ROW + data.logs.length - 1, { wrapColumns: [4] });
    addFilter(logSheet, 5, FIRST_DATA_ROW + data.logs.length - 1);
  } else {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Belum ada catatan aktivitas pada workspace saat file diekspor.',
      ['Keterangan'],
      [100],
    );
    logSheet.addRow(['Belum ada riwayat aktivitas yang dapat diekspor.']);
  }

  // Keep currency cells visually consistent and make summary input/result colors easy to identify.
  summary.getCell('B5').numFmt = numberFormat;
  summary.getCell('D5').numFmt = numberFormat;
  summary.getCell('F5').numFmt = currencyFormat;
  summary.getCell('H5').numFmt = currencyFormat;
  summary.getCell('J5').numFmt = currencyFormat;
  summary.getRow(5).height = 30;
  summary.getRow(5).eachCell((cell) => {
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.font = { name: 'Aptos', size: 11, bold: true, color: { argb: palette.greenText } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
  });

  for (const sheet of workbook.worksheets) {
    sheet.views = (sheet.views ?? []).map((view) => ({ ...view, showGridLines: false, zoomScale: view.zoomScale ?? 90 }));
    if (!sheet.properties.tabColor) sheet.properties.tabColor = { argb: palette.blueText };
    sheet.headerFooter = {
      oddFooter: '&LRealiTrack | Laporan anggaran dan realisasi&RHalaman &P dari &N',
    };
  }

  const output = await workbook.xlsx.writeBuffer();
  return new Uint8Array(output);
}
 + activityEndForLookup + ',0)),""))';
    setFormula(unallocatedSheet, rowNumber, 1, "IF(" + includeFormula + "," + master('A') + ",\"\")", sourceCode);
    setFormula(unallocatedSheet, rowNumber, 2, activityNameFormula, sourceActivityName);
    setFormula(unallocatedSheet, rowNumber, 3, activityYearFormula, sourceYear);
    setFormula(unallocatedSheet, rowNumber, 4, 'IF($A' + rowNumber + '="","",TEXT(' + master('B') + ',"mmmm"))', sourceMonth);
    setFormula(unallocatedSheet, rowNumber, 5, 'IF($A' + rowNumber + '="","",' + master('C') + ')', sourceCategory);
    setFormula(unallocatedSheet, rowNumber, 7, 'IF($A' + rowNumber + '="","",' + master('B') + ')', sourceDate);
    setFormula(unallocatedSheet, rowNumber, 8, 'IF($A' + rowNumber + '="","",' + master('F') + ')', sourceName);
    setFormula(unallocatedSheet, rowNumber, 9, 'IF($A' + rowNumber + '="","",' + master('H') + ')', sourceQuantity);
    setFormula(unallocatedSheet, rowNumber, 10, 'IF($A' + rowNumber + '="","",' + master('I') + ')', sourceUnit);
    setFormula(unallocatedSheet, rowNumber, 11, 'IF($A' + rowNumber + '="","",' + master('J') + ')', sourcePrice);
    setFormula(unallocatedSheet, rowNumber, 12, 'IF($A' + rowNumber + '="","",' + master('K') + ')', sourceAmount);
    setFormula(unallocatedSheet, rowNumber, 13, 'IF($A' + rowNumber + '="","","Dihitung — transaksi lama belum tertaut")',
      sourcePurchase ? 'Dihitung — transaksi lama belum tertaut' : '');
    setFormula(unallocatedSheet, rowNumber, 14, 'IF($A' + rowNumber + '="","",' + master('M') + '&" / "&' + master('N') + ')',
      sourcePurchase ? [sourcePurchase.reference, sourcePurchase.notes].filter(Boolean).join(' / ') : '');
  }
  const unallocatedEndRow = unallocatedSheet.rowCount;
  styleRows(unallocatedSheet, unallocatedStartRow, unallocatedEndRow, {
    formulaColumns: [12, 13, 15],
    currencyColumns: [11, 12, 15],
    numberColumns: [9],
    dateColumns: [7],
    wrapColumns: [2, 5, 6, 8, 13, 14],
  });
  addFilter(unallocatedSheet, 15, unallocatedEndRow);
  const unallocatedTotalRow = unallocatedSheet.rowCount + 1;
  unallocatedSheet.addRow(['', '', '', '', '', 'TOTAL REALISASI TIDAK TERTAUT', '', '', '', '', '', null, '', '', null]);
  setFormula(unallocatedSheet, unallocatedTotalRow, 12,
    "SUM(L" + unallocatedStartRow + ":L" + unallocatedEndRow + ")",
    manualIncludedTotal + unlinkedPurchaseTotal);
  setFormula(unallocatedSheet, unallocatedTotalRow, 15,
    "SUM(O" + unallocatedStartRow + ":O" + unallocatedEndRow + ")",
    rawManualTotal);
  styleGroupedTotalRow(unallocatedSheet, unallocatedTotalRow, 15);
  unallocatedSheet.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };

  if (data.logs?.length) {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Riwayat yang tersedia pada workspace saat file diekspor.',
      ['Waktu', 'Pengguna', 'Aksi', 'Ringkasan', 'ID kegiatan'],
      [22, 24, 24, 70, 24],
    );
    data.logs.forEach((log) => logSheet.addRow([log.occurredAt, log.actor, log.action, log.summary, log.activityId ?? '']));
    styleRows(logSheet, FIRST_DATA_ROW, FIRST_DATA_ROW + data.logs.length - 1, { wrapColumns: [4] });
    addFilter(logSheet, 5, FIRST_DATA_ROW + data.logs.length - 1);
  } else {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Belum ada catatan aktivitas pada workspace saat file diekspor.',
      ['Keterangan'],
      [100],
    );
    logSheet.addRow(['Belum ada riwayat aktivitas yang dapat diekspor.']);
  }

  // Keep currency cells visually consistent and make summary input/result colors easy to identify.
  summary.getCell('B5').numFmt = numberFormat;
  summary.getCell('D5').numFmt = numberFormat;
  summary.getCell('F5').numFmt = currencyFormat;
  summary.getCell('H5').numFmt = currencyFormat;
  summary.getCell('J5').numFmt = currencyFormat;
  summary.getRow(5).height = 30;
  summary.getRow(5).eachCell((cell) => {
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.font = { name: 'Aptos', size: 11, bold: true, color: { argb: palette.greenText } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
  });

  for (const sheet of workbook.worksheets) {
    sheet.views = (sheet.views ?? []).map((view) => ({ ...view, showGridLines: false, zoomScale: view.zoomScale ?? 90 }));
    if (!sheet.properties.tabColor) sheet.properties.tabColor = { argb: palette.blueText };
    sheet.headerFooter = {
      oddFooter: '&LRealiTrack | Laporan anggaran dan realisasi&RHalaman &P dari &N',
    };
  }

  const output = await workbook.xlsx.writeBuffer();
  return new Uint8Array(output);
}
 + trendStartRow + ':$B
  summary.views = [{ state: 'frozen', ySplit: 8, showGridLines: false, zoomScale: 90 }];
  summary.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };

  const activitySheet = createDataSheet(
    workbook,
    'Data Kegiatan',
    'DATA KEGIATAN',
    'Satu baris untuk setiap kegiatan. Kolom hasil dihitung otomatis dari rincian anggaran, transaksi, dan realisasi bulanan.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Program', 'Sumber dana', 'Unit kerja', 'Lokasi', 'Status', 'Jumlah komponen', 'Pagu', 'Realisasi', 'Sisa', 'Serapan', 'Progres fisik'],
    [20, 10, 36, 34, 18, 22, 26, 14, 15, 18, 18, 18, 13, 14],
  );
  data.activities.forEach((activity, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    const metrics = metricsByActivity.get(activity.id) ?? activityMetrics(activity, categories);
    activitySheet.addRow([activity.code, activity.fiscalYear, activity.name, activity.program, activity.fundingSource, activity.unit, activity.location, activity.status, null, null, null, null, null, null]);
    setFormula(activitySheet, rowNumber, 9, `COUNTIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber})`, activity.items.length);
    setFormula(activitySheet, rowNumber, 10, `SUMIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd})`, metrics.budget);
    setFormula(activitySheet, rowNumber, 11, `SUMIF('Realisasi Bulanan'!$A$${monthlyStart}:$A$${monthlyEnd},A${rowNumber},'Realisasi Bulanan'!$R$${monthlyStart}:$R$${monthlyEnd})`, metrics.realized);
    setFormula(activitySheet, rowNumber, 12, `J${rowNumber}-K${rowNumber}`, metrics.remaining);
    setFormula(activitySheet, rowNumber, 13, `IFERROR(K${rowNumber}/J${rowNumber},0)`, metrics.financialRate / 100);
    setFormula(activitySheet, rowNumber, 14, `IFERROR(AVERAGEIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$Q$${itemStart}:$Q$${itemEnd}),0)`, metrics.physicalRate / 100);
  });
  styleRows(activitySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + data.activities.length - 1), {
    formulaColumns: [9, 10, 11, 12, 13, 14],
    currencyColumns: [10, 11, 12],
    percentColumns: [13, 14],
    wrapColumns: [3, 4, 7],
  });
  addFilter(activitySheet, 14, FIRST_DATA_ROW + data.activities.length - 1);

  const detailSheet = createDataSheet(
    workbook,
    'Rincian Anggaran',
    'RINCIAN ANGGARAN PER KOMPONEN',
    'Pagu, volume realisasi, realisasi pembelian, sisa pagu, dan progres fisik memakai rumus Excel.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Unit kerja', 'Kategori', 'ID komponen', 'Kode barang', 'Nama komponen', 'Spesifikasi', 'Volume rencana', 'Satuan', 'Harga satuan', 'Pagu', 'Volume realisasi', 'Realisasi pembelian', 'Sisa pagu', 'Progres fisik', 'Permasalahan', 'Tindak lanjut'],
    [20, 10, 34, 20, 24, 20, 16, 34, 30, 14, 12, 17, 18, 16, 19, 18, 14, 30, 30],
  );
  items.forEach(({ activity, item }) => {
    const rowNumber = detailSheet.rowCount + 1;
    detailSheet.addRow([
      activity.code, activity.fiscalYear, activity.name, activity.unit,
      categories.find((category) => category.id === item.categoryId)?.name ?? item.categoryId,
      item.id, item.itemCode ?? '', item.name, item.specifications ?? '',
      item.plannedVolume, item.unit, item.unitPrice, null, null, null, null, null,
      item.issueDescription ?? '', item.followUp ?? '',
    ]);
    const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
    const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
    const itemRange = `'Transaksi Pembelian'!$D$${FIRST_DATA_ROW}:$D$${purchaseEnd}`;
    const quantityRange = `'Transaksi Pembelian'!$H$${FIRST_DATA_ROW}:$H$${purchaseEnd}`;
    const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
    const dateCriteria = `${dateRange},">="&DATE($B${rowNumber},1,1),${dateRange},"<"&DATE($B${rowNumber}+1,1,1)`;
    const countFormula = `COUNTIFS(${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`;
    const manualVolume = itemActualVolume(activity, item);
    setFormula(detailSheet, rowNumber, 13, `J${rowNumber}*L${rowNumber}`, itemBudget(item));
    setFormula(detailSheet, rowNumber, 14, `IF(${countFormula}>0,SUMIFS(${quantityRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria}),${manualVolume})`, manualVolume);
    setFormula(detailSheet, rowNumber, 15, `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`, itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 16, `M${rowNumber}-O${rowNumber}`, itemBudget(item) - itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 17, `IFERROR(N${rowNumber}/J${rowNumber},0)`, item.plannedVolume > 0 ? manualVolume / item.plannedVolume : 0);
  });
  styleRows(detailSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + items.length - 1), {
    inputColumns: [8, 9, 10, 11, 12, 18, 19],
    formulaColumns: [13, 14, 15, 16, 17],
    currencyColumns: [12, 13, 15, 16],
    numberColumns: [10, 14],
    percentColumns: [17],
    wrapColumns: [3, 8, 9, 18, 19],
  });
  addFilter(detailSheet, 19, FIRST_DATA_ROW + items.length - 1);

  categories.forEach((category) => {
    const sheetName = uniqueWorksheetName(workbook, 'Rincian ' + (category.short || category.name));
    const categorySheet = createDataSheet(
      workbook,
      sheetName,
      'RINCIAN BELANJA — ' + category.name.toUpperCase(),
      'Rincian transaksi pembelian untuk kategori ini dari seluruh kegiatan pada workspace.',
      ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Tanggal', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total pembelian', 'Penyedia', 'Nomor bukti', 'Komponen anggaran'],
      [20, 34, 10, 15, 32, 30, 12, 12, 18, 20, 26, 20, 34],
    );
    const categoryPurchases = purchases.filter(({ purchase }) => purchase.categoryId === category.id);
    const firstCategoryRow = FIRST_DATA_ROW;
    const categoryRowCapacity = categoryPurchases.length + TRANSACTION_BUFFER_ROWS;
    const categoryEndRow = firstCategoryRow + categoryRowCapacity - 1;
    const escapedCategoryName = category.name.replace(/"/g, '""');
    const categoryRange = `'Transaksi Pembelian'!$C${FIRST_DATA_ROW}:$C${purchaseEnd}`;
    const aggregateIndex = (rowNumber: number) =>
      `AGGREGATE(15,6,(ROW(${categoryRange})-ROW('Transaksi Pembelian'!$C${FIRST_DATA_ROW})+1)/(${categoryRange}="${escapedCategoryName}"),ROWS($A${FIRST_DATA_ROW}:A${rowNumber}))`;
    const masterValue = (column: string, rowNumber: number) =>
      `IFERROR(INDEX('Transaksi Pembelian'!${column}${FIRST_DATA_ROW}:${column}${purchaseEnd},${aggregateIndex(rowNumber)}),"")`;
    for (let index = 0; index < categoryRowCapacity; index += 1) {
      const rowNumber = categorySheet.rowCount + 1;
      const entry = categoryPurchases[index];
      const linkedItem = entry?.activity.items.find((item) => item.id === entry.purchase.budgetItemId);
      const results: Array<string | number | Date> = entry
        ? [
            entry.activity.code, entry.activity.name, entry.activity.fiscalYear,
            excelDate(entry.purchase.purchaseDate), entry.purchase.name, entry.purchase.specification,
            entry.purchase.quantity, linkedItem?.unit ?? entry.purchase.specification,
            entry.purchase.unitPrice, purchaseAmount(entry.purchase), entry.purchase.supplier,
            entry.purchase.reference, linkedItem?.name ?? '',
          ]
        : Array(13).fill('') as string[];
      categorySheet.addRow(Array(13).fill(null));
      const formulas = [
        masterValue('A', rowNumber),
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$C${FIRST_DATA_ROW}:$C${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$B${FIRST_DATA_ROW}:$B${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        masterValue('B', rowNumber), masterValue('F', rowNumber), masterValue('G', rowNumber),
        masterValue('H', rowNumber), masterValue('I', rowNumber), masterValue('J', rowNumber),
        masterValue('K', rowNumber), masterValue('L', rowNumber), masterValue('M', rowNumber),
        masterValue('E', rowNumber),
      ];
      formulas.forEach((formula, columnIndex) => {
        setFormula(categorySheet, rowNumber, columnIndex + 1, formula, results[columnIndex] ?? '');
      });
    }
    styleRows(categorySheet, firstCategoryRow, categoryEndRow, {
      formulaColumns: Array.from({ length: 13 }, (_, index) => index + 1),
      currencyColumns: [9, 10],
      numberColumns: [7],
      dateColumns: [4],
      wrapColumns: [2, 5, 6, 11, 12, 13],
    });
    addFilter(categorySheet, 13, categoryEndRow);
    const totalRow = categoryEndRow + 1;
    categorySheet.addRow(['', '', '', '', 'TOTAL KATEGORI', '', null, '', '', null, '', '', '']);
    const quantityTotal = categoryPurchases.reduce((sum, entry) => sum + entry.purchase.quantity, 0);
    const purchaseTotal = categoryPurchases.reduce((sum, entry) => sum + purchaseAmount(entry.purchase), 0);
    setFormula(categorySheet, totalRow, 7, `SUM(G${firstCategoryRow}:G${categoryEndRow})`, quantityTotal);
    setFormula(categorySheet, totalRow, 10, `SUM(J${firstCategoryRow}:J${categoryEndRow})`, purchaseTotal);
    styleGroupedTotalRow(categorySheet, totalRow, 13);
  });

  const transactionSheet = createDataSheet(
    workbook,
    'Transaksi Pembelian',
    'TRANSAKSI PEMBELIAN',
    `Input transaksi aktual. Baris kuning disiapkan untuk penambahan transaksi; total dihitung otomatis. ${TRANSACTION_BUFFER_ROWS} baris input tambahan tersedia.`,
    ['Kode kegiatan', 'Tanggal', 'Kategori', 'ID komponen', 'Nama komponen', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total', 'Penyedia', 'Nomor bukti', 'Catatan'],
    [20, 14, 22, 20, 30, 30, 30, 12, 12, 18, 18, 26, 20, 30],
  );
  for (let index = 0; index < purchaseRowCount; index += 1) {
    const entry = purchases[index];
    const rowNumber = FIRST_DATA_ROW + index;
    if (entry) {
      const { activity, purchase } = entry;
      const linkedItem = activity.items.find((item) => item.id === purchase.budgetItemId);
      transactionSheet.addRow([
        activity.code, excelDate(purchase.purchaseDate),
        categories.find((category) => category.id === purchase.categoryId)?.name ?? purchase.categoryId,
        purchase.budgetItemId, linkedItem?.name ?? '', purchase.name,
        purchase.specification, purchase.quantity, linkedItem?.unit ?? '', purchase.unitPrice,
        null, purchase.supplier, purchase.reference, purchase.notes,
      ]);
    } else {
      transactionSheet.addRow(Array(14).fill(null));
    }
    if (!entry || entry.purchase.budgetItemId) {
      const itemRange = `'Rincian Anggaran'!$F${itemStart}:$F${itemEnd}`;
      const lookup = (sourceColumn: string) => `IFERROR(INDEX('Rincian Anggaran'!${sourceColumn}${itemStart}:${sourceColumn}${itemEnd},MATCH($D${rowNumber},${itemRange},0)),"")`;
      setFormula(transactionSheet, rowNumber, 3, `IF($D${rowNumber}="","",${lookup('E')})`, entry ? categories.find((category) => category.id === entry.purchase.categoryId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 5, `IF($D${rowNumber}="","",${lookup('H')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 9, `IF($D${rowNumber}="","",${lookup('K')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.unit ?? '' : '');
    }
    setFormula(transactionSheet, rowNumber, 11, `IF(OR(H${rowNumber}="",H${rowNumber}<=0,J${rowNumber}=""),"",H${rowNumber}*J${rowNumber})`, entry ? purchaseAmount(entry.purchase) : '');
  }
  styleRows(transactionSheet, FIRST_DATA_ROW, purchaseEnd, {
    inputColumns: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 12, 13, 14],
    formulaColumns: [11],
    currencyColumns: [10, 11],
    numberColumns: [8],
    dateColumns: [2],
    wrapColumns: [5, 6, 7, 14],
  });
  for (let row = FIRST_DATA_ROW; row <= purchaseEnd; row += 1) {
    transactionSheet.getCell(row, 2).dataValidation = { type: 'date', operator: 'greaterThan', formulae: ['DATE(2000,1,1)'], allowBlank: true };
    transactionSheet.getCell(row, 8).dataValidation = { type: 'decimal', operator: 'greaterThan', formulae: [0], allowBlank: true };
    transactionSheet.getCell(row, 10).dataValidation = { type: 'decimal', operator: 'greaterThanOrEqual', formulae: [0], allowBlank: true };
  }
  addFilter(transactionSheet, 14, purchaseEnd);

  const inputSheet = createDataSheet(
    workbook,
    'Input Bulanan',
    'INPUT REALISASI BULANAN',
    'Nilai manual dari workspace. Jika transaksi pembelian tersedia pada kategori dan bulan yang sama, nilai transaksi akan dipakai oleh Realisasi Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember', 'Catatan'],
    [20, 34, 10, 24, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 28],
  );
  categoryRows.forEach(({ activity, category }) => {
    const fallback = activity.manualMonthlyRealization?.[category.id] ?? activity.monthlyRealization[category.id] ?? Array(12).fill(0);
    inputSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      ...Array.from({ length: 12 }, (_, month) => Number(fallback[month] ?? 0)), '',
    ]);
  });
  styleRows(inputSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    inputColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    wrapColumns: [2, 4],
  });
  addFilter(inputSheet, 17, FIRST_DATA_ROW + categoryRows.length - 1);

  const monthlySheet = createDataSheet(
    workbook,
    'Realisasi Bulanan',
    'REALISASI KEUANGAN BULANAN',
    'Rumus mengutamakan transaksi aktual pada bulan dan kategori terkait; jika tidak ada transaksi, rumus mengambil Input Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Pagu', ...Array.from({ length: 12 }, (_, month) => formatMonth(month)), 'Total setahun', 'Serapan', 'Sisa'],
    [20, 34, 10, 24, 18, ...Array(12).fill(16), 18, 13, 18],
  );
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    monthlySheet.addRow([activity.code, activity.name, activity.fiscalYear, category.name, null, ...Array(12).fill(null), null, null, null]);
    const detailCode = `'Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd}`;
    const detailCategory = `'Rincian Anggaran'!$E$${itemStart}:$E$${itemEnd}`;
    const detailBudget = `'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd}`;
    setFormula(monthlySheet, rowNumber, 5, `SUMIFS(${detailBudget},${detailCode},$A${rowNumber},${detailCategory},$D${rowNumber})`, budget);
    for (let month = 0; month < 12; month += 1) {
      const monthColumn = 6 + month;
      const inputColumn = 5 + month;
      const excelColumn = String.fromCharCode(64 + inputColumn);
      const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
      const categoryRange = `'Transaksi Pembelian'!$C$${FIRST_DATA_ROW}:$C$${purchaseEnd}`;
      const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
      const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
      const startDate = `DATE($C${rowNumber},${month + 1},1)`;
      const endDate = `EDATE(${startDate},1)`;
      const quantityRange = `'Transaksi Pembelian'!$H${FIRST_DATA_ROW}:$H${purchaseEnd}`;
      const count = `COUNTIFS(${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      const total = `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      setFormula(monthlySheet, rowNumber, monthColumn, `IF(${count}>0,${total},'Input Bulanan'!${excelColumn}${rowNumber})`, monthly[month] ?? 0);
    }
    setFormula(monthlySheet, rowNumber, 18, `SUM(F${rowNumber}:Q${rowNumber})`, monthly.reduce((sum, amount) => sum + amount, 0));
    const rate = budget > 0 ? monthly.reduce((sum, amount) => sum + amount, 0) / budget : 0;
    setFormula(monthlySheet, rowNumber, 19, `IFERROR(R${rowNumber}/E${rowNumber},0)`, rate);
    setFormula(monthlySheet, rowNumber, 20, `E${rowNumber}-R${rowNumber}`, budget - monthly.reduce((sum, amount) => sum + amount, 0));
  });
  styleRows(monthlySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5),
    percentColumns: [19],
    wrapColumns: [2, 4],
  });
  addFilter(monthlySheet, 20, FIRST_DATA_ROW + categoryRows.length - 1);

  const periodicHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    'Triwulan I (Jan–Mar)', 'Triwulan II (Apr–Jun)', 'Triwulan III (Jul–Sep)', 'Triwulan IV (Okt–Des)',
    'Semester I (Jan–Jun)', 'Semester II (Jul–Des)',
    'Total 1 tahun (Jan–Des)', 'Serapan 1 tahun (%)', 'Sisa anggaran 1 tahun (Rp)',
  ];
  const periodicSheet = createGroupedDataSheet(
    workbook,
    'Rekapitulasi 3-6-12 Bulan',
    'REKAPITULASI REALISASI KEUANGAN BERKALA',
    'Rekap Triwulan (3 bulan), Semester (6 bulan), dan Tahunan (12 bulan). Semua angka ditarik dari Database Bulanan/Realisasi Bulanan.',
    periodicHeaders,
    [20, 34, 10, 24, 20, 19, 19, 19, 19, 19, 19, 20, 15, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'PERHITUNGAN SETIAP 3 BULAN (TRIWULAN)', start: 6, end: 9 },
      { label: 'PERHITUNGAN SETIAP 6 BULAN (SEMESTER)', start: 10, end: 11 },
      { label: 'PERHITUNGAN 1 TAHUN (TAHUNAN)', start: 12, end: 14 },
    ],
  );
  const periodicStartRow = 6;
  const monthlyColumnNames = Array.from({ length: 12 }, (_, month) => String.fromCharCode(70 + month));
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = periodicStartRow + index;
    const sourceRow = FIRST_DATA_ROW + index;
    periodicSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      null, null, null, null, null, null, null, null, null, null,
    ]);
    setFormula(periodicSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
    const quarterRanges = [
      [0, 2], [3, 5], [6, 8], [9, 11],
    ] as const;
    const quarterTotals = quarterRanges.map(([start, end]) =>
      monthly.slice(start, end + 1).reduce((sum, amount) => sum + amount, 0),
    );
    quarterRanges.forEach(([start, end], quarter) => {
      const firstColumn = monthlyColumnNames[start]!;
      const lastColumn = monthlyColumnNames[end]!;
      setFormula(
        periodicSheet,
        rowNumber,
        6 + quarter,
        "SUM('Realisasi Bulanan'!" + firstColumn + sourceRow + ':' + lastColumn + sourceRow + ')',
        quarterTotals[quarter]!,
      );
    });
    const semesterOne = monthly.slice(0, 6).reduce((sum, amount) => sum + amount, 0);
    const semesterTwo = monthly.slice(6, 12).reduce((sum, amount) => sum + amount, 0);
    const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(periodicSheet, rowNumber, 10, 'SUM(F' + rowNumber + ':G' + rowNumber + ')', semesterOne);
    setFormula(periodicSheet, rowNumber, 11, 'SUM(H' + rowNumber + ':I' + rowNumber + ')', semesterTwo);
    setFormula(periodicSheet, rowNumber, 12, 'SUM(F' + rowNumber + ':I' + rowNumber + ')', annualRealized);
    setFormula(periodicSheet, rowNumber, 13, 'IFERROR(L' + rowNumber + '/E' + rowNumber + ',0)', budget > 0 ? annualRealized / budget : 0);
    setFormula(periodicSheet, rowNumber, 14, 'E' + rowNumber + '-L' + rowNumber, budget - annualRealized);
  });
  if (categoryRows.length > 0) {
    const periodicEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(periodicSheet, periodicStartRow, periodicEndRow, {
      formulaColumns: Array.from({ length: 10 }, (_, index) => index + 5),
      currencyColumns: [5, 6, 7, 8, 9, 10, 11, 12, 14],
      percentColumns: [13],
      wrapColumns: [2, 4],
    });
    periodicSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: periodicEndRow, column: 14 },
    };
    const totalRow = periodicEndRow + 1;
    periodicSheet.addRow(['', '', '', 'TOTAL KESELURUHAN', ...Array(10).fill(null)]);
    for (let column = 5; column <= 12; column += 1) {
      const columnName = String.fromCharCode(64 + column);
      const total = column === 5
        ? categoryRows.reduce((sum, row) => sum + row.budget, 0)
        : column === 6 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 3).reduce((a, b) => a + b, 0), 0)
        : column === 7 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(3, 6).reduce((a, b) => a + b, 0), 0)
        : column === 8 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 9).reduce((a, b) => a + b, 0), 0)
        : column === 9 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(9, 12).reduce((a, b) => a + b, 0), 0)
        : column === 10 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 6).reduce((a, b) => a + b, 0), 0)
        : column === 11 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 12).reduce((a, b) => a + b, 0), 0)
        : categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
      setFormula(periodicSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + periodicEndRow + ')', total);
    }
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalRealized = categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
    setFormula(periodicSheet, totalRow, 13, 'IFERROR(L' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(periodicSheet, totalRow, 14, 'E' + totalRow + '-L' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(periodicSheet, totalRow, 14);
  } else {
    periodicSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk direkap.', ...Array(10).fill('')]);
  }

  const monthNames = Array.from({ length: 12 }, (_, month) => formatMonth(month));
  const databaseHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    ...monthNames, 'Total 1 tahun (Rp)', 'Serapan 1 tahun (%)', 'Sisa anggaran (Rp)',
  ];
  const databaseSheet = createGroupedDataSheet(
    workbook,
    'Database Bulanan',
    'DATABASE REALISASI KEUANGAN BULANAN (JANUARI–DESEMBER)',
    'Setiap baris menunjukkan satu kategori dalam satu kegiatan. Nilai bulan, total tahunan, serapan, dan sisa terhubung dengan lembar Realisasi Bulanan.',
    databaseHeaders,
    [20, 34, 10, 24, 21, ...Array(12).fill(15), 20, 16, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'REALISASI PER BULAN', start: 6, end: 17 },
      { label: 'REKAPITULASI TAHUNAN', start: 18, end: 20 },
    ],
  );
  if (categoryRows.length > 0) {
    categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
      const rowNumber = periodicStartRow + index;
      const sourceRow = FIRST_DATA_ROW + index;
      databaseSheet.addRow([
        activity.code, activity.name, activity.fiscalYear, category.name,
        null, ...Array(12).fill(null), null, null, null,
      ]);
      setFormula(databaseSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
      for (let month = 0; month < 12; month += 1) {
        const sourceColumn = String.fromCharCode(70 + month);
        setFormula(databaseSheet, rowNumber, 6 + month, "'Realisasi Bulanan'!" + sourceColumn + sourceRow, monthly[month] ?? 0);
      }
      const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
      setFormula(databaseSheet, rowNumber, 18, "'Realisasi Bulanan'!R" + sourceRow, annualRealized);
      setFormula(databaseSheet, rowNumber, 19, "'Realisasi Bulanan'!S" + sourceRow, budget > 0 ? annualRealized / budget : 0);
      setFormula(databaseSheet, rowNumber, 20, "'Realisasi Bulanan'!T" + sourceRow, budget - annualRealized);
    });
    const databaseEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(databaseSheet, periodicStartRow, databaseEndRow, {
      formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
      currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5).concat([20]),
      percentColumns: [19],
      wrapColumns: [2, 4],
    });
    databaseSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: databaseEndRow, column: 20 },
    };
    const totalRow = databaseEndRow + 1;
    databaseSheet.addRow(['', '', '', 'TOTAL REALISASI PER BULAN', ...Array(16).fill(null)]);
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalMonthly = Array.from({ length: 12 }, (_, month) =>
      categoryRows.reduce((sum, row) => sum + (row.monthly[month] ?? 0), 0),
    );
    const totalRealized = totalMonthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(databaseSheet, totalRow, 5, 'SUM(E' + periodicStartRow + ':E' + databaseEndRow + ')', totalBudget);
    totalMonthly.forEach((amount, month) => {
      const column = 6 + month;
      const columnName = String.fromCharCode(64 + column);
      setFormula(databaseSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + databaseEndRow + ')', amount);
    });
    setFormula(databaseSheet, totalRow, 18, 'SUM(R' + periodicStartRow + ':R' + databaseEndRow + ')', totalRealized);
    setFormula(databaseSheet, totalRow, 19, 'IFERROR(R' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(databaseSheet, totalRow, 20, 'E' + totalRow + '-R' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(databaseSheet, totalRow, 20);
  } else {
    databaseSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk ditampilkan.', ...Array(16).fill('')]);
  }

  if (data.logs?.length) {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Riwayat yang tersedia pada workspace saat file diekspor.',
      ['Waktu', 'Pengguna', 'Aksi', 'Ringkasan', 'ID kegiatan'],
      [22, 24, 24, 70, 24],
    );
    data.logs.forEach((log) => logSheet.addRow([log.occurredAt, log.actor, log.action, log.summary, log.activityId ?? '']));
    styleRows(logSheet, FIRST_DATA_ROW, FIRST_DATA_ROW + data.logs.length - 1, { wrapColumns: [4] });
    addFilter(logSheet, 5, FIRST_DATA_ROW + data.logs.length - 1);
  } else {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Belum ada catatan aktivitas pada workspace saat file diekspor.',
      ['Keterangan'],
      [100],
    );
    logSheet.addRow(['Belum ada riwayat aktivitas yang dapat diekspor.']);
  }

  // Keep currency cells visually consistent and make summary input/result colors easy to identify.
  summary.getCell('B5').numFmt = numberFormat;
  summary.getCell('D5').numFmt = numberFormat;
  summary.getCell('F5').numFmt = currencyFormat;
  summary.getCell('H5').numFmt = currencyFormat;
  summary.getCell('J5').numFmt = currencyFormat;
  summary.getRow(5).height = 30;
  summary.getRow(5).eachCell((cell) => {
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.font = { name: 'Aptos', size: 11, bold: true, color: { argb: palette.greenText } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
  });

  for (const sheet of workbook.worksheets) {
    sheet.views = (sheet.views ?? []).map((view) => ({ ...view, showGridLines: false, zoomScale: view.zoomScale ?? 90 }));
    if (!sheet.properties.tabColor) sheet.properties.tabColor = { argb: palette.blueText };
    sheet.headerFooter = {
      oddFooter: '&LRealiTrack | Laporan anggaran dan realisasi&RHalaman &P dari &N',
    };
  }

  const output = await workbook.xlsx.writeBuffer();
  return new Uint8Array(output);
}
 + trendEndRow + '),0)*24,0))',
      result: '■'.repeat(Math.max(0, Math.round((amount / Math.max(1, ...trendValues)) * 24))),
    };
    summary.getCell(rowNumber, 3).font = { name: 'Aptos', size: 10, bold: true, color: { argb: palette.teal } };
    summary.getCell(rowNumber, 1).font = { name: 'Aptos', size: 9, color: { argb: palette.ink } };
  });
  summary.views = [{ state: 'frozen', ySplit: 8, showGridLines: false, zoomScale: 90 }];
  summary.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };

  const activitySheet = createDataSheet(
    workbook,
    'Data Kegiatan',
    'DATA KEGIATAN',
    'Satu baris untuk setiap kegiatan. Kolom hasil dihitung otomatis dari rincian anggaran, transaksi, dan realisasi bulanan.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Program', 'Sumber dana', 'Unit kerja', 'Lokasi', 'Status', 'Jumlah komponen', 'Pagu', 'Realisasi', 'Sisa', 'Serapan', 'Progres fisik'],
    [20, 10, 36, 34, 18, 22, 26, 14, 15, 18, 18, 18, 13, 14],
  );
  data.activities.forEach((activity, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    const metrics = metricsByActivity.get(activity.id) ?? activityMetrics(activity, categories);
    activitySheet.addRow([activity.code, activity.fiscalYear, activity.name, activity.program, activity.fundingSource, activity.unit, activity.location, activity.status, null, null, null, null, null, null]);
    setFormula(activitySheet, rowNumber, 9, `COUNTIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber})`, activity.items.length);
    setFormula(activitySheet, rowNumber, 10, `SUMIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd})`, metrics.budget);
    setFormula(activitySheet, rowNumber, 11, `SUMIF('Realisasi Bulanan'!$A$${monthlyStart}:$A$${monthlyEnd},A${rowNumber},'Realisasi Bulanan'!$R$${monthlyStart}:$R$${monthlyEnd})`, metrics.realized);
    setFormula(activitySheet, rowNumber, 12, `J${rowNumber}-K${rowNumber}`, metrics.remaining);
    setFormula(activitySheet, rowNumber, 13, `IFERROR(K${rowNumber}/J${rowNumber},0)`, metrics.financialRate / 100);
    setFormula(activitySheet, rowNumber, 14, `IFERROR(AVERAGEIF('Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd},A${rowNumber},'Rincian Anggaran'!$Q$${itemStart}:$Q$${itemEnd}),0)`, metrics.physicalRate / 100);
  });
  styleRows(activitySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + data.activities.length - 1), {
    formulaColumns: [9, 10, 11, 12, 13, 14],
    currencyColumns: [10, 11, 12],
    percentColumns: [13, 14],
    wrapColumns: [3, 4, 7],
  });
  addFilter(activitySheet, 14, FIRST_DATA_ROW + data.activities.length - 1);

  const detailSheet = createDataSheet(
    workbook,
    'Rincian Anggaran',
    'RINCIAN ANGGARAN PER KOMPONEN',
    'Pagu, volume realisasi, realisasi pembelian, sisa pagu, dan progres fisik memakai rumus Excel.',
    ['Kode kegiatan', 'Tahun', 'Nama kegiatan', 'Unit kerja', 'Kategori', 'ID komponen', 'Kode barang', 'Nama komponen', 'Spesifikasi', 'Volume rencana', 'Satuan', 'Harga satuan', 'Pagu', 'Volume realisasi', 'Realisasi pembelian', 'Sisa pagu', 'Progres fisik', 'Permasalahan', 'Tindak lanjut'],
    [20, 10, 34, 20, 24, 20, 16, 34, 30, 14, 12, 17, 18, 16, 19, 18, 14, 30, 30],
  );
  items.forEach(({ activity, item }) => {
    const rowNumber = detailSheet.rowCount + 1;
    detailSheet.addRow([
      activity.code, activity.fiscalYear, activity.name, activity.unit,
      categories.find((category) => category.id === item.categoryId)?.name ?? item.categoryId,
      item.id, item.itemCode ?? '', item.name, item.specifications ?? '',
      item.plannedVolume, item.unit, item.unitPrice, null, null, null, null, null,
      item.issueDescription ?? '', item.followUp ?? '',
    ]);
    const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
    const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
    const itemRange = `'Transaksi Pembelian'!$D$${FIRST_DATA_ROW}:$D$${purchaseEnd}`;
    const quantityRange = `'Transaksi Pembelian'!$H$${FIRST_DATA_ROW}:$H$${purchaseEnd}`;
    const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
    const dateCriteria = `${dateRange},">="&DATE($B${rowNumber},1,1),${dateRange},"<"&DATE($B${rowNumber}+1,1,1)`;
    const countFormula = `COUNTIFS(${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`;
    const manualVolume = itemActualVolume(activity, item);
    setFormula(detailSheet, rowNumber, 13, `J${rowNumber}*L${rowNumber}`, itemBudget(item));
    setFormula(detailSheet, rowNumber, 14, `IF(${countFormula}>0,SUMIFS(${quantityRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria}),${manualVolume})`, manualVolume);
    setFormula(detailSheet, rowNumber, 15, `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${itemRange},$F${rowNumber},${dateCriteria},${quantityRange},">0")`, itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 16, `M${rowNumber}-O${rowNumber}`, itemBudget(item) - itemRealizedAmount(activity, item));
    setFormula(detailSheet, rowNumber, 17, `IFERROR(N${rowNumber}/J${rowNumber},0)`, item.plannedVolume > 0 ? manualVolume / item.plannedVolume : 0);
  });
  styleRows(detailSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + items.length - 1), {
    inputColumns: [8, 9, 10, 11, 12, 18, 19],
    formulaColumns: [13, 14, 15, 16, 17],
    currencyColumns: [12, 13, 15, 16],
    numberColumns: [10, 14],
    percentColumns: [17],
    wrapColumns: [3, 8, 9, 18, 19],
  });
  addFilter(detailSheet, 19, FIRST_DATA_ROW + items.length - 1);

  categories.forEach((category) => {
    const sheetName = uniqueWorksheetName(workbook, 'Rincian ' + (category.short || category.name));
    const categorySheet = createDataSheet(
      workbook,
      sheetName,
      'RINCIAN BELANJA — ' + category.name.toUpperCase(),
      'Rincian transaksi pembelian untuk kategori ini dari seluruh kegiatan pada workspace.',
      ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Tanggal', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total pembelian', 'Penyedia', 'Nomor bukti', 'Komponen anggaran'],
      [20, 34, 10, 15, 32, 30, 12, 12, 18, 20, 26, 20, 34],
    );
    const categoryPurchases = purchases.filter(({ purchase }) => purchase.categoryId === category.id);
    const firstCategoryRow = FIRST_DATA_ROW;
    const categoryRowCapacity = categoryPurchases.length + TRANSACTION_BUFFER_ROWS;
    const categoryEndRow = firstCategoryRow + categoryRowCapacity - 1;
    const escapedCategoryName = category.name.replace(/"/g, '""');
    const categoryRange = `'Transaksi Pembelian'!$C${FIRST_DATA_ROW}:$C${purchaseEnd}`;
    const aggregateIndex = (rowNumber: number) =>
      `AGGREGATE(15,6,(ROW(${categoryRange})-ROW('Transaksi Pembelian'!$C${FIRST_DATA_ROW})+1)/(${categoryRange}="${escapedCategoryName}"),ROWS($A${FIRST_DATA_ROW}:A${rowNumber}))`;
    const masterValue = (column: string, rowNumber: number) =>
      `IFERROR(INDEX('Transaksi Pembelian'!${column}${FIRST_DATA_ROW}:${column}${purchaseEnd},${aggregateIndex(rowNumber)}),"")`;
    for (let index = 0; index < categoryRowCapacity; index += 1) {
      const rowNumber = categorySheet.rowCount + 1;
      const entry = categoryPurchases[index];
      const linkedItem = entry?.activity.items.find((item) => item.id === entry.purchase.budgetItemId);
      const results: Array<string | number | Date> = entry
        ? [
            entry.activity.code, entry.activity.name, entry.activity.fiscalYear,
            excelDate(entry.purchase.purchaseDate), entry.purchase.name, entry.purchase.specification,
            entry.purchase.quantity, linkedItem?.unit ?? entry.purchase.specification,
            entry.purchase.unitPrice, purchaseAmount(entry.purchase), entry.purchase.supplier,
            entry.purchase.reference, linkedItem?.name ?? '',
          ]
        : Array(13).fill('') as string[];
      categorySheet.addRow(Array(13).fill(null));
      const formulas = [
        masterValue('A', rowNumber),
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$C${FIRST_DATA_ROW}:$C${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        `IF($A${rowNumber}="","",IFERROR(INDEX('Data Kegiatan'!$B${FIRST_DATA_ROW}:$B${FIRST_DATA_ROW + data.activities.length - 1},MATCH($A${rowNumber},'Data Kegiatan'!$A${FIRST_DATA_ROW}:$A${FIRST_DATA_ROW + data.activities.length - 1},0)),""))`,
        masterValue('B', rowNumber), masterValue('F', rowNumber), masterValue('G', rowNumber),
        masterValue('H', rowNumber), masterValue('I', rowNumber), masterValue('J', rowNumber),
        masterValue('K', rowNumber), masterValue('L', rowNumber), masterValue('M', rowNumber),
        masterValue('E', rowNumber),
      ];
      formulas.forEach((formula, columnIndex) => {
        setFormula(categorySheet, rowNumber, columnIndex + 1, formula, results[columnIndex] ?? '');
      });
    }
    styleRows(categorySheet, firstCategoryRow, categoryEndRow, {
      formulaColumns: Array.from({ length: 13 }, (_, index) => index + 1),
      currencyColumns: [9, 10],
      numberColumns: [7],
      dateColumns: [4],
      wrapColumns: [2, 5, 6, 11, 12, 13],
    });
    addFilter(categorySheet, 13, categoryEndRow);
    const totalRow = categoryEndRow + 1;
    categorySheet.addRow(['', '', '', '', 'TOTAL KATEGORI', '', null, '', '', null, '', '', '']);
    const quantityTotal = categoryPurchases.reduce((sum, entry) => sum + entry.purchase.quantity, 0);
    const purchaseTotal = categoryPurchases.reduce((sum, entry) => sum + purchaseAmount(entry.purchase), 0);
    setFormula(categorySheet, totalRow, 7, `SUM(G${firstCategoryRow}:G${categoryEndRow})`, quantityTotal);
    setFormula(categorySheet, totalRow, 10, `SUM(J${firstCategoryRow}:J${categoryEndRow})`, purchaseTotal);
    styleGroupedTotalRow(categorySheet, totalRow, 13);
  });

  const transactionSheet = createDataSheet(
    workbook,
    'Transaksi Pembelian',
    'TRANSAKSI PEMBELIAN',
    `Input transaksi aktual. Baris kuning disiapkan untuk penambahan transaksi; total dihitung otomatis. ${TRANSACTION_BUFFER_ROWS} baris input tambahan tersedia.`,
    ['Kode kegiatan', 'Tanggal', 'Kategori', 'ID komponen', 'Nama komponen', 'Nama barang/jasa', 'Spesifikasi', 'Jumlah', 'Satuan', 'Harga satuan', 'Total', 'Penyedia', 'Nomor bukti', 'Catatan'],
    [20, 14, 22, 20, 30, 30, 30, 12, 12, 18, 18, 26, 20, 30],
  );
  for (let index = 0; index < purchaseRowCount; index += 1) {
    const entry = purchases[index];
    const rowNumber = FIRST_DATA_ROW + index;
    if (entry) {
      const { activity, purchase } = entry;
      const linkedItem = activity.items.find((item) => item.id === purchase.budgetItemId);
      transactionSheet.addRow([
        activity.code, excelDate(purchase.purchaseDate),
        categories.find((category) => category.id === purchase.categoryId)?.name ?? purchase.categoryId,
        purchase.budgetItemId, linkedItem?.name ?? '', purchase.name,
        purchase.specification, purchase.quantity, linkedItem?.unit ?? '', purchase.unitPrice,
        null, purchase.supplier, purchase.reference, purchase.notes,
      ]);
    } else {
      transactionSheet.addRow(Array(14).fill(null));
    }
    if (!entry || entry.purchase.budgetItemId) {
      const itemRange = `'Rincian Anggaran'!$F${itemStart}:$F${itemEnd}`;
      const lookup = (sourceColumn: string) => `IFERROR(INDEX('Rincian Anggaran'!${sourceColumn}${itemStart}:${sourceColumn}${itemEnd},MATCH($D${rowNumber},${itemRange},0)),"")`;
      setFormula(transactionSheet, rowNumber, 3, `IF($D${rowNumber}="","",${lookup('E')})`, entry ? categories.find((category) => category.id === entry.purchase.categoryId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 5, `IF($D${rowNumber}="","",${lookup('H')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.name ?? '' : '');
      setFormula(transactionSheet, rowNumber, 9, `IF($D${rowNumber}="","",${lookup('K')})`, entry ? entry.activity.items.find((item) => item.id === entry.purchase.budgetItemId)?.unit ?? '' : '');
    }
    setFormula(transactionSheet, rowNumber, 11, `IF(OR(H${rowNumber}="",H${rowNumber}<=0,J${rowNumber}=""),"",H${rowNumber}*J${rowNumber})`, entry ? purchaseAmount(entry.purchase) : '');
  }
  styleRows(transactionSheet, FIRST_DATA_ROW, purchaseEnd, {
    inputColumns: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 12, 13, 14],
    formulaColumns: [11],
    currencyColumns: [10, 11],
    numberColumns: [8],
    dateColumns: [2],
    wrapColumns: [5, 6, 7, 14],
  });
  for (let row = FIRST_DATA_ROW; row <= purchaseEnd; row += 1) {
    transactionSheet.getCell(row, 2).dataValidation = { type: 'date', operator: 'greaterThan', formulae: ['DATE(2000,1,1)'], allowBlank: true };
    transactionSheet.getCell(row, 8).dataValidation = { type: 'decimal', operator: 'greaterThan', formulae: [0], allowBlank: true };
    transactionSheet.getCell(row, 10).dataValidation = { type: 'decimal', operator: 'greaterThanOrEqual', formulae: [0], allowBlank: true };
  }
  addFilter(transactionSheet, 14, purchaseEnd);

  const inputSheet = createDataSheet(
    workbook,
    'Input Bulanan',
    'INPUT REALISASI BULANAN',
    'Nilai manual dari workspace. Jika transaksi pembelian tersedia pada kategori dan bulan yang sama, nilai transaksi akan dipakai oleh Realisasi Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember', 'Catatan'],
    [20, 34, 10, 24, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 16, 28],
  );
  categoryRows.forEach(({ activity, category }) => {
    const fallback = activity.manualMonthlyRealization?.[category.id] ?? activity.monthlyRealization[category.id] ?? Array(12).fill(0);
    inputSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      ...Array.from({ length: 12 }, (_, month) => Number(fallback[month] ?? 0)), '',
    ]);
  });
  styleRows(inputSheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    inputColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 12 }, (_, index) => index + 5),
    wrapColumns: [2, 4],
  });
  addFilter(inputSheet, 17, FIRST_DATA_ROW + categoryRows.length - 1);

  const monthlySheet = createDataSheet(
    workbook,
    'Realisasi Bulanan',
    'REALISASI KEUANGAN BULANAN',
    'Rumus mengutamakan transaksi aktual pada bulan dan kategori terkait; jika tidak ada transaksi, rumus mengambil Input Bulanan.',
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori', 'Pagu', ...Array.from({ length: 12 }, (_, month) => formatMonth(month)), 'Total setahun', 'Serapan', 'Sisa'],
    [20, 34, 10, 24, 18, ...Array(12).fill(16), 18, 13, 18],
  );
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = FIRST_DATA_ROW + index;
    monthlySheet.addRow([activity.code, activity.name, activity.fiscalYear, category.name, null, ...Array(12).fill(null), null, null, null]);
    const detailCode = `'Rincian Anggaran'!$A$${itemStart}:$A$${itemEnd}`;
    const detailCategory = `'Rincian Anggaran'!$E$${itemStart}:$E$${itemEnd}`;
    const detailBudget = `'Rincian Anggaran'!$M$${itemStart}:$M$${itemEnd}`;
    setFormula(monthlySheet, rowNumber, 5, `SUMIFS(${detailBudget},${detailCode},$A${rowNumber},${detailCategory},$D${rowNumber})`, budget);
    for (let month = 0; month < 12; month += 1) {
      const monthColumn = 6 + month;
      const inputColumn = 5 + month;
      const excelColumn = String.fromCharCode(64 + inputColumn);
      const activityRange = `'Transaksi Pembelian'!$A$${FIRST_DATA_ROW}:$A$${purchaseEnd}`;
      const categoryRange = `'Transaksi Pembelian'!$C$${FIRST_DATA_ROW}:$C$${purchaseEnd}`;
      const dateRange = `'Transaksi Pembelian'!$B$${FIRST_DATA_ROW}:$B$${purchaseEnd}`;
      const totalRange = `'Transaksi Pembelian'!$K$${FIRST_DATA_ROW}:$K$${purchaseEnd}`;
      const startDate = `DATE($C${rowNumber},${month + 1},1)`;
      const endDate = `EDATE(${startDate},1)`;
      const quantityRange = `'Transaksi Pembelian'!$H${FIRST_DATA_ROW}:$H${purchaseEnd}`;
      const count = `COUNTIFS(${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      const total = `SUMIFS(${totalRange},${activityRange},$A${rowNumber},${categoryRange},$D${rowNumber},${dateRange},">="&${startDate},${dateRange},"<"&${endDate},${quantityRange},">0")`;
      setFormula(monthlySheet, rowNumber, monthColumn, `IF(${count}>0,${total},'Input Bulanan'!${excelColumn}${rowNumber})`, monthly[month] ?? 0);
    }
    setFormula(monthlySheet, rowNumber, 18, `SUM(F${rowNumber}:Q${rowNumber})`, monthly.reduce((sum, amount) => sum + amount, 0));
    const rate = budget > 0 ? monthly.reduce((sum, amount) => sum + amount, 0) / budget : 0;
    setFormula(monthlySheet, rowNumber, 19, `IFERROR(R${rowNumber}/E${rowNumber},0)`, rate);
    setFormula(monthlySheet, rowNumber, 20, `E${rowNumber}-R${rowNumber}`, budget - monthly.reduce((sum, amount) => sum + amount, 0));
  });
  styleRows(monthlySheet, FIRST_DATA_ROW, Math.max(FIRST_DATA_ROW, FIRST_DATA_ROW + categoryRows.length - 1), {
    formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
    currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5),
    percentColumns: [19],
    wrapColumns: [2, 4],
  });
  addFilter(monthlySheet, 20, FIRST_DATA_ROW + categoryRows.length - 1);

  const periodicHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    'Triwulan I (Jan–Mar)', 'Triwulan II (Apr–Jun)', 'Triwulan III (Jul–Sep)', 'Triwulan IV (Okt–Des)',
    'Semester I (Jan–Jun)', 'Semester II (Jul–Des)',
    'Total 1 tahun (Jan–Des)', 'Serapan 1 tahun (%)', 'Sisa anggaran 1 tahun (Rp)',
  ];
  const periodicSheet = createGroupedDataSheet(
    workbook,
    'Rekapitulasi 3-6-12 Bulan',
    'REKAPITULASI REALISASI KEUANGAN BERKALA',
    'Rekap Triwulan (3 bulan), Semester (6 bulan), dan Tahunan (12 bulan). Semua angka ditarik dari Database Bulanan/Realisasi Bulanan.',
    periodicHeaders,
    [20, 34, 10, 24, 20, 19, 19, 19, 19, 19, 19, 20, 15, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'PERHITUNGAN SETIAP 3 BULAN (TRIWULAN)', start: 6, end: 9 },
      { label: 'PERHITUNGAN SETIAP 6 BULAN (SEMESTER)', start: 10, end: 11 },
      { label: 'PERHITUNGAN 1 TAHUN (TAHUNAN)', start: 12, end: 14 },
    ],
  );
  const periodicStartRow = 6;
  const monthlyColumnNames = Array.from({ length: 12 }, (_, month) => String.fromCharCode(70 + month));
  categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
    const rowNumber = periodicStartRow + index;
    const sourceRow = FIRST_DATA_ROW + index;
    periodicSheet.addRow([
      activity.code, activity.name, activity.fiscalYear, category.name,
      null, null, null, null, null, null, null, null, null, null,
    ]);
    setFormula(periodicSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
    const quarterRanges = [
      [0, 2], [3, 5], [6, 8], [9, 11],
    ] as const;
    const quarterTotals = quarterRanges.map(([start, end]) =>
      monthly.slice(start, end + 1).reduce((sum, amount) => sum + amount, 0),
    );
    quarterRanges.forEach(([start, end], quarter) => {
      const firstColumn = monthlyColumnNames[start]!;
      const lastColumn = monthlyColumnNames[end]!;
      setFormula(
        periodicSheet,
        rowNumber,
        6 + quarter,
        "SUM('Realisasi Bulanan'!" + firstColumn + sourceRow + ':' + lastColumn + sourceRow + ')',
        quarterTotals[quarter]!,
      );
    });
    const semesterOne = monthly.slice(0, 6).reduce((sum, amount) => sum + amount, 0);
    const semesterTwo = monthly.slice(6, 12).reduce((sum, amount) => sum + amount, 0);
    const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(periodicSheet, rowNumber, 10, 'SUM(F' + rowNumber + ':G' + rowNumber + ')', semesterOne);
    setFormula(periodicSheet, rowNumber, 11, 'SUM(H' + rowNumber + ':I' + rowNumber + ')', semesterTwo);
    setFormula(periodicSheet, rowNumber, 12, 'SUM(F' + rowNumber + ':I' + rowNumber + ')', annualRealized);
    setFormula(periodicSheet, rowNumber, 13, 'IFERROR(L' + rowNumber + '/E' + rowNumber + ',0)', budget > 0 ? annualRealized / budget : 0);
    setFormula(periodicSheet, rowNumber, 14, 'E' + rowNumber + '-L' + rowNumber, budget - annualRealized);
  });
  if (categoryRows.length > 0) {
    const periodicEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(periodicSheet, periodicStartRow, periodicEndRow, {
      formulaColumns: Array.from({ length: 10 }, (_, index) => index + 5),
      currencyColumns: [5, 6, 7, 8, 9, 10, 11, 12, 14],
      percentColumns: [13],
      wrapColumns: [2, 4],
    });
    periodicSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: periodicEndRow, column: 14 },
    };
    const totalRow = periodicEndRow + 1;
    periodicSheet.addRow(['', '', '', 'TOTAL KESELURUHAN', ...Array(10).fill(null)]);
    for (let column = 5; column <= 12; column += 1) {
      const columnName = String.fromCharCode(64 + column);
      const total = column === 5
        ? categoryRows.reduce((sum, row) => sum + row.budget, 0)
        : column === 6 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 3).reduce((a, b) => a + b, 0), 0)
        : column === 7 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(3, 6).reduce((a, b) => a + b, 0), 0)
        : column === 8 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 9).reduce((a, b) => a + b, 0), 0)
        : column === 9 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(9, 12).reduce((a, b) => a + b, 0), 0)
        : column === 10 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(0, 6).reduce((a, b) => a + b, 0), 0)
        : column === 11 ? categoryRows.reduce((sum, row) => sum + row.monthly.slice(6, 12).reduce((a, b) => a + b, 0), 0)
        : categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
      setFormula(periodicSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + periodicEndRow + ')', total);
    }
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalRealized = categoryRows.reduce((sum, row) => sum + row.monthly.reduce((a, b) => a + b, 0), 0);
    setFormula(periodicSheet, totalRow, 13, 'IFERROR(L' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(periodicSheet, totalRow, 14, 'E' + totalRow + '-L' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(periodicSheet, totalRow, 14);
  } else {
    periodicSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk direkap.', ...Array(10).fill('')]);
  }

  const monthNames = Array.from({ length: 12 }, (_, month) => formatMonth(month));
  const databaseHeaders = [
    'Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Kategori belanja', 'Pagu anggaran 1 tahun (Rp)',
    ...monthNames, 'Total 1 tahun (Rp)', 'Serapan 1 tahun (%)', 'Sisa anggaran (Rp)',
  ];
  const databaseSheet = createGroupedDataSheet(
    workbook,
    'Database Bulanan',
    'DATABASE REALISASI KEUANGAN BULANAN (JANUARI–DESEMBER)',
    'Setiap baris menunjukkan satu kategori dalam satu kegiatan. Nilai bulan, total tahunan, serapan, dan sisa terhubung dengan lembar Realisasi Bulanan.',
    databaseHeaders,
    [20, 34, 10, 24, 21, ...Array(12).fill(15), 20, 16, 21],
    [
      { label: 'IDENTITAS KEGIATAN', start: 1, end: 4 },
      { label: 'PAGU ANGGARAN', start: 5, end: 5 },
      { label: 'REALISASI PER BULAN', start: 6, end: 17 },
      { label: 'REKAPITULASI TAHUNAN', start: 18, end: 20 },
    ],
  );
  if (categoryRows.length > 0) {
    categoryRows.forEach(({ activity, category, monthly, budget }, index) => {
      const rowNumber = periodicStartRow + index;
      const sourceRow = FIRST_DATA_ROW + index;
      databaseSheet.addRow([
        activity.code, activity.name, activity.fiscalYear, category.name,
        null, ...Array(12).fill(null), null, null, null,
      ]);
      setFormula(databaseSheet, rowNumber, 5, "'Realisasi Bulanan'!E" + sourceRow, budget);
      for (let month = 0; month < 12; month += 1) {
        const sourceColumn = String.fromCharCode(70 + month);
        setFormula(databaseSheet, rowNumber, 6 + month, "'Realisasi Bulanan'!" + sourceColumn + sourceRow, monthly[month] ?? 0);
      }
      const annualRealized = monthly.reduce((sum, amount) => sum + amount, 0);
      setFormula(databaseSheet, rowNumber, 18, "'Realisasi Bulanan'!R" + sourceRow, annualRealized);
      setFormula(databaseSheet, rowNumber, 19, "'Realisasi Bulanan'!S" + sourceRow, budget > 0 ? annualRealized / budget : 0);
      setFormula(databaseSheet, rowNumber, 20, "'Realisasi Bulanan'!T" + sourceRow, budget - annualRealized);
    });
    const databaseEndRow = periodicStartRow + categoryRows.length - 1;
    styleRows(databaseSheet, periodicStartRow, databaseEndRow, {
      formulaColumns: Array.from({ length: 16 }, (_, index) => index + 5),
      currencyColumns: Array.from({ length: 15 }, (_, index) => index + 5).concat([20]),
      percentColumns: [19],
      wrapColumns: [2, 4],
    });
    databaseSheet.autoFilter = {
      from: { row: 5, column: 1 },
      to: { row: databaseEndRow, column: 20 },
    };
    const totalRow = databaseEndRow + 1;
    databaseSheet.addRow(['', '', '', 'TOTAL REALISASI PER BULAN', ...Array(16).fill(null)]);
    const totalBudget = categoryRows.reduce((sum, row) => sum + row.budget, 0);
    const totalMonthly = Array.from({ length: 12 }, (_, month) =>
      categoryRows.reduce((sum, row) => sum + (row.monthly[month] ?? 0), 0),
    );
    const totalRealized = totalMonthly.reduce((sum, amount) => sum + amount, 0);
    setFormula(databaseSheet, totalRow, 5, 'SUM(E' + periodicStartRow + ':E' + databaseEndRow + ')', totalBudget);
    totalMonthly.forEach((amount, month) => {
      const column = 6 + month;
      const columnName = String.fromCharCode(64 + column);
      setFormula(databaseSheet, totalRow, column, 'SUM(' + columnName + periodicStartRow + ':' + columnName + databaseEndRow + ')', amount);
    });
    setFormula(databaseSheet, totalRow, 18, 'SUM(R' + periodicStartRow + ':R' + databaseEndRow + ')', totalRealized);
    setFormula(databaseSheet, totalRow, 19, 'IFERROR(R' + totalRow + '/E' + totalRow + ',0)', totalBudget > 0 ? totalRealized / totalBudget : 0);
    setFormula(databaseSheet, totalRow, 20, 'E' + totalRow + '-R' + totalRow, totalBudget - totalRealized);
    styleGroupedTotalRow(databaseSheet, totalRow, 20);
  } else {
    databaseSheet.addRow(['', '', '', 'Belum ada data kegiatan untuk ditampilkan.', ...Array(16).fill('')]);
  }

  if (data.logs?.length) {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Riwayat yang tersedia pada workspace saat file diekspor.',
      ['Waktu', 'Pengguna', 'Aksi', 'Ringkasan', 'ID kegiatan'],
      [22, 24, 24, 70, 24],
    );
    data.logs.forEach((log) => logSheet.addRow([log.occurredAt, log.actor, log.action, log.summary, log.activityId ?? '']));
    styleRows(logSheet, FIRST_DATA_ROW, FIRST_DATA_ROW + data.logs.length - 1, { wrapColumns: [4] });
    addFilter(logSheet, 5, FIRST_DATA_ROW + data.logs.length - 1);
  } else {
    const logSheet = createDataSheet(
      workbook,
      'Riwayat Aktivitas',
      'RIWAYAT AKTIVITAS WORKSPACE',
      'Belum ada catatan aktivitas pada workspace saat file diekspor.',
      ['Keterangan'],
      [100],
    );
    logSheet.addRow(['Belum ada riwayat aktivitas yang dapat diekspor.']);
  }

  // Keep currency cells visually consistent and make summary input/result colors easy to identify.
  summary.getCell('B5').numFmt = numberFormat;
  summary.getCell('D5').numFmt = numberFormat;
  summary.getCell('F5').numFmt = currencyFormat;
  summary.getCell('H5').numFmt = currencyFormat;
  summary.getCell('J5').numFmt = currencyFormat;
  summary.getRow(5).height = 30;
  summary.getRow(5).eachCell((cell) => {
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.font = { name: 'Aptos', size: 11, bold: true, color: { argb: palette.greenText } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: palette.green } };
  });

  for (const sheet of workbook.worksheets) {
    sheet.views = (sheet.views ?? []).map((view) => ({ ...view, showGridLines: false, zoomScale: view.zoomScale ?? 90 }));
    if (!sheet.properties.tabColor) sheet.properties.tabColor = { argb: palette.blueText };
    sheet.headerFooter = {
      oddFooter: '&LRealiTrack | Laporan anggaran dan realisasi&RHalaman &P dari &N',
    };
  }

  const output = await workbook.xlsx.writeBuffer();
  return new Uint8Array(output);
}

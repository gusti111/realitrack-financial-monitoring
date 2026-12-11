import {
  activityMetrics,
  categoryMetrics,
  itemActualVolume,
  itemBudget,
  itemRealizedAmount,
  purchaseAmount,
  quarterTotals,
} from './metrics';
import { getWorkspaceCategories } from './storage';
import { formatMonth } from './format';
import type { Activity, BudgetCategory, WorkspaceData } from '../types';

type Cell = string | number;
type Sheet = { name: string; rows: Cell[][] };

function xmlEscape(value: unknown): string {
  return String(value ?? '').replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&apos;');
}

function safeSheetName(raw: string, used: Set<string>): string {
  const base = (raw || 'Laporan').replace(/[\\/?*\[\]:]/g, ' ').trim().slice(0, 31) || 'Laporan';
  let name = base;
  let suffix = 2;
  while (used.has(name.toLowerCase())) {
    const ending = ` (${suffix++})`;
    name = `${base.slice(0, 31 - ending.length)}${ending}`;
  }
  used.add(name.toLowerCase());
  return name;
}

function makeSheetXml(sheet: Sheet): string {
  const rows = sheet.rows.map((row) => {
    const cells = row.map((value) => {
      const numeric = typeof value === 'number' && Number.isFinite(value);
      const type = numeric ? 'Number' : 'String';
      const style = numeric ? ' ss:StyleID="Number"' : '';
      return `<Cell${style}><Data ss:Type="${type}">${xmlEscape(numeric ? value : String(value ?? ''))}</Data></Cell>`;
    }).join('');
    return `<Row>${cells}</Row>`;
  }).join('');
  return `<Worksheet ss:Name="${xmlEscape(sheet.name)}"><Table>${rows}</Table><WorksheetOptions xmlns="urn:schemas-microsoft-com:office:excel"><FreezePanes/><FrozenNoSplit/><SplitHorizontal>1</SplitHorizontal><TopRowBottomPane>1</TopRowBottomPane></WorksheetOptions></Worksheet>`;
}

function sum(values: number[]): number {
  return values.reduce((total, value) => total + (Number.isFinite(value) ? value : 0), 0);
}

function buildActivityRows(activity: Activity, categories: readonly BudgetCategory[]): Cell[][] {
  const rows: Cell[][] = [
    ['LAPORAN REALISASI FISIK DAN KEUANGAN'],
    ['Kode kegiatan', activity.code],
    ['Nama kegiatan', activity.name],
    ['Program', activity.program],
    ['Sumber dana', activity.fundingSource],
    ['Tahun anggaran', activity.fiscalYear],
    ['Unit kerja', activity.unit],
    ['Lokasi', activity.location],
    ['Bulan laporan', formatMonth(activity.reportMonth ?? 0)],
    ['Pejabat penandatangan', activity.signatoryName ?? ''],
    ['NIP pejabat', activity.signatoryNip ?? ''],
    ['PPTK', activity.pptkName ?? ''],
    ['NIP PPTK', activity.pptkNip ?? ''],
    [],
    ['Kategori', 'Kode barang', 'Nama komponen', 'Spesifikasi teknis', 'Volume rencana', 'Satuan', 'Harga satuan', 'Pagu', 'Volume terealisasi', 'Realisasi pembelian', 'Sisa pagu', 'Progres fisik (%)', 'Permasalahan', 'Tindak lanjut'],
  ];
  const categoryRows = categoryMetrics(activity, categories);
  for (const category of categories) {
    rows.push([category.name]);
    for (const item of activity.items.filter((entry) => entry.categoryId === category.id)) {
      const physical = item.plannedVolume > 0 ? itemActualVolume(activity, item) / item.plannedVolume * 100 : 0;
      const realized = itemRealizedAmount(activity, item);
      rows.push([
        category.name, item.itemCode ?? '', item.name, item.specifications ?? '',
        item.plannedVolume, item.unit, item.unitPrice, itemBudget(item),
        itemActualVolume(activity, item), realized, itemBudget(item) - realized,
        physical, item.issueDescription ?? '', item.followUp ?? '',
      ]);
    }
    const summary = categoryRows.find((entry) => entry.categoryId === category.id);
    rows.push(['Subtotal kategori', category.name, '', '', '', '', '', summary?.budget ?? 0, '', summary?.realized ?? 0, summary?.remaining ?? 0]);
    rows.push([]);
  }
  const metrics = activityMetrics(activity, categories);
  rows.push(['TOTAL KEGIATAN', '', '', '', '', '', '', metrics.budget, '', metrics.realized, metrics.remaining, metrics.physicalRate]);
  return rows;
}

export function buildExcelWorkbook(data: WorkspaceData): string {
  const categories = getWorkspaceCategories(data);
  const used = new Set<string>();
  const sheets: Sheet[] = [];
  const add = (name: string, rows: Cell[][]) => sheets.push({ name: safeSheetName(name, used), rows });

  const summaryRows: Cell[][] = [
    ['REALITRACK — REKAP REALISASI KEGIATAN'],
    ['Dibuat pada', new Date().toLocaleString('id-ID')],
    [],
    ['Kode kegiatan', 'Nama kegiatan', 'Tahun', 'Sumber dana', 'Unit kerja', 'Status', 'Jumlah item', 'Pagu', 'Realisasi', 'Sisa', 'Serapan (%)', 'Progres fisik (%)'],
  ];
  for (const activity of data.activities) {
    const metrics = activityMetrics(activity, categories);
    summaryRows.push([
      activity.code, activity.name, activity.fiscalYear, activity.fundingSource, activity.unit,
      activity.status, metrics.itemCount, metrics.budget, metrics.realized, metrics.remaining,
      metrics.financialRate, metrics.physicalRate,
    ]);
  }
  add('Ringkasan', summaryRows);

  for (const activity of data.activities) {
    add(`Realisasi ${activity.code}`, buildActivityRows(activity, categories));
    for (const category of categories) {
      const lines = activity.items.filter((item) => item.categoryId === category.id);
      const purchases = activity.purchaseRecords ?? [];
      const rows: Cell[][] = [
        [`RINCIAN BELANJA — ${category.name}`],
        ['Kegiatan', activity.name],
        ['Kode kegiatan', activity.code],
        [],
        ['Tanggal', 'Nama barang', 'Spesifikasi', 'Komponen tertaut', 'Jumlah', 'Harga satuan', 'Total', 'Penyedia', 'Nomor bukti', 'Catatan'],
      ];
      for (const purchase of purchases.filter((entry) => entry.categoryId === category.id)) {
        const linkedItem = lines.find((item) => item.id === purchase.budgetItemId);
        rows.push([
          purchase.purchaseDate, purchase.name, purchase.specification, linkedItem?.name ?? 'Belum ditautkan',
          purchase.quantity, purchase.unitPrice, purchaseAmount(purchase), purchase.supplier,
          purchase.reference, purchase.notes,
        ]);
      }
      rows.push([]);
      rows.push(['RINGKASAN KOMPONEN']);
      rows.push(['Nama komponen', 'Spesifikasi', 'Volume rencana', 'Volume realisasi', 'Pagu', 'Realisasi', 'Sisa']);
      for (const item of lines) {
        const amount = itemRealizedAmount(activity, item);
        rows.push([
          item.name, item.specifications ?? '', item.plannedVolume, itemActualVolume(activity, item),
          itemBudget(item), amount, itemBudget(item) - amount,
        ]);
      }
      add(`${activity.code} ${category.short}`, rows);
    }

    const monthlyRows: Cell[][] = [
      [`DATABASE REALISASI BULANAN — ${activity.name}`],
      ['Kategori', 'Pagu komponen', ...Array.from({ length: 12 }, (_, month) => formatMonth(month)), 'Total'],
    ];
    for (const metric of categoryMetrics(activity, categories)) {
      monthlyRows.push([metric.name, metric.budget, ...metric.monthly, sum(metric.monthly)]);
    }
    const monthTotals = Array.from({ length: 12 }, (_, month) =>
      categoryMetrics(activity, categories).reduce((total, metric) => total + (metric.monthly[month] ?? 0), 0),
    );
    monthlyRows.push(['TOTAL', sum(categoryMetrics(activity, categories).map((metric) => metric.budget)), ...monthTotals, sum(monthTotals)]);
    add(`Bulanan ${activity.code}`, monthlyRows);

    const categoryTotals = categoryMetrics(activity, categories);
    const monthlyTotals = Array.from({ length: 12 }, (_, month) =>
      categoryTotals.reduce((total, metric) => total + metric.monthly[month]!, 0),
    );
    const quarters = quarterTotals(monthlyTotals);
    const semesters = [sum(monthlyTotals.slice(0, 6)), sum(monthlyTotals.slice(6, 12))];
    const recapRows: Cell[][] = [
      [`REKAP TRIWULAN, SEMESTER DAN TAHUNAN — ${activity.name}`],
      ['Kategori', 'Pagu', 'TW I', 'TW II', 'TW III', 'TW IV', 'Semester I', 'Semester II', 'Total 1 Tahun', 'Serapan (%)', 'Sisa'],
    ];
    for (const metric of categoryTotals) {
      const part = quarterTotals(metric.monthly);
      const half = [sum(metric.monthly.slice(0, 6)), sum(metric.monthly.slice(6, 12))];
      recapRows.push([
        metric.name, metric.budget, ...part, ...half, metric.realized, metric.rate, metric.remaining,
      ]);
    }
    recapRows.push(['TOTAL', sum(categoryTotals.map((metric) => metric.budget)), ...quarters, ...semesters, sum(monthlyTotals),
      activityMetrics(activity, categories).financialRate, activityMetrics(activity, categories).remaining]);
    add(`Rekap ${activity.code}`, recapRows);
  }

  if (data.logs?.length) {
    add('Riwayat Aktivitas', [
      ['WAKTU', 'PENGGUNA', 'AKSI', 'RINGKASAN', 'ID KEGIATAN'],
      ...data.logs.map((log) => [log.occurredAt, log.actor, log.action, log.summary, log.activityId ?? '']),
    ]);
  }

  return `<?xml version="1.0" encoding="UTF-8"?><?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet" xmlns:html="http://www.w3.org/TR/REC-html40">
<Styles><Style ss:ID="Default" ss:Name="Normal"><Alignment ss:Vertical="Center"/><Font ss:FontName="Aptos" ss:Size="10"/></Style><Style ss:ID="Number"><NumberFormat ss:Format="#,##0.00;[Red]-#,##0.00"/></Style></Styles>
${sheets.map(makeSheetXml).join('')}
</Workbook>`;
}

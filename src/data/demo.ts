import { CATEGORY_OPTIONS, type Activity, type CategoryId, type WorkspaceData } from '../types';

const monthSeries = (
  amounts: Partial<Record<CategoryId, number[]>>,
): Record<CategoryId, number[]> => {
  return Object.fromEntries(
    CATEGORY_OPTIONS.map(({ id }) => [id, amounts[id] ?? Array(12).fill(0)]),
  ) as Record<CategoryId, number[]>;
};

const createActivity = (
  activity: Omit<Activity, 'updatedAt'>,
): Activity => ({ ...activity, updatedAt: new Date().toISOString() });

type DemoPurchaseSeed = [itemId: string, month: number, day: number, amount: number, quantity: number, name: string];

function createDemoPurchaseRecords(
  activityCode: string,
  items: Activity['items'],
  seeds: DemoPurchaseSeed[],
) {
  return seeds.map(([itemId, month, day, amount, quantity, name], index) => {
    const item = items.find((entry) => entry.id === itemId);
    if (!item) throw new Error(`Komponen simulasi ${itemId} tidak ditemukan.`);
    const serial = String(index + 1).padStart(3, '0');
    return {
      id: `demo-purchase-${activityCode.toLowerCase()}-${serial}`,
      budgetItemId: item.id,
      categoryId: item.categoryId,
      name,
      specification: item.unit,
      quantity,
      unitPrice: amount / quantity,
      purchaseDate: `2026-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`,
      supplier: ['CV Simulasi Perlengkapan', 'Toko Contoh Mandiri', 'PT Simulasi Pengadaan'][index % 3]!,
      reference: `SIM-${activityCode}-${serial}`,
      notes: 'DATA SIMULASI untuk demonstrasi RealiTrack; bukan bukti transaksi atau data pengadaan riil.',
    };
  });
}

export const demoWorkspace: WorkspaceData = {
  activities: [
    createActivity({
      id: 'act-001',
      code: 'PRG-001/2026',
      name: 'Penyusunan Laporan Kinerja Perangkat Daerah',
      program: 'Program Penunjang Urusan Pemerintahan Daerah',
      fundingSource: 'APBD',
      fiscalYear: 2026,
      unit: 'Bagian Perencanaan',
      location: 'Kantor Perangkat Daerah',
      status: 'Berjalan',
      items: [
        { id: 'i-001', categoryId: 'atk', name: 'Alat tulis dan perlengkapan administrasi', unit: 'Paket', plannedVolume: 12, unitPrice: 850000, actualVolume: 8 },
        { id: 'i-002', categoryId: 'paper', name: 'Kertas kerja dan bahan penggandaan', unit: 'Paket', plannedVolume: 8, unitPrice: 1250000, actualVolume: 6 },
        { id: 'i-003', categoryId: 'printing', name: 'Pencetakan dokumen laporan', unit: 'Paket', plannedVolume: 4, unitPrice: 2750000, actualVolume: 2 },
        { id: 'i-004', categoryId: 'computer', name: 'Bahan pendukung perangkat komputer', unit: 'Paket', plannedVolume: 5, unitPrice: 1650000, actualVolume: 3 },
        { id: 'i-005', categoryId: 'meeting', name: 'Konsumsi rapat koordinasi', unit: 'Kegiatan', plannedVolume: 10, unitPrice: 1800000, actualVolume: 7 },
        { id: 'i-006', categoryId: 'travel', name: 'Perjalanan koordinasi dalam daerah', unit: 'Kegiatan', plannedVolume: 6, unitPrice: 2400000, actualVolume: 3 },
      ],
      monthlyRealization: monthSeries({
        atk: [350000, 420000, 0, 560000, 420000, 0, 560000, 0, 0, 0, 0, 0],
        paper: [0, 750000, 0, 1250000, 0, 0, 1500000, 0, 0, 0, 0, 0],
        printing: [0, 0, 2750000, 0, 0, 2750000, 0, 0, 0, 0, 0, 0],
        computer: [0, 825000, 0, 0, 825000, 0, 825000, 0, 0, 0, 0, 0],
        meeting: [0, 900000, 0, 1800000, 0, 900000, 0, 1800000, 0, 0, 0, 0],
        travel: [0, 0, 1200000, 0, 0, 1200000, 0, 2400000, 0, 0, 0, 0],
      }),
      purchaseRecords: createDemoPurchaseRecords('PRG-001', [
        { id: 'i-001', categoryId: 'atk', name: 'Alat tulis dan perlengkapan administrasi', unit: 'Paket', plannedVolume: 12, unitPrice: 850000, actualVolume: 8 },
        { id: 'i-002', categoryId: 'paper', name: 'Kertas kerja dan bahan penggandaan', unit: 'Paket', plannedVolume: 8, unitPrice: 1250000, actualVolume: 6 },
        { id: 'i-003', categoryId: 'printing', name: 'Pencetakan dokumen laporan', unit: 'Paket', plannedVolume: 4, unitPrice: 2750000, actualVolume: 2 },
        { id: 'i-004', categoryId: 'computer', name: 'Bahan pendukung perangkat komputer', unit: 'Paket', plannedVolume: 5, unitPrice: 1650000, actualVolume: 3 },
        { id: 'i-005', categoryId: 'meeting', name: 'Konsumsi rapat koordinasi', unit: 'Kegiatan', plannedVolume: 10, unitPrice: 1800000, actualVolume: 7 },
        { id: 'i-006', categoryId: 'travel', name: 'Perjalanan koordinasi dalam daerah', unit: 'Kegiatan', plannedVolume: 6, unitPrice: 2400000, actualVolume: 3 },
      ], [
        ['i-001', 1, 12, 350000, 1, 'Paket alat tulis administrasi'],
        ['i-001', 2, 14, 420000, 1, 'Paket alat tulis administrasi'],
        ['i-001', 4, 10, 560000, 2, 'Paket alat tulis administrasi'],
        ['i-001', 5, 12, 420000, 2, 'Paket alat tulis administrasi'],
        ['i-001', 7, 15, 560000, 2, 'Paket alat tulis administrasi'],
        ['i-002', 2, 16, 750000, 1, 'Paket kertas kerja dan cover'],
        ['i-002', 4, 18, 1250000, 2, 'Paket kertas kerja dan cover'],
        ['i-002', 7, 11, 1500000, 3, 'Paket kertas kerja dan cover'],
        ['i-003', 3, 9, 2750000, 1, 'Paket pencetakan dokumen laporan'],
        ['i-003', 6, 17, 2750000, 1, 'Paket pencetakan dokumen laporan'],
        ['i-004', 2, 20, 825000, 1, 'Bahan pendukung perangkat komputer'],
        ['i-004', 5, 13, 825000, 1, 'Bahan pendukung perangkat komputer'],
        ['i-004', 7, 19, 825000, 1, 'Bahan pendukung perangkat komputer'],
        ['i-005', 2, 21, 900000, 1, 'Konsumsi rapat koordinasi'],
        ['i-005', 4, 22, 1800000, 2, 'Konsumsi rapat koordinasi'],
        ['i-005', 6, 23, 900000, 1, 'Konsumsi rapat koordinasi'],
        ['i-005', 8, 24, 1800000, 3, 'Konsumsi rapat koordinasi'],
        ['i-006', 3, 25, 1200000, 1, 'Transportasi koordinasi dalam daerah'],
        ['i-006', 6, 26, 1200000, 1, 'Transportasi koordinasi dalam daerah'],
        ['i-006', 8, 27, 2400000, 1, 'Transportasi koordinasi dalam daerah'],
      ]),
    }),
    createActivity({
      id: 'act-002',
      code: 'PRG-002/2026',
      name: 'Pelayanan Administrasi Perkantoran',
      program: 'Program Penunjang Urusan Pemerintahan Daerah',
      fundingSource: 'APBD',
      fiscalYear: 2026,
      unit: 'Subbagian Umum',
      location: 'Kantor Perangkat Daerah',
      status: 'Berjalan',
      items: [
        { id: 'i-007', categoryId: 'atk', name: 'Kebutuhan ATK operasional', unit: 'Paket', plannedVolume: 12, unitPrice: 1100000, actualVolume: 7 },
        { id: 'i-008', categoryId: 'paper', name: 'Kertas dan perlengkapan arsip', unit: 'Paket', plannedVolume: 10, unitPrice: 950000, actualVolume: 5 },
        { id: 'i-009', categoryId: 'office', name: 'Peralatan kebersihan dan ruang kerja', unit: 'Paket', plannedVolume: 8, unitPrice: 1800000, actualVolume: 4 },
        { id: 'i-010', categoryId: 'meeting', name: 'Konsumsi kegiatan internal', unit: 'Kegiatan', plannedVolume: 12, unitPrice: 1250000, actualVolume: 6 },
      ],
      monthlyRealization: monthSeries({
        atk: [750000, 0, 1100000, 0, 750000, 0, 1100000, 0, 0, 0, 0, 0],
        paper: [0, 950000, 0, 0, 950000, 0, 0, 950000, 0, 0, 0, 0],
        office: [0, 0, 1800000, 0, 0, 1800000, 0, 0, 0, 0, 0, 0],
        meeting: [625000, 0, 625000, 0, 1250000, 0, 0, 1250000, 0, 0, 0, 0],
      }),
      purchaseRecords: createDemoPurchaseRecords('PRG-002', [
        { id: 'i-007', categoryId: 'atk', name: 'Kebutuhan ATK operasional', unit: 'Paket', plannedVolume: 12, unitPrice: 1100000, actualVolume: 7 },
        { id: 'i-008', categoryId: 'paper', name: 'Kertas dan perlengkapan arsip', unit: 'Paket', plannedVolume: 10, unitPrice: 950000, actualVolume: 5 },
        { id: 'i-009', categoryId: 'office', name: 'Peralatan kebersihan dan ruang kerja', unit: 'Paket', plannedVolume: 8, unitPrice: 1800000, actualVolume: 4 },
        { id: 'i-010', categoryId: 'meeting', name: 'Konsumsi kegiatan internal', unit: 'Kegiatan', plannedVolume: 12, unitPrice: 1250000, actualVolume: 6 },
      ], [
        ['i-007', 1, 8, 750000, 1, 'Paket ATK operasional'],
        ['i-007', 3, 10, 1100000, 1, 'Paket ATK operasional'],
        ['i-007', 5, 12, 750000, 1, 'Paket ATK operasional'],
        ['i-007', 7, 14, 1100000, 4, 'Paket ATK operasional'],
        ['i-008', 2, 9, 950000, 1, 'Paket kertas dan perlengkapan arsip'],
        ['i-008', 5, 11, 950000, 2, 'Paket kertas dan perlengkapan arsip'],
        ['i-008', 8, 13, 950000, 2, 'Paket kertas dan perlengkapan arsip'],
        ['i-009', 3, 15, 1800000, 2, 'Paket peralatan kebersihan dan ruang kerja'],
        ['i-009', 6, 17, 1800000, 2, 'Paket peralatan kebersihan dan ruang kerja'],
        ['i-010', 1, 18, 625000, 1, 'Konsumsi kegiatan internal'],
        ['i-010', 3, 20, 625000, 1, 'Konsumsi kegiatan internal'],
        ['i-010', 5, 22, 1250000, 2, 'Konsumsi kegiatan internal'],
        ['i-010', 8, 24, 1250000, 2, 'Konsumsi kegiatan internal'],
      ]),
    }),
    createActivity({
      id: 'act-003',
      code: 'PRG-003/2026',
      name: 'Peningkatan Sarana dan Prasarana Kerja',
      program: 'Program Penunjang Urusan Pemerintahan Daerah',
      fundingSource: 'APBD',
      fiscalYear: 2026,
      unit: 'Bagian Umum',
      location: 'Kantor Perangkat Daerah',
      status: 'Berjalan',
      items: [
        { id: 'i-011', categoryId: 'computer', name: 'Perangkat pendukung pengolahan data', unit: 'Unit', plannedVolume: 6, unitPrice: 4250000, actualVolume: 0 },
        { id: 'i-012', categoryId: 'office', name: 'Perabot ruang kerja', unit: 'Unit', plannedVolume: 5, unitPrice: 3500000, actualVolume: 0 },
        { id: 'i-013', categoryId: 'printing', name: 'Bahan cetak dan dokumentasi', unit: 'Paket', plannedVolume: 4, unitPrice: 1500000, actualVolume: 0 },
      ],
      monthlyRealization: monthSeries({}),
      purchaseRecords: [
        {
          id: 'demo-purchase-001',
          budgetItemId: 'i-011',
          categoryId: 'computer',
          name: 'Monitor LED 24 inci',
          specification: 'Monitor LED 24 inci, resolusi Full HD',
          quantity: 2,
          unitPrice: 1850000,
          purchaseDate: '2026-10-10',
          supplier: 'PT Contoh Teknologi',
          reference: 'INV-DEMO-001',
          notes: 'Contoh transaksi untuk demonstrasi tautan komponen dan progres fisik.',
        },
        {
          id: 'demo-purchase-002',
          budgetItemId: 'i-012',
          categoryId: 'office',
          name: 'Kursi kerja ergonomis',
          specification: 'Kursi kerja dengan sandaran punggung',
          quantity: 2,
          unitPrice: 1600000,
          purchaseDate: '2026-11-03',
          supplier: 'CV Simulasi Perkantoran',
          reference: 'INV-DEMO-002',
          notes: 'Contoh transaksi pembelian perabot kantor.',
        },
        {
          id: 'demo-purchase-003',
          budgetItemId: 'i-013',
          categoryId: 'printing',
          name: 'Pencetakan dokumen kegiatan',
          specification: 'Pencetakan dan penjilidan dokumen',
          quantity: 1,
          unitPrice: 1200000,
          purchaseDate: '2026-11-15',
          supplier: 'Percetakan Contoh Mandiri',
          reference: 'INV-DEMO-003',
          notes: 'Contoh transaksi untuk melihat realisasi bulanan.',
        },
      ],
    }),
  ],
  logs: [
    {
      id: 'demo-log-001',
      occurredAt: '2026-10-10T09:15:00.000Z',
      actor: 'Operator Simulasi',
      action: 'Tambah transaksi',
      summary: '[DATA SIMULASI] Mencatat pembelian alat tulis administrasi untuk PRG-001/2026.',
      activityId: 'act-001',
    },
    {
      id: 'demo-log-002',
      occurredAt: '2026-10-18T10:30:00.000Z',
      actor: 'Operator Simulasi',
      action: 'Tambah transaksi',
      summary: '[DATA SIMULASI] Memperbarui catatan pembelian kertas dan perlengkapan arsip untuk PRG-002/2026.',
      activityId: 'act-002',
    },
    {
      id: 'demo-log-003',
      occurredAt: '2026-11-03T08:45:00.000Z',
      actor: 'Operator Simulasi',
      action: 'Tambah transaksi',
      summary: '[DATA SIMULASI] Mencatat pembelian kursi kerja ergonomis untuk PRG-003/2026.',
      activityId: 'act-003',
    },
    {
      id: 'demo-log-004',
      occurredAt: '2026-11-15T14:20:00.000Z',
      actor: 'Operator Simulasi',
      action: 'Tambah transaksi',
      summary: '[DATA SIMULASI] Mencatat pencetakan dokumen kegiatan untuk PRG-003/2026.',
      activityId: 'act-003',
    },
  ],
};

export function freshDemoWorkspace(): WorkspaceData {
  return structuredClone(demoWorkspace);
}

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
};

export function freshDemoWorkspace(): WorkspaceData {
  return structuredClone(demoWorkspace);
}

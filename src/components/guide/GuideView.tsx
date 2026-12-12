import {
  ArrowRight,
  BookOpen,
  Calculator,
  ClipboardList,
  Download,
  FileSpreadsheet,
  FolderKanban,
  ShoppingCart,
  Wallet,
} from 'lucide-react';
import type { WorkspaceData, ViewKey } from '../../types';
import { activityMetrics, workspaceMetrics } from '../../lib/metrics';
import { formatCurrency, formatPercent } from '../../lib/format';

export function GuideView({
  data,
  onNavigate,
  onExportDemo,
}: {
  data: WorkspaceData;
  onNavigate: (view: ViewKey) => void;
  onExportDemo: () => void;
}) {
  const metrics = workspaceMetrics(data);
  const purchases = data.activities.flatMap((activity) =>
    (activity.purchaseRecords ?? []).map((purchase) => ({
      activity,
      purchase,
      total: purchase.quantity * purchase.unitPrice,
    })),
  );

  const steps = [
    {
      number: '01',
      title: 'Buat kegiatan',
      description: 'Isi kode, nama kegiatan, tahun anggaran, program, sumber dana, unit kerja, dan status.',
      view: 'activities' as const,
      action: 'Buka daftar kegiatan',
      icon: FolderKanban,
    },
    {
      number: '02',
      title: 'Susun rincian anggaran',
      description: 'Tambahkan komponen, kategori, volume rencana, satuan, dan harga satuan. Pagu komponen dihitung dari volume × harga satuan.',
      view: 'expenses' as const,
      action: 'Buka rincian belanja',
      icon: Wallet,
    },
    {
      number: '03',
      title: 'Catat pembelian aktual',
      description: 'Pilih komponen yang sesuai, lalu isi tanggal, jumlah, harga satuan, penyedia, dan nomor bukti. Total transaksi dihitung otomatis.',
      view: 'purchases' as const,
      action: 'Buka transaksi pembelian',
      icon: ShoppingCart,
    },
    {
      number: '04',
      title: 'Perbarui realisasi bulanan',
      description: 'Gunakan input manual bila belum ada transaksi untuk kategori dan bulan tersebut. Bila ada transaksi, aplikasi memakai nilai transaksi pada bulan itu.',
      view: 'monthly' as const,
      action: 'Buka database bulanan',
      icon: ClipboardList,
    },
    {
      number: '05',
      title: 'Pantau hasil dan progres',
      description: 'Tinjau realisasi keuangan, volume aktual, progres fisik, serapan, dan sisa anggaran. Keuangan dan fisik ditampilkan sebagai indikator terpisah.',
      view: 'reports' as const,
      action: 'Buka rekapitulasi',
      icon: Calculator,
    },
  ];

  return (
    <div className="guide-layout">
      <section className="panel guide-intro">
        <div className="guide-intro-icon"><BookOpen size={22} /></div>
        <div>
          <span className="eyebrow">PANDUAN PENGGUNAAN</span>
          <h2>Mulai dari kegiatan, catat realisasi, lalu periksa hasilnya.</h2>
          <p>Ikuti alur berikut secara berurutan. Data simulasi di halaman ini hanya contoh untuk belajar; data tersebut tidak dimasukkan ke workspace aktif dan tidak mengganti data Anda.</p>
        </div>
      </section>

      <section className="guide-metrics">
        <div className="panel guide-metric"><span>Contoh kegiatan</span><strong>{data.activities.length}</strong></div>
        <div className="panel guide-metric"><span>Komponen anggaran</span><strong>{metrics.itemCount}</strong></div>
        <div className="panel guide-metric"><span>Contoh transaksi</span><strong>{purchases.length}</strong></div>
        <div className="panel guide-metric"><span>Contoh total pagu</span><strong>{formatCurrency(metrics.budget)}</strong></div>
      </section>

      <section className="panel page-panel">
        <div className="panel-heading">
          <div><h3>Alur penggunaan aplikasi</h3><p>Gunakan tombol untuk membuka halaman fitur yang dijelaskan.</p></div>
        </div>
        <div className="guide-steps">
          {steps.map((step) => {
            const Icon = step.icon;
            return (
              <article className="guide-step" key={step.number}>
                <div className="guide-step-number">{step.number}</div>
                <div className="guide-step-icon"><Icon size={18} /></div>
                <div className="guide-step-copy">
                  <h4>{step.title}</h4>
                  <p>{step.description}</p>
                  <button className="text-action" onClick={() => onNavigate(step.view)}>{step.action} <ArrowRight size={14} /></button>
                </div>
              </article>
            );
          })}
        </div>
      </section>

      <section className="panel page-panel">
        <div className="panel-heading">
          <div><h3>Contoh data kegiatan</h3><p>Ringkasan dari workspace simulasi yang telah disediakan.</p></div>
        </div>
        <div className="table-scroll" role="region" aria-label="Contoh data kegiatan simulasi" tabIndex={0}>
          <table className="data-table">
            <thead><tr><th>Kode</th><th>Nama kegiatan</th><th>Status</th><th>Komponen</th><th>Pagu</th><th>Realisasi</th><th>Serapan</th><th>Progres fisik</th></tr></thead>
            <tbody>
              {data.activities.map((activity) => {
                const activityResult = activityMetrics(activity, data.categories);
                return <tr key={activity.id}>
                  <td>{activity.code}</td>
                  <td>{activity.name}</td>
                  <td>{activity.status}</td>
                  <td>{activityResult.itemCount}</td>
                  <td>{formatCurrency(activityResult.budget)}</td>
                  <td>{formatCurrency(activityResult.realized)}</td>
                  <td>{formatPercent(activityResult.financialRate)}</td>
                  <td>{formatPercent(activityResult.physicalRate)}</td>
                </tr>;
              })}
            </tbody>
          </table>
        </div>
      </section>

      <section className="panel page-panel">
        <div className="panel-heading">
          <div><h3>Contoh transaksi pembelian</h3><p>Transaksi ini tertaut ke komponen anggaran dan menjadi dasar perhitungan volume serta realisasi.</p></div>
        </div>
        <div className="table-scroll" role="region" aria-label="Contoh transaksi simulasi" tabIndex={0}>
          <table className="data-table">
            <thead><tr><th>Tanggal</th><th>Kode kegiatan</th><th>Barang/jasa</th><th>Jumlah</th><th>Harga satuan</th><th>Total</th><th>Nomor bukti</th></tr></thead>
            <tbody>
              {purchases.map(({ activity, purchase, total }) => (
                <tr key={purchase.id}>
                  <td>{purchase.purchaseDate}</td>
                  <td>{activity.code}</td>
                  <td>{purchase.name}</td>
                  <td>{purchase.quantity}</td>
                  <td>{formatCurrency(purchase.unitPrice)}</td>
                  <td>{formatCurrency(total)}</td>
                  <td>{purchase.reference}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        <div className="guide-note">
          <strong>Catatan simulasi:</strong> nama kegiatan, penyedia, transaksi, dan nominal di atas adalah data ilustratif untuk memahami alur. Jangan gunakan sebagai bukti atau data keuangan resmi.
        </div>
      </section>

      <section className="panel page-panel">
        <div className="panel-heading">
          <div><h3>Cara membaca hasil perhitungan</h3><p>Aturan ini mengikuti perhitungan yang digunakan aplikasi.</p></div>
        </div>
        <div className="guide-rules">
          <div><strong>Pagu komponen</strong><span>Volume rencana × harga satuan.</span></div>
          <div><strong>Total transaksi</strong><span>Jumlah pembelian × harga satuan transaksi.</span></div>
          <div><strong>Realisasi bulanan</strong><span>Transaksi untuk kategori dan bulan yang sama diutamakan. Bila tidak ada transaksi, aplikasi menggunakan angka realisasi manual bulan tersebut.</span></div>
          <div><strong>Serapan keuangan</strong><span>Total realisasi keuangan ÷ total pagu × 100%.</span></div>
          <div><strong>Progres fisik</strong><span>Rata-rata sederhana persentase volume aktual setiap komponen terhadap volume rencana.</span></div>
          <div><strong>Sisa anggaran</strong><span>Pagu − realisasi keuangan. Nilai negatif berarti realisasi melewati pagu dan perlu diperiksa.</span></div>
        </div>
      </section>

      <section className="panel guide-export">
        <div className="guide-export-copy">
          <div className="guide-export-icon"><FileSpreadsheet size={20} /></div>
          <div>
            <h3>Pelajari format ekspor Excel</h3>
            <p>Unduh workbook dengan data simulasi di atas. File berisi petunjuk, ringkasan, rincian anggaran, transaksi, input bulanan, realisasi bulanan, rekapitulasi, dan rumus Excel.</p>
          </div>
        </div>
        <button className="button-primary" onClick={onExportDemo}><Download size={15} /> Unduh contoh Excel</button>
      </section>
    </div>
  );
}

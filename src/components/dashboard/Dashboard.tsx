import {
  ArrowDownRight,
  ArrowUpRight,
  BarChart3,
  ChevronRight,
  CircleDollarSign,
  MoreHorizontal,
  TrendingUp,
  Wallet,
} from 'lucide-react';
import type { LucideIcon } from 'lucide-react';
import type { ActivityStatus, WorkspaceData } from '../../types';
import { formatCompactCurrency, formatCurrency, formatMonth, formatPercent } from '../../lib/format';
import { activityMetrics, workspaceCategoryMetrics, workspaceMetrics } from '../../lib/metrics';
import { getWorkspaceCategories } from '../../lib/storage';
export function Dashboard({
  data,
  metrics,
  categories,
  onOpenActivities,
  onOpenReports,
  year,
}: {
  data: WorkspaceData;
  metrics: ReturnType<typeof workspaceMetrics>;
  categories: ReturnType<typeof workspaceCategoryMetrics>;
  year: number;
  onOpenActivities: () => void;
  onOpenReports: () => void;
}) {
  const currentMonth = new Date().getMonth();
  const currentMonthSpend = metrics.monthly[currentMonth] ?? 0;
  const averageMonthly = metrics.monthly.reduce((total, amount) => total + amount, 0) / Math.max(1, metrics.monthly.filter((amount) => amount > 0).length);
  const completionCount = data.activities.filter((activity) => activity.status === 'Selesai').length;
  return (
    <>
      <section className="welcome-strip">
        <div className="welcome-copy"><div className="welcome-kicker"><span className="live-dot" /> MONITORING ANGGARAN {year}</div><h2>Halo, selamat bekerja.</h2><p>Berikut gambaran realisasi anggaran dari seluruh kegiatan pada workspace ini.</p></div>
        <div className="welcome-illustration"><div className="illustration-orbit orbit-one" /><div className="illustration-orbit orbit-two" /><div className="illustration-card"><BarChart3 size={27} /><span>FINANCE OVERVIEW</span><strong>{formatPercent(metrics.financialRate)}</strong></div><div className="illustration-dot dot-one" /><div className="illustration-dot dot-two" /></div>
      </section>

      <section className="metric-grid">
        <MetricCard label="Total pagu anggaran" value={formatCompactCurrency(metrics.budget)} note={`${data.activities.length} kegiatan terdaftar`} icon={Wallet} tone="blue" />
        <MetricCard label="Realisasi keuangan" value={formatCompactCurrency(metrics.realized)} note={`${formatPercent(metrics.financialRate)} dari total pagu`} icon={CircleDollarSign} tone="green" trend="up" />
        <MetricCard label="Sisa anggaran" value={formatCompactCurrency(metrics.remaining)} note="Pagu dikurangi realisasi" icon={ArrowDownRight} tone="amber" />
        <MetricCard label="Progres fisik rata-rata" value={formatPercent(metrics.physicalRate)} note={`${completionCount} kegiatan selesai`} icon={TrendingUp} tone="violet" />
      </section>

      <section className="dashboard-grid dashboard-grid-top">
        <div className="panel trend-panel">
          <div className="panel-heading"><div><h3>Tren realisasi bulanan</h3><p>Akumulasi realisasi keuangan per bulan</p></div><button className="text-action" onClick={onOpenReports}>Lihat laporan <ChevronRight size={14} /></button></div>
          <div className="chart-summary"><strong>{formatCurrency(metrics.realized)}</strong><span><span className="legend-dot blue-dot" /> Total realisasi tercatat</span></div>
          <MonthlyBarChart values={metrics.monthly} />
          <div className="chart-footnote"><span><i className="legend-dot blue-dot" /> Realisasi aktual</span><span>Rata-rata bulan aktif: <b>{formatCompactCurrency(averageMonthly)}</b></span><span>Bulan ini: <b>{formatCompactCurrency(currentMonthSpend)}</b></span></div>
        </div>
        <div className="panel progress-panel">
          <div className="panel-heading"><div><h3>Serapan per kategori</h3><p>Perbandingan pagu dan realisasi</p></div><button className="icon-button" aria-label="Opsi kategori" onClick={onOpenReports}><MoreHorizontal size={19} /></button></div>
          <div className="category-progress-list">
            {categories.map((category, index) => (
              <div className="category-progress" key={category.categoryId}>
                <div className="category-progress-top"><span>{category.name}</span><strong>{formatPercent(category.rate)}</strong></div>
                <div className="progress-track"><div className={`progress-fill progress-color-${index % 5}`} style={{ width: `${Math.min(100, Math.max(0, category.rate))}%` }} /></div>
                <div className="category-progress-bottom"><span>{formatCompactCurrency(category.realized)}</span><span>{formatCompactCurrency(category.budget)}</span></div>
              </div>
            ))}
          </div>
        </div>
      </section>

      <section className="panel activity-panel">
        <div className="panel-heading"><div><h3>Kegiatan terbaru</h3><p>Ringkasan kegiatan pada workspace</p></div><button className="text-action" onClick={onOpenActivities}>Semua kegiatan <ChevronRight size={14} /></button></div>
        <div className="table-scroll" role="region" aria-label="Tabel data, dapat digulir secara horizontal" tabIndex={0}>
          <table className="data-table">
            <thead><tr><th>Kegiatan</th><th>Unit kerja</th><th>Pagu anggaran</th><th>Realisasi</th><th>Serapan</th><th>Status</th></tr></thead>
            <tbody>
              {data.activities.slice(0, 5).map((activity) => {
                const summary = activityMetrics(activity, getWorkspaceCategories(data));
                return <tr key={activity.id}><td><div className="table-primary">{activity.name}</div><div className="table-secondary">{activity.code}</div></td><td>{activity.unit}</td><td>{formatCurrency(summary.budget)}</td><td>{formatCurrency(summary.realized)}</td><td><div className="table-progress"><div className="progress-track"><div className="progress-fill" style={{ width: `${Math.min(100, summary.financialRate)}%` }} /></div><span>{formatPercent(summary.financialRate)}</span></div></td><td><StatusBadge status={activity.status} /></td></tr>;
              })}
              {data.activities.length === 0 && <tr><td colSpan={6} className="empty-cell">Belum ada kegiatan yang ditambahkan.</td></tr>}
            </tbody>
          </table>
        </div>
      </section>
    </>
  );
}

export function MetricCard({ label, value, note, icon: Icon, tone, trend }: { label: string; value: string; note: string; icon: LucideIcon; tone: string; trend?: 'up' }) {
  return <article className="metric-card"><div className="metric-top"><span>{label}</span><div className={`metric-icon metric-${tone}`}><Icon size={18} /></div></div><strong className="metric-value">{value}</strong><div className="metric-note">{trend && <ArrowUpRight size={13} />}<span>{note}</span></div></article>;
}

function MonthlyBarChart({ values }: { values: number[] }) {
  const max = Math.max(...values, 1);
  return <div className="monthly-chart" role="img" aria-label="Grafik batang realisasi bulanan">
    {values.map((value, index) => <div className="chart-column" key={index} title={`${formatMonth(index)}: ${formatCurrency(value)}`}><div className="chart-bar-wrap"><div className={`chart-bar ${value > 0 ? 'chart-bar-filled' : ''}`} style={{ height: `${Math.max(value > 0 ? 5 : 1, (value / max) * 100)}%` }} /></div><span>{formatMonth(index, true)}</span></div>)}
  </div>;
}

export function StatusBadge({ status }: { status: ActivityStatus }) {
  return <span className={`status-badge status-${status.toLowerCase()}`}><i />{status}</span>;
}

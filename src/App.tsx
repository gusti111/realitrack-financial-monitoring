import { useEffect, useMemo, useRef, useState } from 'react';
import type { FormEvent, ReactNode } from 'react';
import {
  Activity as ActivityIcon,
  ArrowDownRight,
  ArrowUpRight,
  BarChart3,
  Bell,
  BriefcaseBusiness,
  CalendarDays,
  Check,
  ChevronDown,
  ChevronRight,
  CircleHelp,
  ClipboardList,
  CloudDownload,
  Database,
  Download,
  FileBarChart,
  FileSpreadsheet,
  FolderKanban,
  LayoutDashboard,
  LogOut,
  Menu,
  Moon,
  MoreHorizontal,
  Plus,
  Search,
  Settings,
  ShieldCheck,
  Sun,
  TrendingUp,
  Wallet,
  X,
  Pencil,
  Trash2,
  Upload,
  PackageCheck,
  CircleDollarSign,
  ShoppingCart,
  History,
  Tags,
} from 'lucide-react';
import type { LucideIcon } from 'lucide-react';
import { CATEGORY_OPTIONS, type Activity, type ActivityStatus, type ActivityLog, type BudgetCategory, type BudgetItem, type CategoryId, type PurchaseRecord, type ViewKey, type WorkspaceData } from './types';
import { freshDemoWorkspace } from './data/demo';
import { formatCompactCurrency, formatCurrency, formatMonth, formatNumber, formatPercent, downloadFile } from './lib/format';
import { activityMetrics, categoryMetrics, itemActualVolume, itemBudget, itemRealizedAmount, purchaseAmount, quarterTotals, workspaceCategoryMetrics, workspaceMetrics } from './lib/metrics';
import { buildCsv } from './lib/csv';
import { getWorkspaceCategories, isLocalDemoStorage, isWorkspaceData, loadWorkspace, replaceWorkspace, saveWorkspace } from './lib/storage';
import { parseNonNegativeNumberInput, validateActivityInput, validateBudgetItemInput, validateCategoryInput, validatePurchaseRecordInput } from './lib/validation';
import { cloudEnabled, loadCloudWorkspace, saveCloudWorkspace, supabase } from './lib/supabase';
import { readCloudCache, writeCloudCache, clearCloudCache } from './lib/cloud-cache';
import { buildExcelWorkbook } from './lib/excel';
import { AuthScreen } from './components/AuthScreen';
import { PasswordRecoveryScreen } from './components/PasswordRecoveryScreen';

const NAV_ITEMS: { key: ViewKey; label: string; icon: LucideIcon; group: string }[] = [
  { key: 'dashboard', label: 'Ringkasan', icon: LayoutDashboard, group: 'WORKSPACE' },
  { key: 'activities', label: 'Daftar Kegiatan', icon: FolderKanban, group: 'WORKSPACE' },
  { key: 'realization', label: 'Realisasi Fisik', icon: ActivityIcon, group: 'MONITORING' },
  { key: 'expenses', label: 'Rincian Belanja', icon: ClipboardList, group: 'MONITORING' },
  { key: 'purchases', label: 'Transaksi Pembelian', icon: ShoppingCart, group: 'MONITORING' },
  { key: 'monthly', label: 'Database Bulanan', icon: Database, group: 'LAPORAN' },
  { key: 'reports', label: 'Rekapitulasi', icon: FileBarChart, group: 'LAPORAN' },
  { key: 'logs', label: 'Riwayat Aktivitas', icon: History, group: 'SYSTEM' },
  { key: 'settings', label: 'Pengaturan', icon: Settings, group: 'SYSTEM' },
];

const pageTitles: Record<ViewKey, { eyebrow: string; title: string; description: string }> = {
  dashboard: { eyebrow: 'OVERVIEW', title: 'Ringkasan anggaran', description: 'Pantau perkembangan anggaran dan realisasi kegiatan dalam satu tampilan.' },
  activities: { eyebrow: 'WORKSPACE', title: 'Daftar kegiatan', description: 'Kelola kegiatan, program, sumber dana, dan informasi unit kerja.' },
  realization: { eyebrow: 'MONITORING', title: 'Realisasi fisik', description: 'Pantau progres pelaksanaan berdasarkan volume setiap item kegiatan.' },
  expenses: { eyebrow: 'MONITORING', title: 'Rincian belanja', description: 'Kelola komponen anggaran dan nilai pagu per kategori belanja.' },
  purchases: { eyebrow: 'MONITORING', title: 'Transaksi pembelian', description: 'Catat pembelian aktual dan hubungkan ke komponen anggaran.' },
  monthly: { eyebrow: 'DATA & REPORTING', title: 'Database bulanan', description: 'Catat dan tinjau realisasi keuangan berdasarkan kategori dan bulan.' },
  reports: { eyebrow: 'DATA & REPORTING', title: 'Rekapitulasi anggaran', description: 'Tinjau ringkasan triwulan, semester, dan akumulasi tahunan.' },
  logs: { eyebrow: 'SYSTEM', title: 'Riwayat aktivitas', description: 'Telusuri catatan perubahan data pada workspace ini.' },
  settings: { eyebrow: 'PREFERENCES', title: 'Pengaturan workspace', description: 'Atur preferensi tampilan dan kelola salinan data workspace.' },
};

type ModalState = { type: 'activity'; activity?: Activity } | { type: 'item'; item?: BudgetItem } | { type: 'physical'; item: BudgetItem } | { type: 'purchase'; purchase?: PurchaseRecord } | { type: 'category'; category?: BudgetCategory } | null;

const createId = (prefix: string) => `${prefix}-${globalThis.crypto?.randomUUID?.() ?? `${Date.now()}-${Math.random().toString(16).slice(2)}`}`;
const defaultMonthly = (categories: readonly BudgetCategory[] = CATEGORY_OPTIONS): Record<CategoryId, number[]> => Object.fromEntries(
  categories.map(({ id }) => [id, Array(12).fill(0)]),
) as Record<CategoryId, number[]>;

function App() {
  const [data, setData] = useState<WorkspaceData>(() => loadWorkspace());
  const [session, setSession] = useState<import('@supabase/supabase-js').Session | null>(null);
  const [passwordRecovery, setPasswordRecovery] = useState(false);
  const [authChecked, setAuthChecked] = useState(!cloudEnabled);
  const [cloudReady, setCloudReady] = useState(!cloudEnabled);
  const [cloudOwnerId, setCloudOwnerId] = useState<string | null>(null);
  const [cloudReloadKey, setCloudReloadKey] = useState(0);
  const [cloudError, setCloudError] = useState('');
  const [syncStatus, setSyncStatus] = useState<'local' | 'loading' | 'saving' | 'saved' | 'error'>('local');
  const [importing, setImporting] = useState(false);
  const cloudSaveQueueRef = useRef<Promise<void>>(Promise.resolve());
  const cloudSaveTimerRef = useRef<number | null>(null);
  const cloudRevisionRef = useRef<{ userId: string; revision: number | null } | null>(null);
  const cloudSaveGenerationRef = useRef(0);
  const skipNextCloudSaveRef = useRef(false);
  const [view, setView] = useState<ViewKey>('dashboard');
  const [selectedActivityId, setSelectedActivityId] = useState<string>(() => data.activities[0]?.id ?? '');
  const [dashboardYear, setDashboardYear] = useState<number>(() => data.activities[0]?.fiscalYear ?? new Date().getFullYear());
  const [sidebarOpen, setSidebarOpen] = useState(false);
  const [search, setSearch] = useState('');
  const [modal, setModal] = useState<ModalState>(null);
  const modalOpenerRef = useRef<HTMLElement | null>(null);
  const [darkMode, setDarkMode] = useState<boolean>(() => {
    try {
      return window.localStorage.getItem('realitrack.theme') === 'dark';
    } catch {
      return false;
    }
  });
  const [toast, setToast] = useState('');
  const [onlineEpoch, setOnlineEpoch] = useState(0);
  const importRef = useRef<HTMLInputElement>(null);

  const categories = useMemo(() => getWorkspaceCategories(data), [data]);

  useEffect(() => {
    if (!cloudEnabled || !supabase) return;
    let active = true;
    const { data: { subscription } } = supabase.auth.onAuthStateChange((event, nextSession) => {
      if (event === 'PASSWORD_RECOVERY') setPasswordRecovery(true);
      if (event === 'SIGNED_OUT') setPasswordRecovery(false);
      setSession(nextSession);
      setAuthChecked(true);
    });
    void supabase.auth.getSession().then(({ data: authData, error }) => {
      if (!active) return;
      if (error) setCloudError(error.message);
      setSession(authData.session);
      setAuthChecked(true);
    });
    return () => {
      active = false;
      subscription.unsubscribe();
    };
  }, []);

  useEffect(() => {
    if (!cloudEnabled) return;
    const userId = session?.user.id;
    if (!authChecked || !userId) {
      cloudSaveGenerationRef.current += 1;
      if (cloudSaveTimerRef.current !== null) {
        window.clearTimeout(cloudSaveTimerRef.current);
        cloudSaveTimerRef.current = null;
      }
      cloudRevisionRef.current = null;
      setCloudReady(false);
      setCloudOwnerId(null);
      return;
    }
    let active = true;
    const loadGeneration = ++cloudSaveGenerationRef.current;
    if (cloudSaveTimerRef.current !== null) {
      window.clearTimeout(cloudSaveTimerRef.current);
      cloudSaveTimerRef.current = null;
    }
    cloudRevisionRef.current = null;
    setCloudReady(false);
    setSyncStatus('loading');
    setCloudError('');
    void cloudSaveQueueRef.current
      .catch(() => undefined)
      .then(() => {
        if (!active || cloudSaveGenerationRef.current !== loadGeneration) return null;
        return loadCloudWorkspace(userId);
      })
      .then((snapshot) => {
      if (!active || !snapshot || cloudSaveGenerationRef.current !== loadGeneration) return;
      cloudRevisionRef.current = { userId, revision: snapshot.revision };
      writeCloudCache(userId, snapshot.data, snapshot.revision);
      skipNextCloudSaveRef.current = true;
      setData(snapshot.data);
      setSelectedActivityId(snapshot.data.activities[0]?.id ?? '');
      setDashboardYear(snapshot.data.activities[0]?.fiscalYear ?? new Date().getFullYear());
      setCloudOwnerId(userId);
      setCloudReady(true);
      setSyncStatus('saved');
    }).catch((error: unknown) => {
      if (!active) return;
      const cached = readCloudCache(userId);
      if (cached) {
        cloudRevisionRef.current = { userId, revision: cached.revision };
        skipNextCloudSaveRef.current = true;
        setData(cached.data);
        setSelectedActivityId(cached.data.activities[0]?.id ?? '');
        setDashboardYear(cached.data.activities[0]?.fiscalYear ?? new Date().getFullYear());
        setCloudOwnerId(userId);
        setCloudReady(true);
        setSyncStatus('error');
        setCloudError(
          navigator.onLine
            ? 'Database cloud belum dapat dijangkau. Data dari cache perangkat dimuat; perubahan akan ditolak bila versi cloud sudah berubah.'
            : 'Mode offline aktif. Data terakhir yang pernah dimuat tersedia pada perangkat ini; perubahan disimpan lokal dan akan dicoba sinkronkan saat online.',
        );
        return;
      }
      setCloudError(error instanceof Error ? error.message : 'Data cloud tidak dapat dimuat.');
      setSyncStatus('error');
    });
    return () => { active = false; };
  }, [authChecked, session?.user.id, cloudReloadKey]);

  useEffect(() => {
    if (cloudEnabled) {
      if (skipNextCloudSaveRef.current) {
        skipNextCloudSaveRef.current = false;
        return;
      }
      const userId = session?.user.id;
      if (!userId || !cloudReady || cloudOwnerId !== userId) return;
      const cachedRevision = cloudRevisionRef.current?.userId === userId
        ? cloudRevisionRef.current.revision
        : null;
      writeCloudCache(userId, data, cachedRevision);
      if (!navigator.onLine) {
        setSyncStatus('error');
        setCloudError('Mode offline aktif. Perubahan tersimpan di cache perangkat, tetapi belum dikirim ke server. Sinkronisasi akan dicoba kembali saat koneksi pulih.');
        return;
      }
      let active = true;
      const saveGeneration = cloudSaveGenerationRef.current;
      const timer = window.setTimeout(() => {
        cloudSaveTimerRef.current = null;
        setSyncStatus('saving');
        const request = cloudSaveQueueRef.current
          .catch(() => undefined)
          .then(async () => {
            if (cloudSaveGenerationRef.current !== saveGeneration) {
              throw new Error('Penyimpanan dibatalkan karena workspace sedang dimuat ulang.');
            }
            const expectedRevision = cloudRevisionRef.current?.userId === userId
              ? cloudRevisionRef.current.revision
              : null;
            const revision = await saveCloudWorkspace(userId, data, expectedRevision);
            if (cloudSaveGenerationRef.current === saveGeneration) {
              cloudRevisionRef.current = { userId, revision };
              writeCloudCache(userId, data, revision);
            }
          });
        cloudSaveQueueRef.current = request;
        void request.then(() => {
          if (!active) return;
          setSyncStatus('saved');
          setCloudError('');
        }).catch((error: unknown) => {
          if (!active) return;
          setSyncStatus('error');
          setCloudError(error instanceof Error ? error.message : 'Perubahan belum berhasil disinkronkan.');
        });
      }, 700);
      cloudSaveTimerRef.current = timer;
      return () => {
        active = false;
        window.clearTimeout(timer);
        if (cloudSaveTimerRef.current === timer) cloudSaveTimerRef.current = null;
      };
    }
    if (!saveWorkspace(data)) {
      setToast('Penyimpanan browser gagal. Ekspor cadangan JSON agar perubahan tidak hilang.');
    }
  }, [data, session?.user.id, cloudReady, cloudOwnerId, onlineEpoch]);
  useEffect(() => {
    const handleOnline = () => setOnlineEpoch((value) => value + 1);
    window.addEventListener('online', handleOnline);
    return () => window.removeEventListener('online', handleOnline);
  }, []);

  useEffect(() => {
    document.documentElement.dataset.theme = darkMode ? 'dark' : 'light';
    try {
      window.localStorage.setItem('realitrack.theme', darkMode ? 'dark' : 'light');
    } catch {
      // Theme preference is optional; the application remains usable without storage access.
    }
  }, [darkMode]);
  useEffect(() => {
    if (!toast) return;
    const timer = window.setTimeout(() => setToast(''), 2600);
    return () => window.clearTimeout(timer);
  }, [toast]);

  const selectedActivity = data.activities.find((activity) => activity.id === selectedActivityId) ?? data.activities[0];
  const availableFiscalYears = useMemo(
    () => Array.from(new Set(data.activities.map((activity) => activity.fiscalYear))).sort((a, b) => b - a),
    [data],
  );
  useEffect(() => {
    if (availableFiscalYears.length > 0 && !availableFiscalYears.includes(dashboardYear)) {
      setDashboardYear(availableFiscalYears[0]!);
    }
  }, [availableFiscalYears, dashboardYear]);

  const dashboardData = useMemo<WorkspaceData>(
    () => ({ ...data, activities: data.activities.filter((activity) => activity.fiscalYear === dashboardYear) }),
    [data, dashboardYear],
  );
  const totalMetrics = useMemo(() => workspaceMetrics(data), [data]);
  const dashboardMetrics = useMemo(() => workspaceMetrics(dashboardData), [dashboardData]);
  const globalCategories = useMemo(() => workspaceCategoryMetrics(dashboardData), [dashboardData]);
  const selectedMetrics = selectedActivity ? activityMetrics(selectedActivity, categories) : null;

  const notify = (message: string) => setToast(message);
  const recordLog = (action: string, summary: string, activityId?: string) => {
    const log: ActivityLog = {
      id: createId('log'),
      occurredAt: new Date().toISOString(),
      actor: session?.user.email ?? 'Operator',
      action,
      summary,
      ...(activityId ? { activityId } : {}),
    };
    setData((current) => ({ ...current, logs: [log, ...(current.logs ?? [])].slice(0, 1000) }));
  };
  const openModal = (nextModal: Exclude<ModalState, null>) => {
    modalOpenerRef.current = document.activeElement instanceof HTMLElement ? document.activeElement : null;
    setModal(nextModal);
  };
  const navigate = (nextView: ViewKey) => {
    setView(nextView);
    setSidebarOpen(false);
    setSearch('');
  };

  const updateActivity = (activityId: string, updater: (activity: Activity) => Activity): boolean => {
    const nextData: WorkspaceData = {
      ...data,
      activities: data.activities.map((activity) => activity.id === activityId ? updater(activity) : activity),
    };
    if (!isWorkspaceData(nextData)) {
      notify('Perubahan ditolak karena ukuran atau total nilai workspace melewati batas angka yang aman. Periksa kembali input.');
      return false;
    }
    setData(nextData);
    return true;
  };

  const handleSaveActivity = (values: ActivityFormValues, activityId?: string) => {
    if (activityId) {
      const saved = updateActivity(activityId, (activity) => ({
        ...activity,
        ...values,
        updatedAt: new Date().toISOString(),
      }));
      if (!saved) return;
      setDashboardYear(values.fiscalYear);
      setModal(null);
      recordLog('Ubah kegiatan', `Memperbarui identitas kegiatan: ${values.name}`, activityId);
      notify('Informasi kegiatan berhasil diperbarui.');
      return;
    }

    const activity: Activity = {
      ...values,
      id: createId('act'),
      items: [],
      monthlyRealization: defaultMonthly(categories),
      manualMonthlyRealization: defaultMonthly(categories),
      purchaseRecords: [],
      reportMonth: values.reportMonth ?? new Date().getMonth(),
      updatedAt: new Date().toISOString(),
    };
    const createdLog: ActivityLog = { id: createId('log'), occurredAt: new Date().toISOString(), actor: session?.user.email ?? 'Operator', action: 'Tambah kegiatan', summary: `Membuat kegiatan: ${activity.name}`, activityId: activity.id };
    const nextData: WorkspaceData = { ...data, activities: [activity, ...data.activities], logs: [createdLog, ...(data.logs ?? [])].slice(0, 1000) };
    if (!isWorkspaceData(nextData)) {
      notify('Kegiatan tidak dapat ditambahkan karena batas jumlah atau total angka workspace telah tercapai.');
      return;
    }
    setData(nextData);
    setSelectedActivityId(activity.id);
    setDashboardYear(activity.fiscalYear);
    setModal(null);
    navigate('expenses');
    notify('Kegiatan baru berhasil ditambahkan.');
  };

  const handleDeleteActivity = (activityId: string) => {
    const activity = data.activities.find((entry) => entry.id === activityId);
    if (!activity) return;
    const confirmed = window.confirm(
      `Hapus kegiatan "${activity.name}" beserta seluruh rincian belanja dan realisasinya?`,
    );
    if (!confirmed) return;

    const remainingActivities = data.activities.filter((entry) => entry.id !== activityId);
    const deletedLog: ActivityLog = { id: createId('log'), occurredAt: new Date().toISOString(), actor: session?.user.email ?? 'Operator', action: 'Hapus kegiatan', summary: `Menghapus kegiatan: ${activity.name}`, activityId };
    setData({ ...data, activities: remainingActivities, logs: [deletedLog, ...(data.logs ?? [])].slice(0, 1000) });
    if (selectedActivityId === activityId) {
      setSelectedActivityId(remainingActivities[0]?.id ?? '');
    }
    if (!remainingActivities.some((entry) => entry.fiscalYear === dashboardYear)) {
      setDashboardYear(remainingActivities[0]?.fiscalYear ?? new Date().getFullYear());
    }
    setModal(null);
    notify('Kegiatan dan seluruh data terkait berhasil dihapus.');
  };

  const handleSaveItem = (values: BudgetItemFormValues, itemId?: string) => {
    if (!selectedActivity) return;
    const nextItem: BudgetItem = { ...values, id: itemId ?? createId('item') };
    const saved = updateActivity(selectedActivity.id, (activity) => ({
      ...activity,
      items: itemId
        ? activity.items.map((item) => item.id === itemId ? nextItem : item)
        : [...activity.items, nextItem],
      updatedAt: new Date().toISOString(),
    }));
    if (!saved) return;
    setModal(null);
    recordLog(itemId ? 'Ubah komponen' : 'Tambah komponen', `${itemId ? 'Memperbarui' : 'Menambahkan'} komponen: ${nextItem.name}`, selectedActivity.id);
    notify(itemId ? 'Komponen belanja diperbarui.' : 'Komponen belanja ditambahkan.');
  };

  const handleDeleteItem = (itemId: string) => {
    if (!selectedActivity) return;
    const linkedPurchases = (selectedActivity.purchaseRecords ?? []).filter((purchase) => purchase.budgetItemId === itemId);
    if (linkedPurchases.length > 0) {
      notify('Komponen ini masih ditautkan ke transaksi pembelian. Hapus atau tautkan ulang transaksi sebelum menghapus komponen.');
      return;
    }
    if (!window.confirm('Hapus komponen belanja ini?')) return;
    if (!updateActivity(selectedActivity.id, (activity) => ({
      ...activity,
      items: activity.items.filter((item) => item.id !== itemId),
      updatedAt: new Date().toISOString(),
    }))) return;
    recordLog('Hapus komponen', `Menghapus komponen anggaran ${itemId}`, selectedActivity.id);
    notify('Komponen belanja dihapus.');
  };

  const handleSavePhysical = (itemId: string, actualVolume: number) => {
    if (!selectedActivity) return;
    const saved = updateActivity(selectedActivity.id, (activity) => ({
      ...activity,
      items: activity.items.map((item) => item.id === itemId ? { ...item, actualVolume } : item),
      updatedAt: new Date().toISOString(),
    }));
    if (!saved) return;
    setModal(null);
    recordLog('Ubah realisasi fisik', `Memperbarui volume aktual komponen ${itemId}`, selectedActivity.id);
    notify('Realisasi fisik diperbarui.');
  };

  const handleMonthlyChange = (categoryId: CategoryId, monthIndex: number, rawValue: string) => {
    if (!selectedActivity) return;
    const numericValue = parseNonNegativeNumberInput(rawValue);
    if (numericValue === null) {
      notify('Nilai realisasi harus berupa angka positif yang masih dalam batas aman.');
      return;
    }
    updateActivity(selectedActivity.id, (activity) => {
      const manualMonthly = { ...(activity.manualMonthlyRealization ?? activity.monthlyRealization) };
      const values = [...(manualMonthly[categoryId] ?? Array(12).fill(0))];
      values[monthIndex] = numericValue;
      manualMonthly[categoryId] = values;
      return { ...activity, manualMonthlyRealization: manualMonthly, monthlyRealization: manualMonthly, updatedAt: new Date().toISOString() };
    });
    recordLog('Ubah realisasi bulanan', `Memperbarui ${categories.find((category) => category.id === categoryId)?.name ?? categoryId} — ${formatMonth(monthIndex)}`, selectedActivity.id);
  };

  const handleExportJson = () => {
    const stamp = new Date().toISOString().slice(0, 10);
    downloadFile(`realitrack-workspace-${stamp}.json`, JSON.stringify(data, null, 2), 'application/json');
    notify('Salinan data JSON berhasil dibuat.');
  };

  const handleExportCsv = () => {
    const fields = ['Kode Kegiatan', 'Nama Kegiatan', 'Kategori', 'Bulan', 'Realisasi Keuangan'];
    const rows = data.activities.flatMap((activity) => categoryMetrics(activity, categories).flatMap((category) =>
      category.monthly.map((amount, index) => [
        activity.code,
        activity.name,
        category.name,
        formatMonth(index),
        amount,
      ]),
    ));
    const csv = buildCsv(fields, rows);
    downloadFile(`realitrack-realisasi-${new Date().toISOString().slice(0, 10)}.csv`, `\uFEFF${csv}`, 'text/csv;charset=utf-8');
    notify('Data CSV berhasil diekspor.');
  };

  const handleSignOut = async () => {
    if (!supabase) return;
    const { error } = await supabase.auth.signOut();
    if (error) notify(`Tidak dapat keluar: ${error.message}`);
    else if (session?.user.id) {
      clearCloudCache(session.user.id);
      notify('Sesi akun ditutup dan cache lokal akun ini dibersihkan.');
    }
  };

  const handleSavePurchase = (values: Omit<PurchaseRecord, 'id'>, purchaseId?: string) => {
    if (!selectedActivity) return;
    const validationError = validatePurchaseRecordInput(values, selectedActivity);
    if (validationError) { notify(validationError); return; }
    const purchase: PurchaseRecord = { ...values, id: purchaseId ?? createId('purchase') };
    const saved = updateActivity(selectedActivity.id, (activity) => ({
      ...activity,
      purchaseRecords: purchaseId
        ? (activity.purchaseRecords ?? []).map((entry) => entry.id === purchaseId ? purchase : entry)
        : [...(activity.purchaseRecords ?? []), purchase],
      updatedAt: new Date().toISOString(),
    }));
    if (!saved) return;
    setModal(null);
    recordLog(purchaseId ? 'Ubah transaksi' : 'Tambah transaksi', `${purchaseId ? 'Memperbarui' : 'Mencatat'} pembelian ${purchase.name} sebesar ${formatCurrency(purchaseAmount(purchase))}`, selectedActivity.id);
    notify(purchaseId ? 'Transaksi pembelian diperbarui.' : 'Transaksi pembelian berhasil dicatat.');
  };

  const handleDeletePurchase = (purchaseId: string) => {
    if (!selectedActivity || !window.confirm('Hapus transaksi pembelian ini?')) return;
    const purchase = (selectedActivity.purchaseRecords ?? []).find((entry) => entry.id === purchaseId);
    if (!purchase) return;
    const saved = updateActivity(selectedActivity.id, (activity) => ({
      ...activity,
      purchaseRecords: (activity.purchaseRecords ?? []).filter((entry) => entry.id !== purchaseId),
      updatedAt: new Date().toISOString(),
    }));
    if (!saved) return;
    recordLog('Hapus transaksi', `Menghapus transaksi pembelian ${purchase.name}`, selectedActivity.id);
    notify('Transaksi pembelian dihapus.');
  };

  const handleSaveCategory = (values: Pick<BudgetCategory, 'name' | 'short'>, categoryId?: string) => {
    const validationError = validateCategoryInput(values, categories, categoryId);
    if (validationError) { notify(validationError); return; }
    const category: BudgetCategory = { id: categoryId ?? createId('category'), name: values.name.trim(), short: values.short.trim() };
    const nextCategories = categoryId
      ? categories.map((entry) => entry.id === categoryId ? category : entry)
      : [...categories, category];
    const nextActivities = data.activities.map((activity) => {
      const monthly = { ...activity.monthlyRealization };
      const manualMonthly = { ...(activity.manualMonthlyRealization ?? activity.monthlyRealization) };
      monthly[category.id] ??= Array(12).fill(0);
      manualMonthly[category.id] ??= Array(12).fill(0);
      return { ...activity, monthlyRealization: monthly, manualMonthlyRealization: manualMonthly, updatedAt: new Date().toISOString() };
    });
    const nextData = { ...data, categories: nextCategories, activities: nextActivities };
    if (!isWorkspaceData(nextData)) { notify('Kategori tidak dapat disimpan karena data workspace tidak lolos validasi.'); return; }
    setData(nextData);
    setModal(null);
    recordLog(categoryId ? 'Ubah kategori' : 'Tambah kategori', `${categoryId ? 'Memperbarui' : 'Membuat'} kategori: ${category.name}`);
    notify(categoryId ? 'Kategori diperbarui.' : 'Kategori baru ditambahkan.');
  };

  const handleDeleteCategory = (categoryId: string) => {
    const category = categories.find((entry) => entry.id === categoryId);
    if (!category || categories.length <= 1) { notify('Workspace harus memiliki minimal satu kategori.'); return; }
    const referenced = data.activities.some((activity) => {
      const hasItems = activity.items.some((item) => item.categoryId === categoryId);
      const hasPurchases = (activity.purchaseRecords ?? []).some((purchase) => purchase.categoryId === categoryId);
      const hasMonthly = [
        activity.monthlyRealization[categoryId] ?? [],
        activity.manualMonthlyRealization?.[categoryId] ?? [],
      ].some((values) => values.some((amount) => amount > 0));
      return hasItems || hasPurchases || hasMonthly;
    });
    if (referenced) {
      notify('Kategori masih digunakan. Pindahkan item, transaksi, dan realisasi ke kategori lain sebelum menghapusnya.');
      return;
    }
    if (!window.confirm(`Hapus kategori "${category.name}"?`)) return;
    const nextActivities = data.activities.map((activity) => {
      const monthly = { ...activity.monthlyRealization };
      const manualMonthly = { ...(activity.manualMonthlyRealization ?? activity.monthlyRealization) };
      delete monthly[categoryId];
      delete manualMonthly[categoryId];
      return { ...activity, monthlyRealization: monthly, manualMonthlyRealization: manualMonthly };
    });
    setData({ ...data, categories: categories.filter((entry) => entry.id !== categoryId), activities: nextActivities });
    recordLog('Hapus kategori', `Menghapus kategori: ${category.name}`);
    notify('Kategori berhasil dihapus.');
  };

  const handleExportExcel = () => {
    const xml = buildExcelWorkbook(data);
    downloadFile(`realitrack-laporan-${new Date().toISOString().slice(0, 10)}.xls`, `\\uFEFF${xml}`, 'application/vnd.ms-excel;charset=utf-8');
    notify('Workbook Excel berisi ringkasan, transaksi, database bulanan, dan rekapitulasi berhasil dibuat.');
  };

  const handleImport = async (file?: File) => {
    if (!file || importing) return;
    setImporting(true);
    try {
      if (file.size > 5 * 1024 * 1024) {
        throw new Error('Ukuran file melebihi batas 5 MB.');
      }
      const fileText = await file.text();
      const parsed: unknown = JSON.parse(fileText.charCodeAt(0) === 0xFEFF ? fileText.slice(1) : fileText);
      if (!isWorkspaceData(parsed)) {
        throw new Error('File tidak valid atau tidak sesuai dengan format RealiTrack.');
      }
      if (cloudEnabled) {
        const userId = session?.user.id;
        if (!userId || !cloudReady || cloudOwnerId !== userId) {
          throw new Error('Workspace belum siap. Tunggu hingga sinkronisasi selesai, lalu ulangi impor.');
        }

        if (cloudSaveTimerRef.current !== null) {
          window.clearTimeout(cloudSaveTimerRef.current);
          cloudSaveTimerRef.current = null;
        }

        setSyncStatus('saving');
        const saveGeneration = cloudSaveGenerationRef.current;
        const saveRequest = cloudSaveQueueRef.current
          .catch(() => undefined)
          .then(async () => {
            if (cloudSaveGenerationRef.current !== saveGeneration) {
              throw new Error('Impor dibatalkan karena workspace sedang dimuat ulang.');
            }
            const expectedRevision = cloudRevisionRef.current?.userId === userId
              ? cloudRevisionRef.current.revision
              : null;
            const revision = await saveCloudWorkspace(userId, parsed, expectedRevision);
            if (cloudSaveGenerationRef.current === saveGeneration) {
              cloudRevisionRef.current = { userId, revision };
            }
          });
        cloudSaveQueueRef.current = saveRequest;
        try {
          await saveRequest;
          setCloudError('');
          setSyncStatus('saved');
        } catch (error) {
          setSyncStatus('error');
          setCloudError(error instanceof Error ? error.message : 'Impor belum berhasil disimpan ke cloud.');
          throw error;
        }
        skipNextCloudSaveRef.current = true;
      } else {
        replaceWorkspace(parsed);
      }

      const nextData = parsed;
      if (cloudEnabled && session?.user.id) {
        writeCloudCache(
          session.user.id,
          nextData,
          cloudRevisionRef.current?.userId === session.user.id ? cloudRevisionRef.current.revision : null,
        );
      }
      setData(nextData);
      setSelectedActivityId(nextData.activities[0]?.id ?? '');
      setDashboardYear(nextData.activities[0]?.fiscalYear ?? new Date().getFullYear());
      notify(cloudEnabled
        ? 'Data workspace berhasil dipulihkan dan tersimpan ke cloud.'
        : 'Data workspace berhasil dipulihkan pada browser ini.');
    } catch (error) {
      notify(error instanceof Error ? error.message : 'File tidak dapat dibaca.');
    } finally {
      setImporting(false);
      if (importRef.current) importRef.current.value = '';
    }
  };

  const handleResetDemo = () => {
    if (cloudEnabled) {
      notify('Reset data simulasi hanya tersedia pada mode demo lokal.');
      return;
    }
    if (!window.confirm('Kembalikan workspace ke data simulasi awal? Perubahan lokal saat ini akan diganti.')) return;
    const fresh = freshDemoWorkspace();
    setData(fresh);
    setSelectedActivityId(fresh.activities[0]?.id ?? '');
    setDashboardYear(fresh.activities[0]?.fiscalYear ?? new Date().getFullYear());
    notify('Workspace simulasi dipulihkan.');
  };

  const page = pageTitles[view];

  if (cloudEnabled && !authChecked) return <CloudLoadingScreen message="Memeriksa sesi akun..." />;
  if (cloudEnabled && authChecked && !session) return <AuthScreen />;
  if (cloudEnabled && passwordRecovery && session) {
    return <PasswordRecoveryScreen onComplete={() => setPasswordRecovery(false)} />;
  }
  if (cloudEnabled && session && (!cloudReady || cloudOwnerId !== session.user.id)) {
    return <CloudLoadingScreen
      message={cloudError || 'Mengambil data workspace dari database...'}
      isError={Boolean(cloudError)}
      onRetry={() => setCloudReloadKey((value) => value + 1)}
      onSignOut={handleSignOut}
    />;
  }

  return (
    <div className="app-shell">
      {sidebarOpen && <button className="sidebar-scrim" aria-label="Tutup menu" onClick={() => setSidebarOpen(false)} />}
      <aside className={`sidebar ${sidebarOpen ? 'sidebar-open' : ''}`}>
        <div className="brand-lockup">
          <img className="brand-mark" src={`${import.meta.env.BASE_URL}realitrack-mark.svg`} alt="" width="40" height="40" />
          <div className="brand-copy"><strong>Reali<em>Track</em></strong><span>FINANCIAL WORKSPACE</span></div>
          <button className="icon-button sidebar-close" aria-label="Tutup menu" onClick={() => setSidebarOpen(false)}><X size={18} /></button>
        </div>

        <div className="workspace-switcher">
          <div className="workspace-avatar">{cloudEnabled ? 'CL' : 'LO'}</div>
          <div className="workspace-meta"><strong>{cloudEnabled ? 'Workspace pribadi' : 'Workspace Lokal'}</strong><span>{cloudEnabled ? 'Akun tersinkronisasi' : `Data perangkat ini · ${data.activities[0]?.fiscalYear ?? new Date().getFullYear()}`}</span></div>
          <ChevronDown size={15} className="muted-icon" />
        </div>

        <nav className="side-navigation" aria-label="Navigasi utama">
          {(['WORKSPACE', 'MONITORING', 'LAPORAN', 'SYSTEM'] as const).map((group) => (
            <div className="nav-group" key={group}>
              <div className="nav-group-label">{group}</div>
              {NAV_ITEMS.filter((item) => item.group === group).map(({ key, label, icon: Icon }) => (
                <button key={key} className={`nav-item ${view === key ? 'nav-item-active' : ''}`} aria-current={view === key ? 'page' : undefined} onClick={() => navigate(key)}>
                  <Icon size={17} strokeWidth={1.9} />
                  <span>{label}</span>
                  {key === 'activities' && <small>{data.activities.length}</small>}
                </button>
              ))}
            </div>
          ))}
        </nav>

        <div className="sidebar-bottom">
          <div className="help-card">
            <div className="help-icon"><CircleHelp size={16} /></div>
            <strong>Butuh bantuan?</strong>
            <p>Pelajari cara mengelola data realisasi.</p>
            <button onClick={() => notify('Panduan penggunaan akan ditambahkan pada pengembangan berikutnya.')}>Lihat panduan <ChevronRight size={13} /></button>
          </div>
          <div className="profile-row">
            <div className="profile-avatar">GF</div>
            <div className="profile-text"><strong>{cloudEnabled ? (session?.user.email ?? 'Pengguna') : 'Operator Lokal'}</strong><span>{cloudEnabled ? 'Akun cloud' : 'Penyimpanan lokal'}</span></div>
            {cloudEnabled && <button className="icon-button" aria-label="Keluar dari akun" title="Keluar" onClick={() => void handleSignOut()}><LogOut size={16} /></button>}
            <button className="icon-button" aria-label="Pengaturan tampilan" onClick={() => setDarkMode((current) => !current)}>{darkMode ? <Sun size={17} /> : <Moon size={17} />}</button>
          </div>
        </div>
      </aside>

      <main className="main-area">
        <header className="topbar">
          <div className="topbar-left">
            <button className="icon-button mobile-menu" aria-label="Buka menu" onClick={() => setSidebarOpen(true)}><Menu size={19} /></button>
            <div className="breadcrumb"><span>Workspace</span><ChevronRight size={14} /><strong>{page.title}</strong></div>
          </div>
          <div className="topbar-actions">
            {view !== 'dashboard' && view !== 'settings' && view !== 'logs' && (
              <label className="activity-select-wrap">
                <BriefcaseBusiness size={15} />
                <select aria-label="Pilih kegiatan aktif" value={selectedActivity?.id ?? ''} onChange={(event) => setSelectedActivityId(event.target.value)}>
                  {data.activities.map((activity) => <option key={activity.id} value={activity.id}>{activity.name}</option>)}
                </select>
                <ChevronDown size={14} />
              </label>
            )}
            <span className={`environment-chip ${cloudEnabled ? 'cloud-environment-chip' : ''}`}><span /> {cloudEnabled ? (syncStatus === 'saving' ? 'MENYIMPAN' : syncStatus === 'error' ? 'SINKRON GAGAL' : syncStatus === 'loading' ? 'MEMUAT CLOUD' : 'CLOUD SYNC') : 'MODE LOKAL'}</span>
            <button className="icon-button notification-button" aria-label="Notifikasi" onClick={() => notify('Belum ada notifikasi baru.')}><Bell size={18} /><i /></button>
            <div className="topbar-avatar">GF</div>
          </div>
        </header>

        <div className="page-content">
          <div className="page-heading">
            <div>
              <div className="eyebrow">{page.eyebrow}</div>
              <h1>{page.title}</h1>
              <p>{page.description}</p>
            </div>
            <div className="heading-actions">
              {view === 'activities' && <button className="button-primary" onClick={() => openModal({ type: 'activity' })}><Plus size={16} /> Tambah kegiatan</button>}
              {view === 'expenses' && selectedActivity && <>
                <button className="button-secondary" onClick={() => openModal({ type: 'category' })}><Tags size={15} /> Kelola kategori</button>
                <button className="button-primary" onClick={() => openModal({ type: 'item' })}><Plus size={16} /> Tambah komponen</button>
              </>}
              {view === 'purchases' && selectedActivity && <button className="button-primary" onClick={() => openModal({ type: 'purchase' })}><Plus size={16} /> Catat pembelian</button>}
              {view === 'dashboard' && (
                <>
                  <label className="activity-select-wrap dashboard-year-filter">
                    <CalendarDays size={15} />
                    <select aria-label="Filter tahun anggaran dashboard" value={dashboardYear} onChange={(event) => setDashboardYear(Number(event.target.value))}>
                      {(availableFiscalYears.length > 0 ? availableFiscalYears : [dashboardYear]).map((year) => <option key={year} value={year}>{year}</option>)}
                    </select>
                    <ChevronDown size={14} />
                  </label>
                  <button className="button-secondary" onClick={handleExportCsv}><Download size={15} /> Ekspor laporan</button>
                </>
              )}
            </div>
          </div>

          {view === 'dashboard' && <Dashboard data={dashboardData} metrics={dashboardMetrics} categories={globalCategories} year={dashboardYear} onOpenActivities={() => navigate('activities')} onOpenReports={() => navigate('reports')} />}
          {view === 'activities' && (
            <ActivitiesView
              data={data}
              categories={categories}
              search={search}
              onSearch={setSearch}
              onSelect={(id) => { setSelectedActivityId(id); navigate('realization'); }}
              onEdit={(activity) => openModal({ type: 'activity', activity })}
              onDelete={handleDeleteActivity}
            />
          )}
          {view === 'realization' && selectedActivity && selectedMetrics && (
            <RealizationView activity={selectedActivity} categories={categories} onEdit={(item) => openModal({ type: 'physical', item })} />
          )}
          {view === 'expenses' && selectedActivity && (
            <ExpensesView activity={selectedActivity} categories={categories} onAdd={() => openModal({ type: 'item' })} onEdit={(item) => openModal({ type: 'item', item })} onDelete={handleDeleteItem} onManageCategory={(category) => openModal({ type: 'category', category })} onDeleteCategory={handleDeleteCategory} />
          )}
          {view === 'purchases' && selectedActivity && <PurchasesView activity={selectedActivity} categories={categories} onAdd={() => openModal({ type: 'purchase' })} onEdit={(purchase) => openModal({ type: 'purchase', purchase })} onDelete={handleDeletePurchase} />}
          {view === 'monthly' && selectedActivity && <MonthlyView activity={selectedActivity} categories={categories} onChange={handleMonthlyChange} />}
          {view === 'reports' && selectedActivity && <ReportsView activity={selectedActivity} categories={categories} />}
          {view === 'logs' && <ActivityLogView logs={data.logs ?? []} />}
          {view === 'settings' && (
            <SettingsView
              activityCount={data.activities.length}
              itemCount={totalMetrics.itemCount}
              darkMode={darkMode}
              onTheme={() => setDarkMode((current) => !current)}
              onExportJson={handleExportJson}
              onExportCsv={handleExportCsv}
              onExportExcel={handleExportExcel}
              onImport={() => importRef.current?.click()}
              onReset={handleResetDemo}
              storageMode={cloudEnabled ? 'Supabase Cloud' : 'Penyimpanan lokal'}
              syncStatus={syncStatus}
            />
          )}
          {data.activities.length === 0 && view !== 'settings' && (
            <EmptyState onCreate={() => openModal({ type: 'activity' })} />
          )}
          <footer className="page-footer"><span>RealiTrack <b>v1.2.1</b></span><span>{cloudEnabled ? `Cloud workspace · ${syncStatus === 'saved' ? 'Perubahan tersimpan' : syncStatus === 'saving' ? 'Menyimpan perubahan' : syncStatus === 'error' ? 'Perlu pemeriksaan sinkronisasi' : 'Memuat data'}` : 'Local workspace · Data tersimpan di perangkat ini'}</span></footer>
        </div>
      </main>

      <input ref={importRef} type="file" accept="application/json,.json" hidden onChange={(event) => void handleImport(event.target.files?.[0])} />
      {modal?.type === 'activity' && (
        <ActivityModal
          activity={modal.activity}
          existingCodes={data.activities.filter((activity) => activity.id !== modal.activity?.id).map((activity) => activity.code)}
          restoreFocus={modalOpenerRef.current}
          onClose={() => setModal(null)}
          onSave={handleSaveActivity}
        />
      )}
      {modal?.type === 'item' && selectedActivity && <BudgetItemModal item={modal.item} categories={categories} restoreFocus={modalOpenerRef.current} onClose={() => setModal(null)} onSave={(values) => handleSaveItem(values, modal.item?.id)} />}
      {modal?.type === 'purchase' && selectedActivity && <PurchaseModal activity={selectedActivity} categories={categories} purchase={modal.purchase} restoreFocus={modalOpenerRef.current} onClose={() => setModal(null)} onSave={(values) => handleSavePurchase(values, modal.purchase?.id)} />}
      {modal?.type === 'category' && <CategoryModal categories={categories} category={modal.category} restoreFocus={modalOpenerRef.current} onClose={() => setModal(null)} onSave={(values) => handleSaveCategory(values, modal.category?.id)} />}
      {modal?.type === 'physical' && <PhysicalModal item={modal.item} restoreFocus={modalOpenerRef.current} onClose={() => setModal(null)} onSave={(value) => handleSavePhysical(modal.item.id, value)} />}
      {cloudError && cloudReady && <div className="cloud-error-banner" role="alert">
        <span>{cloudError}</span>
        <button onClick={() => {
          const confirmed = window.confirm('Muat ulang data terbaru dari cloud? Perubahan lokal yang belum tersinkronisasi akan diganti. Ekspor cadangan JSON terlebih dahulu bila masih membutuhkannya.');
          if (confirmed) setCloudReloadKey((value) => value + 1);
        }}>Muat data cloud terbaru</button>
      </div>}
      {importing && <div className="cloud-import-overlay" role="status" aria-live="polite"><div><span className="import-spinner" aria-hidden="true" /><strong>Mengimpor cadangan</strong><span>Memvalidasi dan menyimpan workspace. Jangan tutup halaman ini.</span></div></div>}
      {toast && <div className="toast-message" role="status" aria-live="polite" aria-atomic="true"><span><Check size={15} /></span>{toast}</div>}
    </div>
  );
}

function CloudLoadingScreen({ message, isError = false, onRetry, onSignOut }: { message: string; isError?: boolean; onRetry?: () => void; onSignOut?: () => void | Promise<void> }) {
  return <main className="cloud-loading-screen"><section className="auth-card cloud-loading-card">
    <img className="auth-brand-mark" src={`${import.meta.env.BASE_URL}realitrack-mark.svg`} alt="" width="52" height="52" />
    <p className="auth-eyebrow">REALITRACK WORKSPACE</p>
    <h1>{isError ? 'Data belum dapat dimuat' : 'Menghubungkan workspace'}</h1>
    <p className="auth-description">{message}</p>
    {isError && <div className="auth-actions"><button className="auth-submit" onClick={onRetry}>Coba lagi</button>{onSignOut && <button className="auth-secondary" onClick={() => void onSignOut()}>Keluar akun</button>}</div>}
  </section></main>;
}

function Dashboard({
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

function MetricCard({ label, value, note, icon: Icon, tone, trend }: { label: string; value: string; note: string; icon: LucideIcon; tone: string; trend?: 'up' }) {
  return <article className="metric-card"><div className="metric-top"><span>{label}</span><div className={`metric-icon metric-${tone}`}><Icon size={18} /></div></div><strong className="metric-value">{value}</strong><div className="metric-note">{trend && <ArrowUpRight size={13} />}<span>{note}</span></div></article>;
}

function MonthlyBarChart({ values }: { values: number[] }) {
  const max = Math.max(...values, 1);
  return <div className="monthly-chart" role="img" aria-label="Grafik batang realisasi bulanan">
    {values.map((value, index) => <div className="chart-column" key={index} title={`${formatMonth(index)}: ${formatCurrency(value)}`}><div className="chart-bar-wrap"><div className={`chart-bar ${value > 0 ? 'chart-bar-filled' : ''}`} style={{ height: `${Math.max(value > 0 ? 5 : 1, (value / max) * 100)}%` }} /></div><span>{formatMonth(index, true)}</span></div>)}
  </div>;
}

function StatusBadge({ status }: { status: ActivityStatus }) {
  return <span className={`status-badge status-${status.toLowerCase()}`}><i />{status}</span>;
}

function ActivitiesView({
  data,
  categories,
  search,
  onSearch,
  onSelect,
  onEdit,
  onDelete,
}: {
  data: WorkspaceData;
  categories: BudgetCategory[];
  search: string;
  onSearch: (value: string) => void;
  onSelect: (id: string) => void;
  onEdit: (activity: Activity) => void;
  onDelete: (id: string) => void;
}) {
  const filtered = data.activities.filter((activity) =>
    `${activity.name} ${activity.code} ${activity.unit} ${activity.program}`.toLowerCase().includes(search.trim().toLowerCase()),
  );
  return <section className="panel page-panel">
    <div className="toolbar">
      <div className="search-field"><Search size={16} /><input aria-label="Cari kegiatan berdasarkan nama, kode, program, atau unit" value={search} onChange={(event) => onSearch(event.target.value)} placeholder="Cari nama, kode, program, atau unit..." /></div>
      <div className="toolbar-meta"><span>{filtered.length} dari {data.activities.length} kegiatan</span></div>
    </div>
    <div className="table-scroll" role="region" aria-label="Tabel kegiatan, dapat digulir secara horizontal" tabIndex={0}>
      <table className="data-table">
        <thead><tr><th>Kode / Nama kegiatan</th><th>Program</th><th>Unit kerja</th><th>Tahun</th><th>Pagu</th><th>Realisasi</th><th>Status</th><th>Aksi</th></tr></thead>
        <tbody>
          {filtered.map((activity) => {
            const summary = activityMetrics(activity, categories);
            return <tr key={activity.id}>
              <td><div className="table-primary">{activity.name}</div><div className="table-secondary">{activity.code}</div></td>
              <td>{activity.program || '—'}</td><td>{activity.unit}</td><td>{activity.fiscalYear}</td>
              <td>{formatCurrency(summary.budget)}</td><td>{formatCurrency(summary.realized)}</td><td><StatusBadge status={activity.status} /></td>
              <td><div className="row-actions">
                <button className="button-small" onClick={() => onSelect(activity.id)}>Buka <ChevronRight size={13} /></button>
                <button className="icon-button table-action" aria-label={`Edit kegiatan ${activity.name}`} onClick={() => onEdit(activity)}><Pencil size={14} /></button>
                <button className="icon-button table-action danger-action" aria-label={`Hapus kegiatan ${activity.name}`} onClick={() => onDelete(activity.id)}><Trash2 size={14} /></button>
              </div></td>
            </tr>;
          })}
          {filtered.length === 0 && <tr><td colSpan={8} className="empty-cell">Tidak ada kegiatan yang cocok dengan pencarian.</td></tr>}
        </tbody>
      </table>
    </div>
  </section>;
}

function RealizationView({ activity, categories, onEdit }: { activity: Activity; categories: BudgetCategory[]; onEdit: (item: BudgetItem) => void }) {
  const metrics = activityMetrics(activity, categories);
  return <>
    <section className="detail-banner"><div><span className="detail-code">{activity.code} · {activity.fiscalYear}</span><h2>{activity.name}</h2><p>{activity.program} <span>•</span> {activity.unit}</p></div><StatusBadge status={activity.status} /></section>
    <section className="metric-grid metric-grid-three"><MetricCard label="Volume direncanakan" value={formatNumber(activity.items.reduce((sum, item) => sum + item.plannedVolume, 0))} note={`${metrics.itemCount} komponen belanja`} icon={PackageCheck} tone="blue" /><MetricCard label="Volume terealisasi" value={formatNumber(activity.items.reduce((sum, item) => sum + itemActualVolume(activity, item), 0))} note="Akumulasi volume dari transaksi pembelian" icon={Check} tone="green" /><MetricCard label="Progres fisik" value={formatPercent(metrics.physicalRate)} note="Rata-rata progres setiap komponen" icon={TrendingUp} tone="violet" /></section>
    <section className="panel page-panel"><div className="panel-heading"><div><h3>Progres per komponen</h3><p>Volume aktual dan nilai realisasi otomatis mengikuti transaksi pembelian yang ditautkan.</p></div><span className="subtle-chip">{activity.items.length} item</span></div>
      <div className="table-scroll" role="region" aria-label="Tabel progres per komponen" tabIndex={0}><table className="data-table"><thead><tr><th>Komponen / kategori</th><th>Volume rencana</th><th>Volume aktual</th><th>Satuan</th><th>Pagu</th><th>Realisasi</th><th>Progres fisik</th><th>Catatan</th></tr></thead><tbody>
        {activity.items.map((item) => {
          const actual = itemActualVolume(activity, item);
          const progress = item.plannedVolume > 0 ? actual / item.plannedVolume * 100 : 0;
          const realized = itemRealizedAmount(activity, item);
          const category = categories.find((option) => option.id === item.categoryId);
          const trackedByPurchase = (activity.purchaseRecords ?? []).some((purchase) => purchase.budgetItemId === item.id);
          return <tr key={item.id}><td><div className="table-primary">{item.name}</div><div className="table-secondary">{category?.name ?? 'Kategori lainnya'}</div></td><td>{formatNumber(item.plannedVolume)}</td><td className="strong-cell">{formatNumber(actual)}</td><td>{item.unit}</td><td>{formatCurrency(itemBudget(item))}</td><td>{formatCurrency(realized)}</td><td><div className="table-progress"><div className="progress-track"><div className={`progress-fill ${progress > 100 ? 'progress-over' : ''}`} style={{ width: `${Math.min(100, progress)}%` }} /></div><span>{formatPercent(progress)}</span></div></td><td>{trackedByPurchase ? <span className="subtle-chip">Dari transaksi</span> : <button className="button-small" onClick={() => onEdit(item)}><Pencil size={13} /> Ubah volume</button>}</td></tr>;
        })}
        {activity.items.length === 0 && <tr><td colSpan={8} className="empty-cell">Belum ada komponen anggaran.</td></tr>}
      </tbody></table></div>
    </section>
    <section className="panel page-panel"><div className="panel-heading"><div><h3>Permasalahan dan tindak lanjut</h3><p>Catatan pengendalian untuk setiap komponen kegiatan.</p></div></div>
      <div className="table-scroll"><table className="data-table"><thead><tr><th>Komponen</th><th>Permasalahan</th><th>Tindak lanjut</th><th>Aksi</th></tr></thead><tbody>
        {activity.items.map((item) => <tr key={item.id}><td>{item.name}</td><td>{item.issueDescription || '—'}</td><td>{item.followUp || '—'}</td><td><button className="button-small" onClick={() => onEdit(item)}><Pencil size={13} /> Edit catatan</button></td></tr>)}
      </tbody></table></div>
    </section>
  </>;
}

function ExpensesView({ activity, categories, onAdd, onEdit, onDelete, onManageCategory, onDeleteCategory }: {
  activity: Activity;
  categories: BudgetCategory[];
  onAdd: () => void;
  onEdit: (item: BudgetItem) => void;
  onDelete: (id: string) => void;
  onManageCategory: (category?: BudgetCategory) => void;
  onDeleteCategory: (id: string) => void;
}) {
  const groups = categoryMetrics(activity, categories);
  return <>
    <section className="detail-banner"><div><span className="detail-code">{activity.code} · {activity.fundingSource}</span><h2>{activity.name}</h2><p>{activity.unit} <span>•</span> Tahun anggaran {activity.fiscalYear}</p></div><div className="row-actions"><button className="button-secondary" onClick={() => onManageCategory()}><Tags size={15} /> Tambah kategori</button><button className="button-primary" onClick={onAdd}><Plus size={15} /> Tambah komponen</button></div></section>
    <section className="category-summary-grid">{groups.map((group) => <div className="category-summary-card" key={group.categoryId}><span>{group.name}</span><strong>{formatCompactCurrency(group.budget)}</strong><small>{formatPercent(group.rate)} terserap</small></div>)}</section>
    <section className="panel page-panel"><div className="panel-heading"><div><h3>Komponen anggaran</h3><p>Pagu dihitung dari volume rencana × harga satuan.</p></div><span className="subtle-chip">{activity.items.length} komponen</span></div>
      <div className="table-scroll" role="region" aria-label="Tabel komponen belanja" tabIndex={0}><table className="data-table"><thead><tr><th>Nama komponen</th><th>Kategori</th><th>Volume</th><th>Satuan</th><th>Harga satuan</th><th>Total pagu</th><th>Spesifikasi</th><th>Aksi</th></tr></thead><tbody>
        {activity.items.map((item) => <tr key={item.id}><td><div className="table-primary">{item.name}</div><div className="table-secondary">{item.itemCode || item.productType || item.brand || ''}</div></td><td>{categories.find((category) => category.id === item.categoryId)?.name ?? '—'}</td><td>{formatNumber(item.plannedVolume)}</td><td>{item.unit}</td><td>{formatCurrency(item.unitPrice)}</td><td className="strong-cell">{formatCurrency(itemBudget(item))}</td><td>{item.specifications || item.technicalNotes || '—'}</td><td><div className="row-actions"><button className="icon-button table-action" aria-label={`Edit ${item.name}`} onClick={() => onEdit(item)}><Pencil size={15} /></button><button className="icon-button table-action danger-action" aria-label={`Hapus ${item.name}`} onClick={() => onDelete(item.id)}><Trash2 size={15} /></button></div></td></tr>)}
        {activity.items.length === 0 && <tr><td colSpan={8} className="empty-cell">Belum ada komponen anggaran untuk kegiatan ini.</td></tr>}
      </tbody><tfoot><tr><td colSpan={5}>TOTAL PAGU KEGIATAN</td><td className="strong-cell">{formatCurrency(activityMetrics(activity, categories).budget)}</td><td colSpan={2} /></tr></tfoot></table></div>
    </section>
    <section className="panel page-panel"><div className="panel-heading"><div><h3>Kategori belanja</h3><p>Kategori yang masih dipakai tidak dapat dihapus sebelum item dan transaksinya dipindahkan.</p></div><span className="subtle-chip">{categories.length} kategori</span></div>
      <div className="category-summary-grid">{categories.map((category) => <article className="category-summary-card" key={category.id}><span>{category.short}</span><strong>{category.name}</strong><div className="row-actions"><button className="button-small" onClick={() => onManageCategory(category)}><Pencil size={12} /> Edit</button><button className="button-small" onClick={() => onDeleteCategory(category.id)}><Trash2 size={12} /> Hapus</button></div></article>)}</div>
    </section>
  </>;
}

function PurchasesView({ activity, categories, onAdd, onEdit, onDelete }: {
  activity: Activity;
  categories: BudgetCategory[];
  onAdd: () => void;
  onEdit: (purchase: PurchaseRecord) => void;
  onDelete: (id: string) => void;
}) {
  const purchases = activity.purchaseRecords ?? [];
  const total = purchases.reduce((sum, purchase) => sum + purchaseAmount(purchase), 0);
  return <>
    <section className="detail-banner"><div><span className="detail-code">{activity.code} · {activity.fiscalYear}</span><h2>{activity.name}</h2><p>Setiap transaksi dapat ditautkan ke komponen anggaran untuk memperbarui realisasi fisik dan keuangan.</p></div><button className="button-primary" onClick={onAdd}><Plus size={15} /> Catat pembelian</button></section>
    <section className="metric-grid metric-grid-three"><MetricCard label="Jumlah transaksi" value={formatNumber(purchases.length)} note="Pembelian tercatat" icon={ShoppingCart} tone="blue" /><MetricCard label="Total pembelian" value={formatCompactCurrency(total)} note="Akumulasi seluruh transaksi" icon={CircleDollarSign} tone="green" /><MetricCard label="Belum ditautkan" value={formatNumber(purchases.filter((purchase) => !purchase.budgetItemId).length)} note="Transaksi perlu dikaitkan" icon={ClipboardList} tone="amber" /></section>
    <section className="panel page-panel"><div className="panel-heading"><div><h3>Daftar transaksi pembelian</h3><p>Total transaksi dihitung otomatis: jumlah × harga beli satuan.</p></div><span className="subtle-chip">{purchases.length} transaksi</span></div>
      <div className="table-scroll"><table className="data-table"><thead><tr><th>Tanggal</th><th>Barang / spesifikasi</th><th>Kategori</th><th>Komponen tertaut</th><th>Jumlah</th><th>Harga satuan</th><th>Total</th><th>Penyedia / bukti</th><th>Aksi</th></tr></thead><tbody>
        {purchases.slice().sort((a, b) => b.purchaseDate.localeCompare(a.purchaseDate)).map((purchase) => {
          const linkedItem = activity.items.find((item) => item.id === purchase.budgetItemId);
          return <tr key={purchase.id}><td>{purchase.purchaseDate}</td><td><div className="table-primary">{purchase.name}</div><div className="table-secondary">{purchase.specification || 'Tanpa spesifikasi tambahan'}</div></td><td>{categories.find((category) => category.id === purchase.categoryId)?.name ?? '—'}</td><td>{linkedItem?.name ?? <span className="status-badge status-draf">Belum ditautkan</span>}</td><td>{formatNumber(purchase.quantity)}</td><td>{formatCurrency(purchase.unitPrice)}</td><td className="strong-cell">{formatCurrency(purchaseAmount(purchase))}</td><td>{purchase.supplier || '—'}<div className="table-secondary">{purchase.reference || ''}</div></td><td><div className="row-actions"><button className="icon-button table-action" aria-label="Edit transaksi" onClick={() => onEdit(purchase)}><Pencil size={14} /></button><button className="icon-button table-action danger-action" aria-label="Hapus transaksi" onClick={() => onDelete(purchase.id)}><Trash2 size={14} /></button></div></td></tr>;
        })}
        {purchases.length === 0 && <tr><td colSpan={9} className="empty-cell">Belum ada transaksi. Catat pembelian agar realisasi fisik dan keuangan dapat dihitung dari bukti transaksi.</td></tr>}
      </tbody></table></div>
    </section>
  </>;
}

function ActivityLogView({ logs }: { logs: ActivityLog[] }) {
  return <section className="panel page-panel"><div className="panel-heading"><div><h3>Audit trail workspace</h3><p>Perubahan data tercatat dengan waktu dan pengguna yang sedang masuk.</p></div><span className="subtle-chip">{logs.length} catatan</span></div>
    <div className="table-scroll"><table className="data-table"><thead><tr><th>Waktu</th><th>Pengguna</th><th>Aksi</th><th>Ringkasan</th><th>ID kegiatan</th></tr></thead><tbody>
      {logs.map((log) => <tr key={log.id}><td>{new Date(log.occurredAt).toLocaleString('id-ID')}</td><td>{log.actor}</td><td>{log.action}</td><td>{log.summary}</td><td>{log.activityId ?? '—'}</td></tr>)}
      {logs.length === 0 && <tr><td colSpan={5} className="empty-cell">Belum ada riwayat perubahan pada workspace ini.</td></tr>}
    </tbody></table></div>
  </section>;
}

function MonthlyView({ activity, categories: categoryOptions, onChange }: { activity: Activity; categories: BudgetCategory[]; onChange: (categoryId: CategoryId, monthIndex: number, value: string) => void }) {
  const categories = categoryMetrics(activity, categoryOptions);
  const monthTotals = Array.from({ length: 12 }, (_, month) => categories.reduce((total, category) => total + (category.monthly[month] ?? 0), 0));
  const grandTotal = monthTotals.reduce((total, amount) => total + amount, 0);
  const purchaseMonthCount = (activity.purchaseRecords ?? []).length;
  return <>
    <section className="detail-banner detail-banner-compact"><div><span className="detail-code">{activity.code}</span><h2>{activity.name}</h2><p>Periode pencatatan tahun {activity.fiscalYear}</p></div><span className="subtle-chip"><CalendarDays size={14} /> 12 periode</span></section>
    <section className="panel page-panel"><div className="panel-heading"><div><h3>Realisasi keuangan per bulan</h3><p>Nilai transaksi pembelian otomatis mengisi bulan yang sama. Bulan tanpa transaksi dapat diisi manual.</p></div><span className="subtle-chip">Total {formatCompactCurrency(grandTotal)}</span></div>
      <div className="table-scroll monthly-table-scroll"><table className="data-table monthly-table"><thead><tr><th>Kategori belanja</th>{Array.from({ length: 12 }, (_, index) => <th key={index}>{formatMonth(index, true)}</th>)}<th>Total</th></tr></thead><tbody>
        {categories.map((category) => <tr key={category.categoryId}><td><div className="table-primary">{category.name}</div></td>{category.monthly.map((amount, index) => {
          const tracked = (activity.purchaseRecords ?? []).some((purchase) => purchase.categoryId === category.categoryId && new Date(`${purchase.purchaseDate}T00:00:00`).getMonth() === index);
          return <td key={index}><input className="month-input" type="number" min="0" max={Number.MAX_SAFE_INTEGER} step="1" value={amount || ''} aria-label={`${category.name}, ${formatMonth(index)}`} placeholder="0" disabled={tracked} title={tracked ? 'Dihitung otomatis dari transaksi pembelian pada bulan ini.' : 'Input manual'} onChange={(event) => onChange(category.categoryId, index, event.target.value)} /></td>;
        })}<td className="strong-cell">{formatCompactCurrency(category.realized)}</td></tr>)}
        <tr className="table-total-row"><td>TOTAL PER BULAN</td>{monthTotals.map((amount, index) => <td key={index}>{formatCompactCurrency(amount)}</td>)}<td>{formatCompactCurrency(grandTotal)}</td></tr>
      </tbody></table></div><div className="table-note"><span className="note-dot" /> {purchaseMonthCount > 0 ? 'Sel yang memiliki transaksi pembelian dikunci agar realisasi tidak dihitung dua kali. Nilai pada bulan lain tetap dapat diisi manual.' : 'Masukkan nilai realisasi bulanan secara manual atau mulai gunakan menu Transaksi Pembelian.'}</div>
    </section>
  </>;
}

function ReportsView({ activity, categories: categoryOptions }: { activity: Activity; categories: BudgetCategory[] }) {
  const categories = categoryMetrics(activity, categoryOptions);
  const allMonthly = Array.from({ length: 12 }, (_, month) => categories.reduce((total, category) => total + (category.monthly[month] ?? 0), 0));
  const quarters = quarterTotals(allMonthly);
  const semesters = [allMonthly.slice(0, 6).reduce((sum, amount) => sum + amount, 0), allMonthly.slice(6).reduce((sum, amount) => sum + amount, 0)];
  const budget = categories.reduce((sum, category) => sum + category.budget, 0);
  const realized = allMonthly.reduce((sum, amount) => sum + amount, 0);
  const overBudget = realized > budget;
  return <>
    <section className="detail-banner detail-banner-compact">
      <div><span className="detail-code">LAPORAN TAHUNAN · {activity.fiscalYear}</span><h2>{activity.name}</h2><p>Rekapitulasi berdasarkan database bulanan dan transaksi aktual. Bulan laporan: {formatMonth(activity.reportMonth ?? 0)}.</p></div>
      <div className="report-heading-actions">
        <div className="report-total">
          <span>Serapan anggaran</span>
          <strong className={overBudget ? 'negative-cell' : ''}>{formatPercent(budget > 0 ? (realized / budget) * 100 : 0)}</strong>
          {overBudget && <span className="report-overrun-note" role="status">Melebihi pagu sebesar {formatCurrency(realized - budget)}.</span>}
        </div>
        <button className="button-secondary report-print-button" type="button" onClick={() => window.print()}>
          <FileSpreadsheet size={15} /> Cetak / simpan PDF
        </button>
      </div>
    </section>
    <section className="metric-grid metric-grid-three"><MetricCard label="Pagu satu tahun" value={formatCompactCurrency(budget)} note="Akumulasi pagu komponen" icon={Wallet} tone="blue" /><MetricCard label="Realisasi sampai saat ini" value={formatCompactCurrency(realized)} note="Akumulasi 12 bulan" icon={CircleDollarSign} tone="green" /><MetricCard label="Sisa anggaran" value={formatCompactCurrency(budget - realized)} note="Belum terealisasi" icon={ArrowDownRight} tone="amber" /></section>
    <section className="panel page-panel"><div className="panel-heading"><div><h3>Rekapitulasi triwulan dan semester</h3><p>Nilai dihitung otomatis dari database bulanan.</p></div><span className="subtle-chip">Tahun {activity.fiscalYear}</span></div>
      <div className="table-scroll" role="region" aria-label="Tabel data, dapat digulir secara horizontal" tabIndex={0}><table className="data-table reports-table"><thead><tr><th>Periode</th><th>Rincian bulan</th><th>Realisasi</th><th>Proporsi tahunan</th></tr></thead><tbody>
        {quarters.map((amount, index) => <tr key={`q${index}`}><td><div className="table-primary">Triwulan {['I', 'II', 'III', 'IV'][index]}</div></td><td>{formatMonth(index * 3, true)} – {formatMonth(index * 3 + 2, true)}</td><td className="strong-cell">{formatCurrency(amount)}</td><td>{formatPercent(realized > 0 ? (amount / realized) * 100 : 0)}</td></tr>)}
        {semesters.map((amount, index) => <tr key={`s${index}`} className="semester-row"><td><div className="table-primary">Semester {index === 0 ? 'I' : 'II'}</div></td><td>{index === 0 ? 'Januari – Juni' : 'Juli – Desember'}</td><td className="strong-cell">{formatCurrency(amount)}</td><td>{formatPercent(realized > 0 ? (amount / realized) * 100 : 0)}</td></tr>)}
        <tr className="table-total-row"><td>Total tahunan</td><td>Januari – Desember</td><td>{formatCurrency(realized)}</td><td>{formatPercent(budget > 0 ? (realized / budget) * 100 : 0)} dari pagu</td></tr>
      </tbody></table></div>
    </section>
    <section className="panel page-panel"><div className="panel-heading"><div><h3>Rekapitulasi per kategori</h3><p>Perbandingan antara pagu, realisasi, dan sisa anggaran.</p></div></div>
      <div className="table-scroll" role="region" aria-label="Tabel data, dapat digulir secara horizontal" tabIndex={0}><table className="data-table"><thead><tr><th>Kategori</th><th>Pagu</th><th>Realisasi</th><th>Sisa anggaran</th><th>Serapan</th></tr></thead><tbody>
        {categories.map((category) => <tr key={category.categoryId}><td>{category.name}</td><td>{formatCurrency(category.budget)}</td><td>{formatCurrency(category.realized)}</td><td className={category.remaining < 0 ? 'negative-cell' : ''}>{formatCurrency(category.remaining)}</td><td>{formatPercent(category.rate)}</td></tr>)}
      </tbody></table></div>
    </section>
      <div className="panel page-panel report-signatories"><div className="signatory-grid"><div><strong>Mengetahui</strong><p>{activity.signatoryName || 'Nama pejabat belum diisi'}</p><small>{activity.signatoryNip ? `NIP. ${activity.signatoryNip}` : 'NIP belum diisi'}</small></div><div><strong>Pejabat Pelaksana Teknis Kegiatan</strong><p>{activity.pptkName || 'Nama PPTK belum diisi'}</p><small>{activity.pptkNip ? `NIP. ${activity.pptkNip}` : 'NIP belum diisi'}</small></div></div></div>
  </>;
}

function SettingsView({ activityCount, itemCount, darkMode, onTheme, onExportJson, onExportCsv, onExportExcel, onImport, onReset, storageMode, syncStatus }: { activityCount: number; itemCount: number; darkMode: boolean; onTheme: () => void; onExportJson: () => void; onExportCsv: () => void; onExportExcel: () => void; onImport: () => void; onReset: () => void; storageMode: string; syncStatus: 'local' | 'loading' | 'saving' | 'saved' | 'error' }) {
  return <div className="settings-layout">
    <section className="panel settings-panel"><div className="settings-section-head"><div><h3>Preferensi tampilan</h3><p>Sesuaikan tampilan workspace.</p></div><div className="settings-icon"><Sun size={18} /></div></div>
      <div className="settings-row"><div><strong>Tema aplikasi</strong><span>Pilih tampilan terang atau gelap.</span></div><button className="button-secondary" onClick={onTheme}>{darkMode ? <Sun size={15} /> : <Moon size={15} />}{darkMode ? 'Mode terang' : 'Mode gelap'}</button></div>
    </section>
    <section className="panel settings-panel"><div className="settings-section-head"><div><h3>Data workspace</h3><p>{storageMode === 'Supabase Cloud' ? 'Data tersimpan pada database cloud khusus akun ini.' : 'Data tersimpan pada penyimpanan browser ini.'}</p></div><div className="settings-icon"><Database size={18} /></div></div>
      <div className="storage-stats"><div><span>Kegiatan</span><strong>{activityCount}</strong></div><div><span>Komponen belanja</span><strong>{itemCount}</strong></div><div><span>Mode penyimpanan</span><strong>{storageMode === 'Supabase Cloud' ? 'Cloud' : 'Local'}</strong></div></div>
      {storageMode === 'Supabase Cloud' && <div className="settings-row"><div><strong>Status sinkronisasi</strong><span>{syncStatus === 'saved' ? 'Data terakhir berhasil disimpan.' : syncStatus === 'saving' ? 'Perubahan sedang disimpan.' : syncStatus === 'error' ? 'Periksa koneksi dan konfigurasi database.' : 'Menghubungkan ke database.'}</span></div><span className={`sync-status sync-${syncStatus}`}>{syncStatus.toUpperCase()}</span></div>}
      <div className="settings-row"><div><strong>Ekspor seluruh data</strong><span>Unduh cadangan workspace dalam format JSON.</span></div><button className="button-secondary" onClick={onExportJson}><CloudDownload size={15} /> Cadangkan data</button></div>
      <div className="settings-row"><div><strong>Ekspor realisasi CSV</strong><span>Unduh data bulanan agar dapat dibuka di spreadsheet.</span></div><button className="button-secondary" onClick={onExportCsv}><FileSpreadsheet size={15} /> Ekspor CSV</button></div>
      <div className="settings-row"><div><strong>Ekspor laporan Excel multi-sheet</strong><span>Ringkasan, realisasi, rincian pembelian per kategori, database bulanan, rekapitulasi, dan riwayat.</span></div><button className="button-secondary" onClick={onExportExcel}><FileSpreadsheet size={15} /> Ekspor Excel</button></div>
      <div className="settings-row"><div><strong>Impor cadangan</strong><span>Pulihkan data dari file JSON RealiTrack.</span></div><button className="button-secondary" onClick={onImport}><Upload size={15} /> Impor JSON</button></div>
    </section>
    {isLocalDemoStorage(storageMode) && (
      <section className="panel settings-panel"><div className="settings-section-head"><div><h3>Data simulasi</h3><p>Kembalikan contoh kegiatan awal untuk kebutuhan demonstrasi.</p></div><div className="settings-icon"><ShieldCheck size={18} /></div></div>
        <div className="settings-row"><div><strong>Reset workspace demo</strong><span>Perubahan lokal akan diganti dengan data simulasi awal.</span></div><button className="button-danger" onClick={onReset}><Trash2 size={15} /> Reset data demo</button></div>
      </section>
    )}
    <div className="notice-card"><ShieldCheck size={18} /><div><strong>Catatan penggunaan dan keamanan</strong><p>{storageMode === 'Supabase Cloud' ? 'Workspace cloud dipisahkan berdasarkan akun pengguna dan dibatasi dengan Row Level Security (RLS). Cache offline tersimpan per perangkat dan konflik versi ditolak agar data baru tidak tertimpa. Riwayat di aplikasi masih berupa catatan workspace pada sisi klien; role organisasi, persetujuan, serta audit trail server yang tidak dapat diubah belum diterapkan.' : 'Mode penyimpanan lokal aktif. Data dan riwayat tersimpan hanya di browser/perangkat ini, baik saat online maupun offline, dan tidak disinkronkan ke laptop lain. Data dapat hilang bila data browser dihapus; buat cadangan JSON secara berkala. Aplikasi ini belum merupakan sistem keuangan institusional resmi.'}</p></div></div>
  </div>;
}

function EmptyState({ onCreate }: { onCreate: () => void }) {
  return <div className="empty-state panel"><div className="empty-state-icon"><FolderKanban size={25} /></div><h3>Belum ada kegiatan</h3><p>Tambahkan kegiatan pertama untuk mulai mencatat anggaran dan realisasinya.</p><button className="button-primary" onClick={onCreate}><Plus size={16} /> Tambah kegiatan</button></div>;
}

interface ActivityFormValues extends Omit<Activity, 'id' | 'items' | 'monthlyRealization' | 'updatedAt'> {}
interface BudgetItemFormValues extends Omit<BudgetItem, 'id'> {}

function Modal({ title, description, children, onClose, restoreFocus }: { title: string; description: string; children: ReactNode; onClose: () => void; restoreFocus: HTMLElement | null }) {
  const dialogRef = useRef<HTMLElement | null>(null);
  const closeRef = useRef(onClose);

  useEffect(() => {
    closeRef.current = onClose;
  }, [onClose]);

  useEffect(() => {
    const dialog = dialogRef.current;
    const focusableSelector = 'a[href], button:not([disabled]), input:not([disabled]), select:not([disabled]), textarea:not([disabled]), [tabindex]:not([tabindex="-1"])';
    const focusable = () => Array.from(dialog?.querySelectorAll<HTMLElement>(focusableSelector) ?? []);
    const firstFocusable = focusable()[0];
    if (firstFocusable) firstFocusable.focus();
    else dialog?.focus();

    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        event.preventDefault();
        closeRef.current();
        return;
      }
      if (event.key !== 'Tab') return;
      const elements = focusable();
      if (elements.length === 0) {
        event.preventDefault();
        dialog?.focus();
        return;
      }
      const first = elements[0]!;
      const last = elements[elements.length - 1]!;
      if (event.shiftKey && document.activeElement === first) {
        event.preventDefault();
        last.focus();
      } else if (!event.shiftKey && document.activeElement === last) {
        event.preventDefault();
        first.focus();
      }
    };

    document.addEventListener('keydown', handleKeyDown);
    return () => {
      document.removeEventListener('keydown', handleKeyDown);
      if (restoreFocus?.isConnected) restoreFocus.focus();
    };
  }, [restoreFocus]);

  return <div className="modal-backdrop" role="presentation" onMouseDown={(event) => { if (event.target === event.currentTarget) onClose(); }}>
    <section ref={dialogRef} className="modal-card" role="dialog" aria-modal="true" aria-labelledby="modal-title" aria-describedby="modal-description" tabIndex={-1}>
      <div className="modal-heading">
        <div><h2 id="modal-title">{title}</h2><p id="modal-description">{description}</p></div>
        <button className="icon-button" aria-label="Tutup dialog" onClick={onClose}><X size={19} /></button>
      </div>
      {children}
    </section>
  </div>;
}

function ActivityModal({
  activity,
  existingCodes,
  restoreFocus,
  onClose,
  onSave,
}: {
  activity?: Activity;
  existingCodes: string[];
  restoreFocus: HTMLElement | null;
  onClose: () => void;
  onSave: (values: ActivityFormValues, activityId?: string) => void;
}) {
  const [name, setName] = useState(activity?.name ?? '');
  const [program, setProgram] = useState(activity?.program ?? '');
  const [code, setCode] = useState(activity?.code ?? `ACT-${new Date().getFullYear()}-${String(Date.now()).slice(-3)}`);
  const [fundingSource, setFundingSource] = useState(activity?.fundingSource ?? 'APBD');
  const [fiscalYear, setFiscalYear] = useState(activity?.fiscalYear ?? new Date().getFullYear());
  const [unit, setUnit] = useState(activity?.unit ?? '');
  const [location, setLocation] = useState(activity?.location ?? '');
  const [status, setStatus] = useState<ActivityStatus>(activity?.status ?? 'Draf');
  const [reportMonth, setReportMonth] = useState(activity?.reportMonth ?? new Date().getMonth());
  const [signatoryName, setSignatoryName] = useState(activity?.signatoryName ?? '');
  const [signatoryNip, setSignatoryNip] = useState(activity?.signatoryNip ?? '');
  const [pptkName, setPptkName] = useState(activity?.pptkName ?? '');
  const [pptkNip, setPptkNip] = useState(activity?.pptkNip ?? '');
  const [error, setError] = useState('');
  const submit = (event: FormEvent<HTMLFormElement>) => {
    event.preventDefault();
    const values: ActivityFormValues = { name: name.trim(), program: program.trim(), code: code.trim(), fundingSource, fiscalYear, unit: unit.trim(), location: location.trim(), status, reportMonth, signatoryName: signatoryName.trim(), signatoryNip: signatoryNip.trim(), pptkName: pptkName.trim(), pptkNip: pptkNip.trim() };
    const validationError = validateActivityInput(values, existingCodes);
    if (validationError) { setError(validationError); return; }
    onSave(values, activity?.id);
  };
  return <Modal title={activity ? "Edit kegiatan" : "Tambah kegiatan"} description="Lengkapi informasi kegiatan dan status pelaksanaannya." restoreFocus={restoreFocus} onClose={onClose}>
    <form className="form-grid" onSubmit={submit}>
      <label className="form-field span-two"><span>Nama kegiatan <b>*</b></span><input autoFocus required maxLength={300} value={name} onChange={(event) => setName(event.target.value)} placeholder="Contoh: Penyusunan laporan kinerja" /></label>
      <label className="form-field span-two"><span>Program</span><input value={program} onChange={(event) => setProgram(event.target.value)} placeholder="Nama program" /></label>
      <label className="form-field"><span>Kode kegiatan <b>*</b></span><input required maxLength={100} value={code} onChange={(event) => setCode(event.target.value.toUpperCase())} /></label>
      <label className="form-field"><span>Tahun anggaran</span><input required type="number" min="2000" max="2100" step="1" value={fiscalYear} onChange={(event) => setFiscalYear(Number(event.target.value))} /></label>
      <label className="form-field"><span>Sumber dana</span><select value={fundingSource} onChange={(event) => setFundingSource(event.target.value)}><option>APBD</option><option>APBN</option><option>DAK</option><option>DAU</option><option>Lainnya</option></select></label>
      <label className="form-field"><span>Status</span><select value={status} onChange={(event) => setStatus(event.target.value as ActivityStatus)}><option>Draf</option><option>Berjalan</option><option>Selesai</option></select></label>
      <label className="form-field"><span>Unit kerja <b>*</b></span><input required maxLength={160} value={unit} onChange={(event) => setUnit(event.target.value)} placeholder="Nama unit kerja" /></label>
      <label className="form-field"><span>Lokasi</span><input value={location} onChange={(event) => setLocation(event.target.value)} placeholder="Lokasi kegiatan" /></label>
      <div className="form-section-title span-two"><strong>Informasi pelaporan dan penanggung jawab</strong><span>Data ini muncul pada bagian identitas dan penandatangan laporan.</span></div>
      <label className="form-field"><span>Bulan laporan</span><select value={reportMonth} onChange={(event) => setReportMonth(Number(event.target.value))}>{Array.from({ length: 12 }, (_, index) => <option key={index} value={index}>{formatMonth(index)}</option>)}</select></label>
      <label className="form-field"><span>Nama pejabat penandatangan</span><input maxLength={160} value={signatoryName} onChange={(event) => setSignatoryName(event.target.value)} /></label>
      <label className="form-field"><span>NIP pejabat</span><input maxLength={160} value={signatoryNip} onChange={(event) => setSignatoryNip(event.target.value)} /></label>
      <label className="form-field"><span>Nama PPTK</span><input maxLength={160} value={pptkName} onChange={(event) => setPptkName(event.target.value)} /></label>
      <label className="form-field"><span>NIP PPTK</span><input maxLength={160} value={pptkNip} onChange={(event) => setPptkNip(event.target.value)} /></label>
      {error && <p className="form-error span-two" role="alert">{error}</p>}
      <div className="modal-actions span-two"><button type="button" className="button-secondary" onClick={onClose}>Batal</button><button type="submit" className="button-primary"><Check size={15} /> {activity ? 'Simpan perubahan' : 'Simpan kegiatan'}</button></div>
    </form>
  </Modal>;
}

function BudgetItemModal({ item, categories, restoreFocus, onClose, onSave }: { item?: BudgetItem; categories: BudgetCategory[]; restoreFocus: HTMLElement | null; onClose: () => void; onSave: (values: BudgetItemFormValues) => void }) {
  const [name, setName] = useState(item?.name ?? '');
  const [categoryId, setCategoryId] = useState<CategoryId>(item?.categoryId ?? categories[0]?.id ?? 'atk');
  const [unit, setUnit] = useState(item?.unit ?? 'Paket');
  const [plannedVolume, setPlannedVolume] = useState(item?.plannedVolume ?? 1);
  const [unitPrice, setUnitPrice] = useState(item?.unitPrice ?? 0);
  const [actualVolume, setActualVolume] = useState(item?.actualVolume ?? 0);
  const [itemCode, setItemCode] = useState(item?.itemCode ?? '');
  const [productType, setProductType] = useState(item?.productType ?? '');
  const [brand, setBrand] = useState(item?.brand ?? '');
  const [model, setModel] = useState(item?.model ?? '');
  const [specifications, setSpecifications] = useState(item?.specifications ?? '');
  const [technicalNotes, setTechnicalNotes] = useState(item?.technicalNotes ?? '');
  const [issueDescription, setIssueDescription] = useState(item?.issueDescription ?? '');
  const [followUp, setFollowUp] = useState(item?.followUp ?? '');
  const [error, setError] = useState('');
  const submit = (event: FormEvent<HTMLFormElement>) => {
    event.preventDefault();
    const values: BudgetItemFormValues = { name: name.trim(), categoryId, unit: unit.trim(), plannedVolume, unitPrice, actualVolume, itemCode: itemCode.trim(), productType: productType.trim(), brand: brand.trim(), model: model.trim(), specifications: specifications.trim(), technicalNotes: technicalNotes.trim(), issueDescription: issueDescription.trim(), followUp: followUp.trim() };
    const unchangedLegacyFractionalPrice = Boolean(
      item
      && !Number.isInteger(item.unitPrice)
      && unitPrice === item.unitPrice,
    );
    const validationError = validateBudgetItemInput(values, unchangedLegacyFractionalPrice);
    if (validationError) { setError(validationError); return; }
    onSave(values);
  };
  return <Modal title={item ? 'Edit komponen belanja' : 'Tambah komponen belanja'} description="Lengkapi identitas dan spesifikasi barang. Pagu dihitung otomatis dari volume dikalikan harga satuan." restoreFocus={restoreFocus} onClose={onClose}>
    <form className="form-grid" onSubmit={submit}>
      <label className="form-field span-two"><span>Nama komponen <b>*</b></span><input autoFocus value={name} onChange={(event) => setName(event.target.value)} placeholder="Nama barang atau kebutuhan" /></label>
      <label className="form-field span-two"><span>Kategori belanja</span><select value={categoryId} onChange={(event) => setCategoryId(event.target.value as CategoryId)}>{categories.map((category) => <option key={category.id} value={category.id}>{category.name}</option>)}</select></label>
      <div className="form-section-title span-two"><strong>Identitas dan spesifikasi barang</strong><span>Isi sesuai kebutuhan; kolom spesifikasi dapat digunakan untuk ukuran, kapasitas, bahan, warna, kompatibilitas, dan standar teknis.</span></div>
      <label className="form-field"><span>Kode barang / referensi</span><input maxLength={100} value={itemCode} onChange={(event) => setItemCode(event.target.value)} placeholder="Kode internal (opsional)" /></label>
      <label className="form-field"><span>Jenis barang</span><input maxLength={120} value={productType} onChange={(event) => setProductType(event.target.value)} placeholder="Contoh: Perangkat komputer" /></label>
      <label className="form-field"><span>Merek</span><input maxLength={120} value={brand} onChange={(event) => setBrand(event.target.value)} placeholder="Merek (jika relevan)" /></label>
      <label className="form-field"><span>Model / tipe</span><input maxLength={120} value={model} onChange={(event) => setModel(event.target.value)} placeholder="Model atau tipe" /></label>
      <label className="form-field span-two"><span>Spesifikasi teknis</span><textarea rows={3} maxLength={2000} value={specifications} onChange={(event) => setSpecifications(event.target.value)} placeholder="Contoh: prosesor, RAM, kapasitas penyimpanan, ukuran, bahan, warna, daya, atau detail teknis lain yang relevan." /></label>
      <label className="form-field span-two"><span>Catatan teknis / kebutuhan khusus</span><textarea rows={2} maxLength={2000} value={technicalNotes} onChange={(event) => setTechnicalNotes(event.target.value)} placeholder="Persyaratan tambahan, kompatibilitas, garansi, atau catatan pemeriksaan." /></label>
      <div className="form-section-title span-two"><strong>Pengendalian pelaksanaan</strong><span>Catat kendala dan rencana tindak lanjut agar dapat ditinjau dalam laporan.</span></div>
      <label className="form-field span-two"><span>Permasalahan</span><textarea rows={2} maxLength={2000} value={issueDescription} onChange={(event) => setIssueDescription(event.target.value)} placeholder="Kendala pelaksanaan, pengadaan, atau penyerapan anggaran." /></label>
      <label className="form-field span-two"><span>Tindak lanjut</span><textarea rows={2} maxLength={2000} value={followUp} onChange={(event) => setFollowUp(event.target.value)} placeholder="Langkah tindak lanjut atau penyelesaian yang direncanakan." /></label>
      <div className="form-section-title span-two"><strong>Volume dan anggaran</strong><span>Nilai pagu dihitung otomatis berdasarkan volume rencana dan harga satuan.</span></div>
      <label className="form-field"><span>Volume rencana</span><input required type="number" min="0.01" max={Number.MAX_SAFE_INTEGER} step="any" value={plannedVolume} onChange={(event) => setPlannedVolume(Number(event.target.value))} /></label>
      <label className="form-field"><span>Satuan</span><input value={unit} onChange={(event) => setUnit(event.target.value)} placeholder="Paket / Unit / Kegiatan" /></label>
      <label className="form-field"><span>Harga satuan (Rp)</span><input required type="number" min="0" max={Number.MAX_SAFE_INTEGER} step={item && !Number.isInteger(item.unitPrice) && unitPrice === item.unitPrice ? 'any' : '1'} value={unitPrice} onChange={(event) => setUnitPrice(Number(event.target.value))} /></label>
      <label className="form-field"><span>Volume aktual</span><input required type="number" min="0" max={Number.MAX_SAFE_INTEGER} step="any" value={actualVolume} onChange={(event) => setActualVolume(Number(event.target.value))} /></label>
      <div className="calculation-preview span-two"><span>Estimasi pagu komponen</span><strong>{formatCurrency(Number.isFinite(plannedVolume * unitPrice) ? plannedVolume * unitPrice : 0)}</strong></div>
      {error && <p className="form-error span-two">{error}</p>}
      <div className="modal-actions span-two"><button type="button" className="button-secondary" onClick={onClose}>Batal</button><button type="submit" className="button-primary"><Check size={15} /> Simpan komponen</button></div>
    </form>
  </Modal>;
}

function CategoryModal({ categories, category, restoreFocus, onClose, onSave }: {
  categories: BudgetCategory[];
  category?: BudgetCategory;
  restoreFocus: HTMLElement | null;
  onClose: () => void;
  onSave: (values: Pick<BudgetCategory, 'name' | 'short'>) => void;
}) {
  const [name, setName] = useState(category?.name ?? '');
  const [short, setShort] = useState(category?.short ?? '');
  const [error, setError] = useState('');
  const submit = (event: FormEvent<HTMLFormElement>) => {
    event.preventDefault();
    const normalized = { name: name.trim(), short: (short.trim() || name.trim().slice(0, 22)) };
    const validationError = validateCategoryInput(normalized, categories, category?.id);
    if (validationError) { setError(validationError); return; }
    onSave(normalized);
  };
  return <Modal title={category ? 'Edit kategori belanja' : 'Tambah kategori belanja'} description="Kategori digunakan untuk mengelompokkan komponen, transaksi, dan laporan." restoreFocus={restoreFocus} onClose={onClose}>
    <form className="form-grid" onSubmit={submit}>
      <label className="form-field span-two"><span>Nama kategori <b>*</b></span><input autoFocus maxLength={120} required value={name} onChange={(event) => setName(event.target.value)} placeholder="Contoh: Peralatan Teknologi Informasi" /></label>
      <label className="form-field span-two"><span>Nama singkat <b>*</b></span><input maxLength={40} required value={short} onChange={(event) => setShort(event.target.value)} placeholder="Contoh: Perangkat TI" /></label>
      {error && <p className="form-error span-two" role="alert">{error}</p>}
      <div className="modal-actions span-two"><button type="button" className="button-secondary" onClick={onClose}>Batal</button><button type="submit" className="button-primary"><Check size={15} /> Simpan kategori</button></div>
    </form>
  </Modal>;
}

function PurchaseModal({ activity, categories, purchase, restoreFocus, onClose, onSave }: {
  activity: Activity;
  categories: BudgetCategory[];
  purchase?: PurchaseRecord;
  restoreFocus: HTMLElement | null;
  onClose: () => void;
  onSave: (values: Omit<PurchaseRecord, 'id'>) => void;
}) {
  const initialItem = activity.items.find((item) => item.id === purchase?.budgetItemId)
    ?? activity.items[0];
  const [categoryId, setCategoryId] = useState<CategoryId>(purchase?.categoryId ?? initialItem?.categoryId ?? categories[0]?.id ?? '');
  const linkedItem = activity.items.find((item) => item.id === purchase?.budgetItemId);
  const [budgetItemId, setBudgetItemId] = useState(purchase?.budgetItemId ?? (initialItem?.categoryId === categoryId ? initialItem.id : ''));
  const [name, setName] = useState(purchase?.name ?? linkedItem?.name ?? '');
  const [specification, setSpecification] = useState(purchase?.specification ?? linkedItem?.specifications ?? '');
  const [quantity, setQuantity] = useState(purchase?.quantity ?? 1);
  const [unitPrice, setUnitPrice] = useState(purchase?.unitPrice ?? linkedItem?.unitPrice ?? 0);
  const fallbackReportMonth = activity.reportMonth ?? new Date().getMonth();
  const [purchaseDate, setPurchaseDate] = useState(purchase?.purchaseDate ?? `${activity.fiscalYear}-${String(fallbackReportMonth + 1).padStart(2, '0')}-01`);
  const [supplier, setSupplier] = useState(purchase?.supplier ?? '');
  const [reference, setReference] = useState(purchase?.reference ?? '');
  const [notes, setNotes] = useState(purchase?.notes ?? '');
  const [error, setError] = useState('');
  const matchingItems = activity.items.filter((item) => item.categoryId === categoryId);
  const total = Number.isFinite(quantity * unitPrice) ? quantity * unitPrice : 0;

  const selectItem = (id: string) => {
    setBudgetItemId(id);
    const item = activity.items.find((entry) => entry.id === id);
    if (item) {
      setName(item.name);
      setSpecification(item.specifications ?? item.technicalNotes ?? '');
    }
  };

  const changeCategory = (id: string) => {
    setCategoryId(id);
    const firstItem = activity.items.find((item) => item.categoryId === id);
    setBudgetItemId(firstItem?.id ?? '');
    if (firstItem && !purchase) {
      setName(firstItem.name);
      setSpecification(firstItem.specifications ?? firstItem.technicalNotes ?? '');
      setUnitPrice(firstItem.unitPrice);
    }
  };

  const submit = (event: FormEvent<HTMLFormElement>) => {
    event.preventDefault();
    const values = {
      budgetItemId,
      categoryId,
      name: name.trim(),
      specification: specification.trim(),
      quantity,
      unitPrice,
      purchaseDate,
      supplier: supplier.trim(),
      reference: reference.trim(),
      notes: notes.trim(),
    };
    const validationError = validatePurchaseRecordInput(values, activity);
    if (validationError) { setError(validationError); return; }
    onSave(values);
  };

  return <Modal title={purchase ? 'Edit transaksi pembelian' : 'Catat transaksi pembelian'} description="Transaksi yang ditautkan akan memperbarui volume fisik dan realisasi keuangan komponen secara otomatis." restoreFocus={restoreFocus} onClose={onClose}>
    <form className="form-grid" onSubmit={submit}>
      <label className="form-field"><span>Tanggal pembelian <b>*</b></span><input required type="date" value={purchaseDate} onChange={(event) => setPurchaseDate(event.target.value)} /></label>
      <label className="form-field"><span>Kategori belanja <b>*</b></span><select value={categoryId} onChange={(event) => changeCategory(event.target.value)}>{categories.map((entry) => <option key={entry.id} value={entry.id}>{entry.name}</option>)}</select></label>
      <label className="form-field span-two"><span>Komponen anggaran tertaut</span><select value={budgetItemId} onChange={(event) => selectItem(event.target.value)}><option value="">— Tidak ditautkan —</option>{matchingItems.map((item) => <option key={item.id} value={item.id}>{item.name}</option>)}</select></label>
      <label className="form-field span-two"><span>Nama barang <b>*</b></span><input autoFocus required maxLength={300} value={name} onChange={(event) => setName(event.target.value)} placeholder="Nama barang yang dibeli" /></label>
      <label className="form-field span-two"><span>Spesifikasi</span><textarea rows={2} maxLength={2000} value={specification} onChange={(event) => setSpecification(event.target.value)} placeholder="Merek, model, ukuran, kapasitas, atau detail spesifik barang." /></label>
      <label className="form-field"><span>Jumlah <b>*</b></span><input required type="number" min="0.01" max={Number.MAX_SAFE_INTEGER} step="any" value={quantity} onChange={(event) => setQuantity(Number(event.target.value))} /></label>
      <label className="form-field"><span>Harga beli satuan (Rp) <b>*</b></span><input required type="number" min="0" max={Number.MAX_SAFE_INTEGER} step="1" value={unitPrice} onChange={(event) => setUnitPrice(Number(event.target.value))} /></label>
      <label className="form-field"><span>Penyedia / toko</span><input maxLength={200} value={supplier} onChange={(event) => setSupplier(event.target.value)} placeholder="Nama penyedia" /></label>
      <label className="form-field"><span>Nomor bukti / referensi</span><input maxLength={120} value={reference} onChange={(event) => setReference(event.target.value)} placeholder="Nomor kuitansi atau dokumen" /></label>
      <label className="form-field span-two"><span>Catatan</span><textarea rows={2} maxLength={1000} value={notes} onChange={(event) => setNotes(event.target.value)} placeholder="Catatan tambahan transaksi." /></label>
      <div className="calculation-preview span-two"><span>Total realisasi pembelian</span><strong>{formatCurrency(total)}</strong></div>
      {error && <p className="form-error span-two" role="alert">{error}</p>}
      <div className="modal-actions span-two"><button type="button" className="button-secondary" onClick={onClose}>Batal</button><button type="submit" className="button-primary"><Check size={15} /> Simpan transaksi</button></div>
    </form>
  </Modal>;
}

function PhysicalModal({ item, restoreFocus, onClose, onSave }: { item: BudgetItem; restoreFocus: HTMLElement | null; onClose: () => void; onSave: (value: number) => void }) {
  const [actualVolume, setActualVolume] = useState(item.actualVolume);
  const progress = item.plannedVolume > 0 ? (actualVolume / item.plannedVolume) * 100 : 0;
  const submit = (event: FormEvent<HTMLFormElement>) => {
    event.preventDefault();
    if (!Number.isFinite(actualVolume) || actualVolume < 0 || actualVolume > Number.MAX_SAFE_INTEGER) return;
    onSave(actualVolume);
  };
  return <Modal title="Perbarui realisasi fisik" description="Masukkan akumulasi volume yang telah direalisasikan." restoreFocus={restoreFocus} onClose={onClose}>
    <form className="form-grid" onSubmit={submit}>
      <div className="item-preview span-two"><span>Komponen</span><strong>{item.name}</strong><small>Target {formatNumber(item.plannedVolume)} {item.unit}</small></div>
      <label className="form-field span-two"><span>Volume aktual</span><input autoFocus type="number" min="0" step="any" value={actualVolume} onChange={(event) => setActualVolume(Number(event.target.value))} /></label>
      <div className="calculation-preview span-two"><span>Progres fisik saat ini</span><strong>{formatPercent(progress)}</strong></div>
      <div className="modal-actions span-two"><button type="button" className="button-secondary" onClick={onClose}>Batal</button><button type="submit" className="button-primary"><Check size={15} /> Simpan progres</button></div>
    </form>
  </Modal>;
}

export default App;

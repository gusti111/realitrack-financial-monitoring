import { expect, test } from '@playwright/test';

test.beforeEach(async ({ page }) => {
  await page.goto('/');
  await page.evaluate(() => {
    localStorage.clear();
    localStorage.removeItem('realitrack.theme');
  });
  await page.reload();
});

test('lets a user load sample data from an empty workspace without replacing existing records', async ({ page }) => {
  await page.evaluate(() => {
    localStorage.setItem('realitrack.workspace.v1', JSON.stringify({ activities: [] }));
  });
  await page.reload();

  await expect(page.getByRole('heading', { name: 'Workspace masih kosong' })).toBeVisible();
  await expect(page.getByRole('button', { name: 'Muat data simulasi' })).toBeVisible();
  await expect(page.getByText(/bukan data keuangan riil/i)).toBeVisible();

  await page.getByRole('button', { name: 'Muat data simulasi' }).click();
  await expect(page.getByRole('heading', { name: 'Ringkasan anggaran' })).toBeVisible();
  await expect(page.getByText('Penyusunan Laporan Kinerja Perangkat Daerah')).toBeVisible();

  await page.getByRole('button', { name: 'Daftar Kegiatan' }).click();
  const activityTable = page.getByRole('region', { name: 'Tabel kegiatan, dapat digulir' });
  await expect(activityTable.getByText('PRG-001/2026')).toBeVisible();
  await expect(activityTable.getByText('PRG-002/2026')).toBeVisible();
  await expect(activityTable.getByText('PRG-003/2026')).toBeVisible();
});

test('does not offer sample data when the empty workspace still has saved custom categories', async ({ page }) => {
  await page.evaluate(() => {
    localStorage.setItem('realitrack.workspace.v1', JSON.stringify({
      activities: [],
      categories: [{ id: 'custom-category', name: 'Kategori Khusus', short: 'Khusus' }],
    }));
  });
  await page.reload();

  await expect(page.getByRole('heading', { name: 'Workspace masih kosong' })).toBeVisible();
  await expect(page.getByRole('button', { name: 'Muat data simulasi' })).toBeDisabled();
  await expect(page.getByText(/sudah menyimpan kategori khusus atau riwayat/i)).toBeVisible();
});

test('loads the dashboard and exposes year-based summary controls', async ({ page }) => {
  await expect(page.getByRole('heading', { name: 'Ringkasan anggaran' })).toBeVisible();
  await expect(page.getByLabel('Filter tahun anggaran dashboard')).toHaveValue('2026');
  await expect(page.getByText('MONITORING ANGGARAN 2026')).toBeVisible();
  await expect(page.getByText('Penyusunan Laporan Kinerja Perangkat Daerah')).toBeVisible();
});

test('creates an activity, adds a budget item, and saves monthly realization', async ({ page }) => {
  await page.getByRole('button', { name: 'Daftar Kegiatan' }).click();
  await page.getByRole('button', { name: 'Tambah kegiatan' }).click();

  await page.getByPlaceholder('Contoh: Penyusunan laporan kinerja').fill('Pengembangan Sistem Informasi');
  await page.getByLabel(/Kode kegiatan/).fill('ACT-2026-900');
  await page.getByLabel('Tahun anggaran').fill('2026');
  await page.getByLabel('Unit kerja').fill('Tim Teknologi Informasi');
  await page.getByRole('button', { name: 'Simpan kegiatan' }).click();

  await expect(page.getByRole('heading', { name: 'Rincian belanja' })).toBeVisible();
  await expect(page.getByRole('heading', { name: 'Pengembangan Sistem Informasi' })).toBeVisible();

  await page.getByRole('button', { name: 'Tambah komponen' }).first().click();
  await page.getByLabel(/Nama barang \/ kebutuhan/).fill('Kertas A4');
  await page.getByLabel('Kategori belanja').selectOption('paper');
  await page.getByLabel('Volume rencana').fill('10');
  await page.getByLabel(/^Satuan/).selectOption('rim');
  await page.getByLabel('Harga satuan (Rp)').fill('75000');
  await page.getByLabel('Volume aktual').fill('2');
  await page.getByRole('button', { name: 'Simpan komponen' }).click();

  await expect(page.getByRole('cell', { name: 'Kertas A4', exact: true })).toBeVisible();

  await page.getByRole('button', { name: 'Database Bulanan' }).click();
  const januaryRealization = page.getByLabel('Kertas dan Cover, Januari');
  await januaryRealization.fill('125000');
  await expect(januaryRealization).toHaveValue('125000');
});

test('can edit a legacy component while preserving its fractional unit price', async ({ page }) => {
  await page.evaluate(() => {
    const raw = localStorage.getItem('realitrack.workspace.v1');
    if (!raw) throw new Error('Demo workspace was not initialized.');
    const data = JSON.parse(raw);
    data.activities[0].items[0].unitPrice = 850000.5;
    localStorage.setItem('realitrack.workspace.v1', JSON.stringify(data));
  });
  await page.reload();

  await page.getByRole('button', { name: 'Rincian Belanja', exact: true }).click();
  await page.getByRole('button', { name: 'Edit Alat tulis dan perlengkapan administrasi' }).click();
  const unitPrice = page.getByLabel('Harga satuan (Rp)');
  await expect(unitPrice).toHaveValue('850000.5');
  await page.getByRole('button', { name: 'Simpan komponen' }).click();

  await expect(page.locator('.toast-message')).toContainText('Komponen belanja diperbarui.');
  await expect(page.getByRole('dialog')).toHaveCount(0);
});

test('rejects duplicate activity codes and supports editing an activity', async ({ page }) => {
  await page.getByRole('button', { name: 'Daftar Kegiatan' }).click();
  await page.getByRole('button', { name: 'Tambah kegiatan' }).click();

  await page.getByPlaceholder('Contoh: Penyusunan laporan kinerja').fill('Aktivitas Duplikat');
  await page.getByLabel(/Kode kegiatan/).fill('prg-001/2026');
  await page.getByLabel('Unit kerja').fill('Unit Uji');
  await page.getByRole('button', { name: 'Simpan kegiatan' }).click();
  await expect(page.getByRole('alert')).toContainText('Kode kegiatan sudah digunakan');

  await page.getByRole('button', { name: 'Tutup dialog' }).click();
  const firstActivityRow = page.getByRole('row').filter({ hasText: 'PRG-001/2026' });
  await firstActivityRow.getByRole('button', { name: /Edit kegiatan/ }).click();
  await page.getByLabel('Status').selectOption('Selesai');
  await page.getByRole('button', { name: 'Simpan perubahan' }).click();
  await expect(firstActivityRow.getByText('Selesai')).toBeVisible();
});

test('exports the selected month as a dedicated XLSX report from Database Bulanan', async ({ page }) => {
  await page.getByRole('button', { name: 'Database Bulanan' }).click();
  await page.getByLabel('Pilih kegiatan aktif').selectOption('act-003');
  await expect(page.getByRole('heading', { name: 'Peningkatan Sarana dan Prasarana Kerja' })).toBeVisible();
  await page.getByLabel('Pilih bulan laporan').selectOption('10');

  const downloadPromise = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Ekspor XLSX bulanan' }).click();
  const download = await downloadPromise;
  expect(download.suggestedFilename()).toBe('realitrack-realisasi-prg-003-2026-11.xlsx');
});

test('persists the selected theme across reloads and restores focus after closing a dialog', async ({ page }) => {
  await page.getByRole('button', { name: 'Pengaturan tampilan' }).click();
  await expect(page.locator('html')).toHaveAttribute('data-theme', 'dark');
  await page.reload();
  await expect(page.locator('html')).toHaveAttribute('data-theme', 'dark');

  await page.getByRole('button', { name: 'Daftar Kegiatan' }).click();
  const addActivityButton = page.getByRole('button', { name: 'Tambah kegiatan' });
  await addActivityButton.focus();
  await addActivityButton.click();
  await expect(page.getByRole('dialog')).toBeVisible();
  await page.keyboard.press('Escape');
  await expect(page.getByRole('dialog')).toHaveCount(0);
  await expect(addActivityButton).toBeFocused();
});


test('provides a stable Windows installer download from settings', async ({ page }) => {
  await page.getByRole('button', { name: 'Pengaturan', exact: true }).click();
  const installerLink = page.getByRole('link', { name: 'Unduh installer Windows' });
  await expect(installerLink).toHaveAttribute('href', 'https://github.com/gusti111/realitrack-financial-monitoring/releases/download/desktop-latest/RealiTrack-Setup.exe');
  await expect(installerLink).toHaveAttribute('target', '_blank');
  await expect(page.getByText('Pembaruan otomatis')).toHaveCount(0);
});

test('restores a validated JSON backup and reports the imported workspace', async ({ page }) => {
  await page.getByRole('button', { name: 'Pengaturan', exact: true }).click();
  const payload = await page.evaluate(() => {
    const raw = localStorage.getItem('realitrack.workspace.v1');
    if (!raw) throw new Error('Demo workspace was not initialized.');
    const data = JSON.parse(raw);
    data.activities[0].name = 'Kegiatan hasil pemulihan cadangan';
    return JSON.stringify(data);
  });

  await page.locator('input[type="file"]').setInputFiles({
    name: 'realitrack-backup.json',
    mimeType: 'application/json',
    buffer: Buffer.from(`\uFEFF${payload}`, 'utf-8'),
  });

  await expect(page.locator('.toast-message')).toContainText('Data workspace berhasil dipulihkan');
  await page.getByRole('button', { name: /Daftar Kegiatan/ }).click();
  const activityTable = page.getByRole('region', { name: 'Tabel kegiatan, dapat digulir' });
  await expect(activityTable.getByText('Kegiatan hasil pemulihan cadangan', { exact: true })).toBeVisible();
});


test('keeps demo reset available only in the local demo settings', async ({ page }) => {
  await page.getByRole('button', { name: 'Pengaturan', exact: true }).click();
  await expect(page.getByRole('heading', { name: 'Data simulasi' })).toBeVisible();

  page.on('dialog', (dialog) => dialog.accept());
  await page.getByRole('button', { name: 'Reset data demo' }).click();
  await expect(page.locator('.toast-message')).toContainText('Workspace simulasi dipulihkan.');
});

test('offers a printable annual report that can be saved as PDF', async ({ page }) => {
  await page.getByRole('button', { name: 'Rekapitulasi' }).click();
  const printButton = page.getByRole('button', { name: 'Cetak / simpan PDF' });
  await expect(printButton).toBeVisible();

  await page.evaluate(() => {
    window.print = () => {
      document.documentElement.dataset.printRequested = 'true';
    };
  });
  await printButton.click();
  await expect(page.locator('html')).toHaveAttribute('data-print-requested', 'true');
});


test('keeps core screens within mobile, tablet, and desktop viewports', async ({ page }) => {
  const viewportWidths = [320, 375, 768, 1024, 1440];
  const navigationLabels = [
    'Ringkasan',
    'Daftar Kegiatan',
    'Realisasi Fisik',
    'Rincian Belanja',
    'Database Bulanan',
    'Rekapitulasi',
    'Pengaturan',
  ];

  const expectNoHorizontalOverflow = async () => {
    const widths = await page.evaluate(() => {
      const viewport = document.documentElement.clientWidth;
      const offenders = Array.from(document.body.querySelectorAll('*'))
        .map((element) => {
          const rect = element.getBoundingClientRect();
          const style = getComputedStyle(element);
          const className = typeof element.className === 'string' ? element.className : '';
          return {
            tag: element.tagName.toLowerCase(),
            className: className.toString().slice(0, 90),
            text: (element.textContent ?? '').trim().slice(0, 45),
            left: Math.round(rect.left),
            right: Math.round(rect.right),
            width: Math.round(rect.width),
            scrollWidth: element.scrollWidth,
            overflowX: style.overflowX,
          };
        })
        .filter((element) => element.right > viewport + 1 || element.left < -1)
        .sort((a, b) => b.right - a.right)
        .slice(0, 8);
      return {
        viewport,
        document: document.documentElement.scrollWidth,
        body: document.body.scrollWidth,
        offenders,
      };
    });
    const details = JSON.stringify(widths.offenders);
    expect(widths.document, `document overflow at ${widths.viewport}px: ${details}`).toBeLessThanOrEqual(widths.viewport);
    expect(widths.body, `body overflow at ${widths.viewport}px: ${details}`).toBeLessThanOrEqual(widths.viewport);
  };

  for (const width of viewportWidths) {
    await page.setViewportSize({ width, height: 900 });
    await expectNoHorizontalOverflow();

    for (const label of navigationLabels) {
      if (width <= 980) {
        await page.getByRole('button', { name: 'Buka menu' }).click();
      }
      await page.locator('.side-navigation').getByRole('button').filter({ hasText: label }).click();
      await expectNoHorizontalOverflow();

      if (label === 'Daftar Kegiatan') {
        await expect(page.getByRole('heading', { name: 'Daftar kegiatan' })).toBeVisible();
      } else if (label === 'Database Bulanan') {
        await expect(page.getByRole('heading', { name: 'Database bulanan' })).toBeVisible();
      } else if (label === 'Rekapitulasi') {
        await expect(page.getByRole('heading', { name: 'Rekapitulasi anggaran' })).toBeVisible();
      }
    }
  }
});


test('preserves unreadable local data and pauses writes until the user makes a recovery decision', async ({ page }) => {
  const damagedPayload = '{"activities":';
  await page.evaluate((payload) => {
    localStorage.setItem('realitrack.workspace.v1', payload);
  }, damagedPayload);

  await page.reload();
  const recoveryNotice = page.getByRole('alert');
  await expect(recoveryNotice).toContainText('Data lokal perlu dipulihkan');
  const startFreshButton = page.getByRole('button', { name: 'Mulai workspace baru' });
  await expect(startFreshButton).toBeDisabled();

  const preservedPayload = await page.evaluate(() => localStorage.getItem('realitrack.workspace.v1'));
  expect(preservedPayload).toBe(damagedPayload);

  const downloadPromise = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Unduh salinan pemulihan' }).click();
  const download = await downloadPromise;
  expect(download.suggestedFilename()).toMatch(/realitrack-recovery-.*\.txt$/);
  await expect(startFreshButton).toBeEnabled();

  page.once('dialog', (dialog) => dialog.accept());
  await page.getByRole('button', { name: 'Mulai workspace baru' }).click();
  await expect(recoveryNotice).toHaveCount(0);

  const newWorkspace = await page.evaluate(() => {
    const raw = localStorage.getItem('realitrack.workspace.v1');
    return raw ? JSON.parse(raw) : null;
  });
  expect(newWorkspace).not.toBeNull();
  expect(newWorkspace.activities).toBeInstanceOf(Array);
  const recoveryState = await page.evaluate(() => ({
    primary: localStorage.getItem('realitrack.workspace.v1'),
    recovery: localStorage.getItem('realitrack.workspace.recovery.v1'),
  }));
  expect(recoveryState.primary).not.toBe(damagedPayload);
  expect(recoveryState.recovery).toBeNull();
});

test('reopens the PWA offline, saves new activity data, and keeps workspaces isolated per browser profile', async ({ page, context, browser }) => {
  await page.goto('/realitrack-financial-monitoring/');
  await expect(page.getByRole('heading', { name: 'Ringkasan anggaran' })).toBeVisible();
  await expect(page.locator('.environment-chip')).toContainText('LOKAL · TERSIMPAN');

  await page.evaluate(async () => {
    if (!('serviceWorker' in navigator)) throw new Error('Service workers are not supported.');
    await navigator.serviceWorker.ready;
  });
  await page.reload();
  await expect.poll(() => page.evaluate(() => Boolean(navigator.serviceWorker.controller))).toBe(true);

  await context.setOffline(true);
  await page.reload();
  await expect(page.getByRole('heading', { name: 'Ringkasan anggaran' })).toBeVisible();

  const offlineActivityName = 'Kegiatan disimpan tanpa internet';
  await page.getByRole('button', { name: 'Daftar Kegiatan' }).click();
  await page.getByRole('button', { name: 'Tambah kegiatan' }).click();
  await page.getByPlaceholder('Contoh: Penyusunan laporan kinerja').fill(offlineActivityName);
  await page.getByLabel(/Kode kegiatan/).fill('OFFLINE-2026-001');
  await page.getByLabel('Tahun anggaran').fill('2026');
  await page.getByLabel('Unit kerja').fill('Unit Pengujian Offline');
  await page.getByRole('button', { name: 'Simpan kegiatan' }).click();

  await expect(page.getByRole('heading', { name: 'Rincian belanja' })).toBeVisible();
  await expect(page.locator('.environment-chip')).toContainText('LOKAL · TERSIMPAN');

  await page.reload();
  await expect(page.getByRole('heading', { name: 'Ringkasan anggaran' })).toBeVisible();
  await page.getByRole('button', { name: 'Daftar Kegiatan' }).click();
  const firstDeviceHasActivity = await page.evaluate((name) => {
    const raw = localStorage.getItem('realitrack.workspace.v1');
    return raw ? JSON.parse(raw).activities.some((activity: { name: string }) => activity.name === name) : false;
  }, offlineActivityName);
  expect(firstDeviceHasActivity).toBe(true);
  await expect(page.getByRole('region', { name: 'Tabel kegiatan, dapat digulir' }).getByText(offlineActivityName, { exact: true })).toBeVisible();

  const secondContext = await browser.newContext();
  try {
    const secondPage = await secondContext.newPage();
    await secondPage.goto('http://127.0.0.1:4173/realitrack-financial-monitoring/');
    await expect(secondPage.getByRole('heading', { name: 'Ringkasan anggaran' })).toBeVisible();
    const secondDeviceHasActivity = await secondPage.evaluate((name) => {
      const raw = localStorage.getItem('realitrack.workspace.v1');
      return raw ? JSON.parse(raw).activities.some((activity: { name: string }) => activity.name === name) : false;
    }, offlineActivityName);
    expect(secondDeviceHasActivity).toBe(false);
  } finally {
    await secondContext.close();
    await context.setOffline(false);
  }
});

test('shows a separate sample workspace and exports an Excel workbook without changing user data', async ({ page }) => {
  const originalWorkspace = await page.evaluate(() => localStorage.getItem('realitrack.workspace.v1'));
  await page.getByRole('button', { name: 'Panduan Penggunaan' }).click();

  await expect(page.getByRole('heading', { name: 'Panduan penggunaan' })).toBeVisible();
  await expect(page.getByRole('heading', { name: 'Alur penggunaan aplikasi' })).toBeVisible();
  await expect(page.getByText('Monitor LED 24 inci')).toBeVisible();
  await expect(page.getByText('INV-DEMO-003')).toBeVisible();

  const downloadPromise = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Unduh contoh Excel' }).click();
  const download = await downloadPromise;
  expect(download.suggestedFilename()).toMatch(/^realitrack-laporan-simulasi-.*\.xlsx$/);

  const workspaceAfterExport = await page.evaluate(() => localStorage.getItem('realitrack.workspace.v1'));
  expect(workspaceAfterExport).toBe(originalWorkspace);
});

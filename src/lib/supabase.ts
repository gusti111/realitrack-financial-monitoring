import { createClient } from '@supabase/supabase-js';
import type { WorkspaceData } from '../types';
import { isWorkspaceData } from './storage';

// The URL and publishable key are public frontend configuration.
// They are safe to bundle because exposed data is protected by RLS.
const DEFAULT_SUPABASE_URL = 'https://zosbazkcccdashxickib.supabase.co';
const DEFAULT_SUPABASE_PUBLISHABLE_KEY = 'sb_publishable_2r7ElF2gsNqgwQEVHsIfbQ_qyW81fJ0';

const projectUrl = import.meta.env.VITE_SUPABASE_URL?.trim() || DEFAULT_SUPABASE_URL;
const publishableKey = (
  import.meta.env.VITE_SUPABASE_PUBLISHABLE_KEY?.trim()
  || import.meta.env.VITE_SUPABASE_ANON_KEY?.trim()
  || DEFAULT_SUPABASE_PUBLISHABLE_KEY
);
const demoMode = import.meta.env.VITE_REALITRACK_DEMO_MODE === 'true';

export const cloudEnabled = !demoMode && Boolean(projectUrl && publishableKey);

export const supabase = cloudEnabled
  ? createClient(projectUrl, publishableKey, {
      auth: {
        autoRefreshToken: true,
        persistSession: true,
        detectSessionInUrl: true,
      },
    })
  : null;

export interface CloudWorkspaceSnapshot {
  data: WorkspaceData;
  revision: number | null;
}

export async function loadCloudWorkspace(userId: string): Promise<CloudWorkspaceSnapshot> {
  if (!supabase) throw new Error('Konfigurasi Supabase belum lengkap.');

  const { data, error } = await supabase
    .from('workspaces')
    .select('data, revision')
    .eq('user_id', userId)
    .maybeSingle();

  if (error) {
    throw new Error(
      (error.code === '42P01' || error.code === 'PGRST205')
        ? 'Tabel workspaces belum tersedia. Jalankan supabase/schema.sql pada SQL Editor Supabase.'
        : `Data cloud tidak dapat dibaca: ${error.message}`,
    );
  }

  if (!data) return { data: { activities: [] }, revision: null };

  const workspaceData: unknown = data.data;
  if (!isWorkspaceData(workspaceData)) {
    throw new Error('Struktur data di database tidak valid. Pulihkan dari cadangan JSON setelah diperiksa.');
  }

  const revision = Number(data.revision);
  if (!Number.isSafeInteger(revision) || revision < 1) {
    throw new Error('Versi workspace cloud tidak valid. Hubungi pengelola aplikasi sebelum mengubah data.');
  }

  return { data: workspaceData, revision };
}

export async function saveCloudWorkspace(
  userId: string,
  workspace: WorkspaceData,
  expectedRevision: number | null,
): Promise<number> {
  if (!supabase) throw new Error('Konfigurasi Supabase belum lengkap.');
  if (!isWorkspaceData(workspace)) throw new Error('Data workspace tidak lolos validasi sebelum disimpan.');

  if (expectedRevision === null) {
    const { data, error } = await supabase
      .from('workspaces')
      .insert({
        user_id: userId,
        data: workspace,
        updated_at: new Date().toISOString(),
        revision: 1,
      })
      .select('revision')
      .single();

    if (error) {
      if (error.code === '23505') {
        throw new Error(
          'Konflik sinkronisasi: workspace telah dibuat dari tab atau perangkat lain. Data lokal belum disimpan. Cadangkan data lokal sebagai JSON, lalu muat data cloud terbaru.',
        );
      }
      if (error.code === '42501') {
        throw new Error('Sesi akun berubah atau tidak memiliki izin menyimpan workspace. Masuk kembali sebelum mencoba lagi.');
      }
      throw new Error(`Data belum tersinkronisasi: ${error.message}`);
    }
    const revision = Number(data?.revision);
    if (!Number.isSafeInteger(revision) || revision !== 1) {
      throw new Error('Database tidak mengembalikan versi awal workspace yang valid.');
    }
    return revision;
  }

  if (!Number.isSafeInteger(expectedRevision) || expectedRevision < 1 || expectedRevision >= 2_147_483_647) {
    throw new Error('Versi workspace tidak valid. Muat data cloud terbaru sebelum menyimpan.');
  }

  const nextRevision = expectedRevision + 1;
  const { data, error } = await supabase
    .from('workspaces')
    .update({
      data: workspace,
      updated_at: new Date().toISOString(),
      revision: nextRevision,
    })
    .eq('user_id', userId)
    .eq('revision', expectedRevision)
    .select('revision')
    .maybeSingle();

  if (error) {
    if (error.code === '42501') {
      throw new Error('Sesi akun berubah atau tidak memiliki izin menyimpan workspace. Masuk kembali sebelum mencoba lagi.');
    }
    throw new Error(`Data belum tersinkronisasi: ${error.message}`);
  }

  if (!data) {
    throw new Error(
      'Konflik sinkronisasi: workspace telah diubah dari tab atau perangkat lain. Perubahan ini belum disimpan. Cadangkan data lokal sebagai JSON, lalu muat data cloud terbaru sebelum menggabungkan perubahan.',
    );
  }

  const revision = Number(data.revision);
  if (!Number.isSafeInteger(revision) || revision !== nextRevision) {
    throw new Error('Database tidak mengembalikan versi workspace yang sesuai.');
  }
  return revision;
}

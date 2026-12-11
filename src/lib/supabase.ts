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

export async function loadCloudWorkspace(userId: string): Promise<WorkspaceData> {
  if (!supabase) throw new Error('Konfigurasi Supabase belum lengkap.');

  const { data, error } = await supabase
    .from('workspaces')
    .select('data')
    .eq('user_id', userId)
    .maybeSingle();

  if (error) {
    throw new Error(
      (error.code === '42P01' || error.code === 'PGRST205')
        ? 'Tabel workspaces belum tersedia. Jalankan supabase/schema.sql pada SQL Editor Supabase.'
        : `Data cloud tidak dapat dibaca: ${error.message}`,
    );
  }

  if (!data) return { activities: [] };

  const workspaceData: unknown = data.data;
  if (!isWorkspaceData(workspaceData)) {
    throw new Error('Struktur data di database tidak valid. Pulihkan dari cadangan JSON setelah diperiksa.');
  }

  return workspaceData;
}

export async function saveCloudWorkspace(userId: string, workspace: WorkspaceData): Promise<void> {
  if (!supabase) throw new Error('Konfigurasi Supabase belum lengkap.');
  if (!isWorkspaceData(workspace)) throw new Error('Data workspace tidak lolos validasi sebelum disimpan.');

  const { error } = await supabase
    .from('workspaces')
    .upsert(
      {
        user_id: userId,
        data: workspace,
        updated_at: new Date().toISOString(),
      },
      { onConflict: 'user_id' },
    );

  if (error) throw new Error(`Data belum tersinkronisasi: ${error.message}`);
}

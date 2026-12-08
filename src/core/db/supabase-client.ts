import { createClient, type SupabaseClient } from '@supabase/supabase-js';
import type { DonViKyInput } from '@modules/hssv-tach-so-thu/types';
import type { PersistedAppState } from '@modules/hssv-tach-so-thu/store/seed-data';

const SUPABASE_URL = (import.meta.env.VITE_SUPABASE_URL as string | undefined)?.trim() ?? '';
const SUPABASE_KEY =
  (
    (import.meta.env.VITE_SUPABASE_PUBLISHABLE_KEY as string | undefined) ||
    (import.meta.env.VITE_SUPABASE_ANON_KEY as string | undefined) ||
    ''
  ).trim();

export const isSupabaseConfigured = Boolean(SUPABASE_URL && SUPABASE_KEY);

export const supabase: SupabaseClient | null = isSupabaseConfigured
  ? createClient(SUPABASE_URL, SUPABASE_KEY, {
      auth: {
        persistSession: true,
        autoRefreshToken: true,
      },
    })
  : null;

export type CloudConfigPayload = Omit<PersistedAppState, 'donViKys'>;

export interface CloudUnitDocRow {
  kyId: string;
  maDonVi: string;
  payload: DonViKyInput;
}

export interface CloudSnapshot {
  config: CloudConfigPayload | null;
  unitDocs: CloudUnitDocRow[];
}

export function extractCloudConfig(state: PersistedAppState): CloudConfigPayload {
  const { donViKys: _omit, ...config } = state;
  return config;
}

export async function loadCloudState(): Promise<CloudSnapshot> {
  if (!supabase) {
    return { config: null, unitDocs: [] };
  }

  const { data: cfgRow, error: cfgErr } = await supabase
    .from('app_cloud_config')
    .select('payload')
    .eq('id', 'main')
    .maybeSingle();

  if (cfgErr) {
    throw new Error(`Không tải được cấu hình Cloud: ${cfgErr.message}`);
  }

  const unitDocs: CloudUnitDocRow[] = [];
  const PAGE_SIZE = 1000;
  let from = 0;

  while (true) {
    const { data: rows, error: docErr } = await supabase
      .from('app_cloud_unit_docs')
      .select('ky_id, ma_don_vi, payload')
      .order('ky_id', { ascending: true })
      .order('ma_don_vi', { ascending: true })
      .range(from, from + PAGE_SIZE - 1);

    if (docErr) {
      throw new Error(`Không tải được dữ liệu đơn vị từ Cloud: ${docErr.message}`);
    }

    if (!rows || rows.length === 0) break;

    for (const r of rows as Array<{
      ky_id: string;
      ma_don_vi: string;
      payload: DonViKyInput;
    }>) {
      unitDocs.push({
        kyId: r.ky_id,
        maDonVi: r.ma_don_vi,
        payload: r.payload,
      });
    }

    if (rows.length < PAGE_SIZE) break;
    from += PAGE_SIZE;
  }

  return {
    config: (cfgRow?.payload as CloudConfigPayload | undefined) ?? null,
    unitDocs,
  };
}

export async function saveCloudConfig(
  config: CloudConfigPayload,
  updatedBy?: string | null
): Promise<void> {
  if (!supabase) return;

  const { error } = await supabase.from('app_cloud_config').upsert(
    {
      id: 'main',
      payload: config,
      updated_at: new Date().toISOString(),
      updated_by: updatedBy ?? null,
    },
    { onConflict: 'id' }
  );

  if (error) {
    throw new Error(`Không lưu được cấu hình lên Cloud: ${error.message}`);
  }
}

export async function upsertCloudUnitDocs(
  docs: ReadonlyArray<CloudUnitDocRow>,
  updatedBy?: string | null
): Promise<void> {
  if (!supabase || docs.length === 0) return;

  const CHUNK_SIZE = 50;
  const now = new Date().toISOString();

  for (let i = 0; i < docs.length; i += CHUNK_SIZE) {
    const chunk = docs.slice(i, i + CHUNK_SIZE).map((d) => ({
      ky_id: d.kyId,
      ma_don_vi: d.maDonVi,
      payload: d.payload,
      updated_at: now,
      updated_by: updatedBy ?? null,
    }));

    const { error } = await supabase
      .from('app_cloud_unit_docs')
      .upsert(chunk, { onConflict: 'ky_id,ma_don_vi' });

    if (error) {
      throw new Error(`Không lưu được số liệu đơn vị lên Cloud: ${error.message}`);
    }
  }
}

export async function deleteCloudUnitDocs(
  keys: ReadonlyArray<{ kyId: string; maDonVi: string }>
): Promise<void> {
  if (!supabase || keys.length === 0) return;

  const byKy = new Map<string, string[]>();
  for (const k of keys) {
    const arr = byKy.get(k.kyId) ?? [];
    arr.push(k.maDonVi);
    byKy.set(k.kyId, arr);
  }

  for (const [kyId, maList] of byKy.entries()) {
    const CHUNK_SIZE = 100;
    for (let i = 0; i < maList.length; i += CHUNK_SIZE) {
      const slice = maList.slice(i, i + CHUNK_SIZE);
      const { error } = await supabase
        .from('app_cloud_unit_docs')
        .delete()
        .eq('ky_id', kyId)
        .in('ma_don_vi', slice);

      if (error) {
        throw new Error(`Không xóa được dữ liệu đơn vị trên Cloud: ${error.message}`);
      }
    }
  }
}

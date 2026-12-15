import { createClient, type SupabaseClient } from '@supabase/supabase-js';
import type { KyBaoCao, UserProfile, UserRole } from '@core/types';
import type { CloudUnitMeta } from '@core/db/sync-helpers';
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

export function usernameToAuthEmail(username: string): string {
  return `${username.trim().toLowerCase()}@qltdaklak.internal`;
}

export type CloudConfigPayload = Omit<PersistedAppState, 'donViKys'>;

export interface CloudUnitDocRow {
  kyId: string;
  maDonVi: string;
  payload: DonViKyInput;
  updatedAt?: string | null;
  updatedBy?: string | null;
}

export interface CloudSnapshot {
  config: CloudConfigPayload | null;
  profiles: UserProfile[];
  unitDocs: CloudUnitDocRow[];
  loadedKyIds: string[];
}

/**
 * Chuẩn hóa cấu hình gửi lên Cloud — tuyệt đối không bao giờ lưu trường mật khẩu trong JSONB.
 */
export function extractCloudConfig(state: PersistedAppState): CloudConfigPayload {
  const { donViKys: _omit, accounts, ...rest } = state;
  return {
    ...rest,
    accounts: accounts.map(({ profile }) => ({
      profile,
      password: '',
    })),
  };
}

/**
 * Thu thập tập kỳ cần tải cho `startKyId` (bao gồm cả chuỗi `sourceKyId` nếu kỳ đang ở chế độ `carry_forward`).
 */
export function collectRequiredKyIds(
  kyBaoCaos: ReadonlyArray<KyBaoCao>,
  startKyId?: string | null
): string[] {
  if (!startKyId) return [];
  const result: string[] = [];
  const visited = new Set<string>();
  let curId: string | null | undefined = startKyId;

  while (curId && !visited.has(curId)) {
    const ky = kyBaoCaos.find((k) => k.id === curId);
    if (!ky) break;
    visited.add(curId);
    result.push(curId);
    if (ky.slNamTruocMode === 'carry_forward' && ky.sourceKyId) {
      curId = ky.sourceKyId;
    } else {
      break;
    }
  }

  return result;
}

export async function getCurrentAuthSession(): Promise<{ userId: string } | null> {
  if (!supabase) return null;
  const { data: sessionData } = await supabase.auth.getSession();
  if (!sessionData.session) return null;
  const { data: userData, error } = await supabase.auth.getUser();
  if (error || !userData.user) {
    await supabase.auth.signOut();
    return null;
  }
  return { userId: userData.user.id };
}

export async function hasActiveSupabaseSession(): Promise<boolean> {
  if (!supabase) return false;
  const { data } = await supabase.auth.getSession();
  return Boolean(data.session);
}

export function isAuthSessionError(err: unknown): boolean {
  const msg = (err instanceof Error ? err.message : String(err ?? '')).toLowerCase();
  return (
    msg.includes('permission denied') ||
    msg.includes('row-level security') ||
    msg.includes('jwt') ||
    msg.includes('refresh token') ||
    msg.includes('not authenticated') ||
    msg.includes('session') ||
    msg.includes('401')
  );
}

export async function signInWithUsername(
  username: string,
  password: string
): Promise<{ ok: true; userId: string } | { ok: false; error: string }> {
  if (!supabase) return { ok: false, error: 'Chưa cấu hình kết nối Supabase.' };
  const clean = username.trim().toLowerCase();
  if (!clean) return { ok: false, error: 'Vui lòng nhập tên đăng nhập.' };

  const { data, error } = await supabase.auth.signInWithPassword({
    email: usernameToAuthEmail(clean),
    password,
  });

  if (error || !data.user) {
    return {
      ok: false,
      error:
        error?.message?.toLowerCase().includes('banned')
          ? 'Tài khoản đã bị khóa.'
          : 'Tên đăng nhập hoặc mật khẩu không chính xác.',
    };
  }

  const { data: prof } = await supabase
    .from('core_profiles')
    .select('id, is_active')
    .eq('id', data.user.id)
    .maybeSingle();

  if (prof && !prof.is_active) {
    await supabase.auth.signOut();
    return { ok: false, error: 'Tài khoản đã bị khóa.' };
  }

  return { ok: true, userId: data.user.id };
}

export async function signOutSupabase(): Promise<void> {
  if (!supabase) return;
  await supabase.auth.signOut();
}

export async function changeOwnPasswordSupabase(
  username: string,
  oldPassword: string,
  newPassword: string
): Promise<{ ok: boolean; error?: string }> {
  if (!supabase) return { ok: false, error: 'Chưa cấu hình Supabase.' };
  if (newPassword.length < 6) {
    return { ok: false, error: 'Mật khẩu mới tối thiểu 6 ký tự.' };
  }

  const verify = await supabase.auth.signInWithPassword({
    email: usernameToAuthEmail(username),
    password: oldPassword,
  });
  if (verify.error) {
    return { ok: false, error: 'Mật khẩu hiện tại không đúng.' };
  }

  const { error: updErr } = await supabase.auth.updateUser({ password: newPassword });
  if (updErr) {
    return { ok: false, error: `Không thể đổi mật khẩu: ${updErr.message}` };
  }

  await supabase.rpc('mark_own_password_changed');
  return { ok: true };
}

export async function listCloudProfiles(): Promise<UserProfile[]> {
  if (!supabase) return [];
  const { data, error } = await supabase
    .from('core_profiles')
    .select('id, username, full_name, role, must_change_password, is_active')
    .order('username', { ascending: true });

  if (error) {
    throw new Error(`Không tải được danh sách tài khoản: ${error.message}`);
  }

  return (data ?? []).map((r) => ({
    id: r.id as string,
    username: r.username as string,
    fullName: r.full_name as string,
    role: r.role as UserRole,
    mustChangePassword: Boolean(r.must_change_password),
    isActive: Boolean(r.is_active),
  }));
}

export async function callAdminUsersEdge(
  body: Record<string, unknown>
): Promise<{ ok: boolean; error?: string; profile?: UserProfile; isActive?: boolean }> {
  if (!supabase) return { ok: false, error: 'Chưa cấu hình Supabase.' };
  const { data: sessionData } = await supabase.auth.getSession();
  const token = sessionData.session?.access_token;
  if (!token) {
    return { ok: false, error: 'Phiên đăng nhập đã hết hạn, vui lòng đăng nhập lại.' };
  }

  const res = await fetch(`${SUPABASE_URL}/functions/v1/admin-users`, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      apikey: SUPABASE_KEY,
      Authorization: `Bearer ${token}`,
    },
    body: JSON.stringify(body),
  });

  const json = (await res.json().catch(() => ({}))) as {
    ok?: boolean;
    error?: string;
    profile?: UserProfile;
    isActive?: boolean;
  };
  if (!res.ok || json.error) {
    return { ok: false, error: json.error ?? `Lỗi quản trị tài khoản (HTTP ${res.status})` };
  }
  return {
    ok: true,
    profile: json.profile,
    isActive: json.isActive,
  };
}

export async function loadCloudUnitDocsForKys(
  kyIds: ReadonlyArray<string>
): Promise<CloudUnitDocRow[]> {
  if (!supabase || kyIds.length === 0) return [];

  const unitDocs: CloudUnitDocRow[] = [];
  const PAGE_SIZE = 1000;
  let from = 0;

  while (true) {
    const { data: rows, error: docErr } = await supabase
      .from('app_cloud_unit_docs')
      .select('ky_id, ma_don_vi, payload, updated_at, updated_by')
      .in('ky_id', [...kyIds])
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
      updated_at?: string | null;
      updated_by?: string | null;
    }>) {
      unitDocs.push({
        kyId: r.ky_id,
        maDonVi: r.ma_don_vi,
        payload: r.payload,
        updatedAt: r.updated_at ?? null,
        updatedBy: r.updated_by ?? null,
      });
    }

    if (rows.length < PAGE_SIZE) break;
    from += PAGE_SIZE;
  }

  return unitDocs;
}

export async function loadCloudState(preferredActiveKyId?: string): Promise<CloudSnapshot> {
  if (!supabase) {
    return { config: null, profiles: [], unitDocs: [], loadedKyIds: [] };
  }

  const [{ data: cfgRow, error: cfgErr }, profiles] = await Promise.all([
    supabase.from('app_cloud_config').select('payload').eq('id', 'main').maybeSingle(),
    listCloudProfiles(),
  ]);

  if (cfgErr) {
    throw new Error(`Không tải được cấu hình Cloud: ${cfgErr.message}`);
  }

  const config = (cfgRow?.payload as CloudConfigPayload | undefined) ?? null;
  if (!config) {
    return { config: null, profiles, unitDocs: [], loadedKyIds: [] };
  }

  const kyList = config.kyBaoCaos ?? [];
  const targetKyId =
    preferredActiveKyId && kyList.some((k) => k.id === preferredActiveKyId)
      ? preferredActiveKyId
      : config.activeKyId && kyList.some((k) => k.id === config.activeKyId)
        ? config.activeKyId
        : kyList[0]?.id;

  const loadedKyIds = collectRequiredKyIds(kyList, targetKyId);
  const unitDocs = await loadCloudUnitDocsForKys(loadedKyIds);

  return {
    config,
    profiles,
    unitDocs,
    loadedKyIds,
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

export async function loadSingleCloudUnitDoc(
  kyId: string,
  maDonVi: string
): Promise<CloudUnitDocRow | null> {
  if (!supabase) return null;

  const { data, error } = await supabase
    .from('app_cloud_unit_docs')
    .select('ky_id, ma_don_vi, payload, updated_at, updated_by')
    .eq('ky_id', kyId)
    .eq('ma_don_vi', maDonVi)
    .maybeSingle();

  if (error) {
    throw new Error(`Không tải được dữ liệu đơn vị từ Cloud: ${error.message}`);
  }
  if (!data) return null;

  const r = data as {
    ky_id: string;
    ma_don_vi: string;
    payload: DonViKyInput;
    updated_at?: string | null;
    updated_by?: string | null;
  };
  return {
    kyId: r.ky_id,
    maDonVi: r.ma_don_vi,
    payload: r.payload,
    updatedAt: r.updated_at ?? null,
    updatedBy: r.updated_by ?? null,
  };
}

export async function fetchCloudUnitUpdatedAt(
  units: ReadonlyArray<{ kyId: string; maDonVi: string }>
): Promise<CloudUnitMeta[]> {
  if (!supabase || units.length === 0) return [];

  const byKy = new Map<string, Set<string>>();
  for (const u of units) {
    let set = byKy.get(u.kyId);
    if (!set) {
      set = new Set();
      byKy.set(u.kyId, set);
    }
    set.add(u.maDonVi);
  }

  const metas: CloudUnitMeta[] = [];
  for (const [kyId, maSet] of byKy.entries()) {
    const maList = Array.from(maSet);
    const CHUNK = 100;
    for (let i = 0; i < maList.length; i += CHUNK) {
      const slice = maList.slice(i, i + CHUNK);
      const { data, error } = await supabase
        .from('app_cloud_unit_docs')
        .select('ky_id, ma_don_vi, updated_at, updated_by')
        .eq('ky_id', kyId)
        .in('ma_don_vi', slice);

      if (error) {
        throw new Error(`Không kiểm tra được phiên bản dữ liệu trên Cloud: ${error.message}`);
      }
      for (const r of (data ?? []) as Array<{
        ky_id: string;
        ma_don_vi: string;
        updated_at?: string | null;
        updated_by?: string | null;
      }>) {
        metas.push({
          kyId: r.ky_id,
          maDonVi: r.ma_don_vi,
          updatedAt: r.updated_at ?? null,
          updatedBy: r.updated_by ?? null,
        });
      }
    }
  }
  return metas;
}

export async function upsertCloudUnitDocs(
  docs: ReadonlyArray<CloudUnitDocRow>,
  updatedBy?: string | null
): Promise<string> {
  const now = new Date().toISOString();
  if (!supabase || docs.length === 0) return now;

  const CHUNK_SIZE = 50;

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
  return now;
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

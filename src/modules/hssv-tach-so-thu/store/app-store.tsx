import React, { createContext, useCallback, useContext, useEffect, useMemo, useRef, useState } from 'react';
import { idbDelete, idbGet, idbSet } from '@core/db/local-idb';
import {
  callAdminUsersEdge,
  changeOwnPasswordSupabase,
  collectRequiredKyIds,
  deleteCloudUnitDocs,
  extractCloudConfig,
  fetchCloudUnitUpdatedAt,
  getCurrentAuthSession,
  hasActiveSupabaseSession,
  isAuthSessionError,
  isSupabaseConfigured,
  loadCloudState,
  loadCloudUnitDocsForKys,
  loadSingleCloudUnitDoc,
  saveCloudConfig,
  signInWithUsername,
  signOutSupabase,
  supabase,
  upsertCloudUnitDocs,
  type CloudSnapshot,
  type CloudUnitDocRow,
} from '@core/db/supabase-client';
import {
  EMPTY_PENDING_SYNC_QUEUE,
  countPendingSyncItems,
  detectUnitSyncConflicts,
  getNextRetryDelayMs,
  makeUnitSyncKey,
  mergePendingUnitsIntoCloudState,
  normalizePendingSyncQueue,
  parseUnitSyncKey,
  type PendingSyncQueue,
  type UnitSyncConflictItem,
} from '@core/db/sync-helpers';
import type {
  DonVi,
  KyBaoCao,
  MucDongConfig,
  PhatSinhTypeConfig,
  ReasonItemConfig,
  SystemSettings,
  ThuLaoRuleConfig,
  UncTypeConfig,
  UserProfile,
  UserRole,
  WorkflowStatus,
} from '@core/types';
import { mergeD11RecordsForUnit } from '../engine/d11-reconcile';
import { computeMucDongUnitPrices, type CreateMucDongParams } from '../engine/muc-dong';
import { validateThuLaoGroupEffectiveRange } from '../engine/row-calc';
import {
  calculateUnitSummary,
  carryForwardToNextPeriod,
  resolveEffectiveSlNamTruoc,
} from '../engine/unit-summary';
import { clearAllUnitImportCaches } from '../io/unit-import-storage';
import {
  mergeImportedPhatSinhRowsIntoCums,
  type ImportedPhatSinhGroupMode,
} from '../io/unit-importers';
import type { LegacyImportResult } from '../io/legacy-importer';
import type {
  C12ImportInput,
  CumDoiChieuInput,
  D11GiaiTrinhPsInput,
  D11RecordInput,
  DonViKyInput,
  EngineContext,
  NguyenNhanOnlyD11,
  PhatSinhInput,
  UncInput,
  UnitSummaryResult,
} from '../types';
import {
  createInitialSeedState,
  type LocalAccountRecord,
  type PersistedAppState,
} from './seed-data';

const IDB_KEY = 'qltdaklak_app_state_v2';
const PENDING_SYNC_KEY = 'qltdaklak_pending_sync_v1';
const SESSION_USER_KEY = 'qltdaklak_session_user_id';
const SILENT_REFRESH_MIN_INTERVAL_MS = 30_000;

export type CloudSyncStatus = 'local' | 'syncing' | 'synced' | 'error';

function normalizeLoadedState(saved: PersistedAppState): PersistedAppState {
  const seed = createInitialSeedState();
  const migratedDept =
    saved.settings?.departmentName === 'PHÒNG QUẢN LÝ THU - SỔ, THẺ'
      ? 'PHÒNG QUẢN LÝ THU VÀ PHÁT TRIỂN NGƯỜI THAM GIA'
      : saved.settings?.departmentName || seed.settings.departmentName;
  const isLegacyThuLao = saved.thuLaoRules?.some((r) => r.id === 'tl-old-1') ?? true;
  return {
    ...seed,
    ...saved,
    kyBaoCaos: (saved.kyBaoCaos ?? seed.kyBaoCaos).map((k) => ({
      ...k,
      slNamTruocMode: k.slNamTruocMode ?? 'import',
      sourceKyId: k.sourceKyId ?? null,
    })),
    thuLaoRules: isLegacyThuLao ? seed.thuLaoRules : saved.thuLaoRules,
    uncTypes: saved.uncTypes?.length ? saved.uncTypes : seed.uncTypes,
    phatSinhTypes: saved.phatSinhTypes?.length ? saved.phatSinhTypes : seed.phatSinhTypes,
    reasonConfigs: saved.reasonConfigs?.length ? saved.reasonConfigs : seed.reasonConfigs,
    settings: { ...seed.settings, ...saved.settings, departmentName: migratedDept },
    donViKys: saved.donViKys ?? [],
  };
}

function serializeConfigForDiff(s: PersistedAppState): string {
  return JSON.stringify({ ...extractCloudConfig(s), activeKyId: '' });
}

function buildUnitSnapshotMap(donViKys: ReadonlyArray<DonViKyInput>): Map<string, string> {
  const m = new Map<string, string>();
  for (const d of donViKys) {
    m.set(`${d.ky.id}::${d.maDonVi}`, JSON.stringify(d));
  }
  return m;
}

function hydrateStateFromCloud(
  cloud: CloudSnapshot,
  preferredActiveKyId?: string
): PersistedAppState | null {
  if (!cloud.config) return null;
  const accountsFromProfiles =
    cloud.profiles.length > 0
      ? cloud.profiles.map((profile) => ({ profile, password: '' }))
      : cloud.config.accounts;
  const reconstructed: PersistedAppState = {
    ...cloud.config,
    accounts: accountsFromProfiles,
    donViKys: cloud.unitDocs.map((u) => u.payload),
  };
  const normalized = normalizeLoadedState(reconstructed);
  if (
    preferredActiveKyId &&
    normalized.kyBaoCaos.some((k) => k.id === preferredActiveKyId)
  ) {
    normalized.activeKyId = preferredActiveKyId;
  } else if (!normalized.kyBaoCaos.some((k) => k.id === normalized.activeKyId)) {
    normalized.activeKyId = normalized.kyBaoCaos[0]?.id ?? '';
  }
  return normalized;
}

interface AppStoreContextValue {
  ready: boolean;
  cloudStatus: CloudSyncStatus;
  cloudError: string | null;
  sessionExpired: boolean;
  pendingSyncCount: number;
  lastSyncedAt: string | null;
  syncConflict: UnitSyncConflictItem[] | null;
  syncFromCloud: () => Promise<void>;
  reauthenticateAndSync: (password: string) => Promise<{ ok: boolean; error?: string }>;
  resolveSyncConflict: (strategy: 'use_cloud' | 'force_local') => Promise<void>;
  refreshUnitFromCloud: (maDonVi: string, kyId?: string) => Promise<void>;
  state: PersistedAppState;
  currentUser: UserProfile | null;
  activeKy: KyBaoCao;
  activeMucDongs: MucDongConfig[];
  activeDonViKys: DonViKyInput[];
  unitSummaries: UnitSummaryResult[];
  summaryMap: Map<string, UnitSummaryResult>;
  engineContext: EngineContext;

  // Auth & RBAC
  login: (username: string, password: string) => Promise<{ ok: boolean; error?: string }>;
  logout: () => Promise<void>;
  changePassword: (oldPass: string, newPass: string) => Promise<{ ok: boolean; error?: string }>;
  switchTestUser: (userId: string) => void;
  canEditUnit: (maDonVi: string) => boolean;

  // Admin: Accounts & Settings
  updateSettings: (patch: Partial<SystemSettings>) => void;
  createAccount: (params: {
    username: string;
    fullName: string;
    role: UserRole;
    password: string;
  }) => Promise<{ ok: boolean; error?: string }>;
  toggleAccountActive: (userId: string) => Promise<{ ok: boolean; error?: string }>;
  resetAccountPassword: (
    userId: string,
    newPassword: string
  ) => Promise<{ ok: boolean; error?: string }>;
  deleteAccount: (userId: string) => Promise<{ ok: boolean; error?: string }>;
  updateAccountRole: (
    userId: string,
    newRole: UserRole
  ) => Promise<{ ok: boolean; error?: string }>;

  // Admin: Master Data & Periods
  setActiveKyId: (kyId: string) => void;
  createNextPeriod: (
    namHienTai: number,
    slNamTruocMode?: 'carry_forward' | 'import',
    carryForwardFromKyId?: string
  ) => { ok: boolean; kyId?: string; error?: string };
  updatePeriod: (
    kyId: string,
    params: {
      namHienTai: number;
      slNamTruocMode: 'carry_forward' | 'import';
      sourceKyId?: string | null;
    }
  ) => { ok: boolean; error?: string };
  togglePeriodLock: (kyId: string, locked: boolean) => { ok: boolean; error?: string };
  deletePeriod: (kyId: string) => { ok: boolean; error?: string };
  upsertMucDong: (params: CreateMucDongParams) => void;
  deleteMucDong: (id: string) => void;
  upsertThuLaoRule: (rule: ThuLaoRuleConfig) => void;
  deleteThuLaoRule: (id: string) => void;
  upsertThuLaoGroup: (groupId: string, rules: ThuLaoRuleConfig[]) => void;
  deleteThuLaoGroup: (groupId: string) => void;
  upsertUncType: (item: UncTypeConfig) => void;
  deleteUncType: (id: string) => void;
  upsertPhatSinhType: (item: PhatSinhTypeConfig) => void;
  deletePhatSinhType: (id: string) => void;
  upsertReasonConfig: (item: ReasonItemConfig) => void;
  deleteReasonConfig: (id: string) => void;
  upsertDonViAndAssignment: (
    dv: DonVi,
    chuyenQuanId: string | null,
    originalMaDonVi?: string
  ) => { ok: boolean; error?: string };
  deleteDonVi: (maDonVi: string) => { ok: boolean; error?: string };

  // Unit Operations
  upsertCum: (maDonVi: string, cum: CumDoiChieuInput) => void;
  deleteCum: (maDonVi: string, cumId: string) => void;
  moveCum: (maDonVi: string, cumId: string, direction: 'up' | 'down') => void;
  moveUncToCum: (maDonVi: string, fromCumId: string, uncId: string, toCumId: string) => void;
  moveUncsToCum: (
    maDonVi: string,
    items: Array<{ fromCumId: string; uncId: string }>,
    toCumId: string
  ) => void;
  movePhatSinhToCum: (maDonVi: string, fromCumId: string, psId: string, toCumId: string) => void;
  appendImportedUncs: (maDonVi: string, uncs: Array<Omit<UncInput, 'id'>>) => number;
  appendImportedPhatSinhRows: (
    maDonVi: string,
    rows: Array<Omit<PhatSinhInput, 'id' | 'cumId' | 'nguon'>>,
    options?: { groupMode?: ImportedPhatSinhGroupMode }
  ) => number;
  replaceGiamHoanTraRecoveryRows: (
    maDonVi: string,
    upgrades: ReadonlyArray<{
      cumId: string;
      oldPsIds: ReadonlyArray<string>;
      newRows: ReadonlyArray<Omit<PhatSinhInput, 'id' | 'cumId' | 'nguon'>>;
    }>
  ) => number;
  updateCsskbdMonths: (maDonVi: string, months: boolean[]) => void;
  updateUnitManualFields: (
    maDonVi: string,
    patch: Partial<
      Pick<
        DonViKyInput,
        | 'csskbdTreEmNoiTinh'
        | 'csskbdTreEmNgoaiTinh'
        | 'csskbdKhacNoiTinh'
        | 'csskbdKhacNgoaiTinh'
        | 'csskbdDaChi'
        | 'thuLaoDaChi'
        | 'thuLaoDieuChinh'
        | 'thuLaoDieuChinhLyDo'
        | 'overrideTongP'
        | 'overrideTongQ'
        | 'overrideTongReason'
        | 'overrideTongDetail'
      >
    >
  ) => void;
  updateD11Annotation: (
    maDonVi: string,
    namPs: number,
    thangPs: number,
    dotPs: number,
    kind: 'only_d11' | 'ps_side',
    nguyenNhan: string,
    thuyetMinh?: string
  ) => void;
  toggleD11ChiTheoD11: (maDonVi: string, dotKey: string, useD11: boolean) => void;
  transitionUnitStatus: (maDonVi: string, nextStatus: WorkflowStatus, reason?: string) => void;
  bulkTransitionUnitStatus: (
    maDonVis: ReadonlyArray<string>,
    nextStatus: 'draft' | 'locked',
    reason?: string
  ) => number;

  // Imports & Backup
  applyLegacyImport: (res: LegacyImportResult) => void;
  applyStandardSlNamTruoc: (byUnit: Map<string, PhatSinhInput[]>, targetKyId?: string) => number;
  syncSlNamTruocFromSourceKy: (
    kyId?: string
  ) => { ok: boolean; rowCount?: number; unitCount?: number; error?: string };
  applyStandardD11: (
    byUnit: Map<string, D11RecordInput[]>,
    mode?: 'merge' | 'replace_units',
    options?: { includeLockedUnits?: boolean }
  ) => number;
  applyStandardC12: (
    byUnit: Map<string, C12ImportInput[]>,
    options?: { includeLockedUnits?: boolean }
  ) => number;
  applyStandardDaChi: (
    byUnit: Map<string, { csskbdDaChi: number; thuLaoDaChi: number }>
  ) => number;
  applyStandardDaTrichCsskbd: (byUnit: Map<string, number>) => number;
  applyStandardDaChiThuLao: (byUnit: Map<string, number>) => number;
  updateUnitSlNamTruoc: (maDonVi: string, rows: PhatSinhInput[]) => void;
  updateUnitSlNamTruocAdjustment: (
    maDonVi: string,
    patch: { dtY1: number; nsY1: number; lyDo?: string }
  ) => void;
  updateUnitD11Records: (maDonVi: string, rows: D11RecordInput[]) => void;
  updateUnitC12Imports: (maDonVi: string, rows: C12ImportInput[]) => void;
  clearImportTabData: (
    tab:
      | 'sl_nam_truoc'
      | 'd11'
      | 'c12'
      | 'da_trich_csskbd'
      | 'da_chi_thu_lao'
      | 'dieu_chinh_nam_truoc',
    options?: { thangKt?: number }
  ) => void;
  applyStandardUnits: (
    rows: Array<{
      maDonVi: string;
      maDonViMoi?: string;
      tenDonVi: string;
      chuyenQuanUsername: string;
      trangThai: 'active' | 'merged' | 'dissolved';
      ghiChu?: string;
    }>
  ) => number;
  restoreFullBackup: (jsonText: string) => { ok: boolean; error?: string };
  resetDemoData: () => void;
}

const AppStoreContext = createContext<AppStoreContextValue | null>(null);

export function AppStoreProvider({ children }: { children: React.ReactNode }) {
  const [ready, setReady] = useState(false);
  const [state, setState] = useState<PersistedAppState>(() => createInitialSeedState());
  const [cloudStatus, setCloudStatus] = useState<CloudSyncStatus>(() =>
    isSupabaseConfigured ? 'syncing' : 'local'
  );
  const [cloudError, setCloudError] = useState<string | null>(null);
  const [sessionExpired, setSessionExpired] = useState(false);
  const sessionExpiredRef = useRef(false);
  sessionExpiredRef.current = sessionExpired;
  const [pendingSyncCount, setPendingSyncCount] = useState(0);
  const [lastSyncedAt, setLastSyncedAt] = useState<string | null>(null);
  const [syncConflict, setSyncConflict] = useState<UnitSyncConflictItem[] | null>(null);
  const syncConflictRef = useRef<UnitSyncConflictItem[] | null>(null);
  syncConflictRef.current = syncConflict;
  const cloudStatusRef = useRef<CloudSyncStatus>(cloudStatus);
  cloudStatusRef.current = cloudStatus;

  const intentionalLogoutRef = useRef(false);
  const cloudReadyRef = useRef(false);
  const loadedKyIdsRef = useRef<Set<string>>(new Set());
  const lastConfigSnapRef = useRef<string>('');
  const lastUnitsSnapRef = useRef<Map<string, string>>(new Map());
  const unitUpdatedAtMapRef = useRef<Map<string, string | null>>(new Map());
  const pendingQueueRef = useRef<PendingSyncQueue>({
    configDirty: false,
    dirtyUnits: {},
    deletedUnits: [],
  });
  const lastSyncCompletedAtRef = useRef<number>(0);
  const retryAttemptRef = useRef<number>(0);
  const retryTimerRef = useRef<number | null>(null);
  const syncInFlightRef = useRef<Promise<boolean> | null>(null);
  const flushPendingSyncRef = useRef<(options?: { forceOverwrite?: boolean }) => Promise<boolean>>(
    async () => false
  );
  const stateRef = useRef(state);
  stateRef.current = state;

  const [currentUserId, setCurrentUserId] = useState<string | null>(() => {
    if (isSupabaseConfigured) return null;
    try {
      return localStorage.getItem(SESSION_USER_KEY) ?? 'usr_admin';
    } catch {
      return 'usr_admin';
    }
  });
  const currentUserIdRef = useRef<string | null>(null);
  currentUserIdRef.current = currentUserId;
  const currentUsernameRef = useRef<string | null>(null);
  currentUsernameRef.current =
    state.accounts.find((a) => a.profile.id === currentUserId)?.profile.username ?? null;

  const clearRetryTimer = useCallback(() => {
    if (retryTimerRef.current !== null) {
      window.clearTimeout(retryTimerRef.current);
      retryTimerRef.current = null;
    }
  }, []);

  const persistPendingQueue = useCallback((nextQueue: PendingSyncQueue) => {
    pendingQueueRef.current = nextQueue;
    setPendingSyncCount(countPendingSyncItems(nextQueue));
    void idbSet(PENDING_SYNC_KEY, nextQueue);
  }, []);

  const recordCloudSnapshot = useCallback(
    (s: PersistedAppState, cloudDocs?: ReadonlyArray<CloudUnitDocRow>) => {
      lastConfigSnapRef.current = serializeConfigForDiff(s);
      lastUnitsSnapRef.current = buildUnitSnapshotMap(s.donViKys);
      if (cloudDocs) {
        const dirty = pendingQueueRef.current.dirtyUnits;
        for (const d of cloudDocs) {
          const key = makeUnitSyncKey(d.kyId, d.maDonVi);
          if (!dirty[key]) {
            unitUpdatedAtMapRef.current.set(key, d.updatedAt ?? null);
          }
        }
      }
    },
    []
  );

  const flushPendingSync = useCallback(
    async (options?: { forceOverwrite?: boolean }): Promise<boolean> => {
      if (!isSupabaseConfigured || !cloudReadyRef.current || !currentUserIdRef.current) {
        return true;
      }
      if (syncInFlightRef.current) {
        const prevOk = await syncInFlightRef.current;
        if (!options?.forceOverwrite || syncConflictRef.current) {
          return prevOk;
        }
      }

      const task = (async (): Promise<boolean> => {
        const curState = stateRef.current;
        const actorId = currentUserIdRef.current;
        const actorProfile = curState.accounts.find((a) => a.profile.id === actorId)?.profile;
        if (!actorProfile || actorProfile.role === 'leader') {
          if (countPendingSyncItems(pendingQueueRef.current) > 0) {
            persistPendingQueue({ ...EMPTY_PENDING_SYNC_QUEUE, dirtyUnits: {}, deletedUnits: [] });
          }
          return true;
        }

        const isAdminActor = actorProfile.role === 'admin';
        const assignedUnits =
          actorProfile.role === 'specialist'
            ? new Set(
                curState.phanCongs
                  .filter((p) => p.chuyenQuanId === actorProfile.id)
                  .map((p) => p.maDonVi)
              )
            : null;

        const nextCfg = serializeConfigForDiff(curState);
        const nextUnits = buildUnitSnapshotMap(curState.donViKys);
        const q = pendingQueueRef.current;

        const cfgChanged = isAdminActor && (q.configDirty || nextCfg !== lastConfigSnapRef.current);

        const changedDocsMap = new Map<string, CloudUnitDocRow>();
        for (const d of curState.donViKys) {
          if (!isAdminActor && assignedUnits && !assignedUnits.has(d.maDonVi)) continue;
          const key = makeUnitSyncKey(d.ky.id, d.maDonVi);
          if (Boolean(q.dirtyUnits[key]) || nextUnits.get(key) !== lastUnitsSnapRef.current.get(key)) {
            changedDocsMap.set(key, { kyId: d.ky.id, maDonVi: d.maDonVi, payload: d });
          }
        }
        const changedDocs = Array.from(changedDocsMap.values());

        const deletedKeyStrings = new Set<string>();
        if (isAdminActor) {
          for (const key of q.deletedUnits) {
            const parsed = parseUnitSyncKey(key);
            if (parsed && !nextUnits.has(key) && loadedKyIdsRef.current.has(parsed.kyId)) {
              deletedKeyStrings.add(key);
            }
          }
          for (const prevKey of lastUnitsSnapRef.current.keys()) {
            if (!nextUnits.has(prevKey)) {
              const parsed = parseUnitSyncKey(prevKey);
              if (parsed && loadedKyIdsRef.current.has(parsed.kyId)) {
                deletedKeyStrings.add(prevKey);
              }
            }
          }
        }
        const deletedKeys = Array.from(deletedKeyStrings)
          .map((k) => parseUnitSyncKey(k))
          .filter((x): x is { kyId: string; maDonVi: string } => x !== null);

        if (!cfgChanged && changedDocs.length === 0 && deletedKeys.length === 0) {
          clearRetryTimer();
          retryAttemptRef.current = 0;
          if (countPendingSyncItems(pendingQueueRef.current) > 0) {
            persistPendingQueue({ ...EMPTY_PENDING_SYNC_QUEUE, dirtyUnits: {}, deletedUnits: [] });
          }
          setCloudStatus('synced');
          setCloudError(null);
          return true;
        }

        const hasSession = await hasActiveSupabaseSession();
        if (!hasSession) {
          clearRetryTimer();
          setSessionExpired(true);
          setCloudStatus('error');
          setCloudError(
            'Phiên đăng nhập Supabase đã hết hạn. Dữ liệu vừa nhập vẫn đang giữ trên máy — hãy đăng nhập lại để đẩy lên Cloud.'
          );
          return false;
        }

        setCloudStatus('syncing');
        try {
          // 1. Check for 2-machine conflicts before overwriting Cloud
          if (!options?.forceOverwrite && changedDocs.length > 0) {
            const cloudMetas = await fetchCloudUnitUpdatedAt(
              changedDocs.map((d) => ({ kyId: d.kyId, maDonVi: d.maDonVi }))
            );
            const conflicts = detectUnitSyncConflicts(
              changedDocs.map((d) => makeUnitSyncKey(d.kyId, d.maDonVi)),
              (key) =>
                pendingQueueRef.current.dirtyUnits[key]?.baseUpdatedAt ??
                unitUpdatedAtMapRef.current.get(key) ??
                null,
              cloudMetas,
              (kyId, maDonVi) =>
                stateRef.current.donViKys.find((u) => u.ky.id === kyId && u.maDonVi === maDonVi)
                  ?.tenDonVi ?? maDonVi
            );
            if (conflicts.length > 0) {
              clearRetryTimer();
              setSyncConflict(conflicts);
              setCloudStatus('error');
              setCloudError(
                `Phát hiện ${conflicts.length} đơn vị đã được cập nhật từ máy khác. Vui lòng chọn bản giữ lại.`
              );
              return false;
            }
          }

          // Snapshot payloads before async upload so edits made mid-flight are preserved as dirty
          const snapBeforePush = new Map<string, string>();
          for (const d of changedDocs) {
            snapBeforePush.set(makeUnitSyncKey(d.kyId, d.maDonVi), JSON.stringify(d.payload));
          }

          const actor = actorProfile.username;
          if (cfgChanged) {
            await saveCloudConfig(extractCloudConfig(curState), actor);
            lastConfigSnapRef.current = nextCfg;
          }

          let pushedAt: string | null = null;
          if (changedDocs.length > 0) {
            pushedAt = await upsertCloudUnitDocs(changedDocs, actor);
          }

          if (deletedKeys.length > 0) {
            await deleteCloudUnitDocs(deletedKeys);
            for (const k of deletedKeys) {
              const key = makeUnitSyncKey(k.kyId, k.maDonVi);
              lastUnitsSnapRef.current.delete(key);
              unitUpdatedAtMapRef.current.delete(key);
            }
          }

          // Reconcile pending queue against latest stateRef (in case user typed during upload)
          const latestUnitsMap = buildUnitSnapshotMap(stateRef.current.donViKys);
          const nextQueue: PendingSyncQueue = {
            configDirty:
              isAdminActor && serializeConfigForDiff(stateRef.current) !== lastConfigSnapRef.current,
            dirtyUnits: { ...pendingQueueRef.current.dirtyUnits },
            deletedUnits: pendingQueueRef.current.deletedUnits.filter(
              (k) => !deletedKeyStrings.has(k)
            ),
          };

          for (const [key, uploadedSnap] of snapBeforePush.entries()) {
            lastUnitsSnapRef.current.set(key, uploadedSnap);
            if (pushedAt) {
              unitUpdatedAtMapRef.current.set(key, pushedAt);
            }
            if (latestUnitsMap.get(key) === uploadedSnap) {
              delete nextQueue.dirtyUnits[key];
            } else if (nextQueue.dirtyUnits[key] && pushedAt) {
              nextQueue.dirtyUnits[key] = {
                dirtySince: nextQueue.dirtyUnits[key]!.dirtySince,
                baseUpdatedAt: pushedAt,
              };
            }
          }

          persistPendingQueue(nextQueue);
          clearRetryTimer();
          retryAttemptRef.current = 0;
          const nowIso = new Date().toISOString();
          setLastSyncedAt(nowIso);
          lastSyncCompletedAtRef.current = Date.now();
          setSyncConflict(null);
          setCloudStatus('synced');
          setCloudError(null);
          return true;
        } catch (err) {
          const authLost = isAuthSessionError(err) || !(await hasActiveSupabaseSession());
          if (authLost) {
            clearRetryTimer();
            setSessionExpired(true);
            setCloudError(
              'Phiên đăng nhập đã hết hạn hoặc không còn quyền ghi Cloud (JWT/RLS). Dữ liệu vẫn được giữ trên máy — vui lòng đăng nhập lại để tiếp tục đồng bộ.'
            );
          } else {
            const delayMs = getNextRetryDelayMs(retryAttemptRef.current);
            retryAttemptRef.current += 1;
            clearRetryTimer();
            retryTimerRef.current = window.setTimeout(() => {
              retryTimerRef.current = null;
              if (
                cloudReadyRef.current &&
                !sessionExpiredRef.current &&
                !syncConflictRef.current
              ) {
                void flushPendingSyncRef.current();
              }
            }, delayMs);
            setCloudError(
              err instanceof Error
                ? `${err.message} (Tự động thử lại sau ${Math.round(delayMs / 1000)}s)`
                : 'Lỗi đồng bộ Supabase'
            );
          }
          setCloudStatus('error');
          return false;
        }
      })();

      syncInFlightRef.current = task;
      try {
        return await task;
      } finally {
        if (syncInFlightRef.current === task) {
          syncInFlightRef.current = null;
        }
      }
    },
    [clearRetryTimer, persistPendingQueue]
  );

  flushPendingSyncRef.current = flushPendingSync;

  useEffect(() => {
    let mounted = true;
    (async () => {
      const [saved, savedQueueRaw] = await Promise.all([
        idbGet<PersistedAppState>(IDB_KEY),
        idbGet<PendingSyncQueue>(PENDING_SYNC_KEY),
      ]);
      if (!mounted) return;
      const localState =
        saved && saved.version === 1 && saved.kyBaoCaos?.length > 0
          ? normalizeLoadedState(saved)
          : createInitialSeedState();
      const savedQueue = normalizePendingSyncQueue(savedQueueRaw);
      pendingQueueRef.current = savedQueue;
      setPendingSyncCount(countPendingSyncItems(savedQueue));

      if (!isSupabaseConfigured) {
        setState(localState);
        setCloudStatus('local');
        setReady(true);
        return;
      }

      setCloudStatus('syncing');
      try {
        const session = await getCurrentAuthSession();
        if (!mounted) return;
        if (!session) {
          cloudReadyRef.current = false;
          setCurrentUserId(null);
          setCloudStatus('synced');
          setCloudError(null);
          return;
        }

        const cloud = await loadCloudState(localState.activeKyId);
        if (!mounted) return;
        const fromCloud = hydrateStateFromCloud(cloud, localState.activeKyId);
        if (fromCloud) {
          loadedKyIdsRef.current = new Set(cloud.loadedKyIds);
          recordCloudSnapshot(fromCloud, cloud.unitDocs);

          const hasPending = countPendingSyncItems(savedQueue) > 0;
          const mergedUnits = hasPending
            ? mergePendingUnitsIntoCloudState(fromCloud.donViKys, localState.donViKys, savedQueue)
            : fromCloud.donViKys;
          const nextState: PersistedAppState =
            hasPending && savedQueue.configDirty
              ? {
                  ...localState,
                  accounts: fromCloud.accounts,
                  donViKys: mergedUnits,
                }
              : {
                  ...fromCloud,
                  donViKys: mergedUnits,
                };

          cloudReadyRef.current = true;
          setSessionExpired(false);
          setState(nextState);
          setCurrentUserId(session.userId);
          void idbSet(IDB_KEY, nextState);
          setLastSyncedAt(new Date().toISOString());
          lastSyncCompletedAtRef.current = Date.now();
          setCloudStatus(hasPending ? 'syncing' : 'synced');
          setCloudError(null);

          if (hasPending) {
            window.setTimeout(() => {
              if (mounted) void flushPendingSyncRef.current();
            }, 150);
          }
        } else {
          cloudReadyRef.current = false;
          setState(localState);
          setCurrentUserId(null);
          setCloudStatus('error');
          setCloudError('Chưa có cấu hình dữ liệu trên Cloud.');
        }
      } catch (err) {
        if (!mounted) return;
        cloudReadyRef.current = false;
        setState(localState);
        setCloudStatus('error');
        setCloudError(err instanceof Error ? err.message : 'Lỗi kết nối Supabase');
      } finally {
        if (mounted) setReady(true);
      }
    })();

    return () => {
      mounted = false;
      clearRetryTimer();
    };
  }, [clearRetryTimer, recordCloudSnapshot]);

  useEffect(() => {
    if (!isSupabaseConfigured || !supabase) return;
    const { data: sub } = supabase.auth.onAuthStateChange((event, session) => {
      if (intentionalLogoutRef.current) return;
      if ((event === 'SIGNED_OUT' || !session) && currentUserIdRef.current && cloudReadyRef.current) {
        clearRetryTimer();
        setSessionExpired(true);
        setCloudStatus('error');
        setCloudError(
          'Phiên đăng nhập đã hết hạn hoặc bị đăng xuất. Dữ liệu vẫn được giữ trên máy — vui lòng đăng nhập lại để tiếp tục đồng bộ lên Cloud.'
        );
      }
    });
    return () => {
      sub.subscription.unsubscribe();
    };
  }, [clearRetryTimer]);

  // Persist local state + pending sync queue immediately on edits, then debounce Cloud push
  useEffect(() => {
    if (!ready) return;
    if (isSupabaseConfigured && !currentUserId) return;
    void idbSet(IDB_KEY, state);

    if (!isSupabaseConfigured || !cloudReadyRef.current) return;

    const actorProfile = state.accounts.find((a) => a.profile.id === currentUserId)?.profile;
    if (!actorProfile || actorProfile.role === 'leader') return;

    const isAdminActor = actorProfile.role === 'admin';
    const assignedUnits =
      actorProfile.role === 'specialist'
        ? new Set(
            state.phanCongs
              .filter((p) => p.chuyenQuanId === actorProfile.id)
              .map((p) => p.maDonVi)
          )
        : null;

    const nextCfg = serializeConfigForDiff(state);
    const nextUnits = buildUnitSnapshotMap(state.donViKys);
    const cfgChanged = isAdminActor && nextCfg !== lastConfigSnapRef.current;

    const prevQ = pendingQueueRef.current;
    const nextDirtyUnits = { ...prevQ.dirtyUnits };
    const deletedSet = new Set(prevQ.deletedUnits);
    const nowIso = new Date().toISOString();
    let queueMutated = cfgChanged !== prevQ.configDirty;

    for (const d of state.donViKys) {
      if (!isAdminActor && assignedUnits && !assignedUnits.has(d.maDonVi)) continue;
      const key = makeUnitSyncKey(d.ky.id, d.maDonVi);
      if (nextUnits.get(key) !== lastUnitsSnapRef.current.get(key)) {
        if (!nextDirtyUnits[key]) {
          nextDirtyUnits[key] = {
            dirtySince: nowIso,
            baseUpdatedAt: unitUpdatedAtMapRef.current.get(key) ?? null,
          };
          queueMutated = true;
        }
        if (deletedSet.delete(key)) {
          queueMutated = true;
        }
      }
    }

    if (isAdminActor) {
      for (const prevKey of lastUnitsSnapRef.current.keys()) {
        if (!nextUnits.has(prevKey)) {
          const parsed = parseUnitSyncKey(prevKey);
          if (parsed && loadedKyIdsRef.current.has(parsed.kyId)) {
            if (nextDirtyUnits[prevKey]) {
              delete nextDirtyUnits[prevKey];
              queueMutated = true;
            }
            if (!deletedSet.has(prevKey)) {
              deletedSet.add(prevKey);
              queueMutated = true;
            }
          }
        }
      }
    }

    const nextQueue: PendingSyncQueue = {
      configDirty: cfgChanged,
      dirtyUnits: nextDirtyUnits,
      deletedUnits: Array.from(deletedSet),
    };
    if (queueMutated) {
      persistPendingQueue(nextQueue);
    }

    if (sessionExpired || syncConflict || countPendingSyncItems(nextQueue) === 0) {
      return;
    }

    const timer = window.setTimeout(() => {
      void flushPendingSyncRef.current();
    }, 600);

    return () => {
      window.clearTimeout(timer);
    };
  }, [ready, state, currentUserId, sessionExpired, syncConflict, persistPendingQueue]);

  // Warn user before closing/refreshing tab while uploading or holding unsynced changes
  useEffect(() => {
    if (!isSupabaseConfigured) return;
    const handleBeforeUnload = (e: BeforeUnloadEvent) => {
      if (
        cloudStatusRef.current === 'syncing' ||
        countPendingSyncItems(pendingQueueRef.current) > 0
      ) {
        e.preventDefault();
        e.returnValue = '';
      }
    };
    const handleOnline = () => {
      if (
        cloudReadyRef.current &&
        !sessionExpiredRef.current &&
        !syncConflictRef.current &&
        countPendingSyncItems(pendingQueueRef.current) > 0
      ) {
        void flushPendingSyncRef.current();
      }
    };
    window.addEventListener('beforeunload', handleBeforeUnload);
    window.addEventListener('online', handleOnline);
    return () => {
      window.removeEventListener('beforeunload', handleBeforeUnload);
      window.removeEventListener('online', handleOnline);
    };
  }, []);

  const syncFromCloud = useCallback(async () => {
    if (!isSupabaseConfigured) {
      setCloudStatus('local');
      return;
    }
    if (!currentUserIdRef.current) return;
    if (sessionExpiredRef.current) {
      setCloudStatus('error');
      setCloudError(
        'Phiên đăng nhập đã hết hạn. Vui lòng đăng nhập lại trước khi đồng bộ để tránh mất dữ liệu vừa nhập.'
      );
      return;
    }

    // 1. Push any local pending edits FIRST so unsynced data is never overwritten
    if (countPendingSyncItems(pendingQueueRef.current) > 0) {
      const pushedOk = await flushPendingSyncRef.current();
      if (!pushedOk) return;
    }

    setCloudStatus('syncing');
    try {
      const hasSession = await hasActiveSupabaseSession();
      if (!hasSession) {
        setSessionExpired(true);
        setCloudStatus('error');
        setCloudError(
          'Phiên đăng nhập đã hết hạn. Vui lòng đăng nhập lại để đồng bộ với Cloud.'
        );
        return;
      }
      const cloud = await loadCloudState(stateRef.current.activeKyId);
      const fromCloud = hydrateStateFromCloud(cloud, stateRef.current.activeKyId);
      if (fromCloud) {
        loadedKyIdsRef.current = new Set(cloud.loadedKyIds);
        recordCloudSnapshot(fromCloud, cloud.unitDocs);
        const latestQueue = pendingQueueRef.current;
        const mergedUnits =
          countPendingSyncItems(latestQueue) > 0
            ? mergePendingUnitsIntoCloudState(
                fromCloud.donViKys,
                stateRef.current.donViKys,
                latestQueue
              )
            : fromCloud.donViKys;
        const mergedState: PersistedAppState = {
          ...fromCloud,
          donViKys: mergedUnits,
        };
        cloudReadyRef.current = true;
        setState(mergedState);
        void idbSet(IDB_KEY, mergedState);
      }
      setLastSyncedAt(new Date().toISOString());
      lastSyncCompletedAtRef.current = Date.now();
      setCloudStatus('synced');
      setCloudError(null);
    } catch (err) {
      const authLost = isAuthSessionError(err) || !(await hasActiveSupabaseSession());
      if (authLost) {
        setSessionExpired(true);
        setCloudError(
          'Phiên đăng nhập đã hết hạn hoặc không còn quyền truy cập Cloud. Vui lòng đăng nhập lại.'
        );
      } else {
        setCloudError(err instanceof Error ? err.message : 'Không tải được dữ liệu từ Supabase');
      }
      setCloudStatus('error');
    }
  }, [recordCloudSnapshot]);

  // Auto-refresh silently when returning to tab / focusing window (>= 30s since last sync)
  useEffect(() => {
    if (!isSupabaseConfigured) return;
    const maybeSilentRefresh = () => {
      if (document.visibilityState && document.visibilityState !== 'visible') return;
      if (
        !cloudReadyRef.current ||
        !currentUserIdRef.current ||
        sessionExpiredRef.current ||
        syncConflictRef.current ||
        syncInFlightRef.current
      ) {
        return;
      }
      if (Date.now() - lastSyncCompletedAtRef.current < SILENT_REFRESH_MIN_INTERVAL_MS) {
        return;
      }
      void (async () => {
        if (countPendingSyncItems(pendingQueueRef.current) > 0) {
          const ok = await flushPendingSyncRef.current();
          if (!ok) return;
        }
        try {
          const hasSession = await hasActiveSupabaseSession();
          if (!hasSession) return;
          const cloud = await loadCloudState(stateRef.current.activeKyId);
          const fromCloud = hydrateStateFromCloud(cloud, stateRef.current.activeKyId);
          if (!fromCloud) return;
          loadedKyIdsRef.current = new Set(cloud.loadedKyIds);

          const latestQueue = pendingQueueRef.current;
          const mergedUnits =
            countPendingSyncItems(latestQueue) > 0
              ? mergePendingUnitsIntoCloudState(
                  fromCloud.donViKys,
                  stateRef.current.donViKys,
                  latestQueue
                )
              : fromCloud.donViKys;
          const mergedState: PersistedAppState = {
            ...fromCloud,
            donViKys: mergedUnits,
          };

          const cfgChanged =
            serializeConfigForDiff(mergedState) !== serializeConfigForDiff(stateRef.current);
          const prevUnits = buildUnitSnapshotMap(stateRef.current.donViKys);
          const nextUnits = buildUnitSnapshotMap(mergedState.donViKys);
          let unitsChanged = prevUnits.size !== nextUnits.size;
          if (!unitsChanged) {
            for (const [k, v] of nextUnits.entries()) {
              if (prevUnits.get(k) !== v) {
                unitsChanged = true;
                break;
              }
            }
          }

          recordCloudSnapshot(fromCloud, cloud.unitDocs);
          setLastSyncedAt(new Date().toISOString());
          lastSyncCompletedAtRef.current = Date.now();
          if (cfgChanged || unitsChanged) {
            setState(mergedState);
            void idbSet(IDB_KEY, mergedState);
          }
        } catch {
          // Silent background refresh ignores transient errors
        }
      })();
    };

    document.addEventListener('visibilitychange', maybeSilentRefresh);
    window.addEventListener('focus', maybeSilentRefresh);
    return () => {
      document.removeEventListener('visibilitychange', maybeSilentRefresh);
      window.removeEventListener('focus', maybeSilentRefresh);
    };
  }, [recordCloudSnapshot]);

  const refreshUnitFromCloud = useCallback(async (maDonVi: string, kyId?: string) => {
    if (
      !isSupabaseConfigured ||
      !cloudReadyRef.current ||
      !currentUserIdRef.current ||
      sessionExpiredRef.current ||
      syncConflictRef.current
    ) {
      return;
    }
    const targetKyId = kyId ?? stateRef.current.activeKyId;
    if (!targetKyId || !maDonVi) return;

    const key = makeUnitSyncKey(targetKyId, maDonVi);
    const q = pendingQueueRef.current;
    if (q.dirtyUnits[key] || q.deletedUnits.includes(key)) {
      // Skip overwriting unsynced local changes on this unit
      return;
    }

    try {
      const doc = await loadSingleCloudUnitDoc(targetKyId, maDonVi);
      if (!doc) return;
      // Re-check dirty status after async load in case user edited while loading
      if (pendingQueueRef.current.dirtyUnits[key]) return;

      const remoteSnap = JSON.stringify(doc.payload);
      const prevSnap = lastUnitsSnapRef.current.get(key);
      unitUpdatedAtMapRef.current.set(key, doc.updatedAt ?? null);
      setLastSyncedAt(new Date().toISOString());
      lastSyncCompletedAtRef.current = Date.now();

      if (remoteSnap === prevSnap) return;
      lastUnitsSnapRef.current.set(key, remoteSnap);

      setState((prev) => {
        const exists = prev.donViKys.some(
          (u) => u.ky.id === targetKyId && u.maDonVi === maDonVi
        );
        const nextDonViKys = exists
          ? prev.donViKys.map((u) =>
              u.ky.id === targetKyId && u.maDonVi === maDonVi ? doc.payload : u
            )
          : [...prev.donViKys, doc.payload];
        return {
          ...prev,
          donViKys: nextDonViKys,
        };
      });
    } catch (err) {
      if (isAuthSessionError(err)) {
        setSessionExpired(true);
      }
    }
  }, []);

  const resolveSyncConflict = useCallback(
    async (strategy: 'use_cloud' | 'force_local') => {
      const conflicts = syncConflictRef.current;
      if (!conflicts || conflicts.length === 0) return;

      if (strategy === 'force_local') {
        setSyncConflict(null);
        await flushPendingSyncRef.current({ forceOverwrite: true });
        return;
      }

      // 'use_cloud': fetch fresh Cloud payloads for conflicting keys and discard local conflicting edits
      setCloudStatus('syncing');
      try {
        const fetched = await Promise.all(
          conflicts.map((c) => loadSingleCloudUnitDoc(c.kyId, c.maDonVi))
        );

        const nextDirty = { ...pendingQueueRef.current.dirtyUnits };
        const fetchedByKey = new Map<string, CloudUnitDocRow | null>();
        conflicts.forEach((c, idx) => {
          delete nextDirty[c.key];
          fetchedByKey.set(c.key, fetched[idx] ?? null);
        });

        persistPendingQueue({
          ...pendingQueueRef.current,
          dirtyUnits: nextDirty,
        });

        for (const [key, doc] of fetchedByKey.entries()) {
          if (doc) {
            lastUnitsSnapRef.current.set(key, JSON.stringify(doc.payload));
            unitUpdatedAtMapRef.current.set(key, doc.updatedAt ?? null);
          }
        }

        setState((prev) => {
          let nextDonViKys = [...prev.donViKys];
          for (const c of conflicts) {
            const doc = fetchedByKey.get(c.key);
            if (doc) {
              const exists = nextDonViKys.some(
                (u) => u.ky.id === c.kyId && u.maDonVi === c.maDonVi
              );
              nextDonViKys = exists
                ? nextDonViKys.map((u) =>
                    u.ky.id === c.kyId && u.maDonVi === c.maDonVi ? doc.payload : u
                  )
                : [...nextDonViKys, doc.payload];
            }
          }
          return { ...prev, donViKys: nextDonViKys };
        });

        setSyncConflict(null);
        if (countPendingSyncItems(pendingQueueRef.current) > 0) {
          await flushPendingSyncRef.current();
        } else {
          setLastSyncedAt(new Date().toISOString());
          lastSyncCompletedAtRef.current = Date.now();
          setCloudStatus('synced');
          setCloudError(null);
        }
      } catch (err) {
        setCloudStatus('error');
        setCloudError(
          err instanceof Error ? err.message : 'Không tải được bản dữ liệu mới từ Cloud.'
        );
      }
    },
    [persistPendingQueue]
  );

  const reauthenticateAndSync = useCallback(
    async (password: string): Promise<{ ok: boolean; error?: string }> => {
      if (!isSupabaseConfigured) return { ok: true };
      const curState = stateRef.current;
      const actorProfile = curState.accounts.find(
        (a) => a.profile.id === currentUserIdRef.current
      )?.profile;
      if (!actorProfile) {
        return { ok: false, error: 'Không tìm thấy thông tin tài khoản hiện tại.' };
      }

      const authRes = await signInWithUsername(actorProfile.username, password);
      if (!authRes.ok) {
        return { ok: false, error: authRes.error };
      }

      cloudReadyRef.current = true;
      setSessionExpired(false);
      const pushedOk = await flushPendingSyncRef.current();
      if (!pushedOk) {
        return {
          ok: false,
          error:
            syncConflictRef.current
              ? 'Phát hiện xung đột phiên bản trên Cloud — vui lòng chọn cách xử lý.'
              : 'Lỗi đồng bộ dữ liệu lên Cloud sau khi đăng nhập lại.',
        };
      }
      return { ok: true };
    },
    []
  );

  const currentUser = useMemo(() => {
    if (!currentUserId) return null;
    return (
      state.accounts.find((a) => a.profile.id === currentUserId && a.profile.isActive)?.profile ??
      null
    );
  }, [state.accounts, currentUserId]);

  const activeKy = useMemo(() => {
    return state.kyBaoCaos.find((k) => k.id === state.activeKyId) ?? state.kyBaoCaos[0]!;
  }, [state.kyBaoCaos, state.activeKyId]);

  // Danh mục mức đóng dùng chung cho tất cả các năm học
  const activeMucDongs = useMemo(() => {
    const seen = new Set<string>();
    const list: MucDongConfig[] = [];
    for (const m of state.mucDongs) {
      if (!m.isActive) continue;
      if (seen.has(m.maMuc)) continue;
      seen.add(m.maMuc);
      list.push(m);
    }
    return list;
  }, [state.mucDongs]);

  const activeDonViKys = useMemo(() => {
    const units = state.donViKys.filter((d) => d.ky.id === activeKy.id);
    if (
      activeKy.trangThai === 'locked' ||
      activeKy.slNamTruocMode !== 'carry_forward' ||
      !activeKy.sourceKyId
    ) {
      return units;
    }
    return units.map((d) => ({
      ...d,
      slNamTruoc: resolveEffectiveSlNamTruoc(
        activeKy.id,
        d.maDonVi,
        state.kyBaoCaos,
        state.donViKys
      ),
    }));
  }, [
    state.donViKys,
    state.kyBaoCaos,
    activeKy.id,
    activeKy.trangThai,
    activeKy.slNamTruocMode,
    activeKy.sourceKyId,
  ]);

  const engineContext = useMemo<EngineContext>(() => {
    const map = new Map<string, MucDongConfig>();
    for (const m of state.mucDongs) {
      map.set(m.id, m);
    }
    return {
      mucDongMap: map,
      thuLaoRules: state.thuLaoRules,
      uncTypes: state.uncTypes,
      phatSinhTypes: state.phatSinhTypes,
      defaultEffectiveDate: `${activeKy.namHienTai}-01-01`,
    };
  }, [state.mucDongs, state.thuLaoRules, state.uncTypes, state.phatSinhTypes, activeKy.namHienTai]);

  const unitSummaries = useMemo(() => {
    return activeDonViKys.map((u) => {
      const months = Array.from(
        new Set([12, ...u.c12Imports.map((c) => c.thangKt)])
      );
      return calculateUnitSummary(u, engineContext, months);
    });
  }, [activeDonViKys, engineContext]);

  const summaryMap = useMemo(() => {
    const m = new Map<string, UnitSummaryResult>();
    for (const s of unitSummaries) {
      m.set(s.maDonVi, s);
    }
    return m;
  }, [unitSummaries]);

  const pushLog = (
    prev: PersistedAppState,
    action: PersistedAppState['auditLogs'][number]['action'],
    entityTable: string,
    entityId: string,
    reason?: string
  ): PersistedAppState['auditLogs'] => {
    const entry = {
      id: `log_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      userId: currentUser?.id ?? null,
      username: currentUser?.username ?? null,
      moduleCode: entityTable.startsWith('core_') ? 'core' : 'hssv-tach-so-thu',
      entityTable,
      entityId,
      action,
      reason,
      createdAt: new Date().toISOString(),
    };
    return [entry, ...prev.auditLogs].slice(0, 500);
  };

  const canEditUnit = useCallback(
    (maDonVi: string) => {
      if (!currentUser) return false;
      if (activeKy.trangThai === 'locked') return false;
      const dvk = activeDonViKys.find((d) => d.maDonVi === maDonVi);
      if (!dvk) return false;
      if (currentUser.role === 'admin') return dvk.trangThai !== 'locked';
      if (currentUser.role === 'leader') return false;
      if (dvk.trangThai !== 'draft') return false;
      const assigned =
        state.phanCongs.find((p) => p.kyId === activeKy.id && p.maDonVi === maDonVi) ??
        state.phanCongs.find((p) => p.maDonVi === maDonVi);
      return assigned?.chuyenQuanId === currentUser.id;
    },
    [currentUser, activeKy.id, activeKy.trangThai, activeDonViKys, state.phanCongs]
  );

  const login = useCallback(
    async (username: string, password: string): Promise<{ ok: boolean; error?: string }> => {
      if (isSupabaseConfigured) {
        const authRes = await signInWithUsername(username, password);
        if (!authRes.ok) {
          return { ok: false, error: authRes.error };
        }
        setCloudStatus('syncing');
        try {
          const cloud = await loadCloudState(stateRef.current.activeKyId);
          const fromCloud = hydrateStateFromCloud(cloud, stateRef.current.activeKyId);
          if (!fromCloud) {
            return { ok: false, error: 'Không tải được dữ liệu cấu hình hệ thống từ Cloud.' };
          }
          clearRetryTimer();
          retryAttemptRef.current = 0;
          persistPendingQueue({ ...EMPTY_PENDING_SYNC_QUEUE, dirtyUnits: {}, deletedUnits: [] });
          unitUpdatedAtMapRef.current.clear();
          loadedKyIdsRef.current = new Set(cloud.loadedKyIds);
          recordCloudSnapshot(fromCloud, cloud.unitDocs);
          cloudReadyRef.current = true;
          setSyncConflict(null);
          setSessionExpired(false);
          setState(fromCloud);
          setCurrentUserId(authRes.userId);
          void idbSet(IDB_KEY, fromCloud);
          setLastSyncedAt(new Date().toISOString());
          lastSyncCompletedAtRef.current = Date.now();
          setCloudStatus('synced');
          setCloudError(null);
          return { ok: true };
        } catch (err) {
          const msg = err instanceof Error ? err.message : 'Lỗi tải dữ liệu từ Supabase.';
          setCloudStatus('error');
          setCloudError(msg);
          return { ok: false, error: msg };
        }
      }

      const clean = username.trim().toLowerCase();
      const acc = state.accounts.find((a) => a.profile.username.toLowerCase() === clean);
      if (!acc) return { ok: false, error: 'Tên đăng nhập không tồn tại.' };
      if (!acc.profile.isActive) return { ok: false, error: 'Tài khoản đã bị khóa.' };
      if (acc.password !== password) return { ok: false, error: 'Mật khẩu không chính xác.' };
      setCurrentUserId(acc.profile.id);
      try {
        localStorage.setItem(SESSION_USER_KEY, acc.profile.id);
      } catch {
        // ignore
      }
      return { ok: true };
    },
    [state.accounts, recordCloudSnapshot]
  );

  const logout = useCallback(async () => {
    intentionalLogoutRef.current = true;
    try {
      clearRetryTimer();
      retryAttemptRef.current = 0;
      cloudReadyRef.current = false;
      loadedKyIdsRef.current.clear();
      unitUpdatedAtMapRef.current.clear();
      persistPendingQueue({ ...EMPTY_PENDING_SYNC_QUEUE, dirtyUnits: {}, deletedUnits: [] });
      setSyncConflict(null);
      setLastSyncedAt(null);
      setSessionExpired(false);
      setCloudError(null);
      setCurrentUserId(null);
      try {
        localStorage.removeItem(SESSION_USER_KEY);
      } catch {
        // ignore
      }
      await clearAllUnitImportCaches();
      if (isSupabaseConfigured) {
        await signOutSupabase();
        await idbDelete(IDB_KEY);
        await idbDelete(PENDING_SYNC_KEY);
        setState(createInitialSeedState());
      }
    } finally {
      intentionalLogoutRef.current = false;
    }
  }, [clearRetryTimer, persistPendingQueue]);

  const changePassword = useCallback(
    async (oldPass: string, newPass: string): Promise<{ ok: boolean; error?: string }> => {
      if (!currentUser) return { ok: false, error: 'Chưa đăng nhập.' };
      if (newPass.length < 6) return { ok: false, error: 'Mật khẩu mới tối thiểu 6 ký tự.' };

      if (isSupabaseConfigured) {
        const res = await changeOwnPasswordSupabase(currentUser.username, oldPass, newPass);
        if (!res.ok) return res;
        setState((prev) => ({
          ...prev,
          accounts: prev.accounts.map((a) =>
            a.profile.id === currentUser.id
              ? { ...a, profile: { ...a.profile, mustChangePassword: false } }
              : a
          ),
          auditLogs: pushLog(
            prev,
            'update',
            'core_profiles',
            currentUser.username,
            'Tự đổi mật khẩu'
          ),
        }));
        return { ok: true };
      }

      const acc = state.accounts.find((a) => a.profile.id === currentUser.id);
      if (!acc || acc.password !== oldPass) {
        return { ok: false, error: 'Mật khẩu hiện tại không đúng.' };
      }
      setState((prev) => ({
        ...prev,
        accounts: prev.accounts.map((a) =>
          a.profile.id === currentUser.id
            ? {
                ...a,
                password: newPass,
                profile: { ...a.profile, mustChangePassword: false },
              }
            : a
        ),
        auditLogs: pushLog(prev, 'update', 'core_profiles', currentUser.username, 'Tự đổi mật khẩu'),
      }));
      return { ok: true };
    },
    [currentUser, state.accounts]
  );

  const switchTestUser = useCallback((userId: string) => {
    setCurrentUserId(userId);
    try {
      localStorage.setItem(SESSION_USER_KEY, userId);
    } catch {
      // ignore
    }
  }, []);

  const updateSettings = useCallback(
    (patch: Partial<SystemSettings>) => {
      if (currentUser?.role !== 'admin') return;
      setState((prev) => ({
        ...prev,
        settings: { ...prev.settings, ...patch },
        auditLogs: pushLog(prev, 'update', 'core_system_settings', '1', 'Cập nhật cấu hình hệ thống'),
      }));
    },
    [currentUser]
  );

  const createAccount = useCallback(
    async (params: {
      username: string;
      fullName: string;
      role: UserRole;
      password: string;
    }): Promise<{ ok: boolean; error?: string }> => {
      if (currentUser?.role !== 'admin') return { ok: false, error: 'Chỉ Admin được tạo tài khoản.' };
      const clean = params.username.trim();
      if (!clean) return { ok: false, error: 'Username không được trống.' };
      if (state.accounts.some((a) => a.profile.username.toLowerCase() === clean.toLowerCase())) {
        return { ok: false, error: `Username "${clean}" đã tồn tại.` };
      }

      if (isSupabaseConfigured) {
        const edgeRes = await callAdminUsersEdge({
          action: 'create',
          username: clean,
          fullName: params.fullName.trim() || clean,
          role: params.role,
          password: params.password || '123456',
        });
        if (!edgeRes.ok || !edgeRes.profile) {
          return { ok: false, error: edgeRes.error ?? 'Không tạo được tài khoản.' };
        }
        const createdProfile = edgeRes.profile;
        setState((prev) => ({
          ...prev,
          accounts: [
            ...prev.accounts,
            {
              profile: createdProfile,
              password: '',
            },
          ],
          auditLogs: pushLog(prev, 'create', 'core_profiles', clean, `Cấp tài khoản (${params.role})`),
        }));
        return { ok: true };
      }

      const id = `usr_${clean.toLowerCase()}_${Date.now().toString(36)}`;
      setState((prev) => ({
        ...prev,
        accounts: [
          ...prev.accounts,
          {
            profile: {
              id,
              username: clean,
              fullName: params.fullName.trim() || clean,
              role: params.role,
              mustChangePassword: true,
              isActive: true,
            },
            password: params.password || '123456',
          },
        ],
        auditLogs: pushLog(prev, 'create', 'core_profiles', clean, `Cấp tài khoản (${params.role})`),
      }));
      return { ok: true };
    },
    [currentUser, state.accounts]
  );

  const toggleAccountActive = useCallback(
    async (userId: string): Promise<{ ok: boolean; error?: string }> => {
      if (currentUser?.role !== 'admin') {
        return { ok: false, error: 'Chỉ Admin được khóa/mở khóa tài khoản.' };
      }
      if (isSupabaseConfigured) {
        const edgeRes = await callAdminUsersEdge({ action: 'toggle_active', userId });
        if (!edgeRes.ok) return { ok: false, error: edgeRes.error };
      }
      setState((prev) => ({
        ...prev,
        accounts: prev.accounts.map((a) =>
          a.profile.id === userId
            ? { ...a, profile: { ...a.profile, isActive: !a.profile.isActive } }
            : a
        ),
        auditLogs: pushLog(prev, 'update', 'core_profiles', userId, 'Đổi trạng thái hoạt động tài khoản'),
      }));
      return { ok: true };
    },
    [currentUser]
  );

  const resetAccountPassword = useCallback(
    async (userId: string, newPassword: string): Promise<{ ok: boolean; error?: string }> => {
      if (currentUser?.role !== 'admin') {
        return { ok: false, error: 'Chỉ Admin được đặt lại mật khẩu.' };
      }
      if (isSupabaseConfigured) {
        const edgeRes = await callAdminUsersEdge({
          action: 'reset_password',
          userId,
          newPassword,
        });
        if (!edgeRes.ok) return { ok: false, error: edgeRes.error };
      }
      setState((prev) => ({
        ...prev,
        accounts: prev.accounts.map((a) =>
          a.profile.id === userId
            ? {
                ...a,
                password: isSupabaseConfigured ? '' : newPassword,
                profile: { ...a.profile, mustChangePassword: true },
              }
            : a
        ),
        auditLogs: pushLog(prev, 'update', 'core_profiles', userId, 'Admin đặt lại mật khẩu'),
      }));
      return { ok: true };
    },
    [currentUser]
  );

  const deleteAccount = useCallback(
    async (userId: string): Promise<{ ok: boolean; error?: string }> => {
      if (currentUser?.role !== 'admin') {
        return { ok: false, error: 'Chỉ Admin được xóa tài khoản.' };
      }
      const target = state.accounts.find((a) => a.profile.id === userId);
      if (!target) {
        return { ok: false, error: 'Không tìm thấy tài khoản.' };
      }
      if (
        target.profile.role === 'admin' ||
        target.profile.username.toLowerCase() === 'admin' ||
        target.profile.id === currentUser.id
      ) {
        return { ok: false, error: 'Không thể xóa tài khoản Admin.' };
      }
      if (isSupabaseConfigured) {
        const edgeRes = await callAdminUsersEdge({ action: 'delete', userId });
        if (!edgeRes.ok) return { ok: false, error: edgeRes.error };
      }
      const removedUsername = target.profile.username.toLowerCase();
      setState((prev) => ({
        ...prev,
        accounts: prev.accounts.filter((a) => a.profile.id !== userId),
        phanCongs: prev.phanCongs.filter((p) => p.chuyenQuanId !== userId),
        donViKys: prev.donViKys.map((u) =>
          u.chuyenQuanUsername?.toLowerCase() === removedUsername
            ? { ...u, chuyenQuanUsername: undefined }
            : u
        ),
        auditLogs: pushLog(
          prev,
          'delete',
          'core_profiles',
          target.profile.username,
          `Xóa tài khoản (${target.profile.role})`
        ),
      }));
      return { ok: true };
    },
    [currentUser, state.accounts]
  );

  const updateAccountRole = useCallback(
    async (userId: string, newRole: UserRole): Promise<{ ok: boolean; error?: string }> => {
      if (currentUser?.role !== 'admin') {
        return { ok: false, error: 'Chỉ Admin được đổi vai trò tài khoản.' };
      }
      const target = state.accounts.find((a) => a.profile.id === userId);
      if (!target) {
        return { ok: false, error: 'Không tìm thấy tài khoản.' };
      }
      if (
        target.profile.username.toLowerCase() === 'admin' ||
        target.profile.id === currentUser.id
      ) {
        return {
          ok: false,
          error: 'Không thể thay đổi vai trò của tài khoản admin mặc định hoặc chính bạn.',
        };
      }
      if (target.profile.role === newRole) {
        return { ok: true };
      }
      if (isSupabaseConfigured) {
        const edgeRes = await callAdminUsersEdge({ action: 'update_role', userId, newRole });
        if (!edgeRes.ok) return { ok: false, error: edgeRes.error };
      }
      setState((prev) => ({
        ...prev,
        accounts: prev.accounts.map((a) =>
          a.profile.id === userId
            ? { ...a, profile: { ...a.profile, role: newRole } }
            : a
        ),
        auditLogs: pushLog(
          prev,
          'update',
          'core_profiles',
          target.profile.username,
          `Đổi vai trò: ${target.profile.role} -> ${newRole}`
        ),
      }));
      return { ok: true };
    },
    [currentUser, state.accounts]
  );

  const setActiveKyId = useCallback((kyId: string) => {
    setState((prev) => ({ ...prev, activeKyId: kyId }));
    if (!isSupabaseConfigured || !cloudReadyRef.current) return;

    const required = collectRequiredKyIds(stateRef.current.kyBaoCaos, kyId);
    const missing = required.filter((id) => !loadedKyIdsRef.current.has(id));
    if (missing.length === 0) return;

    setCloudStatus('syncing');
    void loadCloudUnitDocsForKys(missing)
      .then((docs) => {
        for (const id of missing) {
          loadedKyIdsRef.current.add(id);
        }
        if (docs.length > 0) {
          const dirty = pendingQueueRef.current.dirtyUnits;
          setState((prev) => {
            const existingMap = new Map(
              prev.donViKys.map((u) => [makeUnitSyncKey(u.ky.id, u.maDonVi), u])
            );
            for (const doc of docs) {
              const p = doc.payload;
              const key = makeUnitSyncKey(p.ky.id, p.maDonVi);
              if (!dirty[key]) {
                existingMap.set(key, p);
                lastUnitsSnapRef.current.set(key, JSON.stringify(p));
                unitUpdatedAtMapRef.current.set(key, doc.updatedAt ?? null);
              }
            }
            return {
              ...prev,
              donViKys: Array.from(existingMap.values()),
            };
          });
        }
        setCloudStatus('synced');
        setCloudError(null);
      })
      .catch((err) => {
        setCloudStatus('error');
        setCloudError(
          err instanceof Error ? err.message : 'Không tải được dữ liệu kỳ báo cáo từ Cloud'
        );
      });
  }, []);

  const createNextPeriod = useCallback(
    (
      namHienTai: number,
      slNamTruocMode: 'carry_forward' | 'import' = 'carry_forward',
      carryForwardFromKyId?: string
    ) => {
      if (currentUser?.role !== 'admin') return { ok: false, error: 'Chỉ Admin được tạo kỳ báo cáo mới.' };
      if (!Number.isFinite(namHienTai) || namHienTai < 2000 || namHienTai > 2100) {
        return { ok: false, error: 'Năm báo cáo (Y1) không hợp lệ.' };
      }
      const maKy = `${namHienTai}-${namHienTai + 1}`;
      if (state.kyBaoCaos.some((k) => k.maKy === maKy || k.namHienTai === namHienTai)) {
        return { ok: false, error: `Kỳ báo cáo năm ${namHienTai} đã tồn tại.` };
      }
      const newKy: KyBaoCao = {
        id: `ky-${maKy}`,
        maKy,
        namHienTai,
        namSau: namHienTai + 1,
        trangThai: 'open',
        slNamTruocMode,
        sourceKyId: slNamTruocMode === 'carry_forward' ? carryForwardFromKyId ?? null : null,
      };

      setState((prev) => {
        const sourceKyId =
          slNamTruocMode === 'carry_forward' ? carryForwardFromKyId ?? prev.activeKyId : undefined;
        const sourceUnits = sourceKyId
          ? prev.donViKys.filter((d) => d.ky.id === sourceKyId)
          : [];
        const sourceUnitMap = new Map(sourceUnits.map((u) => [u.maDonVi, u]));

        const globalCqMap = new Map<string, string>();
        for (const p of prev.phanCongs) {
          if (!globalCqMap.has(p.maDonVi)) globalCqMap.set(p.maDonVi, p.chuyenQuanId);
        }

        const clonedPhanCongs = prev.donVis
          .filter((dv) => globalCqMap.has(dv.maDonVi))
          .map((dv) => ({
            id: `pc_${newKy.id}_${dv.maDonVi}`,
            kyId: newKy.id,
            maDonVi: dv.maDonVi,
            chuyenQuanId: globalCqMap.get(dv.maDonVi)!,
          }));

        const newUnits: DonViKyInput[] = prev.donVis.map((dv) => {
          const src = sourceUnitMap.get(dv.maDonVi);
          const cqId = globalCqMap.get(dv.maDonVi);
          const cqUser = cqId
            ? prev.accounts.find((a) => a.profile.id === cqId)?.profile.username
            : src?.chuyenQuanUsername;
          const initialSlNamTruoc =
            slNamTruocMode === 'carry_forward' && sourceKyId && src
              ? carryForwardToNextPeriod(
                  {
                    ...src,
                    slNamTruoc: resolveEffectiveSlNamTruoc(
                      sourceKyId,
                      dv.maDonVi,
                      prev.kyBaoCaos,
                      prev.donViKys
                    ),
                  },
                  namHienTai
                )
              : [];
          return {
            ky: newKy,
            maDonVi: dv.maDonVi,
            maDonViMoi: dv.maDonViMoi,
            tenDonVi: dv.tenDonVi,
            chuyenQuanUsername: cqUser,
            csskbdThang: Array<boolean>(12).fill(false),
            tyLeCsskbd: src?.tyLeCsskbd ?? 0.05,
            csskbdTreEmNoiTinh: 0,
            csskbdTreEmNgoaiTinh: 0,
            csskbdKhacNoiTinh: 0,
            csskbdKhacNgoaiTinh: 0,
            csskbdDaChi: 0,
            thuLaoDaChi: 0,
            thuLaoDieuChinh: 0,
            trangThai: 'draft',
            cums: [],
            slNamTruoc: initialSlNamTruoc,
            d11Records: [],
            c12Imports: [],
          };
        });

        return {
          ...prev,
          kyBaoCaos: [...prev.kyBaoCaos, newKy],
          activeKyId: newKy.id,
          phanCongs: [...prev.phanCongs, ...clonedPhanCongs],
          donViKys: [...prev.donViKys, ...newUnits],
          auditLogs: pushLog(
            prev,
            'create',
            'core_ky_bao_cao',
            maKy,
            slNamTruocMode === 'carry_forward'
              ? `Tạo kỳ báo cáo năm ${namHienTai} (nguồn: tải từ kỳ báo cáo năm trước)`
              : `Tạo kỳ báo cáo năm ${namHienTai} (nguồn: Import DS năm trước)`
          ),
        };
      });

      loadedKyIdsRef.current.add(newKy.id);
      return { ok: true, kyId: newKy.id };
    },
    [currentUser, state.kyBaoCaos]
  );

  const updatePeriod = useCallback(
    (
      kyId: string,
      params: {
        namHienTai: number;
        slNamTruocMode: 'carry_forward' | 'import';
        sourceKyId?: string | null;
      }
    ) => {
      if (currentUser?.role !== 'admin') return { ok: false, error: 'Chỉ Admin được sửa kỳ báo cáo.' };
      const existingKy = state.kyBaoCaos.find((k) => k.id === kyId);
      if (existingKy?.trangThai === 'locked') {
        return { ok: false, error: 'Kỳ báo cáo đã khóa số liệu. Hãy mở khóa kỳ trước khi sửa.' };
      }
      if (!Number.isFinite(params.namHienTai) || params.namHienTai < 2000 || params.namHienTai > 2100) {
        return { ok: false, error: 'Năm báo cáo (Y1) không hợp lệ.' };
      }
      const nextMaKy = `${params.namHienTai}-${params.namHienTai + 1}`;
      if (state.kyBaoCaos.some((k) => k.id !== kyId && k.namHienTai === params.namHienTai)) {
        return { ok: false, error: `Kỳ báo cáo năm ${params.namHienTai} đã tồn tại.` };
      }

      setState((prev) => {
        const target = prev.kyBaoCaos.find((k) => k.id === kyId);
        if (!target) return prev;
        const updatedKy: KyBaoCao = {
          ...target,
          maKy: nextMaKy,
          namHienTai: params.namHienTai,
          namSau: params.namHienTai + 1,
          slNamTruocMode: params.slNamTruocMode,
          sourceKyId:
            params.slNamTruocMode === 'carry_forward' ? params.sourceKyId ?? null : null,
        };

        const nextKyBaoCaos = prev.kyBaoCaos.map((k) => (k.id === kyId ? updatedKy : k));
        const baseDonViKys = prev.donViKys.map((d) =>
          d.ky.id === kyId ? { ...d, ky: updatedKy } : d
        );
        const syncedDonViKys =
          updatedKy.trangThai !== 'locked' &&
          updatedKy.slNamTruocMode === 'carry_forward' &&
          updatedKy.sourceKyId
            ? baseDonViKys.map((d) =>
                d.ky.id === kyId
                  ? {
                      ...d,
                      slNamTruoc: resolveEffectiveSlNamTruoc(
                        kyId,
                        d.maDonVi,
                        nextKyBaoCaos,
                        baseDonViKys
                      ),
                    }
                  : d
              )
            : baseDonViKys;

        return {
          ...prev,
          kyBaoCaos: nextKyBaoCaos,
          donViKys: syncedDonViKys,
          auditLogs: pushLog(prev, 'update', 'core_ky_bao_cao', nextMaKy, 'Cập nhật kỳ báo cáo & nguồn năm trước'),
        };
      });

      return { ok: true };
    },
    [currentUser, state.kyBaoCaos]
  );

  const togglePeriodLock = useCallback(
    (kyId: string, locked: boolean) => {
      if (currentUser?.role !== 'admin') {
        return { ok: false, error: 'Chỉ Admin được khóa/mở khóa kỳ báo cáo.' };
      }
      const target = state.kyBaoCaos.find((k) => k.id === kyId);
      if (!target) return { ok: false, error: 'Không tìm thấy kỳ báo cáo.' };
      const nextStatus: KyBaoCao['trangThai'] = locked ? 'locked' : 'open';
      setState((prev) => {
        const currentTarget = prev.kyBaoCaos.find((k) => k.id === kyId);
        const frozenSlByUnit = new Map<string, PhatSinhInput[]>();
        if (
          locked &&
          currentTarget &&
          currentTarget.slNamTruocMode === 'carry_forward' &&
          currentTarget.sourceKyId
        ) {
          for (const d of prev.donViKys) {
            if (d.ky.id === kyId) {
              frozenSlByUnit.set(
                d.maDonVi,
                resolveEffectiveSlNamTruoc(kyId, d.maDonVi, prev.kyBaoCaos, prev.donViKys)
              );
            }
          }
        }
        return {
          ...prev,
          kyBaoCaos: prev.kyBaoCaos.map((k) =>
            k.id === kyId ? { ...k, trangThai: nextStatus } : k
          ),
          donViKys: prev.donViKys.map((d) =>
            d.ky.id === kyId
              ? {
                  ...d,
                  ky: { ...d.ky, trangThai: nextStatus },
                  slNamTruoc: frozenSlByUnit.has(d.maDonVi)
                    ? frozenSlByUnit.get(d.maDonVi)!
                    : d.slNamTruoc,
                }
              : d
          ),
          auditLogs: pushLog(
            prev,
            locked ? 'lock' : 'unlock',
            'core_ky_bao_cao',
            target.maKy,
            locked
              ? `Khóa số liệu Kỳ báo cáo năm ${target.namHienTai}`
              : `Mở khóa số liệu Kỳ báo cáo năm ${target.namHienTai}`
          ),
        };
      });
      return { ok: true };
    },
    [currentUser, state.kyBaoCaos]
  );

  const syncSlNamTruocFromSourceKy = useCallback(
    (kyId?: string) => {
      if (currentUser?.role !== 'admin') {
        return { ok: false, error: 'Chỉ Admin được tải dữ liệu từ kỳ báo cáo năm trước.' };
      }
      const targetKyId = kyId ?? activeKy.id;
      const targetKy = state.kyBaoCaos.find((k) => k.id === targetKyId);
      if (!targetKy) {
        return { ok: false, error: 'Không tìm thấy kỳ báo cáo đích.' };
      }
      if (targetKy.trangThai === 'locked') {
        return {
          ok: false,
          error: `Kỳ báo cáo năm ${targetKy.namHienTai} đã khóa số liệu. Hãy mở khóa trước khi tải lại.`,
        };
      }
      if (targetKy.slNamTruocMode !== 'carry_forward') {
        return {
          ok: false,
          error: `Kỳ báo cáo năm ${targetKy.namHienTai} đang cấu hình nguồn Import Excel, không ở chế độ lấy từ kỳ báo cáo năm trước.`,
        };
      }
      const srcKy = targetKy.sourceKyId
        ? state.kyBaoCaos.find((k) => k.id === targetKy.sourceKyId)
        : undefined;
      if (!srcKy) {
        return {
          ok: false,
          error: `Chưa chọn kỳ báo cáo nguồn trong Tham số cho kỳ báo cáo năm ${targetKy.namHienTai}.`,
        };
      }

      const sourceUnits = state.donViKys.filter((d) => d.ky.id === srcKy.id);
      const carriedByUnit = new Map<string, PhatSinhInput[]>();
      let rowCount = 0;
      let unitCount = 0;
      for (const src of sourceUnits) {
        const srcEffectiveSl = resolveEffectiveSlNamTruoc(
          srcKy.id,
          src.maDonVi,
          state.kyBaoCaos,
          state.donViKys
        );
        const carried = carryForwardToNextPeriod(
          { ...src, slNamTruoc: srcEffectiveSl },
          targetKy.namHienTai
        );
        if (carried.length > 0) {
          carriedByUnit.set(src.maDonVi, carried);
          rowCount += carried.length;
          unitCount += 1;
        }
      }

      setState((prev) => ({
        ...prev,
        donViKys: prev.donViKys.map((d) =>
          d.ky.id === targetKy.id
            ? { ...d, slNamTruoc: carriedByUnit.get(d.maDonVi) ?? [] }
            : d
        ),
        auditLogs: pushLog(
          prev,
          'import',
          'hssv_sl_nam_truoc',
          targetKy.maKy,
          `Tải ${rowCount} dòng SL năm trước (${unitCount} đơn vị) từ ${srcKy.maKy}`
        ),
      }));

      return { ok: true, rowCount, unitCount };
    },
    [currentUser, activeKy.id, state.kyBaoCaos, state.donViKys]
  );

  const deletePeriod = useCallback(
    (kyId: string) => {
      if (currentUser?.role !== 'admin') return { ok: false, error: 'Chỉ Admin được xóa kỳ báo cáo.' };
      const targetKy = state.kyBaoCaos.find((k) => k.id === kyId);
      if (targetKy?.trangThai === 'locked') {
        return { ok: false, error: 'Kỳ báo cáo đã khóa số liệu. Hãy mở khóa trước khi xóa.' };
      }
      if (state.kyBaoCaos.length <= 1) {
        return { ok: false, error: 'Không thể xóa kỳ báo cáo duy nhất còn lại.' };
      }
      const unitsInPeriod = state.donViKys.filter((d) => d.ky.id === kyId);
      const unitsWithData = unitsInPeriod.filter(
        (u) =>
          u.cums.length > 0 ||
          u.d11Records.length > 0 ||
          u.c12Imports.length > 0 ||
          u.csskbdDaChi !== 0 ||
          u.thuLaoDaChi !== 0 ||
          u.thuLaoDieuChinh !== 0 ||
          u.csskbdTreEmNoiTinh !== 0 ||
          u.csskbdTreEmNgoaiTinh !== 0 ||
          u.csskbdKhacNoiTinh !== 0 ||
          u.csskbdKhacNgoaiTinh !== 0 ||
          Boolean(u.overrideTongDetail) ||
          u.overrideTongP != null ||
          u.overrideTongQ != null
      );
      if (unitsWithData.length > 0) {
        return {
          ok: false,
          error: `Không thể xóa vì còn ${unitsWithData.length} đơn vị đã nhập số liệu (ví dụ: ${unitsWithData[0]!.maDonVi}). Hãy xóa hết số liệu các đơn vị trước khi xóa kỳ báo cáo.`,
        };
      }

      setState((prev) => {
        const remainingKys = prev.kyBaoCaos.filter((k) => k.id !== kyId);
        const nextActiveId =
          prev.activeKyId === kyId ? remainingKys[0]!.id : prev.activeKyId;
        return {
          ...prev,
          kyBaoCaos: remainingKys,
          activeKyId: nextActiveId,
          phanCongs: prev.phanCongs.filter((p) => p.kyId !== kyId),
          donViKys: prev.donViKys.filter((d) => d.ky.id !== kyId),
          mucDongs: prev.mucDongs.map((m) => {
            if (!m.appliedKyIds?.includes(kyId)) return m;
            const nextIds = m.appliedKyIds.filter((id) => id !== kyId);
            return nextIds.length > 0
              ? { ...m, appliedKyIds: nextIds }
              : { ...m, appliedKyIds: undefined };
          }),
          auditLogs: pushLog(prev, 'delete', 'core_ky_bao_cao', kyId, 'Xóa kỳ báo cáo'),
        };
      });

      return { ok: true };
    },
    [currentUser, state.kyBaoCaos, state.donViKys]
  );

  const upsertMucDong = useCallback(
    (params: CreateMucDongParams) => {
      if (currentUser?.role !== 'admin') return;
      const computed = computeMucDongUnitPrices(params);
      setState((prev) => {
        const exists = prev.mucDongs.some((m) => m.id === computed.id);
        return {
          ...prev,
          mucDongs: exists
            ? prev.mucDongs.map((m) => (m.id === computed.id ? computed : m))
            : [...prev.mucDongs, computed],
          auditLogs: pushLog(prev, exists ? 'update' : 'create', 'core_muc_dong', computed.maMuc),
        };
      });
    },
    [currentUser]
  );

  const deleteMucDong = useCallback(
    (id: string) => {
      if (currentUser?.role !== 'admin') return;
      setState((prev) => ({
        ...prev,
        mucDongs: prev.mucDongs.filter((m) => m.id !== id),
        auditLogs: pushLog(prev, 'delete', 'core_muc_dong', id),
      }));
    },
    [currentUser]
  );

  const upsertThuLaoRule = useCallback(
    (rule: ThuLaoRuleConfig) => {
      if (currentUser?.role !== 'admin') return;
      setState((prev) => {
        const exists = prev.thuLaoRules.some((r) => r.id === rule.id);
        return {
          ...prev,
          thuLaoRules: exists
            ? prev.thuLaoRules.map((r) => (r.id === rule.id ? rule : r))
            : [...prev.thuLaoRules, rule],
          auditLogs: pushLog(prev, exists ? 'update' : 'create', 'core_cau_hinh_thulao', rule.tenQuyDinh),
        };
      });
    },
    [currentUser]
  );

  const deleteThuLaoRule = useCallback(
    (id: string) => {
      if (currentUser?.role !== 'admin') return;
      setState((prev) => ({
        ...prev,
        thuLaoRules: prev.thuLaoRules.filter((r) => r.id !== id),
        auditLogs: pushLog(prev, 'delete', 'core_cau_hinh_thulao', id),
      }));
    },
    [currentUser]
  );

  const upsertThuLaoGroup = useCallback(
    (groupId: string, rules: ThuLaoRuleConfig[]) => {
      if (currentUser?.role !== 'admin' || rules.length === 0) return;
      setState((prev) => {
        const rangeCheck = validateThuLaoGroupEffectiveRange({
          groupId,
          hieuLucTu: rules[0]!.hieuLucTu,
          hieuLucDen: rules[0]!.hieuLucDen,
          existingRules: prev.thuLaoRules,
        });
        if (!rangeCheck.ok) return prev;
        const others = prev.thuLaoRules.filter(
          (r) => (r.groupId ?? r.tenQuyDinh) !== groupId
        );
        return {
          ...prev,
          thuLaoRules: [...others, ...rules],
          auditLogs: pushLog(
            prev,
            'update',
            'core_cau_hinh_thulao',
            rules[0]?.tenQuyDinh ?? groupId,
            `Cập nhật nhóm quy định thù lao (${rules.length} dòng)`
          ),
        };
      });
    },
    [currentUser]
  );

  const deleteThuLaoGroup = useCallback(
    (groupId: string) => {
      if (currentUser?.role !== 'admin') return;
      setState((prev) => ({
        ...prev,
        thuLaoRules: prev.thuLaoRules.filter((r) => (r.groupId ?? r.tenQuyDinh) !== groupId),
        auditLogs: pushLog(prev, 'delete', 'core_cau_hinh_thulao', groupId, 'Xóa nhóm quy định thù lao'),
      }));
    },
    [currentUser]
  );

  const upsertUncType = useCallback(
    (item: UncTypeConfig) => {
      if (currentUser?.role !== 'admin') return;
      setState((prev) => {
        const exists = prev.uncTypes.some((t) => t.id === item.id);
        return {
          ...prev,
          uncTypes: exists
            ? prev.uncTypes.map((t) => (t.id === item.id ? item : t))
            : [...prev.uncTypes, item],
          auditLogs: pushLog(prev, exists ? 'update' : 'create', 'hssv_unc_type', item.tenLoai),
        };
      });
    },
    [currentUser]
  );

  const deleteUncType = useCallback(
    (id: string) => {
      if (currentUser?.role !== 'admin') return;
      setState((prev) => ({
        ...prev,
        uncTypes: prev.uncTypes.filter((t) => t.id !== id),
        auditLogs: pushLog(prev, 'delete', 'hssv_unc_type', id),
      }));
    },
    [currentUser]
  );

  const upsertPhatSinhType = useCallback(
    (item: PhatSinhTypeConfig) => {
      if (currentUser?.role !== 'admin') return;
      setState((prev) => {
        const exists = prev.phatSinhTypes.some((t) => t.id === item.id);
        return {
          ...prev,
          phatSinhTypes: exists
            ? prev.phatSinhTypes.map((t) => (t.id === item.id ? item : t))
            : [...prev.phatSinhTypes, item],
          auditLogs: pushLog(prev, exists ? 'update' : 'create', 'hssv_phat_sinh_type', item.tenLoai),
        };
      });
    },
    [currentUser]
  );

  const deletePhatSinhType = useCallback(
    (id: string) => {
      if (currentUser?.role !== 'admin') return;
      setState((prev) => ({
        ...prev,
        phatSinhTypes: prev.phatSinhTypes.filter((t) => t.id !== id),
        auditLogs: pushLog(prev, 'delete', 'hssv_phat_sinh_type', id),
      }));
    },
    [currentUser]
  );

  const upsertReasonConfig = useCallback(
    (item: ReasonItemConfig) => {
      if (currentUser?.role !== 'admin') return;
      setState((prev) => {
        const exists = prev.reasonConfigs.some((r) => r.id === item.id);
        return {
          ...prev,
          reasonConfigs: exists
            ? prev.reasonConfigs.map((r) => (r.id === item.id ? item : r))
            : [...prev.reasonConfigs, item],
          auditLogs: pushLog(prev, exists ? 'update' : 'create', 'hssv_reason_config', item.label),
        };
      });
    },
    [currentUser]
  );

  const deleteReasonConfig = useCallback(
    (id: string) => {
      if (currentUser?.role !== 'admin') return;
      setState((prev) => ({
        ...prev,
        reasonConfigs: prev.reasonConfigs.filter((r) => r.id !== id),
        auditLogs: pushLog(prev, 'delete', 'hssv_reason_config', id),
      }));
    },
    [currentUser]
  );

  const upsertDonViAndAssignment = useCallback(
    (dv: DonVi, chuyenQuanId: string | null, originalMaDonVi?: string) => {
      if (currentUser?.role !== 'admin') {
        return { ok: false, error: 'Chỉ Admin được thêm/sửa đơn vị.' };
      }
      const targetKey = originalMaDonVi ?? dv.maDonVi;
      if (originalMaDonVi && originalMaDonVi !== dv.maDonVi) {
        if (state.donVis.some((d) => d.maDonVi === dv.maDonVi)) {
          return { ok: false, error: `Mã đơn vị cũ "${dv.maDonVi}" đã tồn tại trong danh mục.` };
        }
      }

      setState((prev) => {
        const dvExists = prev.donVis.some((d) => d.maDonVi === targetKey);
        const donVis = dvExists
          ? prev.donVis.map((d) => (d.maDonVi === targetKey ? dv : d))
          : [...prev.donVis, dv];

        const cqProfile = chuyenQuanId
          ? prev.accounts.find((a) => a.profile.id === chuyenQuanId)?.profile
          : undefined;

        // Chuyên quản đơn vị áp dụng chung, không phân biệt kỳ báo cáo
        const phanCongs = prev.phanCongs.filter(
          (p) => p.maDonVi !== targetKey && p.maDonVi !== dv.maDonVi
        );
        if (chuyenQuanId) {
          for (const ky of prev.kyBaoCaos) {
            phanCongs.push({
              id: `pc_${ky.id}_${dv.maDonVi}`,
              kyId: ky.id,
              maDonVi: dv.maDonVi,
              chuyenQuanId,
            });
          }
        }

        const updatedDonViKys = prev.donViKys.map((d) =>
          d.maDonVi === targetKey
            ? {
                ...d,
                maDonVi: dv.maDonVi,
                maDonViMoi: dv.maDonViMoi,
                tenDonVi: dv.tenDonVi,
                chuyenQuanUsername: cqProfile?.username,
                d11Records:
                  targetKey !== dv.maDonVi
                    ? d.d11Records.map((r) => ({ ...r, maDonVi: dv.maDonVi }))
                    : d.d11Records,
              }
            : d
        );

        const dvkExists = updatedDonViKys.some(
          (d) => d.ky.id === activeKy.id && d.maDonVi === dv.maDonVi
        );
        const donViKys = dvkExists
          ? updatedDonViKys
          : [
              ...updatedDonViKys,
              {
                ky: activeKy,
                maDonVi: dv.maDonVi,
                maDonViMoi: dv.maDonViMoi,
                tenDonVi: dv.tenDonVi,
                chuyenQuanUsername: cqProfile?.username,
                csskbdThang: Array<boolean>(12).fill(false),
                tyLeCsskbd: 0.05,
                csskbdTreEmNoiTinh: 0,
                csskbdTreEmNgoaiTinh: 0,
                csskbdKhacNoiTinh: 0,
                csskbdKhacNgoaiTinh: 0,
                csskbdDaChi: 0,
                thuLaoDaChi: 0,
                thuLaoDieuChinh: 0,
                trangThai: 'draft' as WorkflowStatus,
                cums: [],
                slNamTruoc: [],
                d11Records: [],
                c12Imports: [],
              },
            ];

        return {
          ...prev,
          donVis,
          phanCongs,
          donViKys,
          auditLogs: pushLog(prev, dvExists ? 'update' : 'create', 'core_don_vi', dv.maDonVi),
        };
      });
      return { ok: true };
    },
    [currentUser, activeKy, state.donVis]
  );

  const deleteDonVi = useCallback(
    (maDonVi: string) => {
      if (currentUser?.role !== 'admin') {
        return { ok: false, error: 'Chỉ Admin được xóa đơn vị.' };
      }
      const target = state.donVis.find((d) => d.maDonVi === maDonVi);
      if (!target) {
        return { ok: false, error: `Không tìm thấy đơn vị "${maDonVi}".` };
      }
      const kyLockedIds = new Set(
        state.kyBaoCaos.filter((k) => k.trangThai === 'locked').map((k) => k.id)
      );
      const lockedRecords = state.donViKys.filter(
        (d) =>
          d.maDonVi === maDonVi &&
          (d.trangThai === 'locked' || kyLockedIds.has(d.ky.id))
      );
      if (lockedRecords.length > 0) {
        const years = Array.from(new Set(lockedRecords.map((r) => r.ky.namHienTai)))
          .sort((a, b) => a - b)
          .join(', ');
        return {
          ok: false,
          error: `Đơn vị "${maDonVi}" đang khóa số liệu tại Kỳ báo cáo năm ${years}. Hãy mở khóa trước khi xóa.`,
        };
      }

      setState((prev) => ({
        ...prev,
        donVis: prev.donVis.filter((d) => d.maDonVi !== maDonVi),
        phanCongs: prev.phanCongs.filter((p) => p.maDonVi !== maDonVi),
        donViKys: prev.donViKys.filter((d) => d.maDonVi !== maDonVi),
        auditLogs: pushLog(
          prev,
          'delete',
          'core_don_vi',
          maDonVi,
          `Xóa đơn vị ${target.tenDonVi}`
        ),
      }));
      return { ok: true };
    },
    [currentUser, state.donVis, state.kyBaoCaos, state.donViKys]
  );

  const mutateActiveUnit = useCallback(
    (
      maDonVi: string,
      updater: (u: DonViKyInput) => DonViKyInput,
      action: PersistedAppState['auditLogs'][number]['action'] = 'update',
      reason?: string
    ) => {
      if (!canEditUnit(maDonVi)) return;
      setState((prev) => ({
        ...prev,
        donViKys: prev.donViKys.map((d) =>
          d.ky.id === activeKy.id && d.maDonVi === maDonVi ? updater(d) : d
        ),
        auditLogs: pushLog(prev, action, 'hssv_don_vi_ky', maDonVi, reason),
      }));
    },
    [canEditUnit, activeKy.id]
  );

  const upsertCum = useCallback(
    (maDonVi: string, cum: CumDoiChieuInput) => {
      mutateActiveUnit(
        maDonVi,
        (u) => {
          const exists = u.cums.some((c) => c.id === cum.id);
          return {
            ...u,
            cums: exists
              ? u.cums.map((c) => (c.id === cum.id ? cum : c))
              : [...u.cums, cum],
          };
        },
        cum.isOverride ? 'override' : 'update',
        cum.isOverride ? cum.overrideReason : `Cập nhật cụm #${cum.stt}`
      );
    },
    [mutateActiveUnit]
  );

  const deleteCum = useCallback(
    (maDonVi: string, cumId: string) => {
      mutateActiveUnit(
        maDonVi,
        (u) => ({
          ...u,
          cums: u.cums
            .filter((c) => c.id !== cumId)
            .map((c, idx) => ({ ...c, stt: idx + 1 })),
        }),
        'delete',
        `Xóa cụm ${cumId}`
      );
    },
    [mutateActiveUnit]
  );

  const moveCum = useCallback(
    (maDonVi: string, cumId: string, direction: 'up' | 'down') => {
      mutateActiveUnit(
        maDonVi,
        (u) => {
          const idx = u.cums.findIndex((c) => c.id === cumId);
          if (idx === -1) return u;
          const targetIdx = direction === 'up' ? idx - 1 : idx + 1;
          if (targetIdx < 0 || targetIdx >= u.cums.length) return u;
          const next = [...u.cums];
          const cur = next[idx];
          const tgt = next[targetIdx];
          if (!cur || !tgt) return u;
          next[idx] = tgt;
          next[targetIdx] = cur;
          return {
            ...u,
            cums: next.map((c, i) => ({ ...c, stt: i + 1 })),
          };
        },
        'update',
        `Sắp xếp vị trí đợt (${direction === 'up' ? 'lên' : 'xuống'})`
      );
    },
    [mutateActiveUnit]
  );

  const moveUncToCum = useCallback(
    (maDonVi: string, fromCumId: string, uncId: string, toCumId: string) => {
      if (fromCumId === toCumId) return;
      mutateActiveUnit(
        maDonVi,
        (u) => {
          const fromCum = u.cums.find((c) => c.id === fromCumId);
          const toCum = u.cums.find((c) => c.id === toCumId);
          if (!fromCum || !toCum) return u;
          const unc = fromCum.uncs.find((x) => x.id === uncId);
          if (!unc) return u;
          return {
            ...u,
            cums: u.cums.map((c) =>
              c.id === fromCumId
                ? { ...c, uncs: c.uncs.filter((x) => x.id !== uncId) }
                : c.id === toCumId
                  ? { ...c, uncs: [...c.uncs, unc] }
                  : c
            ),
          };
        },
        'update',
        'Chuyển chứng từ UNC giữa các đợt'
      );
    },
    [mutateActiveUnit]
  );

  const moveUncsToCum = useCallback(
    (
      maDonVi: string,
      items: Array<{ fromCumId: string; uncId: string }>,
      toCumId: string
    ) => {
      const seen = new Set<string>();
      const filtered: Array<{ fromCumId: string; uncId: string }> = [];
      for (const item of items) {
        if (item.fromCumId === toCumId) continue;
        const key = `${item.fromCumId}__${item.uncId}`;
        if (seen.has(key)) continue;
        seen.add(key);
        filtered.push(item);
      }
      if (filtered.length === 0) return;

      mutateActiveUnit(
        maDonVi,
        (u) => {
          const toCum = u.cums.find((c) => c.id === toCumId);
          if (!toCum) return u;

          const movedUncs: UncInput[] = [];
          const removedIdsByCum = new Map<string, Set<string>>();

          for (const item of filtered) {
            const fromCum = u.cums.find((c) => c.id === item.fromCumId);
            if (!fromCum) continue;
            const unc = fromCum.uncs.find((x) => x.id === item.uncId);
            if (!unc) continue;
            movedUncs.push(unc);
            let removedSet = removedIdsByCum.get(item.fromCumId);
            if (!removedSet) {
              removedSet = new Set<string>();
              removedIdsByCum.set(item.fromCumId, removedSet);
            }
            removedSet.add(item.uncId);
          }

          if (movedUncs.length === 0) return u;

          return {
            ...u,
            cums: u.cums.map((c) => {
              if (c.id === toCumId) {
                return { ...c, uncs: [...c.uncs, ...movedUncs] };
              }
              const removedSet = removedIdsByCum.get(c.id);
              if (removedSet) {
                return { ...c, uncs: c.uncs.filter((x) => !removedSet.has(x.id)) };
              }
              return c;
            }),
          };
        },
        'update',
        `Chuyển ${filtered.length} chứng từ UNC giữa các đợt`
      );
    },
    [mutateActiveUnit]
  );

  const movePhatSinhToCum = useCallback(
    (maDonVi: string, fromCumId: string, psId: string, toCumId: string) => {
      if (fromCumId === toCumId) return;
      mutateActiveUnit(
        maDonVi,
        (u) => {
          const fromCum = u.cums.find((c) => c.id === fromCumId);
          const toCum = u.cums.find((c) => c.id === toCumId);
          if (!fromCum || !toCum) return u;
          const ps = fromCum.phatSinhs.find((x) => x.id === psId);
          if (!ps) return u;
          return {
            ...u,
            cums: u.cums.map((c) =>
              c.id === fromCumId
                ? { ...c, phatSinhs: c.phatSinhs.filter((x) => x.id !== psId) }
                : c.id === toCumId
                  ? { ...c, phatSinhs: [...c.phatSinhs, { ...ps, cumId: toCumId }] }
                  : c
            ),
          };
        },
        'update',
        'Chuyển dòng phát sinh giữa các đợt'
      );
    },
    [mutateActiveUnit]
  );

  const appendImportedUncs = useCallback(
    (maDonVi: string, uncs: Array<Omit<UncInput, 'id'>>) => {
      if (uncs.length === 0) return 0;
      const batchStamp = Date.now().toString(36);
      const createdUncs: UncInput[] = uncs.map((u, idx) => ({
        ...u,
        id: `unc_imp_${batchStamp}_${idx}`,
      }));
      mutateActiveUnit(
        maDonVi,
        (u) => {
          const specialIdx = u.cums.findIndex(
            (c) => (c.tenCum ?? '').trim().toLowerCase() === 'unc chưa gắn phát sinh'
          );
          if (specialIdx !== -1) {
            return {
              ...u,
              cums: u.cums.map((c, idx) =>
                idx === specialIdx ? { ...c, uncs: [...c.uncs, ...createdUncs] } : c
              ),
            };
          }
          const newCum: CumDoiChieuInput = {
            id: `cum_unc_${batchStamp}`,
            stt: u.cums.length + 1,
            tenCum: 'UNC chưa gắn phát sinh',
            uncs: createdUncs,
            phatSinhs: [],
          };
          return {
            ...u,
            cums: [...u.cums, newCum],
          };
        },
        'import',
        `Import ${uncs.length} chứng từ UNC vào đợt "UNC chưa gắn phát sinh"`
      );
      return createdUncs.length;
    },
    [mutateActiveUnit]
  );

  const appendImportedPhatSinhRows = useCallback(
    (
      maDonVi: string,
      rows: Array<Omit<PhatSinhInput, 'id' | 'cumId' | 'nguon'>>,
      options?: { groupMode?: ImportedPhatSinhGroupMode }
    ) => {
      if (rows.length === 0) return 0;
      const groupMode = options?.groupMode ?? 'default';
      mutateActiveUnit(
        maDonVi,
        (u) => ({
          ...u,
          cums: mergeImportedPhatSinhRowsIntoCums({
            existingCums: u.cums,
            rows,
            phatSinhTypes: state.phatSinhTypes,
            groupMode,
          }),
        }),
        'import',
        groupMode === 'bo_sung'
          ? `Import ${rows.length} dòng phát sinh bổ sung (DEN_THANG < Tháng PS)`
          : `Import ${rows.length} dòng phát sinh D03a-TS`
      );
      return rows.length;
    },
    [mutateActiveUnit, state.phatSinhTypes]
  );

  const replaceGiamHoanTraRecoveryRows = useCallback(
    (
      maDonVi: string,
      upgrades: ReadonlyArray<{
        cumId: string;
        oldPsIds: ReadonlyArray<string>;
        newRows: ReadonlyArray<Omit<PhatSinhInput, 'id' | 'cumId' | 'nguon'>>;
      }>
    ) => {
      if (upgrades.length === 0) return 0;
      const stamp = Date.now().toString(36);
      const upgradesByCum = new Map<string, typeof upgrades>();
      upgrades.forEach((up) => {
        const list = upgradesByCum.get(up.cumId) ?? [];
        upgradesByCum.set(up.cumId, [...list, up]);
      });

      mutateActiveUnit(
        maDonVi,
        (u) => ({
          ...u,
          cums: u.cums.map((c) => {
            const cumUpgrades = upgradesByCum.get(c.id);
            if (!cumUpgrades || cumUpgrades.length === 0) return c;
            let nextPs = [...c.phatSinhs];
            cumUpgrades.forEach((up, uIdx) => {
              const oldIdSet = new Set(up.oldPsIds);
              const firstIdx = nextPs.findIndex((p) => oldIdSet.has(p.id));
              if (firstIdx === -1) return;
              const prefix = nextPs.slice(0, firstIdx).filter((p) => !oldIdSet.has(p.id));
              const suffix = nextPs.slice(firstIdx).filter((p) => !oldIdSet.has(p.id));
              const inserted: PhatSinhInput[] = up.newRows.map((item, nIdx) => ({
                ...item,
                id: `ps_rec_${stamp}_${uIdx}_${nIdx}`,
                cumId: c.id,
                nguon: 'NAM_NAY',
              }));
              nextPs = [...prefix, ...inserted, ...suffix];
            });
            return { ...c, phatSinhs: nextPs };
          }),
        }),
        'update',
        `Cập nhật tách ${upgrades.length} đợt Giảm hoàn trả theo mức thù lao gốc`
      );
      return upgrades.length;
    },
    [mutateActiveUnit]
  );

  const updateCsskbdMonths = useCallback(
    (maDonVi: string, months: boolean[]) => {
      mutateActiveUnit(maDonVi, (u) => ({ ...u, csskbdThang: months }), 'update', 'Cập nhật tháng đủ ĐK CSSKBĐ');
    },
    [mutateActiveUnit]
  );

  const updateUnitManualFields = useCallback(
    (maDonVi: string, patch: Partial<DonViKyInput>) => {
      const isOverride =
        patch.overrideTongP !== undefined ||
        patch.overrideTongQ !== undefined ||
        patch.overrideTongDetail !== undefined;
      mutateActiveUnit(
        maDonVi,
        (u) => ({ ...u, ...patch }),
        isOverride ? 'override' : 'update',
        patch.overrideTongDetail?.reasonLabel ?? patch.overrideTongReason ?? 'Cập nhật thông số đơn vị'
      );
    },
    [mutateActiveUnit]
  );

  const updateD11Annotation = useCallback(
    (
      maDonVi: string,
      namPs: number,
      thangPs: number,
      dotPs: number,
      kind: 'only_d11' | 'ps_side',
      nguyenNhan: string,
      thuyetMinh?: string
    ) => {
      mutateActiveUnit(
        maDonVi,
        (u) => {
          if (kind === 'only_d11') {
            return {
              ...u,
              d11Records: u.d11Records.map((r) =>
                r.namPs === namPs && r.thangPs === thangPs && r.dotPs === dotPs
                  ? {
                      ...r,
                      nguyenNhanOnlyD11: nguyenNhan as NguyenNhanOnlyD11,
                      thuyetMinh,
                    }
                  : r
              ),
            };
          }
          const existing = u.d11GiaiTrinhPs ?? [];
          const matchIdx = existing.findIndex(
            (g) => g.namPs === namPs && g.thangPs === thangPs && g.dotPs === dotPs
          );
          const nextItem: D11GiaiTrinhPsInput = {
            namPs,
            thangPs,
            dotPs,
            nguyenNhan,
            thuyetMinh,
          };
          const nextList =
            matchIdx >= 0
              ? existing.map((g, i) => (i === matchIdx ? nextItem : g))
              : [...existing, nextItem];
          return { ...u, d11GiaiTrinhPs: nextList };
        },
        'update',
        `Giải trình D11 đợt ${namPs}.${thangPs}.${dotPs}`
      );
    },
    [mutateActiveUnit]
  );

  const toggleD11ChiTheoD11 = useCallback(
    (maDonVi: string, dotKey: string, useD11: boolean) => {
      mutateActiveUnit(
        maDonVi,
        (u) => {
          const cur = new Set(u.d11ChiTheoD11Keys ?? []);
          if (useD11) {
            cur.add(dotKey);
          } else {
            cur.delete(dotKey);
          }
          return { ...u, d11ChiTheoD11Keys: Array.from(cur) };
        },
        'update',
        `Chọn nguồn chi thù lao D11 đợt ${dotKey}: ${useD11 ? 'Theo D11a-TS' : 'Theo phát sinh'}`
      );
    },
    [mutateActiveUnit]
  );

  const transitionUnitStatus = useCallback(
    (maDonVi: string, nextStatus: WorkflowStatus, reason?: string) => {
      if (!currentUser) return;
      if (activeKy.trangThai === 'locked') return;
      if (currentUser.role === 'leader') return;
      if (currentUser.role === 'specialist') {
        if (nextStatus !== 'submitted' || !canEditUnit(maDonVi)) return;
      }

      const action =
        nextStatus === 'submitted'
          ? 'submit'
          : nextStatus === 'locked'
            ? 'lock'
            : 'unlock';

      setState((prev) => ({
        ...prev,
        donViKys: prev.donViKys.map((d) =>
          d.ky.id === activeKy.id && d.maDonVi === maDonVi
            ? { ...d, trangThai: nextStatus }
            : d
        ),
        auditLogs: pushLog(prev, action, 'hssv_don_vi_ky', maDonVi, reason),
      }));
    },
    [currentUser, canEditUnit, activeKy.id, activeKy.trangThai]
  );

  const bulkTransitionUnitStatus = useCallback(
    (
      maDonVis: ReadonlyArray<string>,
      nextStatus: 'draft' | 'locked',
      reason?: string
    ): number => {
      if (currentUser?.role !== 'admin') return 0;
      if (activeKy.trangThai === 'locked') return 0;

      const targetSet = new Set(maDonVis);
      if (targetSet.size === 0) return 0;

      const changedCodes = stateRef.current.donViKys
        .filter(
          (d) =>
            d.ky.id === activeKy.id &&
            targetSet.has(d.maDonVi) &&
            d.trangThai !== nextStatus
        )
        .map((d) => d.maDonVi);

      if (changedCodes.length === 0) return 0;

      const changedSet = new Set(changedCodes);
      const action = nextStatus === 'locked' ? 'lock' : 'unlock';
      const entityId =
        changedCodes.length <= 5
          ? changedCodes.join(', ')
          : `${changedCodes.length} đơn vị`;
      const logReason =
        reason ??
        (nextStatus === 'locked'
          ? `Admin chốt khóa hàng loạt (${changedCodes.length} đơn vị)`
          : `Admin mở khóa hàng loạt (${changedCodes.length} đơn vị)`);

      setState((prev) => ({
        ...prev,
        donViKys: prev.donViKys.map((d) =>
          d.ky.id === activeKy.id && changedSet.has(d.maDonVi)
            ? { ...d, trangThai: nextStatus }
            : d
        ),
        auditLogs: pushLog(prev, action, 'hssv_don_vi_ky', entityId, logReason),
      }));

      return changedCodes.length;
    },
    [currentUser, activeKy.id, activeKy.trangThai]
  );

  const applyLegacyImport = useCallback(
    (res: LegacyImportResult) => {
      if (currentUser?.role !== 'admin') return;
      setState((prev) => {
        const existingAccMap = new Map<string, LocalAccountRecord>();
        for (const a of prev.accounts) {
          existingAccMap.set(a.profile.username.toLowerCase(), a);
        }
        for (const p of res.profiles) {
          if (!existingAccMap.has(p.username.toLowerCase())) {
            existingAccMap.set(p.username.toLowerCase(), {
              profile: p,
              password: '123456',
            });
          }
        }

        const otherKys = prev.kyBaoCaos.filter((k) => k.id !== res.ky.id);
        const otherMucDongs = prev.mucDongs.filter((m) => m.kyId !== res.ky.id);
        const otherPhanCongs = prev.phanCongs.filter((p) => p.kyId !== res.ky.id);
        const otherDonViKys = prev.donViKys.filter((d) => d.ky.id !== res.ky.id);

        const donViMap = new Map<string, DonVi>();
        for (const d of prev.donVis) donViMap.set(d.maDonVi, d);
        for (const d of res.donVis) donViMap.set(d.maDonVi, d);

        return {
          ...prev,
          accounts: Array.from(existingAccMap.values()),
          kyBaoCaos: [...otherKys, res.ky],
          activeKyId: res.ky.id,
          donVis: Array.from(donViMap.values()),
          mucDongs: [...otherMucDongs, ...res.mucDongs],
          phanCongs: [...otherPhanCongs, ...res.phanCongs],
          donViKys: [...otherDonViKys, ...res.donViKys],
          auditLogs: pushLog(
            prev,
            'import',
            'hssv_legacy_workbook',
            res.ky.maKy,
            `Import file mẫu cũ: ${res.stats.unitCount} đơn vị, ${res.stats.psCount} dòng PS, ${res.stats.d11Count} D11`
          ),
        };
      });
    },
    [currentUser]
  );

  const applyStandardSlNamTruoc = useCallback(
    (byUnit: Map<string, PhatSinhInput[]>, targetKyId?: string) => {
      if (currentUser?.role !== 'admin') return 0;
      const kyTarget = targetKyId ?? activeKy.id;
      const targetKy = state.kyBaoCaos.find((k) => k.id === kyTarget);
      if (targetKy?.trangThai === 'locked') return 0;
      let count = 0;
      setState((prev) => ({
        ...prev,
        donViKys: prev.donViKys.map((d) => {
          if (d.ky.id !== kyTarget) return d;
          const rows = byUnit.get(d.maDonVi);
          if (!rows) return d;
          count += rows.length;
          return { ...d, slNamTruoc: rows };
        }),
        auditLogs: pushLog(prev, 'import', 'hssv_sl_nam_truoc', kyTarget, 'Import SL_NAMTRUOC chuẩn'),
      }));
      return count;
    },
    [currentUser, activeKy.id, state.kyBaoCaos]
  );

  const applyStandardD11 = useCallback(
    (
      byUnit: Map<string, D11RecordInput[]>,
      mode: 'merge' | 'replace_units' = 'merge',
      options?: { includeLockedUnits?: boolean }
    ) => {
      if (currentUser?.role !== 'admin' || activeKy.trangThai === 'locked') return 0;
      let count = 0;
      setState((prev) => ({
        ...prev,
        donViKys: prev.donViKys.map((d) => {
          if (d.ky.id !== activeKy.id) return d;
          if (d.trangThai === 'locked' && !options?.includeLockedUnits) return d;
          const incomingRows = byUnit.get(d.maDonVi);
          if (!incomingRows) return d;

          const nextRecords = mergeD11RecordsForUnit(d.d11Records, incomingRows, mode);
          count += incomingRows.length;
          return { ...d, d11Records: nextRecords };
        }),
        auditLogs: pushLog(
          prev,
          'import',
          'hssv_d11',
          activeKy.maKy,
          `${
            mode === 'replace_units'
              ? 'Import D11a-TS (thay thế theo đơn vị)'
              : 'Import D11a-TS (gộp & cập nhật)'
          }${options?.includeLockedUnits ? ' — ghi đè cả ĐV đã khóa' : ''}`
        ),
      }));
      return count;
    },
    [currentUser, activeKy.id, activeKy.maKy, activeKy.trangThai]
  );

  const applyStandardC12 = useCallback(
    (
      byUnit: Map<string, C12ImportInput[]>,
      options?: { includeLockedUnits?: boolean }
    ) => {
      if (currentUser?.role !== 'admin' || activeKy.trangThai === 'locked') return 0;
      let count = 0;
      setState((prev) => ({
        ...prev,
        donViKys: prev.donViKys.map((d) => {
          if (d.ky.id !== activeKy.id) return d;
          if (d.trangThai === 'locked' && !(options?.includeLockedUnits ?? true)) return d;
          const rows = byUnit.get(d.maDonVi);
          if (!rows) return d;
          count += rows.length;
          const merged = new Map<number, C12ImportInput>();
          for (const old of d.c12Imports) merged.set(old.thangKt, old);
          for (const nw of rows) merged.set(nw.thangKt, nw);
          return {
            ...d,
            c12Imports: Array.from(merged.values()),
          };
        }),
        auditLogs: pushLog(
          prev,
          'import',
          'hssv_c12_import',
          activeKy.maKy,
          `Import số dư C12-TS${options?.includeLockedUnits === false ? ' (bỏ qua ĐV đã khóa)' : ''}`
        ),
      }));
      return count;
    },
    [currentUser, activeKy.id, activeKy.maKy, activeKy.trangThai]
  );

  const applyStandardDaChi = useCallback(
    (byUnit: Map<string, { csskbdDaChi: number; thuLaoDaChi: number }>) => {
      if (currentUser?.role !== 'admin' || activeKy.trangThai === 'locked') return 0;
      let count = 0;
      setState((prev) => ({
        ...prev,
        donViKys: prev.donViKys.map((d) => {
          if (d.ky.id !== activeKy.id) return d;
          const item = byUnit.get(d.maDonVi);
          if (!item) return d;
          count++;
          return { ...d, csskbdDaChi: item.csskbdDaChi, thuLaoDaChi: item.thuLaoDaChi };
        }),
        auditLogs: pushLog(prev, 'import', 'hssv_don_vi_ky', activeKy.maKy, 'Import Đã chi CSSKBĐ & Thù lao'),
      }));
      return count;
    },
    [currentUser, activeKy.id, activeKy.maKy, activeKy.trangThai]
  );

  const applyStandardDaTrichCsskbd = useCallback(
    (byUnit: Map<string, number>) => {
      if (currentUser?.role !== 'admin' || activeKy.trangThai === 'locked') return 0;
      let count = 0;
      setState((prev) => ({
        ...prev,
        donViKys: prev.donViKys.map((d) => {
          if (d.ky.id !== activeKy.id) return d;
          const val = byUnit.get(d.maDonVi);
          if (val === undefined) return d;
          count++;
          return { ...d, csskbdDaChi: val };
        }),
        auditLogs: pushLog(prev, 'import', 'hssv_don_vi_ky', activeKy.maKy, 'Import CSSKBĐ đã trích'),
      }));
      return count;
    },
    [currentUser, activeKy.id, activeKy.maKy, activeKy.trangThai]
  );

  const applyStandardDaChiThuLao = useCallback(
    (byUnit: Map<string, number>) => {
      if (currentUser?.role !== 'admin' || activeKy.trangThai === 'locked') return 0;
      let count = 0;
      setState((prev) => ({
        ...prev,
        donViKys: prev.donViKys.map((d) => {
          if (d.ky.id !== activeKy.id) return d;
          const val = byUnit.get(d.maDonVi);
          if (val === undefined) return d;
          count++;
          return { ...d, thuLaoDaChi: val };
        }),
        auditLogs: pushLog(prev, 'import', 'hssv_don_vi_ky', activeKy.maKy, 'Import Thù lao đã chi'),
      }));
      return count;
    },
    [currentUser, activeKy.id, activeKy.maKy, activeKy.trangThai]
  );

  const updateUnitSlNamTruoc = useCallback(
    (maDonVi: string, rows: PhatSinhInput[]) => {
      if (currentUser?.role !== 'admin' || activeKy.trangThai === 'locked') return;
      setState((prev) => ({
        ...prev,
        donViKys: prev.donViKys.map((d) =>
          d.ky.id === activeKy.id && d.maDonVi === maDonVi ? { ...d, slNamTruoc: rows } : d
        ),
        auditLogs: pushLog(prev, 'update', 'hssv_sl_nam_truoc', maDonVi, 'Cập nhật thủ công SL năm trước'),
      }));
    },
    [currentUser, activeKy.id, activeKy.trangThai]
  );

  const updateUnitSlNamTruocAdjustment = useCallback(
    (maDonVi: string, patch: { dtY1: number; nsY1: number; lyDo?: string }) => {
      if (currentUser?.role !== 'admin' || activeKy.trangThai === 'locked') return;
      const dtY1 = Math.round(patch.dtY1);
      const nsY1 = Math.round(patch.nsY1);
      const lyDo = patch.lyDo?.trim() || undefined;
      setState((prev) => ({
        ...prev,
        donViKys: prev.donViKys.map((d) =>
          d.ky.id === activeKy.id && d.maDonVi === maDonVi
            ? {
                ...d,
                slNamTruocDieuChinhDtY1: dtY1,
                slNamTruocDieuChinhNsY1: nsY1,
                slNamTruocDieuChinhLyDo: dtY1 === 0 && nsY1 === 0 ? undefined : lyDo,
              }
            : d
        ),
        auditLogs: pushLog(
          prev,
          'update',
          'hssv_sl_nam_truoc_adj',
          maDonVi,
          `Điều chỉnh SL năm trước Y0->Y1 (ĐT: ${dtY1}, NS: ${nsY1})${lyDo ? ` - ${lyDo}` : ''}`
        ),
      }));
    },
    [currentUser, activeKy.id, activeKy.trangThai]
  );

  const updateUnitD11Records = useCallback(
    (maDonVi: string, rows: D11RecordInput[]) => {
      if (currentUser?.role !== 'admin' || activeKy.trangThai === 'locked') return;
      setState((prev) => ({
        ...prev,
        donViKys: prev.donViKys.map((d) =>
          d.ky.id === activeKy.id && d.maDonVi === maDonVi ? { ...d, d11Records: rows } : d
        ),
        auditLogs: pushLog(prev, 'update', 'hssv_d11', maDonVi, 'Cập nhật thủ công D11a-TS'),
      }));
    },
    [currentUser, activeKy.id, activeKy.trangThai]
  );

  const updateUnitC12Imports = useCallback(
    (maDonVi: string, rows: C12ImportInput[]) => {
      if (currentUser?.role !== 'admin' || activeKy.trangThai === 'locked') return;
      setState((prev) => ({
        ...prev,
        donViKys: prev.donViKys.map((d) =>
          d.ky.id === activeKy.id && d.maDonVi === maDonVi ? { ...d, c12Imports: rows } : d
        ),
        auditLogs: pushLog(prev, 'update', 'hssv_c12_import', maDonVi, 'Cập nhật thủ công số dư C12-TS'),
      }));
    },
    [currentUser, activeKy.id, activeKy.trangThai]
  );

  const clearImportTabData = useCallback(
    (
      tab:
        | 'sl_nam_truoc'
        | 'd11'
        | 'c12'
        | 'da_trich_csskbd'
        | 'da_chi_thu_lao'
        | 'dieu_chinh_nam_truoc',
      options?: { thangKt?: number }
    ) => {
      if (currentUser?.role !== 'admin' || activeKy.trangThai === 'locked') return;
      const reasonMap: Record<typeof tab, string> = {
        sl_nam_truoc: `Xóa toàn bộ SL năm trước kỳ báo cáo năm ${activeKy.namHienTai}`,
        d11: `Xóa toàn bộ dữ liệu D11a-TS kỳ báo cáo năm ${activeKy.namHienTai}`,
        c12: options?.thangKt
          ? `Xóa toàn bộ số dư C12-TS Tháng ${options.thangKt}/${activeKy.namHienTai}`
          : `Xóa toàn bộ số dư C12-TS kỳ báo cáo năm ${activeKy.namHienTai}`,
        da_trich_csskbd: `Xóa toàn bộ số liệu CSSKBĐ đã trích kỳ báo cáo năm ${activeKy.namHienTai}`,
        da_chi_thu_lao: `Xóa toàn bộ số liệu Thù lao đã chi kỳ báo cáo năm ${activeKy.namHienTai}`,
        dieu_chinh_nam_truoc: `Xóa toàn bộ điều chỉnh SL năm trước kỳ báo cáo năm ${activeKy.namHienTai}`,
      };
      setState((prev) => ({
        ...prev,
        donViKys: prev.donViKys.map((d) => {
          if (d.ky.id !== activeKy.id) return d;
          if (tab === 'sl_nam_truoc') return { ...d, slNamTruoc: [] };
          if (tab === 'd11') return { ...d, d11Records: [] };
          if (tab === 'c12') {
            return {
              ...d,
              c12Imports: options?.thangKt
                ? d.c12Imports.filter((c) => c.thangKt !== options.thangKt)
                : [],
            };
          }
          if (tab === 'da_trich_csskbd') return { ...d, csskbdDaChi: 0 };
          if (tab === 'da_chi_thu_lao') return { ...d, thuLaoDaChi: 0 };
          return {
            ...d,
            slNamTruocDieuChinhDtY1: 0,
            slNamTruocDieuChinhNsY1: 0,
            slNamTruocDieuChinhLyDo: undefined,
          };
        }),
        auditLogs: pushLog(prev, 'delete', `hssv_clear_${tab}`, activeKy.maKy, reasonMap[tab]),
      }));
    },
    [currentUser, activeKy.id, activeKy.namHienTai, activeKy.maKy, activeKy.trangThai]
  );

  const applyStandardUnits = useCallback(
    (
      rows: Array<{
        maDonVi: string;
        maDonViMoi?: string;
        tenDonVi: string;
        chuyenQuanUsername: string;
        trangThai: 'active' | 'merged' | 'dissolved';
        ghiChu?: string;
      }>
    ) => {
      if (currentUser?.role !== 'admin') return 0;
      setState((prev) => {
        const accounts = [...prev.accounts];
        const findOrCreateUser = (uname: string): string | null => {
          const clean = uname.trim();
          if (!clean) return null;
          const found = accounts.find(
            (a) => a.profile.username.toLowerCase() === clean.toLowerCase()
          );
          if (found) return found.profile.id;
          const id = `usr_${clean.toLowerCase()}`;
          accounts.push({
            profile: {
              id,
              username: clean,
              fullName: clean,
              role: 'specialist',
              mustChangePassword: true,
              isActive: true,
            },
            password: '123456',
          });
          return id;
        };

        const dvMap = new Map<string, DonVi>();
        for (const d of prev.donVis) dvMap.set(d.maDonVi, d);

        const pcMap = new Map<string, string>();
        for (const p of prev.phanCongs) {
          if (p.kyId === activeKy.id) pcMap.set(p.maDonVi, p.chuyenQuanId);
        }

        const dvkMap = new Map<string, DonViKyInput>();
        for (const d of prev.donViKys) {
          if (d.ky.id === activeKy.id) dvkMap.set(d.maDonVi, d);
        }

        for (const r of rows) {
          dvMap.set(r.maDonVi, {
            maDonVi: r.maDonVi,
            maDonViMoi: r.maDonViMoi,
            tenDonVi: r.tenDonVi,
            trangThai: r.trangThai,
            ghiChu: r.ghiChu,
          });
          const cqId = findOrCreateUser(r.chuyenQuanUsername);
          if (cqId) pcMap.set(r.maDonVi, cqId);

          const existingDvk = dvkMap.get(r.maDonVi);
          if (existingDvk) {
            dvkMap.set(r.maDonVi, {
              ...existingDvk,
              maDonViMoi: r.maDonViMoi,
              tenDonVi: r.tenDonVi,
              chuyenQuanUsername: r.chuyenQuanUsername || existingDvk.chuyenQuanUsername,
            });
          } else {
            dvkMap.set(r.maDonVi, {
              ky: activeKy,
              maDonVi: r.maDonVi,
              maDonViMoi: r.maDonViMoi,
              tenDonVi: r.tenDonVi,
              chuyenQuanUsername: r.chuyenQuanUsername || undefined,
              csskbdThang: Array<boolean>(12).fill(false),
              tyLeCsskbd: 0.05,
              csskbdTreEmNoiTinh: 0,
              csskbdTreEmNgoaiTinh: 0,
              csskbdKhacNoiTinh: 0,
              csskbdKhacNgoaiTinh: 0,
              csskbdDaChi: 0,
              thuLaoDaChi: 0,
              thuLaoDieuChinh: 0,
              trangThai: 'draft',
              cums: [],
              slNamTruoc: [],
              d11Records: [],
              c12Imports: [],
            });
          }
        }

        const nextPhanCongs = prev.phanCongs.filter(
          (p) => !rows.some((r) => r.maDonVi === p.maDonVi)
        );
        for (const [maDonVi, chuyenQuanId] of pcMap.entries()) {
          for (const ky of prev.kyBaoCaos) {
            nextPhanCongs.push({
              id: `pc_${ky.id}_${maDonVi}`,
              kyId: ky.id,
              maDonVi,
              chuyenQuanId,
            });
          }
        }

        const rowMap = new Map(rows.map((r) => [r.maDonVi, r]));
        const nextDvks = [
          ...prev.donViKys
            .filter((d) => d.ky.id !== activeKy.id)
            .map((d) => {
              const r = rowMap.get(d.maDonVi);
              return r
                ? {
                    ...d,
                    maDonViMoi: r.maDonViMoi,
                    tenDonVi: r.tenDonVi,
                    chuyenQuanUsername: r.chuyenQuanUsername || d.chuyenQuanUsername,
                  }
                : d;
            }),
          ...Array.from(dvkMap.values()),
        ];

        return {
          ...prev,
          accounts,
          donVis: Array.from(dvMap.values()),
          phanCongs: nextPhanCongs,
          donViKys: nextDvks,
          auditLogs: pushLog(prev, 'import', 'core_don_vi', activeKy.maKy, `Import ${rows.length} đơn vị`),
        };
      });
      return rows.length;
    },
    [currentUser, activeKy]
  );

  const restoreFullBackup = useCallback(
    (jsonText: string) => {
      if (currentUser?.role !== 'admin') return { ok: false, error: 'Chỉ Admin được khôi phục sao lưu.' };
      try {
        const parsed = JSON.parse(jsonText) as PersistedAppState;
        if (!parsed || parsed.version !== 1 || !Array.isArray(parsed.kyBaoCaos)) {
          return { ok: false, error: 'File sao lưu JSON không đúng định dạng.' };
        }
        setState(parsed);
        return { ok: true };
      } catch (e) {
        return { ok: false, error: (e as Error).message };
      }
    },
    [currentUser]
  );

  const resetDemoData = useCallback(() => {
    if (currentUser?.role !== 'admin') return;
    const fresh = createInitialSeedState();
    setState(fresh);
  }, [currentUser]);

  const value: AppStoreContextValue = {
    ready,
    cloudStatus,
    cloudError,
    sessionExpired,
    pendingSyncCount,
    lastSyncedAt,
    syncConflict,
    syncFromCloud,
    reauthenticateAndSync,
    resolveSyncConflict,
    refreshUnitFromCloud,
    state,
    currentUser,
    activeKy,
    activeMucDongs,
    activeDonViKys,
    unitSummaries,
    summaryMap,
    engineContext,
    login,
    logout,
    changePassword,
    switchTestUser,
    canEditUnit,
    updateSettings,
    createAccount,
    toggleAccountActive,
    resetAccountPassword,
    deleteAccount,
    updateAccountRole,
    setActiveKyId,
    createNextPeriod,
    updatePeriod,
    togglePeriodLock,
    deletePeriod,
    upsertMucDong,
    deleteMucDong,
    upsertThuLaoRule,
    deleteThuLaoRule,
    upsertThuLaoGroup,
    deleteThuLaoGroup,
    upsertUncType,
    deleteUncType,
    upsertPhatSinhType,
    deletePhatSinhType,
    upsertReasonConfig,
    deleteReasonConfig,
    upsertDonViAndAssignment,
    deleteDonVi,
    upsertCum,
    deleteCum,
    moveCum,
    moveUncToCum,
    moveUncsToCum,
    movePhatSinhToCum,
    appendImportedUncs,
    appendImportedPhatSinhRows,
    replaceGiamHoanTraRecoveryRows,
    updateCsskbdMonths,
    updateUnitManualFields,
    updateD11Annotation,
    toggleD11ChiTheoD11,
    transitionUnitStatus,
    bulkTransitionUnitStatus,
    applyLegacyImport,
    applyStandardSlNamTruoc,
    syncSlNamTruocFromSourceKy,
    applyStandardD11,
    applyStandardC12,
    applyStandardDaChi,
    applyStandardDaTrichCsskbd,
    applyStandardDaChiThuLao,
    updateUnitSlNamTruoc,
    updateUnitSlNamTruocAdjustment,
    updateUnitD11Records,
    updateUnitC12Imports,
    clearImportTabData,
    applyStandardUnits,
    restoreFullBackup,
    resetDemoData,
  };

  return React.createElement(AppStoreContext.Provider, { value }, children);
}

export function useAppStore(): AppStoreContextValue {
  const ctx = useContext(AppStoreContext);
  if (!ctx) {
    throw new Error('useAppStore phải được sử dụng bên trong AppStoreProvider.');
  }
  return ctx;
}

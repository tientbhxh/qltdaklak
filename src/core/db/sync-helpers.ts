export interface DirtyUnitEntry {
  dirtySince: string;
  baseUpdatedAt: string | null;
}

export interface PendingSyncQueue {
  configDirty: boolean;
  /** Map `${kyId}::${maDonVi}` -> metadata about local unsynced edits */
  dirtyUnits: Record<string, DirtyUnitEntry>;
  /** Keys `${kyId}::${maDonVi}` pending deletion on Cloud */
  deletedUnits: string[];
}

export interface CloudUnitMeta {
  kyId: string;
  maDonVi: string;
  updatedAt: string | null;
  updatedBy: string | null;
}

export interface UnitSyncConflictItem {
  key: string;
  kyId: string;
  maDonVi: string;
  tenDonVi: string;
  knownUpdatedAt: string | null;
  cloudUpdatedAt: string;
  cloudUpdatedBy: string | null;
}

export const EMPTY_PENDING_SYNC_QUEUE: PendingSyncQueue = {
  configDirty: false,
  dirtyUnits: {},
  deletedUnits: [],
};

const RETRY_DELAYS_MS = [5_000, 15_000, 30_000] as const;

export function makeUnitSyncKey(kyId: string, maDonVi: string): string {
  return `${kyId}::${maDonVi}`;
}

export function parseUnitSyncKey(
  key: string
): { kyId: string; maDonVi: string } | null {
  const sepIdx = key.indexOf('::');
  if (sepIdx <= 0 || sepIdx >= key.length - 2) return null;
  return {
    kyId: key.slice(0, sepIdx),
    maDonVi: key.slice(sepIdx + 2),
  };
}

export function normalizePendingSyncQueue(raw: unknown): PendingSyncQueue {
  if (!raw || typeof raw !== 'object') {
    return { configDirty: false, dirtyUnits: {}, deletedUnits: [] };
  }
  const obj = raw as Partial<PendingSyncQueue>;
  const dirtyUnits: Record<string, DirtyUnitEntry> = {};
  if (obj.dirtyUnits && typeof obj.dirtyUnits === 'object') {
    for (const [k, v] of Object.entries(obj.dirtyUnits)) {
      if (v && typeof v === 'object' && typeof v.dirtySince === 'string') {
        dirtyUnits[k] = {
          dirtySince: v.dirtySince,
          baseUpdatedAt: typeof v.baseUpdatedAt === 'string' ? v.baseUpdatedAt : null,
        };
      }
    }
  }
  const deletedUnits = Array.isArray(obj.deletedUnits)
    ? Array.from(new Set(obj.deletedUnits.filter((k): k is string => typeof k === 'string')))
    : [];
  return {
    configDirty: Boolean(obj.configDirty),
    dirtyUnits,
    deletedUnits,
  };
}

export function countPendingSyncItems(queue: PendingSyncQueue): number {
  return (
    Object.keys(queue.dirtyUnits).length +
    queue.deletedUnits.length +
    (queue.configDirty ? 1 : 0)
  );
}

/**
 * Exponential/stepped retry backoff: 5s -> 15s -> 30s (max 30s).
 */
export function getNextRetryDelayMs(attempt: number): number {
  if (!Number.isFinite(attempt) || attempt <= 0) return RETRY_DELAYS_MS[0];
  const idx = Math.min(Math.floor(attempt), RETRY_DELAYS_MS.length - 1);
  return RETRY_DELAYS_MS[idx] ?? 30_000;
}

function isCloudNewer(cloudUpdatedAt: string, knownUpdatedAt: string | null): boolean {
  if (!knownUpdatedAt) return true;
  const cloudTs = Date.parse(cloudUpdatedAt);
  const knownTs = Date.parse(knownUpdatedAt);
  if (!Number.isNaN(cloudTs) && !Number.isNaN(knownTs)) {
    return cloudTs > knownTs;
  }
  return cloudUpdatedAt > knownUpdatedAt;
}

/**
 * Compare local dirty unit keys against latest Cloud metadata (`updated_at`).
 * Any dirty unit whose Cloud `updated_at` is newer than the machine's last-known
 * `baseUpdatedAt` (or exists on Cloud when `knownUpdatedAt` is null) is returned as a conflict.
 */
export function detectUnitSyncConflicts(
  dirtyKeys: ReadonlyArray<string>,
  knownUpdatedAtLookup: (key: string) => string | null,
  cloudMetas: ReadonlyArray<CloudUnitMeta>,
  unitNameLookup: (kyId: string, maDonVi: string) => string
): UnitSyncConflictItem[] {
  const cloudByKey = new Map<string, CloudUnitMeta>();
  for (const meta of cloudMetas) {
    cloudByKey.set(makeUnitSyncKey(meta.kyId, meta.maDonVi), meta);
  }

  const conflicts: UnitSyncConflictItem[] = [];
  for (const key of dirtyKeys) {
    const cloudMeta = cloudByKey.get(key);
    if (!cloudMeta || !cloudMeta.updatedAt) continue;

    const knownUpdatedAt = knownUpdatedAtLookup(key);
    if (isCloudNewer(cloudMeta.updatedAt, knownUpdatedAt)) {
      conflicts.push({
        key,
        kyId: cloudMeta.kyId,
        maDonVi: cloudMeta.maDonVi,
        tenDonVi: unitNameLookup(cloudMeta.kyId, cloudMeta.maDonVi),
        knownUpdatedAt,
        cloudUpdatedAt: cloudMeta.updatedAt,
        cloudUpdatedBy: cloudMeta.updatedBy,
      });
    }
  }
  return conflicts;
}

/**
 * Merge Cloud unit list with local unsynced pending edits/deletions.
 * Clean units always adopt Cloud state; pending dirty units keep local edits;
 * pending deleted units are excluded until deleted on Cloud.
 */
export function mergePendingUnitsIntoCloudState<
  T extends { ky: { id: string }; maDonVi: string }
>(
  cloudDonViKys: ReadonlyArray<T>,
  localDonViKys: ReadonlyArray<T>,
  queue: PendingSyncQueue
): T[] {
  const deletedSet = new Set(queue.deletedUnits);
  const dirtyKeys = new Set(Object.keys(queue.dirtyUnits));

  const localByKey = new Map<string, T>();
  for (const u of localDonViKys) {
    localByKey.set(makeUnitSyncKey(u.ky.id, u.maDonVi), u);
  }

  const result: T[] = [];
  const seenKeys = new Set<string>();

  for (const cu of cloudDonViKys) {
    const key = makeUnitSyncKey(cu.ky.id, cu.maDonVi);
    if (deletedSet.has(key)) continue;
    seenKeys.add(key);
    if (dirtyKeys.has(key)) {
      const localUnit = localByKey.get(key);
      result.push(localUnit ?? cu);
    } else {
      result.push(cu);
    }
  }

  // Include newly created local dirty units that do not yet exist on Cloud
  for (const key of dirtyKeys) {
    if (seenKeys.has(key) || deletedSet.has(key)) continue;
    const localUnit = localByKey.get(key);
    if (localUnit) {
      result.push(localUnit);
      seenKeys.add(key);
    }
  }

  return result;
}

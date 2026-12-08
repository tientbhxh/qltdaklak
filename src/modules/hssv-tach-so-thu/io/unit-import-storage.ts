import { idbDelete, idbDeleteByPrefix, idbGet, idbSet } from '@core/db/local-idb';

export interface CachedPsTangGiamRow {
  rowNum: number;
  maDonVi: string;
  hoTen: string;
  soBhxh: string;
  mucLuongCu: number;
  mucLuongMoi: number;
  tuThangNam: string;
  denThangNam: string;
  ghiChuPs: string;
  namPs: number;
  thangPs: number;
  phuongAn: string;
  ngayPs: string; // YYYY-MM-DD
}

export interface CachedDstgRow {
  rowNum: number;
  maDonVi: string;
  hoTen: string;
  soBhxh: string;
  mucLuong: number;
  maQt: string;
  namPs: number;
  thangPs: number;
  dotPs: number;
  pa: string;
  tuThang: number;
  tuNam: number;
  soThang: number;
  hsdEndIdx: number;
  tyLeNsnn?: number;
}

export interface CachedD03aRow {
  sourceFile: string;
  rowNum: number;
  maDonVi: string;
  hoTen: string;
  soBhxh: string;
  mucLuong: number;
  tyLeNsnn: number | null;
  tuThang: number;
  tuNam: number;
  denThangD03a: number;
  denNamD03a: number;
  soThang: number;
  phuongAn: string;
  maQt: string;
  namPs: number;
  thangPs: number;
  dotPs: number;
  type: 'T' | 'G';
}

export interface UnitImportCacheData {
  updatedAt: string;
  psTangGiamFile?: string;
  psTangGiam: CachedPsTangGiamRow[];
  dstgThang12File?: string;
  dstgThang12: CachedDstgRow[];
  d03aFiles: string[];
  d03aRows: CachedD03aRow[];
}

export function createEmptyUnitImportCache(): UnitImportCacheData {
  return {
    updatedAt: '',
    psTangGiam: [],
    dstgThang12: [],
    d03aFiles: [],
    d03aRows: [],
  };
}

function cacheStorageKey(kyId: string, maDonVi: string): string {
  return `qltdaklak_unit_import_cache_v1_${kyId}_${maDonVi.trim().toUpperCase()}`;
}

export async function loadUnitImportCache(
  kyId: string,
  maDonVi: string
): Promise<UnitImportCacheData> {
  const saved = await idbGet<UnitImportCacheData>(cacheStorageKey(kyId, maDonVi));
  if (!saved) return createEmptyUnitImportCache();
  return {
    updatedAt: saved.updatedAt ?? '',
    psTangGiamFile: saved.psTangGiamFile,
    psTangGiam: Array.isArray(saved.psTangGiam) ? saved.psTangGiam : [],
    dstgThang12File: saved.dstgThang12File,
    dstgThang12: Array.isArray(saved.dstgThang12) ? saved.dstgThang12 : [],
    d03aFiles: Array.isArray(saved.d03aFiles) ? saved.d03aFiles : [],
    d03aRows: Array.isArray(saved.d03aRows) ? saved.d03aRows : [],
  };
}

export async function saveUnitImportCache(
  kyId: string,
  maDonVi: string,
  data: UnitImportCacheData
): Promise<void> {
  await idbSet(cacheStorageKey(kyId, maDonVi), {
    ...data,
    updatedAt: new Date().toISOString(),
  });
}

export async function clearUnitImportCacheSource(
  kyId: string,
  maDonVi: string,
  source: 'ps_tang_giam' | 'dstg_thang12' | 'd03a' | 'all'
): Promise<UnitImportCacheData> {
  if (source === 'all') {
    await idbDelete(cacheStorageKey(kyId, maDonVi));
    return createEmptyUnitImportCache();
  }
  const current = await loadUnitImportCache(kyId, maDonVi);
  const next: UnitImportCacheData = {
    ...current,
    updatedAt: new Date().toISOString(),
    ...(source === 'ps_tang_giam' ? { psTangGiamFile: undefined, psTangGiam: [] } : {}),
    ...(source === 'dstg_thang12' ? { dstgThang12File: undefined, dstgThang12: [] } : {}),
    ...(source === 'd03a' ? { d03aFiles: [], d03aRows: [] } : {}),
  };
  await idbSet(cacheStorageKey(kyId, maDonVi), next);
  return next;
}

export async function clearAllUnitImportCaches(): Promise<void> {
  await idbDeleteByPrefix('qltdaklak_unit_import_cache_v1_');
}

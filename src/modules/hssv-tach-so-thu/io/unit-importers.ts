import ExcelJS from 'exceljs';
import { loadExcelWorkbook } from '@core/io/excel-loader';
import {
  Decimal,
  parseSmartNumber,
  roundHalfAwayFromZero,
} from '@core/math/decimal';
import {
  fromMonthIndex,
  intervalLength,
  toMonthIndex,
} from '@core/math/month-index';
import type { MucDongConfig, PhatSinhTypeConfig, ThuLaoRuleConfig } from '@core/types';
import { normalizeDotPhatSinh } from '../engine/d11-reconcile';
import { partitionMucDongsByKy } from '../engine/muc-dong';
import {
  isGiamHoanTraDeducted,
  isPhatSinhGiamHoanTra,
  resolveThuLaoRule,
} from '../engine/row-calc';
import type { CumDoiChieuInput, DonViKyInput, LoaiUnc, PhatSinhInput, UncInput } from '../types';
import { normalizeLoaiUnc, parseSmartDate } from './smart-paste';
import { downloadWorkbookBuffer } from './standard-importers';
import type {
  CachedD03aRow,
  CachedDstgRow,
  CachedPsTangGiamRow,
} from './unit-import-storage';

export interface TargetUnitCodes {
  maDonVi: string;
  maDonViMoi?: string;
}

function readCell(cell: ExcelJS.Cell): unknown {
  const v = cell.value;
  if (v && typeof v === 'object' && 'result' in v) return (v as { result?: unknown }).result;
  if (v && typeof v === 'object' && 'richText' in v) {
    return (v as { richText: Array<{ text: string }> }).richText.map((r) => r.text).join('');
  }
  return v;
}

function toStr(v: unknown): string {
  return v === null || v === undefined ? '' : String(v).trim();
}

function stripVietnamese(input: string): string {
  return input
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D');
}

function normalizeHeaderKey(raw: string): string {
  return stripVietnamese(raw)
    .toLowerCase()
    .replace(/[^a-z0-9]/g, '');
}

function buildHeaderColMap(ws: ExcelJS.Worksheet): Map<string, number> {
  const map = new Map<string, number>();
  const row = ws.getRow(1);
  row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
    const key = normalizeHeaderKey(toStr(readCell(cell)));
    if (key && !map.has(key)) {
      map.set(key, colNumber);
    }
  });
  return map;
}

function findCol(colMap: Map<string, number>, ...aliases: string[]): number | undefined {
  for (const a of aliases) {
    const idx = colMap.get(normalizeHeaderKey(a));
    if (idx !== undefined) return idx;
  }
  return undefined;
}

function parseExcelNumber(v: unknown): number | null {
  if (v === null || v === undefined) return null;
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  const s = toStr(v);
  if (!s) return null;
  const parsed = parseSmartNumber(s);
  return Number.isFinite(parsed) ? parsed : null;
}

function parseExcelDate(v: unknown): string | null {
  if (v instanceof Date && !Number.isNaN(v.getTime())) {
    const y = v.getUTCFullYear();
    const m = String(v.getUTCMonth() + 1).padStart(2, '0');
    const d = String(v.getUTCDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }
  if (typeof v === 'number' && Number.isFinite(v) && v >= 20000 && v <= 90000) {
    return parseSmartDate(String(Math.trunc(v)));
  }
  return parseSmartDate(toStr(v));
}

export function parseYearMonthFlexible(v: unknown): { year: number; month: number } | null {
  if (v instanceof Date && !Number.isNaN(v.getTime())) {
    return { year: v.getUTCFullYear(), month: v.getUTCMonth() + 1 };
  }
  const s = toStr(v);
  if (!s) return null;

  const ym6 = /^(\d{4})(\d{2})$/.exec(s);
  if (ym6) {
    const year = Number(ym6[1]);
    const month = Number(ym6[2]);
    if (month >= 1 && month <= 12 && year >= 2000 && year <= 2100) {
      return { year, month };
    }
  }

  const mmyyyy = /^(\d{1,2})[/\-.](\d{4})$/.exec(s);
  if (mmyyyy) {
    const month = Number(mmyyyy[1]);
    const year = Number(mmyyyy[2]);
    if (month >= 1 && month <= 12 && year >= 2000 && year <= 2100) {
      return { year, month };
    }
  }

  const yyyymm = /^(\d{4})[/\-.](\d{1,2})$/.exec(s);
  if (yyyymm) {
    const year = Number(yyyymm[1]);
    const month = Number(yyyymm[2]);
    if (month >= 1 && month <= 12 && year >= 2000 && year <= 2100) {
      return { year, month };
    }
  }

  return null;
}

export function normalizeMaQt(raw: unknown): {
  maQt: string;
  namPs: number;
  thangPs: number;
  dotPs: number;
} | null {
  const s = toStr(raw);
  if (!s) return null;
  if (s.includes('.')) {
    try {
      const p = normalizeDotPhatSinh(s);
      return {
        maQt: `${p.namPs}${String(p.thangPs).padStart(2, '0')}${String(p.dotPs).padStart(6, '0')}`,
        namPs: p.namPs,
        thangPs: p.thangPs,
        dotPs: p.dotPs,
      };
    } catch {
      return null;
    }
  }
  if (!/^\d{7,}$/.test(s)) return null;
  const namPs = Number(s.slice(0, 4));
  const thangPs = Number(s.slice(4, 6));
  const dotPs = Number(s.slice(6));
  if (
    !Number.isInteger(namPs) ||
    namPs < 2000 ||
    namPs > 2100 ||
    !Number.isInteger(thangPs) ||
    thangPs < 1 ||
    thangPs > 12 ||
    !Number.isInteger(dotPs) ||
    dotPs < 1
  ) {
    return null;
  }
  return {
    maQt: `${namPs}${String(thangPs).padStart(2, '0')}${String(dotPs).padStart(6, '0')}`,
    namPs,
    thangPs,
    dotPs,
  };
}

function matchesTargetUnit(rawCode: string, target: TargetUnitCodes): boolean {
  const c = rawCode.trim().toUpperCase();
  if (!c) return false;
  if (c === target.maDonVi.trim().toUpperCase()) return true;
  const moi = (target.maDonViMoi ?? '').trim().toUpperCase();
  return Boolean(moi && c === moi);
}

function unitDisplayLabel(target: TargetUnitCodes): string {
  return target.maDonViMoi ? `${target.maDonViMoi} / ${target.maDonVi}` : target.maDonVi;
}

function resolveTargetUnitFromCols(
  rawOld: string,
  rawNew: string,
  rawSingle: string,
  hasDualCols: boolean,
  target: TargetUnitCodes
): { ok: boolean; displayCode: string; error?: string } {
  const oldCode = rawOld.trim().toUpperCase();
  const newCode = rawNew.trim().toUpperCase();
  const targetOld = target.maDonVi.trim().toUpperCase();
  const targetNew = (target.maDonViMoi ?? '').trim().toUpperCase();

  if (hasDualCols) {
    if (!oldCode && !newCode) {
      return { ok: false, displayCode: '', error: 'Thiếu Mã đơn vị cũ và Mã đơn vị mới' };
    }
    if (oldCode && oldCode !== targetOld) {
      return {
        ok: false,
        displayCode: newCode || oldCode,
        error: `Mã ĐV cũ "${oldCode}" không khớp đơn vị đang rà soát (${unitDisplayLabel(target)})`,
      };
    }
    if (newCode) {
      const matchedNew = targetNew ? newCode === targetNew : newCode === targetOld;
      if (!matchedNew) {
        return {
          ok: false,
          displayCode: newCode,
          error: `Mã ĐV mới "${newCode}" không khớp đơn vị đang rà soát (${unitDisplayLabel(target)})`,
        };
      }
    }
    return { ok: true, displayCode: newCode || oldCode };
  }

  const single = rawSingle.trim().toUpperCase();
  if (!single) {
    return { ok: false, displayCode: '', error: 'Thiếu Mã đơn vị' };
  }
  if (!matchesTargetUnit(single, target)) {
    return {
      ok: false,
      displayCode: single,
      error: `Mã đơn vị "${single}" không khớp đơn vị đang rà soát (${unitDisplayLabel(target)})`,
    };
  }
  return { ok: true, displayCode: single };
}

export function formatYmCode(year: number, month: number): string {
  return `${year}${String(month).padStart(2, '0')}`;
}

export function formatYmDisplay(year: number, month: number): string {
  return `${String(month).padStart(2, '0')}/${year}`;
}

// =====================================================================
// 1. CHỨNG TỪ UNC (7. UNC.xlsx)
// =====================================================================

export interface ReconciledUncRow {
  rowNum: number;
  soUnc: string;
  ngayUnc: string; // YYYY-MM-DD (or raw on error)
  maDonViFile: string;
  soTienUnc: number;
  loaiUnc: LoaiUnc;
  status: 'new' | 'duplicate' | 'error';
  messages: string[];
}

export interface UnitUncImportResult {
  fileError?: string;
  rows: ReconciledUncRow[];
  stats: {
    total: number;
    newCount: number;
    duplicateCount: number;
    errorCount: number;
  };
}

const ALLOWED_UNC_TYPES = new Set<LoaiUnc>(['Thu', 'Thoái thu', 'Trả thừa']);

function makeUncSignature(u: {
  soUnc?: string;
  ngayUnc: string;
  soTienUnc: number;
  loaiUnc: string;
}): string {
  const normType = normalizeLoaiUnc(u.loaiUnc) ?? u.loaiUnc.trim();
  return `${(u.soUnc ?? '').trim()}__${u.ngayUnc.trim()}__${Math.round(u.soTienUnc)}__${normType}`;
}

export async function parseAndReconcileUnitUncFile(
  buffer: ArrayBuffer,
  targetUnit: TargetUnitCodes,
  existingUncs: ReadonlyArray<UncInput>
): Promise<UnitUncImportResult> {
  const wb = await loadExcelWorkbook(buffer);
  const ws = wb.worksheets[0];
  if (!ws || ws.rowCount < 1) {
    return {
      fileError: 'File Excel trống hoặc không tìm thấy trang tính dữ liệu.',
      rows: [],
      stats: { total: 0, newCount: 0, duplicateCount: 0, errorCount: 0 },
    };
  }

  const colMap = buildHeaderColMap(ws);
  const colSoUnc = findCol(colMap, 'Số UNC', 'so_unc');
  const colNgayUnc = findCol(colMap, 'Ngày UNC', 'ngay_unc');
  const colMaDvCu = findCol(colMap, 'Mã đơn vị cũ', 'ma_don_vi_cu');
  const colMaDvMoi = findCol(colMap, 'Mã đơn vị mới', 'ma_don_vi_moi');
  const hasDualUnitCols = Boolean(colMaDvCu && colMaDvMoi);
  const colMaDvSingle = !hasDualUnitCols
    ? findCol(colMap, 'Mã đơn vị mới', 'Mã đơn vị cũ', 'Mã đơn vị', 'ma_don_vi')
    : undefined;
  const colSoTien = findCol(colMap, 'Số tiền', 'Số tiền UNC', 'so_tien');
  const colLoaiUnc = findCol(colMap, 'Loại UNC', 'loai_unc');

  if (!colSoUnc || !colNgayUnc || (!hasDualUnitCols && !colMaDvSingle) || !colSoTien || !colLoaiUnc) {
    return {
      fileError:
        'Cấu trúc cột dòng 1 không khớp mẫu "7. UNC.xlsx" (6 cột: Số UNC | Ngày UNC | Mã đơn vị cũ | Mã đơn vị mới | Số tiền | Loại UNC).',
      rows: [],
      stats: { total: 0, newCount: 0, duplicateCount: 0, errorCount: 0 },
    };
  }

  const existingSigs = new Set(existingUncs.map(makeUncSignature));
  const seenFileSigs = new Map<string, number>();
  const rows: ReconciledUncRow[] = [];

  for (let r = 2; r <= ws.rowCount; r++) {
    const soUncCell = ws.getCell(r, colSoUnc);
    const soUnc = (soUncCell.text ? soUncCell.text : toStr(readCell(soUncCell))).trim();
    const rawNgay = readCell(ws.getCell(r, colNgayUnc));
    const rawOld = colMaDvCu ? toStr(readCell(ws.getCell(r, colMaDvCu))) : '';
    const rawNew = colMaDvMoi ? toStr(readCell(ws.getCell(r, colMaDvMoi))) : '';
    const rawSingle = colMaDvSingle ? toStr(readCell(ws.getCell(r, colMaDvSingle))) : '';
    const rawTien = readCell(ws.getCell(r, colSoTien));
    const rawLoai = toStr(readCell(ws.getCell(r, colLoaiUnc)));

    if (
      !soUnc &&
      !rawOld &&
      !rawNew &&
      !rawSingle &&
      toStr(rawNgay) === '' &&
      toStr(rawTien) === '' &&
      !rawLoai
    ) {
      continue;
    }

    const errors: string[] = [];

    if (!soUnc) errors.push('Thiếu Số UNC');

    const ngayUnc = parseExcelDate(rawNgay);
    if (!ngayUnc) errors.push(`Ngày UNC không đúng định dạng dd/mm/yyyy ("${toStr(rawNgay) || 'trống'}")`);

    const unitRes = resolveTargetUnitFromCols(rawOld, rawNew, rawSingle, hasDualUnitCols, targetUnit);
    const maDonViFile = unitRes.displayCode;
    if (!unitRes.ok && unitRes.error) {
      errors.push(unitRes.error);
    }

    const mappedLoai = normalizeLoaiUnc(rawLoai);
    if (!mappedLoai || !ALLOWED_UNC_TYPES.has(mappedLoai)) {
      errors.push('Loại UNC chỉ được phép là Thu, Thoái thu hoặc Trả thừa');
    }

    const parsedAmount = parseExcelNumber(rawTien);
    const soTienUnc = parsedAmount !== null ? Math.round(parsedAmount) : 0;
    if (parsedAmount === null) {
      errors.push('Số tiền không hợp lệ');
    } else if (mappedLoai === 'Thu' && soTienUnc <= 0) {
      errors.push('Loại UNC là Thu thì số tiền phải > 0');
    } else if ((mappedLoai === 'Thoái thu' || mappedLoai === 'Trả thừa') && soTienUnc >= 0) {
      errors.push(`Loại UNC là ${mappedLoai} thì số tiền phải < 0`);
    }

    let status: ReconciledUncRow['status'] = 'new';
    const messages = [...errors];

    if (errors.length === 0 && ngayUnc && mappedLoai) {
      const sig = makeUncSignature({ soUnc, ngayUnc, soTienUnc, loaiUnc: mappedLoai });
      if (existingSigs.has(sig)) {
        status = 'duplicate';
        messages.push('Đã tồn tại UNC trùng khớp toàn bộ thông tin trên Bảng đối chiếu');
      } else if (seenFileSigs.has(sig)) {
        status = 'duplicate';
        messages.push(`Trùng toàn bộ thông tin với dòng ${seenFileSigs.get(sig)} trong file`);
      } else {
        seenFileSigs.set(sig, r);
      }
    } else {
      status = 'error';
    }

    rows.push({
      rowNum: r,
      soUnc,
      ngayUnc: ngayUnc ?? toStr(rawNgay),
      maDonViFile,
      soTienUnc,
      loaiUnc: mappedLoai ?? rawLoai,
      status,
      messages,
    });
  }

  let newCount = 0;
  let duplicateCount = 0;
  let errorCount = 0;
  for (const row of rows) {
    if (row.status === 'new') newCount++;
    else if (row.status === 'duplicate') duplicateCount++;
    else errorCount++;
  }

  return {
    rows,
    stats: {
      total: rows.length,
      newCount,
      duplicateCount,
      errorCount,
    },
  };
}

// =====================================================================
// 2. PHÁT SINH TĂNG, GIẢM (8. PS tang giam.xlsx)
// =====================================================================

export interface ParseCachedSourceResult<T> {
  fileError?: string;
  rows: T[];
  rowErrors: string[];
}

function parseGhiChuPsField(raw: string): {
  namPs: number;
  thangPs: number;
  phuongAn: string;
} | null {
  const s = raw.trim();
  if (s.length >= 10) {
    const nam = Number(s.slice(0, 4));
    const thang = Number(s.slice(4, 6));
    const paExact = s.slice(8, 10).trim().toUpperCase();
    if (
      Number.isInteger(nam) &&
      nam >= 2000 &&
      nam <= 2100 &&
      Number.isInteger(thang) &&
      thang >= 1 &&
      thang <= 12 &&
      /^[A-Z0-9]{2}$/.test(paExact)
    ) {
      return { namPs: nam, thangPs: thang, phuongAn: paExact };
    }
  }
  const match = /^(\d{4})(\d{2})[^A-Za-z0-9]*([A-Za-z0-9]{2})/.exec(s);
  if (match) {
    const nam = Number(match[1]);
    const thang = Number(match[2]);
    const phuongAn = match[3]!.toUpperCase();
    if (thang >= 1 && thang <= 12 && nam >= 2000 && nam <= 2100) {
      return { namPs: nam, thangPs: thang, phuongAn };
    }
  }
  return null;
}

export async function parseUnitPsTangGiamFile(
  buffer: ArrayBuffer,
  targetUnit: TargetUnitCodes
): Promise<ParseCachedSourceResult<CachedPsTangGiamRow>> {
  const wb = await loadExcelWorkbook(buffer);
  const ws = wb.worksheets[0];
  if (!ws || ws.rowCount < 1) {
    return { fileError: 'File Excel trống hoặc không tìm thấy trang tính dữ liệu.', rows: [], rowErrors: [] };
  }

  const colMap = buildHeaderColMap(ws);
  const colMaDvCu = findCol(colMap, 'Mã đơn vị cũ', 'ma_don_vi_cu');
  const colMaDvMoi = findCol(colMap, 'Mã đơn vị mới', 'ma_don_vi_moi');
  const hasDualUnitCols = Boolean(colMaDvCu && colMaDvMoi);
  const colMaDvSingle = !hasDualUnitCols
    ? findCol(colMap, 'Mã đơn vị', 'Mã đơn vị mới', 'Mã đơn vị cũ')
    : undefined;
  const colHoTen = findCol(colMap, 'Họ tên', 'Họ và tên');
  const colSoBhxh = findCol(colMap, 'Mã số BHXH');
  const colLuongCu = findCol(colMap, 'Mức lương cũ');
  const colLuongMoi = findCol(colMap, 'Mức lương mới');
  const colTuThang = findCol(colMap, 'Từ tháng năm');
  const colDenThang = findCol(colMap, 'Đến tháng năm');
  const colGhiChuPs = findCol(colMap, 'Ghi chú PS');
  const colNgayPs = findCol(colMap, 'Ngày PS');

  if (
    (!hasDualUnitCols && !colMaDvSingle) ||
    !colSoBhxh ||
    !colLuongCu ||
    !colLuongMoi ||
    !colGhiChuPs ||
    !colNgayPs
  ) {
    return {
      fileError:
        'Cấu trúc cột dòng 1 không khớp mẫu "8. PS tang giam.xlsx" (Mã đơn vị cũ | Mã đơn vị mới | Họ tên | Mã số BHXH | Mức lương cũ | Mức lương mới | Từ tháng năm | Đến tháng năm | Ghi chú PS | Ngày PS).',
      rows: [],
      rowErrors: [],
    };
  }

  const rows: CachedPsTangGiamRow[] = [];
  const rowErrors: string[] = [];

  for (let r = 2; r <= ws.rowCount; r++) {
    const rawOld = colMaDvCu ? toStr(readCell(ws.getCell(r, colMaDvCu))) : '';
    const rawNew = colMaDvMoi ? toStr(readCell(ws.getCell(r, colMaDvMoi))) : '';
    const rawSingle = colMaDvSingle ? toStr(readCell(ws.getCell(r, colMaDvSingle))) : '';
    const hoTen = colHoTen ? toStr(readCell(ws.getCell(r, colHoTen))) : '';
    const soBhxh = toStr(readCell(ws.getCell(r, colSoBhxh)));
    const ghiChuPs = toStr(readCell(ws.getCell(r, colGhiChuPs)));
    const rawNgayPs = readCell(ws.getCell(r, colNgayPs));

    if (!rawOld && !rawNew && !rawSingle && !soBhxh && !ghiChuPs) continue;

    const unitRes = resolveTargetUnitFromCols(rawOld, rawNew, rawSingle, hasDualUnitCols, targetUnit);
    const maDonVi = unitRes.displayCode;
    if (!unitRes.ok) {
      rowErrors.push(`Dòng ${r}: ${unitRes.error ?? 'Mã đơn vị không hợp lệ'}.`);
      continue;
    }
    if (!soBhxh) {
      rowErrors.push(`Dòng ${r}: Thiếu Mã số BHXH.`);
      continue;
    }
    const parsedGc = parseGhiChuPsField(ghiChuPs);
    if (!parsedGc) {
      rowErrors.push(`Dòng ${r}: Không đọc được Năm/Tháng/Phương án từ Ghi chú PS ("${ghiChuPs}").`);
      continue;
    }
    const ngayPs = parseExcelDate(rawNgayPs);
    if (!ngayPs) {
      rowErrors.push(`Dòng ${r}: Ngày PS không đúng định dạng dd/mm/yyyy.`);
      continue;
    }

    const mucLuongCu = Math.round(parseExcelNumber(readCell(ws.getCell(r, colLuongCu))) ?? 0);
    const mucLuongMoi = Math.round(parseExcelNumber(readCell(ws.getCell(r, colLuongMoi))) ?? 0);
    const tuThangNam = colTuThang ? toStr(readCell(ws.getCell(r, colTuThang))) : '';
    const denThangNam = colDenThang ? toStr(readCell(ws.getCell(r, colDenThang))) : '';

    rows.push({
      rowNum: r,
      maDonVi,
      hoTen,
      soBhxh,
      mucLuongCu,
      mucLuongMoi,
      tuThangNam,
      denThangNam,
      ghiChuPs,
      namPs: parsedGc.namPs,
      thangPs: parsedGc.thangPs,
      phuongAn: parsedGc.phuongAn,
      ngayPs,
    });
  }

  return { rows, rowErrors };
}

// =====================================================================
// 3. DANH SÁCH THAM GIA THÁNG 12 NĂM TRƯỚC (9. DSTG thang 12 nam truoc.xlsx)
// =====================================================================

export async function parseUnitDstgThang12File(
  buffer: ArrayBuffer,
  targetUnit: TargetUnitCodes
): Promise<ParseCachedSourceResult<CachedDstgRow>> {
  const wb = await loadExcelWorkbook(buffer);
  const ws = wb.worksheets[0];
  if (!ws || ws.rowCount < 1) {
    return { fileError: 'File Excel trống hoặc không tìm thấy trang tính dữ liệu.', rows: [], rowErrors: [] };
  }

  const colMap = buildHeaderColMap(ws);
  const colMaDv = findCol(colMap, 'maDvi', 'MA_DON_VI', 'Mã đơn vị');
  const colSoBhxh = findCol(colMap, 'soBhxh', 'SO_SO_BHXH', 'Mã số BHXH');
  const colHoTen = findCol(colMap, 'hoTen', 'HO_VA_TEN');
  const colMucLuong = findCol(colMap, 'mucLuong', 'MUC_LUONG');
  const colMaQt = findCol(colMap, 'maQt', 'MA_QT');
  const colPa = findCol(colMap, 'pa', 'GHI_CHU');
  const colTuThang = findCol(colMap, 'tuThang', 'TU_THANG');
  const colSoThang = findCol(colMap, 'soThang', 'SO_THANG');
  const colTyLeNsnn = findCol(colMap, 'tyLeNsnn', 'TY_LE_NSNN');

  if (!colMaDv || !colSoBhxh || !colMucLuong || !colMaQt || !colTuThang || !colSoThang) {
    return {
      fileError:
        'Cấu trúc cột dòng 1 không khớp mẫu "9. DSTG thang 12 nam truoc.xlsx" (thiếu một trong các cột: maDvi, soBHXH, mucLuong, maQT, tuThang, soThang).',
      rows: [],
      rowErrors: [],
    };
  }

  const rows: CachedDstgRow[] = [];
  const rowErrors: string[] = [];

  for (let r = 2; r <= ws.rowCount; r++) {
    const maDonVi = toStr(readCell(ws.getCell(r, colMaDv))).toUpperCase();
    const soBhxh = toStr(readCell(ws.getCell(r, colSoBhxh)));
    const hoTen = colHoTen ? toStr(readCell(ws.getCell(r, colHoTen))) : '';

    if (!maDonVi && !soBhxh) continue;

    if (!matchesTargetUnit(maDonVi, targetUnit)) {
      rowErrors.push(`Dòng ${r}: Mã đơn vị "${maDonVi}" không khớp đơn vị ${unitDisplayLabel(targetUnit)}.`);
      continue;
    }
    if (!soBhxh) {
      rowErrors.push(`Dòng ${r}: Thiếu Mã số BHXH.`);
      continue;
    }

    const qt = normalizeMaQt(readCell(ws.getCell(r, colMaQt)));
    if (!qt) {
      rowErrors.push(`Dòng ${r}: Mã đợt phát sinh (maQT) không hợp lệ ("${toStr(readCell(ws.getCell(r, colMaQt)))}").`);
      continue;
    }

    const rawTuThang = readCell(ws.getCell(r, colTuThang));
    const rawSoThang = readCell(ws.getCell(r, colSoThang));
    const tuYm = parseYearMonthFlexible(rawTuThang);
    const soThangNum = parseExcelNumber(rawSoThang);
    const soThang = soThangNum !== null ? Math.trunc(soThangNum) : 0;
    if (!tuYm) {
      rowErrors.push(`Dòng ${r}: tuThang không hợp lệ ("${toStr(rawTuThang) || 'trống'}").`);
      continue;
    }
    if (soThang <= 0) {
      rowErrors.push(`Dòng ${r}: soThang phải > 0 ("${toStr(rawSoThang) || 'trống'}").`);
      continue;
    }

    const mucLuong = Math.round(parseExcelNumber(readCell(ws.getCell(r, colMucLuong))) ?? 0);
    const tyLeNsnnRaw = colTyLeNsnn ? parseExcelNumber(readCell(ws.getCell(r, colTyLeNsnn))) : null;
    const tyLeNsnn =
      tyLeNsnnRaw !== null
        ? tyLeNsnnRaw > 0 && tyLeNsnnRaw < 1
          ? tyLeNsnnRaw * 100
          : tyLeNsnnRaw
        : undefined;
    const hsdEndIdx = toMonthIndex(tuYm.year, tuYm.month) + soThang - 1;

    rows.push({
      rowNum: r,
      maDonVi,
      hoTen,
      soBhxh,
      mucLuong,
      maQt: qt.maQt,
      namPs: qt.namPs,
      thangPs: qt.thangPs,
      dotPs: qt.dotPs,
      pa: colPa ? toStr(readCell(ws.getCell(r, colPa))).toUpperCase() : '',
      tuThang: tuYm.month,
      tuNam: tuYm.year,
      soThang,
      hsdEndIdx,
      tyLeNsnn,
    });
  }

  return { rows, rowErrors };
}

// =====================================================================
// 4. DỮ LIỆU D03a-TS (10. D03a-TS.xlsx — hỗ trợ nhiều file)
// =====================================================================

export async function parseUnitD03aFiles(
  files: ReadonlyArray<{ name: string; buffer: ArrayBuffer }>,
  targetUnit: TargetUnitCodes
): Promise<ParseCachedSourceResult<CachedD03aRow>> {
  const allRows: CachedD03aRow[] = [];
  const allErrors: string[] = [];

  for (const file of files) {
    const wb = await loadExcelWorkbook(file.buffer);
    const ws = wb.worksheets[0];
    if (!ws || ws.rowCount < 1) {
      return {
        fileError: `File "${file.name}" trống hoặc không tìm thấy trang tính dữ liệu.`,
        rows: [],
        rowErrors: [],
      };
    }

    const colMap = buildHeaderColMap(ws);
    const colHoTen = findCol(colMap, 'HO_VA_TEN');
    const colSoBhxh = findCol(colMap, 'SO_SO_BHXH');
    const colMucLuong = findCol(colMap, 'MUC_LUONG');
    const colMaDv = findCol(colMap, 'MA_DON_VI');
    const colTyLeNsnn = findCol(colMap, 'TY_LE_NSNN');
    const colTuThang = findCol(colMap, 'TU_THANG');
    const colDenThang = findCol(colMap, 'DEN_THANG');
    const colSoThang = findCol(colMap, 'SO_THANG');
    const colGhiChu = findCol(colMap, 'GHI_CHU');
    const colMaQt = findCol(colMap, 'MA_QT');
    const colType = findCol(colMap, 'TYPE');

    if (
      !colSoBhxh ||
      !colMucLuong ||
      !colMaDv ||
      !colTyLeNsnn ||
      !colTuThang ||
      !colDenThang ||
      !colSoThang ||
      !colGhiChu ||
      !colMaQt ||
      !colType
    ) {
      return {
        fileError: `File "${file.name}" không khớp cấu trúc mẫu "10. D03a-TS.xlsx" (thiếu một trong các cột: SO_SO_BHXH, MUC_LUONG, MA_DON_VI, TY_LE_NSNN, TU_THANG, DEN_THANG, SO_THANG, GHI_CHU, MA_QT, TYPE).`,
        rows: [],
        rowErrors: [],
      };
    }

    for (let r = 2; r <= ws.rowCount; r++) {
      const maDonVi = toStr(readCell(ws.getCell(r, colMaDv))).toUpperCase();
      const soBhxh = toStr(readCell(ws.getCell(r, colSoBhxh)));
      const rawType = toStr(readCell(ws.getCell(r, colType))).toUpperCase();
      if (!maDonVi && !soBhxh && !rawType) continue;

      if (!matchesTargetUnit(maDonVi, targetUnit)) {
        allErrors.push(
          `${file.name} (dòng ${r}): Mã đơn vị "${maDonVi}" không khớp đơn vị ${unitDisplayLabel(targetUnit)}.`
        );
        continue;
      }
      if (!soBhxh) {
        allErrors.push(`${file.name} (dòng ${r}): Thiếu SO_SO_BHXH.`);
        continue;
      }
      if (rawType !== 'T' && rawType !== 'G') {
        allErrors.push(`${file.name} (dòng ${r}): TYPE chỉ chấp nhận "T" hoặc "G" (đang là "${rawType}").`);
        continue;
      }

      const qt = normalizeMaQt(readCell(ws.getCell(r, colMaQt)));
      if (!qt) {
        allErrors.push(
          `${file.name} (dòng ${r}): MA_QT không hợp lệ ("${toStr(readCell(ws.getCell(r, colMaQt)))}").`
        );
        continue;
      }

      const rawTu = readCell(ws.getCell(r, colTuThang));
      const rawDen = readCell(ws.getCell(r, colDenThang));
      const rawSoThang = readCell(ws.getCell(r, colSoThang));
      const tuYm = parseYearMonthFlexible(rawTu);
      if (!tuYm) {
        allErrors.push(
          `${file.name} (dòng ${r}): TU_THANG không hợp lệ ("${toStr(rawTu) || 'trống'}").`
        );
        continue;
      }

      const rawDenStr = toStr(rawDen);
      const parsedDenYm = parseYearMonthFlexible(rawDen);
      if (rawType === 'T' && !parsedDenYm) {
        allErrors.push(
          `${file.name} (dòng ${r}): DEN_THANG không hợp lệ ("${rawDenStr || 'trống'}").`
        );
        continue;
      }
      if (rawType === 'G' && rawDenStr !== '' && !parsedDenYm) {
        allErrors.push(
          `${file.name} (dòng ${r}): DEN_THANG không hợp lệ ("${rawDenStr}").`
        );
        continue;
      }
      const denYm = parsedDenYm ?? tuYm;

      const rawSoThangStr = toStr(rawSoThang);
      const soThangNum = parseExcelNumber(rawSoThang);
      const soThang = soThangNum !== null ? Math.trunc(soThangNum) : 0;
      if (rawType === 'T' && (soThangNum === null || soThang <= 0)) {
        allErrors.push(
          `${file.name} (dòng ${r}): SO_THANG phải > 0 đối với dòng tăng ("${rawSoThangStr || 'trống'}").`
        );
        continue;
      }
      if (rawType === 'G' && rawSoThangStr !== '' && (soThangNum === null || soThang < 0)) {
        allErrors.push(
          `${file.name} (dòng ${r}): SO_THANG không hợp lệ ("${rawSoThangStr}").`
        );
        continue;
      }

      const mucLuong = Math.round(parseExcelNumber(readCell(ws.getCell(r, colMucLuong))) ?? 0);
      const rawNsnn = parseExcelNumber(readCell(ws.getCell(r, colTyLeNsnn)));
      const tyLeNsnn =
        rawNsnn !== null
          ? rawNsnn > 0 && rawNsnn < 1
            ? rawNsnn * 100
            : rawNsnn
          : null;

      allRows.push({
        sourceFile: file.name,
        rowNum: r,
        maDonVi,
        hoTen: colHoTen ? toStr(readCell(ws.getCell(r, colHoTen))) : '',
        soBhxh,
        mucLuong,
        tyLeNsnn,
        tuThang: tuYm.month,
        tuNam: tuYm.year,
        denThangD03a: denYm.month,
        denNamD03a: denYm.year,
        soThang,
        phuongAn: toStr(readCell(ws.getCell(r, colGhiChu))).toUpperCase(),
        maQt: qt.maQt,
        namPs: qt.namPs,
        thangPs: qt.thangPs,
        dotPs: qt.dotPs,
        type: rawType,
      });
    }
  }

  return { rows: allRows, rowErrors: allErrors };
}

// =====================================================================
// 5. BỘ RÀ SOÁT, CHUẨN HÓA MỨC LƯƠNG GIẢM & PHÂN LOẠI D03a-TS
// =====================================================================

export const GIAM_HOAN_TRA_CUM_NAME = 'Đợt Giảm hoàn trả';
export const BO_SUNG_CUM_NAME = 'Đợt Phát sinh bổ sung (DEN_THANG < Tháng PS)';

export type ImportedPhatSinhGroupMode = 'default' | 'bo_sung';

/**
 * Gom các dòng phát sinh import từ D03a-TS vào danh sách đợt (CumDoiChieuInput):
 * - groupMode = 'bo_sung': toàn bộ các dòng bổ sung được chọn đưa chung vào 1 đợt riêng (BO_SUNG_CUM_NAME).
 * - groupMode = 'default':
 *   + Giảm hoàn trả: gom chung vào 1 đợt (GIAM_HOAN_TRA_CUM_NAME), giữ tương thích đợt cũ nếu cùng mã đợt PS.
 *   + Tăng cấp thẻ & loại khác: tách theo từng cặp (namPs, thangPs, dotPs, loaiPs).
 */
export function mergeImportedPhatSinhRowsIntoCums(params: {
  existingCums: ReadonlyArray<CumDoiChieuInput>;
  rows: ReadonlyArray<Omit<PhatSinhInput, 'id' | 'cumId' | 'nguon'>>;
  phatSinhTypes?: ReadonlyArray<PhatSinhTypeConfig>;
  groupMode?: ImportedPhatSinhGroupMode;
  batchStamp?: string;
}): CumDoiChieuInput[] {
  const { existingCums, rows, phatSinhTypes, groupMode = 'default', batchStamp } = params;
  if (rows.length === 0) return existingCums.map((c) => ({ ...c, phatSinhs: [...c.phatSinhs] }));

  const stamp =
    batchStamp ?? `${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 5)}`;
  const nextCums: CumDoiChieuInput[] = existingCums.map((c) => ({
    ...c,
    phatSinhs: [...c.phatSinhs],
  }));

  if (groupMode === 'bo_sung') {
    let targetCum = nextCums.find((c) => c.tenCum === BO_SUNG_CUM_NAME);
    if (!targetCum) {
      targetCum = {
        id: `cum_bs_${stamp}`,
        stt: nextCums.length + 1,
        tenCum: BO_SUNG_CUM_NAME,
        uncs: [],
        phatSinhs: [],
      };
      nextCums.push(targetCum);
    }
    rows.forEach((item, idx) => {
      targetCum!.phatSinhs.push({
        ...item,
        id: `ps_bs_${stamp}_${idx}`,
        cumId: targetCum!.id,
        nguon: 'NAM_NAY',
      });
    });
    return nextCums.map((c, i) => ({ ...c, stt: i + 1 }));
  }

  rows.forEach((item, idx) => {
    let targetCum: CumDoiChieuInput | undefined;
    if (isPhatSinhGiamHoanTra(item.loaiPs, phatSinhTypes)) {
      targetCum =
        nextCums.find((c) => c.tenCum === GIAM_HOAN_TRA_CUM_NAME) ??
        nextCums.find(
          (c) =>
            c.tenCum !== BO_SUNG_CUM_NAME &&
            c.phatSinhs.some(
              (p) =>
                p.namPs === item.namPs &&
                p.thangPs === item.thangPs &&
                p.dotPs === item.dotPs &&
                p.loaiPs === item.loaiPs
            )
        );
      if (!targetCum) {
        targetCum = {
          id: `cum_ght_${stamp}`,
          stt: nextCums.length + 1,
          tenCum: GIAM_HOAN_TRA_CUM_NAME,
          uncs: [],
          phatSinhs: [],
        };
        nextCums.push(targetCum);
      }
    } else {
      targetCum = nextCums.find(
        (c) =>
          c.tenCum !== BO_SUNG_CUM_NAME &&
          c.tenCum !== GIAM_HOAN_TRA_CUM_NAME &&
          c.phatSinhs.some(
            (p) =>
              p.namPs === item.namPs &&
              p.thangPs === item.thangPs &&
              p.dotPs === item.dotPs &&
              p.loaiPs === item.loaiPs
          )
      );
      if (!targetCum) {
        targetCum = {
          id: `cum_d03_${stamp}_${idx}`,
          stt: nextCums.length + 1,
          tenCum: `Đợt ${item.namPs}.${String(item.thangPs).padStart(2, '0')}.${item.dotPs} (${item.loaiPs})`,
          uncs: [],
          phatSinhs: [],
        };
        nextCums.push(targetCum);
      }
    }
    targetCum.phatSinhs.push({
      ...item,
      id: `ps_d03_${stamp}_${idx}`,
      cumId: targetCum.id,
      nguon: 'NAM_NAY',
    });
  });

  return nextCums.map((c, i) => ({ ...c, stt: i + 1 }));
}

export interface D03aWarningItem {
  soBhxh: string;
  hoTen: string;
  maQt: string;
  phuongAn: string;
  mucLuong: number;
  tuThangDisplay: string;
  denThangD03aDisplay: string;
  hsdEndPrevDisplay?: string;
  soThang: number;
  sourceFile: string;
  rowNum: number;
  lyDo: string;
  itemKey?: string;
  namPs?: number;
  thangPs?: number;
  dotPs?: number;
  loaiPs?: 'Tăng cấp thẻ' | 'Giảm hoàn trả';
  sign?: 1 | -1;
  tuThang?: number;
  tuNam?: number;
  denThang?: number;
  denNam?: number;
  tyLeNsnn?: number | null;
  donGiaDtCalc?: number | null;
  mucDongId?: string;
  thuLaoGocRuleId?: string;
}

export interface AnalyzedImportGroup {
  groupKey: string;
  maQt: string;
  namPs: number;
  thangPs: number;
  dotPs: number;
  loaiPs: 'Tăng cấp thẻ' | 'Giảm hoàn trả';
  mucLuong: number;
  tyLeNsnn: number | null;
  donGiaDtCalc: number | null;
  mucDongId: string;
  soLuong: number; // dương cho Tăng cấp thẻ, âm cho Giảm hoàn trả
  tuThang: number;
  tuNam: number;
  denThang: number; // tháng hết HSD trên Bảng đối chiếu (khác DEN_THANG trên D03a)
  denNam: number;
  expectedAmount: number;
  thuLaoGocRuleId?: string;
  thuLaoGocUnmatched?: boolean;
  status: 'ready' | 'warning_diff_amount' | 'needs_rate' | 'blocked_duplicate';
  message?: string;
}

export interface D03aRecoveryUpgradeItem {
  batchKey: string;
  namPs: number;
  thangPs: number;
  dotPs: number;
  cumId: string;
  cumStt: number;
  cumName?: string;
  oldRows: PhatSinhInput[];
  replacementGroups: AnalyzedImportGroup[];
}

export interface D03aAnalysisResult {
  groups: AnalyzedImportGroup[];
  recoveryUpgrades: D03aRecoveryUpgradeItem[];
  warnings: {
    boSungTang: D03aWarningItem[];
    boSungGiam: D03aWarningItem[];
    giamChuaKipThoi: D03aWarningItem[];
    giamKhongLichSuTang: D03aWarningItem[];
    boQuaLuongKhong: D03aWarningItem[];
    chuaGiamTheHetHan: D03aWarningItem[];
  };
  stats: {
    totalD03a: number;
    skippedZeroSalary: number;
    giamKipThoi: number;
    candidateIndividuals: number;
  };
}

interface CandidateIndividual {
  maQt: string;
  namPs: number;
  thangPs: number;
  dotPs: number;
  loaiPs: 'Tăng cấp thẻ' | 'Giảm hoàn trả';
  mucLuong: number;
  tyLeNsnn: number | null;
  donGiaDtCalc: number | null;
  mucDongId: string;
  sign: 1 | -1;
  tuThang: number;
  tuNam: number;
  denThang: number;
  denNam: number;
  thuLaoGocRuleId?: string;
  thuLaoGocUnmatched?: boolean;
}

function findMucDongMatch(
  donGiaDtCalc: number,
  expectedTyLeDt: number | null,
  list: ReadonlyArray<MucDongConfig>
): MucDongConfig | undefined {
  if (expectedTyLeDt !== null) {
    const exactBoth = list.find(
      (m) => m.donGiaDt === donGiaDtCalc && Math.abs(m.tyLeDt - expectedTyLeDt) < 0.01
    );
    if (exactBoth) return exactBoth;
  }
  return list.find((m) => m.donGiaDt === donGiaDtCalc);
}

function matchMucDongByPriceAndNsnn(
  donGiaDtCalc: number | null,
  tyLeNsnn: number | null,
  mucDongs: ReadonlyArray<MucDongConfig>,
  currentKyId?: string
): MucDongConfig | undefined {
  if (donGiaDtCalc === null) return undefined;
  const expectedTyLeDt = tyLeNsnn !== null ? (100 - tyLeNsnn) / 100 : null;
  const { preferred, others } = partitionMucDongsByKy(mucDongs, currentKyId);
  if (preferred.length > 0) {
    const matchedPreferred = findMucDongMatch(donGiaDtCalc, expectedTyLeDt, preferred);
    if (matchedPreferred) return matchedPreferred;
  }
  return findMucDongMatch(donGiaDtCalc, expectedTyLeDt, others);
}

function makeWarningItem(
  row: CachedD03aRow,
  mucLuong: number,
  lyDo: string,
  hsdEndPrevIdx?: number
): D03aWarningItem {
  const prev = hsdEndPrevIdx !== undefined ? fromMonthIndex(hsdEndPrevIdx) : null;
  return {
    soBhxh: row.soBhxh,
    hoTen: row.hoTen,
    maQt: row.maQt,
    phuongAn: row.phuongAn,
    mucLuong,
    tuThangDisplay: formatYmDisplay(row.tuNam, row.tuThang),
    denThangD03aDisplay: formatYmDisplay(row.denNamD03a, row.denThangD03a),
    hsdEndPrevDisplay: prev ? formatYmDisplay(prev.year, prev.month) : undefined,
    soThang: row.soThang,
    sourceFile: row.sourceFile,
    rowNum: row.rowNum,
    lyDo,
  };
}

export function analyzeUnitD03aImport(params: {
  d03aRows: ReadonlyArray<CachedD03aRow>;
  psTangGiamRows: ReadonlyArray<CachedPsTangGiamRow>;
  dstgThang12Rows: ReadonlyArray<CachedDstgRow>;
  unit: DonViKyInput;
  mucDongs: ReadonlyArray<MucDongConfig>;
  thuLaoRules?: ReadonlyArray<ThuLaoRuleConfig>;
  checkMonth?: number;
}): D03aAnalysisResult {
  const {
    d03aRows,
    psTangGiamRows,
    dstgThang12Rows,
    unit,
    mucDongs,
    thuLaoRules = [],
    checkMonth = 12,
  } = params;
  const mucDongMap = new Map(mucDongs.map((m) => [m.id, m]));

  // Bước 1: Chuẩn bị tra cứu Mức lương cũ từ 8. PS tăng giảm theo (soBhxh, namPs, thangPs, phuongAn), xếp theo Ngày PS tăng dần
  const psTgMap = new Map<string, CachedPsTangGiamRow[]>();
  for (const r of psTangGiamRows) {
    const key = `${r.soBhxh}__${r.namPs}__${r.thangPs}__${r.phuongAn}`;
    const list = psTgMap.get(key) ?? [];
    list.push(r);
    psTgMap.set(key, list);
  }
  for (const list of psTgMap.values()) {
    list.sort((a, b) => a.ngayPs.localeCompare(b.ngayPs) || a.rowNum - b.rowNum);
  }

  // Ghép 1-1 theo thứ tự mã đợt phát sinh tăng dần cho các dòng giảm (TYPE = G) cùng (soBhxh, namPs, thangPs, phuongAn)
  const d03aGRows = d03aRows.filter((r) => r.type === 'G');
  const gBuckets = new Map<string, CachedD03aRow[]>();
  for (const r of d03aGRows) {
    const key = `${r.soBhxh}__${r.namPs}__${r.thangPs}__${r.phuongAn}`;
    const list = gBuckets.get(key) ?? [];
    list.push(r);
    gBuckets.set(key, list);
  }
  const matchedOldSalaryForGRow = new Map<
    CachedD03aRow,
    { matched: boolean; mucLuongCu: number }
  >();
  for (const [key, gList] of gBuckets.entries()) {
    gList.sort((a, b) => a.maQt.localeCompare(b.maQt) || a.rowNum - b.rowNum);
    const tgList = psTgMap.get(key) ?? [];
    gList.forEach((gRow, idx) => {
      const matched = tgList[idx] ?? (tgList.length === 1 ? tgList[0] : undefined);
      matchedOldSalaryForGRow.set(gRow, {
        matched: Boolean(matched),
        mucLuongCu: matched?.mucLuongCu ?? 0,
      });
    });
  }

  // Bước 2: Lọc bỏ dòng có mức lương = 0/trống và phân loại Phát sinh bổ sung (DEN_THANG < Tháng PS tại MA_QT)
  let skippedZeroSalary = 0;
  let giamKipThoi = 0;
  const boSungTang: D03aWarningItem[] = [];
  const boSungGiam: D03aWarningItem[] = [];
  const giamChuaKipThoi: D03aWarningItem[] = [];
  const giamKhongLichSuTang: D03aWarningItem[] = [];
  const boQuaLuongKhong: D03aWarningItem[] = [];

  type TimelineEvent =
    | {
        kind: 'INC_DSTG';
        soBhxh: string;
        namPs: number;
        thangPs: number;
        dotPs: number;
        tuThang: number;
        tuNam: number;
        soThang: number;
        hsdEndIdx: number;
        tyLeNsnn: number | null;
      }
    | {
        kind: 'INC_T';
        row: CachedD03aRow;
        mucLuong: number;
        hsdEndIdx: number;
      }
    | {
        kind: 'DEC_G';
        row: CachedD03aRow;
        mucLuong: number;
      };

  const timelineByPerson = new Map<string, TimelineEvent[]>();
  const pushTimeline = (soBhxh: string, ev: TimelineEvent) => {
    const list = timelineByPerson.get(soBhxh) ?? [];
    list.push(ev);
    timelineByPerson.set(soBhxh, list);
  };

  const nsnnByBhxh = new Map<string, number>();
  const latestIncMetaByBhxh = new Map<
    string,
    { namPs: number; thangPs: number; soThang: number }
  >();
  for (const dstg of dstgThang12Rows) {
    if (dstg.tyLeNsnn !== undefined) {
      nsnnByBhxh.set(dstg.soBhxh, dstg.tyLeNsnn);
    }
    latestIncMetaByBhxh.set(dstg.soBhxh, {
      namPs: dstg.namPs,
      thangPs: dstg.thangPs,
      soThang: dstg.soThang,
    });
    pushTimeline(dstg.soBhxh, {
      kind: 'INC_DSTG',
      soBhxh: dstg.soBhxh,
      namPs: dstg.namPs,
      thangPs: dstg.thangPs,
      dotPs: dstg.dotPs,
      tuThang: dstg.tuThang,
      tuNam: dstg.tuNam,
      soThang: dstg.soThang,
      hsdEndIdx: dstg.hsdEndIdx,
      tyLeNsnn: dstg.tyLeNsnn ?? null,
    });
  }
  for (const r of d03aRows) {
    if (r.type === 'T') {
      if (r.tyLeNsnn !== null) {
        nsnnByBhxh.set(r.soBhxh, r.tyLeNsnn);
      }
      latestIncMetaByBhxh.set(r.soBhxh, {
        namPs: r.namPs,
        thangPs: r.thangPs,
        soThang: r.soThang,
      });
    }
  }

  const candidates: CandidateIndividual[] = [];

  for (const row of d03aRows) {
    const gMatch = row.type === 'G' ? matchedOldSalaryForGRow.get(row) : undefined;
    const resolvedSalary = row.type === 'T' ? row.mucLuong : (gMatch?.mucLuongCu ?? 0);

    // Mục 6: Bỏ qua nếu mức lương bằng 0 hoặc trống (hoặc dòng giảm chưa khớp mức lương cũ ở file 8)
    if (resolvedSalary <= 0) {
      skippedZeroSalary++;
      const lyDo =
        row.type === 'T'
          ? 'Dòng tăng có MUC_LUONG = 0 hoặc trống'
          : gMatch?.matched
            ? 'Dòng giảm có Mức lương cũ = 0 trong file 8. PS tăng giảm'
            : 'Dòng giảm không tìm thấy dòng khớp (Mã BHXH, Tháng PS, Phương án) trong file 8. PS tăng giảm';
      boQuaLuongKhong.push(makeWarningItem(row, 0, lyDo));
      continue;
    }

    const maQtMonthIdx = toMonthIndex(row.namPs, row.thangPs);
    const denThangD03aIdx = toMonthIndex(row.denNamD03a, row.denThangD03a);
    const baseItemKey = `${row.sourceFile}__${row.rowNum}__${row.soBhxh}__${row.maQt}__${row.type}`;

    if (row.type === 'T') {
      const hsdEndIdx = toMonthIndex(row.tuNam, row.tuThang) + row.soThang - 1;
      const denHsd = fromMonthIndex(hsdEndIdx);
      const tyLeNsnn = row.tyLeNsnn ?? 0;
      const donGiaDtCalc = roundHalfAwayFromZero(
        new Decimal(resolvedSalary).times(0.045).times((100 - tyLeNsnn) / 100),
        0
      );
      const md = matchMucDongByPriceAndNsnn(donGiaDtCalc, tyLeNsnn, mucDongs, unit.ky.id);

      if (denThangD03aIdx < maQtMonthIdx) {
        boSungTang.push({
          ...makeWarningItem(
            row,
            resolvedSalary,
            `DEN_THANG (${formatYmDisplay(row.denNamD03a, row.denThangD03a)}) < Tháng PS (${formatYmDisplay(row.namPs, row.thangPs)})`
          ),
          itemKey: baseItemKey,
          namPs: row.namPs,
          thangPs: row.thangPs,
          dotPs: row.dotPs,
          loaiPs: 'Tăng cấp thẻ',
          sign: 1,
          tuThang: row.tuThang,
          tuNam: row.tuNam,
          denThang: denHsd.month,
          denNam: denHsd.year,
          tyLeNsnn,
          donGiaDtCalc,
          mucDongId: md?.id ?? '',
        });
        continue;
      }

      candidates.push({
        maQt: row.maQt,
        namPs: row.namPs,
        thangPs: row.thangPs,
        dotPs: row.dotPs,
        loaiPs: 'Tăng cấp thẻ',
        mucLuong: resolvedSalary,
        tyLeNsnn,
        donGiaDtCalc,
        mucDongId: md?.id ?? '',
        sign: 1,
        tuThang: row.tuThang,
        tuNam: row.tuNam,
        denThang: denHsd.month,
        denNam: denHsd.year,
      });

      pushTimeline(row.soBhxh, {
        kind: 'INC_T',
        row,
        mucLuong: resolvedSalary,
        hsdEndIdx,
      });
    } else {
      if (denThangD03aIdx < maQtMonthIdx) {
        // Bổ sung giảm: Đến tháng/năm trên Bảng đối chiếu lấy đúng theo cột DEN_THANG của D03a-TS
        // (chặn dưới bằng TU_THANG để khoảng HSD luôn hợp lệ)
        const tuIdx = toMonthIndex(row.tuNam, row.tuThang);
        const endIdx = Math.max(tuIdx, denThangD03aIdx);
        const denHsd = fromMonthIndex(endIdx);
        const effectiveNsnn =
          row.tyLeNsnn !== null ? row.tyLeNsnn : (nsnnByBhxh.get(row.soBhxh) ?? null);
        const donGiaDtCalc =
          effectiveNsnn !== null
            ? roundHalfAwayFromZero(
                new Decimal(resolvedSalary).times(0.045).times((100 - effectiveNsnn) / 100),
                0
              )
            : null;
        const md = matchMucDongByPriceAndNsnn(donGiaDtCalc, effectiveNsnn, mucDongs, unit.ky.id);

        let thuLaoGocRuleId: string | undefined;
        const ymGiam = `${row.namPs}-${String(row.thangPs).padStart(2, '0')}`;
        if (thuLaoRules.length > 0 && isGiamHoanTraDeducted(thuLaoRules, ymGiam)) {
          const incMeta = latestIncMetaByBhxh.get(row.soBhxh);
          if (incMeta) {
            const ymGoc = `${incMeta.namPs}-${String(incMeta.thangPs).padStart(2, '0')}`;
            thuLaoGocRuleId = resolveThuLaoRule(thuLaoRules, ymGoc, incMeta.soThang)?.id;
          }
        }

        boSungGiam.push({
          ...makeWarningItem(
            row,
            resolvedSalary,
            `DEN_THANG (${formatYmDisplay(row.denNamD03a, row.denThangD03a)}) < Tháng PS (${formatYmDisplay(row.namPs, row.thangPs)})`
          ),
          itemKey: baseItemKey,
          namPs: row.namPs,
          thangPs: row.thangPs,
          dotPs: row.dotPs,
          loaiPs: 'Giảm hoàn trả',
          sign: -1,
          tuThang: row.tuThang,
          tuNam: row.tuNam,
          denThang: denHsd.month,
          denNam: denHsd.year,
          tyLeNsnn: effectiveNsnn,
          donGiaDtCalc,
          mucDongId: md?.id ?? '',
          thuLaoGocRuleId,
        });
        continue;
      }
      pushTimeline(row.soBhxh, {
        kind: 'DEC_G',
        row,
        mucLuong: resolvedSalary,
      });
    }
  }

  // Bước 3: Duyệt lịch sử từng mã số BHXH để rà soát các dòng Phát sinh giảm
  const eventRank = (ev: TimelineEvent): [number, number, number, number] => {
    if (ev.kind === 'INC_DSTG') return [ev.namPs, ev.thangPs, ev.dotPs, 0];
    if (ev.kind === 'INC_T') return [ev.row.namPs, ev.row.thangPs, ev.row.dotPs, 1];
    return [ev.row.namPs, ev.row.thangPs, ev.row.dotPs, 2];
  };

  interface IncreaseSegment {
    startIdx: number;
    endIdx: number;
    namPsGoc: number;
    thangPsGoc: number;
    soThangTangGoc: number;
    tyLeNsnn: number | null;
  }

  for (const events of timelineByPerson.values()) {
    events.sort((a, b) => {
      const ra = eventRank(a);
      const rb = eventRank(b);
      return ra[0] - rb[0] || ra[1] - rb[1] || ra[2] - rb[2] || ra[3] - rb[3];
    });

    let activeHsdEndIdx: number | null = null;
    let lastTyLeNsnn: number | null = null;
    let activeSegments: IncreaseSegment[] = [];

    for (const ev of events) {
      if (ev.kind === 'INC_DSTG') {
        activeHsdEndIdx =
          activeHsdEndIdx === null ? ev.hsdEndIdx : Math.max(activeHsdEndIdx, ev.hsdEndIdx);
        if (ev.tyLeNsnn !== null) {
          lastTyLeNsnn = ev.tyLeNsnn;
        }
        activeSegments.push({
          startIdx: toMonthIndex(ev.tuNam, ev.tuThang),
          endIdx: ev.hsdEndIdx,
          namPsGoc: ev.namPs,
          thangPsGoc: ev.thangPs,
          soThangTangGoc: ev.soThang,
          tyLeNsnn: ev.tyLeNsnn,
        });
      } else if (ev.kind === 'INC_T') {
        activeHsdEndIdx =
          activeHsdEndIdx === null ? ev.hsdEndIdx : Math.max(activeHsdEndIdx, ev.hsdEndIdx);
        lastTyLeNsnn = ev.row.tyLeNsnn ?? 0;
        activeSegments.push({
          startIdx: toMonthIndex(ev.row.tuNam, ev.row.tuThang),
          endIdx: ev.hsdEndIdx,
          namPsGoc: ev.row.namPs,
          thangPsGoc: ev.row.thangPs,
          soThangTangGoc: ev.row.soThang,
          tyLeNsnn: ev.row.tyLeNsnn ?? 0,
        });
      } else {
        const row = ev.row;
        if (activeHsdEndIdx === null) {
          giamKhongLichSuTang.push(
            makeWarningItem(
              row,
              ev.mucLuong,
              'Không tìm thấy lịch sử tăng trong DSTG tháng 12 năm trước hoặc D03a-TS'
            )
          );
          continue;
        }

        const currentHsdEnd: number = activeHsdEndIdx;
        const tuThangIdx: number = toMonthIndex(row.tuNam, row.tuThang);
        const expectedNextIdx: number = currentHsdEnd + 1;

        if (tuThangIdx === expectedNextIdx) {
          giamKipThoi++;
          continue;
        }

        if (tuThangIdx > expectedNextIdx) {
          giamChuaKipThoi.push(
            makeWarningItem(
              row,
              ev.mucLuong,
              'Từ tháng giảm lớn hơn Tháng hết HSD + 1 (giảm chưa kịp thời)',
              currentHsdEnd
            )
          );
          continue;
        }

        // tuThangIdx < currentHsdEnd + 1 -> Giảm hoàn trả (Từ tháng = TU_THANG D03a, Đến tháng = Tháng hết HSD)
        const ymGiam = `${row.namPs}-${String(row.thangPs).padStart(2, '0')}`;
        const inRecoveryPhase =
          thuLaoRules.length > 0 && isGiamHoanTraDeducted(thuLaoRules, ymGiam);

        if (!inRecoveryPhase || activeSegments.length === 0) {
          const denHsd = fromMonthIndex(currentHsdEnd);
          const effectiveTyLeNsnn = lastTyLeNsnn !== null ? lastTyLeNsnn : row.tyLeNsnn;
          const donGiaDtCalc =
            effectiveTyLeNsnn !== null
              ? roundHalfAwayFromZero(
                  new Decimal(ev.mucLuong).times(0.045).times((100 - effectiveTyLeNsnn) / 100),
                  0
                )
              : null;
          const md = matchMucDongByPriceAndNsnn(
            donGiaDtCalc,
            effectiveTyLeNsnn,
            mucDongs,
            unit.ky.id
          );

          candidates.push({
            maQt: row.maQt,
            namPs: row.namPs,
            thangPs: row.thangPs,
            dotPs: row.dotPs,
            loaiPs: 'Giảm hoàn trả',
            mucLuong: ev.mucLuong,
            tyLeNsnn: effectiveTyLeNsnn,
            donGiaDtCalc,
            mucDongId: md?.id ?? '',
            sign: -1,
            tuThang: row.tuThang,
            tuNam: row.tuNam,
            denThang: denHsd.month,
            denNam: denHsd.year,
          });
        } else {
          // Giai đoạn có thu hồi thù lao: truy từng tháng bị giảm về đoạn tăng gốc để lấy đúng QĐ/tỷ lệ đã chi
          const resolveSegmentForMonth = (mIdx: number): IncreaseSegment => {
            for (let s = activeSegments.length - 1; s >= 0; s--) {
              const seg = activeSegments[s]!;
              if (seg.startIdx <= mIdx && mIdx <= seg.endIdx) return seg;
            }
            for (let s = activeSegments.length - 1; s >= 0; s--) {
              const seg = activeSegments[s]!;
              if (seg.endIdx >= mIdx) return seg;
            }
            return activeSegments[activeSegments.length - 1]!;
          };

          interface SubRange {
            startIdx: number;
            endIdx: number;
            ruleId: string | undefined;
            unmatched: boolean;
            tyLeNsnn: number | null;
          }
          const subRanges: SubRange[] = [];

          for (let m = tuThangIdx; m <= currentHsdEnd; m++) {
            const seg = resolveSegmentForMonth(m);
            const ymGoc = `${seg.namPsGoc}-${String(seg.thangPsGoc).padStart(2, '0')}`;
            const origRule = resolveThuLaoRule(thuLaoRules, ymGoc, seg.soThangTangGoc);
            const ruleId = origRule?.id;
            const unmatched = !origRule;
            const segNsnn =
              seg.tyLeNsnn !== null
                ? seg.tyLeNsnn
                : lastTyLeNsnn !== null
                  ? lastTyLeNsnn
                  : row.tyLeNsnn;

            const lastSub = subRanges[subRanges.length - 1];
            if (
              lastSub &&
              lastSub.ruleId === ruleId &&
              lastSub.unmatched === unmatched &&
              lastSub.tyLeNsnn === segNsnn &&
              lastSub.endIdx + 1 === m
            ) {
              lastSub.endIdx = m;
            } else {
              subRanges.push({
                startIdx: m,
                endIdx: m,
                ruleId,
                unmatched,
                tyLeNsnn: segNsnn,
              });
            }
          }

          for (const sub of subRanges) {
            const tuSub = fromMonthIndex(sub.startIdx);
            const denSub = fromMonthIndex(sub.endIdx);
            const donGiaDtCalc =
              sub.tyLeNsnn !== null
                ? roundHalfAwayFromZero(
                    new Decimal(ev.mucLuong).times(0.045).times((100 - sub.tyLeNsnn) / 100),
                    0
                  )
                : null;
            const md = matchMucDongByPriceAndNsnn(
              donGiaDtCalc,
              sub.tyLeNsnn,
              mucDongs,
              unit.ky.id
            );

            candidates.push({
              maQt: row.maQt,
              namPs: row.namPs,
              thangPs: row.thangPs,
              dotPs: row.dotPs,
              loaiPs: 'Giảm hoàn trả',
              mucLuong: ev.mucLuong,
              tyLeNsnn: sub.tyLeNsnn,
              donGiaDtCalc,
              mucDongId: md?.id ?? '',
              sign: -1,
              tuThang: tuSub.month,
              tuNam: tuSub.year,
              denThang: denSub.month,
              denNam: denSub.year,
              thuLaoGocRuleId: sub.ruleId,
              thuLaoGocUnmatched: sub.unmatched,
            });
          }
        }

        activeHsdEndIdx = tuThangIdx - 1;
        activeSegments = activeSegments
          .filter((seg) => seg.startIdx < tuThangIdx)
          .map((seg) =>
            seg.endIdx >= tuThangIdx ? { ...seg, endIdx: tuThangIdx - 1 } : seg
          );
      }
    }
  }

  // Bước 4: Gom nhóm theo (MA_QT, Loại PS, Mức đóng / Đơn giá, Từ tháng/năm, Đến tháng/năm, Mức thù lao thu hồi gốc)
  const groupedMap = new Map<string, Omit<AnalyzedImportGroup, 'expectedAmount' | 'status' | 'message'>>();
  for (const item of candidates) {
    const rateKey = item.mucDongId || `RAW_${item.donGiaDtCalc ?? 'NONE'}_${item.mucLuong}`;
    const ruleKey =
      item.thuLaoGocRuleId ?? (item.thuLaoGocUnmatched ? 'UNMATCHED' : 'DEFAULT');
    const groupKey = `${item.maQt}__${item.loaiPs}__${rateKey}__${item.tuNam}-${item.tuThang}__${item.denNam}-${item.denThang}__${ruleKey}`;
    const existing = groupedMap.get(groupKey);
    if (existing) {
      existing.soLuong += item.sign;
    } else {
      groupedMap.set(groupKey, {
        groupKey,
        maQt: item.maQt,
        namPs: item.namPs,
        thangPs: item.thangPs,
        dotPs: item.dotPs,
        loaiPs: item.loaiPs,
        mucLuong: item.mucLuong,
        tyLeNsnn: item.tyLeNsnn,
        donGiaDtCalc: item.donGiaDtCalc,
        mucDongId: item.mucDongId,
        soLuong: item.sign,
        tuThang: item.tuThang,
        tuNam: item.tuNam,
        denThang: item.denThang,
        denNam: item.denNam,
        thuLaoGocRuleId: item.thuLaoGocRuleId,
        thuLaoGocUnmatched: item.thuLaoGocUnmatched,
      });
    }
  }

  // Bước 5: Đối chiếu trùng sau khi gom nhóm với SL năm trước và Bảng đối chiếu hiện có
  const calcPsDtAmount = (p: PhatSinhInput): number => {
    const md = mucDongMap.get(p.mucDongId);
    if (!md) return 0;
    const months = intervalLength(
      toMonthIndex(p.tuNam, p.tuThang),
      toMonthIndex(p.denNam, p.denThang)
    );
    return new Decimal(months).times(md.donGiaDt).times(p.soLuong).toNumber();
  };

  const slByBatch = new Map<string, number[]>();
  for (const p of unit.slNamTruoc) {
    const key = `${p.namPs}.${p.thangPs}.${p.dotPs}__${p.loaiPs}`;
    const list = slByBatch.get(key) ?? [];
    list.push(calcPsDtAmount(p));
    slByBatch.set(key, list);
  }

  interface ExistingCumRowEntry {
    cumId: string;
    cumStt: number;
    cumName?: string;
    row: PhatSinhInput;
    amount: number;
  }
  const cumsByBatch = new Map<string, number[]>();
  const existingCumEntriesByBatch = new Map<string, ExistingCumRowEntry[]>();
  for (const cum of unit.cums) {
    for (const p of cum.phatSinhs) {
      const key = `${p.namPs}.${p.thangPs}.${p.dotPs}__${p.loaiPs}`;
      const amt = calcPsDtAmount(p);
      const list = cumsByBatch.get(key) ?? [];
      list.push(amt);
      cumsByBatch.set(key, list);

      const entryList = existingCumEntriesByBatch.get(key) ?? [];
      entryList.push({
        cumId: cum.id,
        cumStt: cum.stt,
        cumName: cum.tenCum,
        row: p,
        amount: amt,
      });
      existingCumEntriesByBatch.set(key, entryList);
    }
  }

  const rawGroups = Array.from(groupedMap.values())
    .sort(
      (a, b) =>
        a.namPs - b.namPs ||
        a.thangPs - b.thangPs ||
        a.dotPs - b.dotPs ||
        a.loaiPs.localeCompare(b.loaiPs) ||
        a.tuNam - b.tuNam ||
        a.tuThang - b.tuThang ||
        (a.thuLaoGocRuleId ?? '').localeCompare(b.thuLaoGocRuleId ?? '')
    )
    .map((g) => {
      const md = mucDongMap.get(g.mucDongId);
      const unitPrice = md?.donGiaDt ?? g.donGiaDtCalc ?? 0;
      const months = intervalLength(
        toMonthIndex(g.tuNam, g.tuThang),
        toMonthIndex(g.denNam, g.denThang)
      );
      const expectedAmount = new Decimal(months).times(unitPrice).times(g.soLuong).toNumber();
      return { ...g, expectedAmount };
    });

  const batchAnalyzedTotals = new Map<string, number>();
  const batchAnalyzedGroupsMap = new Map<string, typeof rawGroups>();
  for (const g of rawGroups) {
    const batchKey = `${g.namPs}.${g.thangPs}.${g.dotPs}__${g.loaiPs}`;
    batchAnalyzedTotals.set(batchKey, (batchAnalyzedTotals.get(batchKey) ?? 0) + g.expectedAmount);
    const list = batchAnalyzedGroupsMap.get(batchKey) ?? [];
    list.push(g);
    batchAnalyzedGroupsMap.set(batchKey, list);
  }

  const batchTotalMatchedCum = new Set<string>();
  const batchTotalMatchedSl = new Set<string>();
  const recoveryUpgrades: D03aRecoveryUpgradeItem[] = [];
  const upgradeEligibleBatchKeys = new Set<string>();

  for (const [batchKey, batchGroups] of batchAnalyzedGroupsMap.entries()) {
    const analyzedTotal = batchAnalyzedTotals.get(batchKey) ?? 0;
    const slAmounts = slByBatch.get(batchKey);
    if (slAmounts && slAmounts.length > 0) {
      const slTotal = slAmounts.reduce((acc, v) => acc + v, 0);
      if (slTotal === analyzedTotal) batchTotalMatchedSl.add(batchKey);
    }

    const cumEntries = existingCumEntriesByBatch.get(batchKey);
    if (cumEntries && cumEntries.length > 0) {
      const cumTotal = cumEntries.reduce((acc, e) => acc + e.amount, 0);
      if (cumTotal === analyzedTotal) {
        batchTotalMatchedCum.add(batchKey);

        const firstGroup = batchGroups[0]!;
        const ymGiam = `${firstGroup.namPs}-${String(firstGroup.thangPs).padStart(2, '0')}`;
        const isRecoveryBatch =
          firstGroup.loaiPs === 'Giảm hoàn trả' &&
          thuLaoRules.length > 0 &&
          isGiamHoanTraDeducted(thuLaoRules, ymGiam);

        const hasMissingExistingRule = cumEntries.some((e) => !e.row.thuLaoGocRuleId);
        const hasResolvedNewRule = batchGroups.some((g) => Boolean(g.thuLaoGocRuleId));
        const cumIds = new Set(cumEntries.map((e) => e.cumId));

        if (isRecoveryBatch && hasMissingExistingRule && hasResolvedNewRule && cumIds.size === 1) {
          const singleRateFallback =
            new Set(cumEntries.map((e) => e.row.mucDongId).filter(Boolean)).size === 1
              ? cumEntries[0]!.row.mucDongId
              : '';
          const replacementGroups: AnalyzedImportGroup[] = batchGroups.map((g) => ({
            ...g,
            mucDongId: g.mucDongId || singleRateFallback,
            status: 'blocked_duplicate',
            message:
              'Đã có trên Bảng đối chiếu (chưa gắn mức thù lao gốc — dùng nút Cập nhật mức thu hồi ở trên)',
          }));

          if (replacementGroups.every((rg) => Boolean(rg.mucDongId))) {
            upgradeEligibleBatchKeys.add(batchKey);
            recoveryUpgrades.push({
              batchKey,
              namPs: firstGroup.namPs,
              thangPs: firstGroup.thangPs,
              dotPs: firstGroup.dotPs,
              cumId: cumEntries[0]!.cumId,
              cumStt: cumEntries[0]!.cumStt,
              cumName: cumEntries[0]!.cumName,
              oldRows: cumEntries.map((e) => e.row),
              replacementGroups,
            });
          }
        }
      }
    }
  }

  const groups: AnalyzedImportGroup[] = rawGroups.map((g) => {
    const batchKey = `${g.namPs}.${g.thangPs}.${g.dotPs}__${g.loaiPs}`;
    const slAmounts = slByBatch.get(batchKey);
    const cumAmounts = cumsByBatch.get(batchKey);

    const matchesAmount = (arr: number[] | undefined): boolean => {
      if (!arr || arr.length === 0) return false;
      const total = arr.reduce((acc, v) => acc + v, 0);
      return arr.some((v) => v === g.expectedAmount) || total === g.expectedAmount;
    };

    let status: AnalyzedImportGroup['status'] = 'ready';
    let message: string | undefined;

    if (batchTotalMatchedSl.has(batchKey) || (slAmounts && matchesAmount(slAmounts))) {
      status = 'blocked_duplicate';
      message = 'Đã có trong SL năm trước (trùng đợt và số tiền)';
    } else if (upgradeEligibleBatchKeys.has(batchKey)) {
      status = 'blocked_duplicate';
      message =
        'Đã có trên Bảng đối chiếu (chưa gắn mức thù lao thu hồi gốc — dùng nút Cập nhật mức thu hồi ở trên)';
    } else if (batchTotalMatchedCum.has(batchKey) || (cumAmounts && matchesAmount(cumAmounts))) {
      status = 'blocked_duplicate';
      message = 'Đã có trên Bảng đối chiếu (trùng đợt và số tiền)';
    } else if (!g.mucDongId) {
      status = 'needs_rate';
      message =
        g.donGiaDtCalc !== null
          ? `Đơn giá ${g.donGiaDtCalc} chưa khớp danh mục Mức đóng — vui lòng chọn Mức đóng`
          : 'Chưa xác định được Tỷ lệ NSNN / Mức đóng — vui lòng chọn Mức đóng trước khi thêm';
    } else if (cumAmounts && cumAmounts.length > 0) {
      status = 'warning_diff_amount';
      message =
        'Trùng mã đợt phát sinh trên Bảng đối chiếu nhưng khác số tiền — bấm thêm sẽ nối vào đợt sẵn có';
    } else if (slAmounts && slAmounts.length > 0) {
      status = 'warning_diff_amount';
      message = 'Trùng mã đợt phát sinh trong SL năm trước nhưng khác số tiền';
    } else if (g.thuLaoGocUnmatched) {
      message = 'Mã đợt tăng gốc quá cũ không có trong danh mục — hãy chọn mức thù lao thu hồi (hoặc chọn sau trên bảng)';
    }

    return {
      ...g,
      status,
      message,
    };
  });

  // Bước 3b: Kiểm tra các mã số BHXH có trong DSTG tháng 12 năm trước hoặc có phát sinh tăng (TYPE = T)
  // đã hết HSD tại Tháng kiểm tra nhưng chưa có dòng PS giảm (TYPE = G)
  const checkMonthIdx = toMonthIndex(unit.ky.namHienTai, checkMonth);
  type ExpiryIncEvent = {
    kind: 'INC';
    soBhxh: string;
    hoTen: string;
    maQt: string;
    phuongAn: string;
    mucLuong: number;
    namPs: number;
    thangPs: number;
    dotPs: number;
    tuThang: number;
    tuNam: number;
    soThang: number;
    hsdEndIdx: number;
    sourceFile: string;
    rowNum: number;
  };
  type ExpiryDecEvent = {
    kind: 'DEC';
    namPs: number;
    thangPs: number;
    dotPs: number;
  };
  type ExpiryEvent = ExpiryIncEvent | ExpiryDecEvent;

  const expiryTimelineByPerson = new Map<string, ExpiryEvent[]>();
  const pushExpiryEvent = (soBhxh: string, ev: ExpiryEvent) => {
    const list = expiryTimelineByPerson.get(soBhxh) ?? [];
    list.push(ev);
    expiryTimelineByPerson.set(soBhxh, list);
  };

  for (const dstg of dstgThang12Rows) {
    if (toMonthIndex(dstg.namPs, dstg.thangPs) > checkMonthIdx) continue;
    pushExpiryEvent(dstg.soBhxh, {
      kind: 'INC',
      soBhxh: dstg.soBhxh,
      hoTen: dstg.hoTen,
      maQt: dstg.maQt || 'DSTG T12',
      phuongAn: dstg.pa || '',
      mucLuong: dstg.mucLuong,
      namPs: dstg.namPs,
      thangPs: dstg.thangPs,
      dotPs: dstg.dotPs,
      tuThang: dstg.tuThang,
      tuNam: dstg.tuNam,
      soThang: dstg.soThang,
      hsdEndIdx: dstg.hsdEndIdx,
      sourceFile: 'DSTG tháng 12 năm trước',
      rowNum: dstg.rowNum,
    });
  }

  for (const row of d03aRows) {
    if (toMonthIndex(row.namPs, row.thangPs) > checkMonthIdx) continue;
    if (row.type === 'T') {
      if (row.mucLuong <= 0) continue;
      const maQtIdx = toMonthIndex(row.namPs, row.thangPs);
      const denIdx = toMonthIndex(row.denNamD03a, row.denThangD03a);
      if (denIdx < maQtIdx) continue;
      pushExpiryEvent(row.soBhxh, {
        kind: 'INC',
        soBhxh: row.soBhxh,
        hoTen: row.hoTen,
        maQt: row.maQt,
        phuongAn: row.phuongAn,
        mucLuong: row.mucLuong,
        namPs: row.namPs,
        thangPs: row.thangPs,
        dotPs: row.dotPs,
        tuThang: row.tuThang,
        tuNam: row.tuNam,
        soThang: row.soThang,
        hsdEndIdx: toMonthIndex(row.tuNam, row.tuThang) + row.soThang - 1,
        sourceFile: row.sourceFile,
        rowNum: row.rowNum,
      });
    } else {
      pushExpiryEvent(row.soBhxh, {
        kind: 'DEC',
        namPs: row.namPs,
        thangPs: row.thangPs,
        dotPs: row.dotPs,
      });
    }
  }

  const chuaGiamTheHetHan: D03aWarningItem[] = [];
  for (const events of expiryTimelineByPerson.values()) {
    events.sort(
      (a, b) =>
        a.namPs - b.namPs ||
        a.thangPs - b.thangPs ||
        a.dotPs - b.dotPs ||
        (a.kind === 'INC' ? 0 : 1) - (b.kind === 'INC' ? 0 : 1)
    );
    let isOpen = false;
    let activeHsdEndIdx = -1;
    let lastInc: ExpiryIncEvent | null = null;

    for (const ev of events) {
      if (ev.kind === 'INC') {
        isOpen = true;
        if (ev.hsdEndIdx >= activeHsdEndIdx) {
          activeHsdEndIdx = ev.hsdEndIdx;
          lastInc = ev;
        }
      } else {
        isOpen = false;
        activeHsdEndIdx = -1;
      }
    }

    if (isOpen && lastInc && activeHsdEndIdx < checkMonthIdx) {
      const hsdEnd = fromMonthIndex(activeHsdEndIdx);
      chuaGiamTheHetHan.push({
        soBhxh: lastInc.soBhxh,
        hoTen: lastInc.hoTen,
        maQt: lastInc.maQt,
        phuongAn: lastInc.phuongAn,
        mucLuong: lastInc.mucLuong,
        tuThangDisplay: formatYmDisplay(lastInc.tuNam, lastInc.tuThang),
        denThangD03aDisplay: formatYmDisplay(hsdEnd.year, hsdEnd.month),
        hsdEndPrevDisplay: formatYmDisplay(hsdEnd.year, hsdEnd.month),
        soThang: lastInc.soThang,
        sourceFile: lastInc.sourceFile,
        rowNum: lastInc.rowNum,
        lyDo: `Thẻ hết HSD tháng ${formatYmDisplay(hsdEnd.year, hsdEnd.month)} (< Tháng kiểm tra ${formatYmDisplay(unit.ky.namHienTai, checkMonth)}) nhưng chưa có dòng PS giảm (TYPE = G)`,
      });
    }
  }
  chuaGiamTheHetHan.sort((a, b) => a.soBhxh.localeCompare(b.soBhxh));

  return {
    groups,
    recoveryUpgrades,
    warnings: {
      boSungTang,
      boSungGiam,
      giamChuaKipThoi,
      giamKhongLichSuTang,
      boQuaLuongKhong,
      chuaGiamTheHetHan,
    },
    stats: {
      totalD03a: d03aRows.length,
      skippedZeroSalary,
      giamKipThoi,
      candidateIndividuals: candidates.length,
    },
  };
}

export async function exportUnitSourceErrorsExcel(
  fileName: string,
  errors: ReadonlyArray<string>
): Promise<void> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Dong_Loi_Nap_File');
  ws.addRow(['STT', 'Chi tiết lỗi khi đọc file']);
  ws.getRow(1).font = { bold: true };
  errors.forEach((err, idx) => {
    ws.addRow([idx + 1, err]);
  });
  await downloadWorkbookBuffer(wb, fileName);
}

// =====================================================================
// 6. XUẤT EXCEL DANH SÁCH CẢNH BÁO
// =====================================================================

export async function exportUnitImportWarningsExcel(
  sheetTitle: string,
  fileName: string,
  rows: ReadonlyArray<D03aWarningItem>
): Promise<void> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet(sheetTitle.slice(0, 31));
  ws.addRow([
    'STT',
    'Mã số BHXH',
    'Họ và tên',
    'Mã đợt PS (MA_QT)',
    'Phương án',
    'Mức lương',
    'Từ tháng',
    'Đến tháng (D03a)',
    'Tháng hết HSD trước',
    'Số tháng',
    'File / Dòng',
    'Nội dung cảnh báo',
  ]);
  ws.getRow(1).font = { bold: true };
  rows.forEach((r, idx) => {
    ws.addRow([
      idx + 1,
      r.soBhxh,
      r.hoTen,
      r.maQt,
      r.phuongAn,
      r.mucLuong,
      r.tuThangDisplay,
      r.denThangD03aDisplay,
      r.hsdEndPrevDisplay ?? '',
      r.soThang,
      `${r.sourceFile} (d${r.rowNum})`,
      r.lyDo,
    ]);
  });
  await downloadWorkbookBuffer(wb, fileName);
}

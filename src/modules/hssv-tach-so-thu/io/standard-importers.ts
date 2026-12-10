import ExcelJS from 'exceljs';
import { loadExcelWorkbook } from '@core/io/excel-loader';
import { Decimal, formatCurrency, parseSmartNumber, roundHalfAwayFromZero } from '@core/math/decimal';
import type { DonVi, MucDongConfig, ThousandSeparator } from '@core/types';
import type { ImportPreviewRow } from '@core/ui/ImportPreviewModal';
import { buildDotKey, formatDotPhatSinh, normalizeDotPhatSinh } from '../engine/d11-reconcile';
import { normalizeLoaiPs } from './smart-paste';
import type { C12ImportInput, D11RecordInput, DonViKyInput, PhatSinhInput } from '../types';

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

function parseExcelNumber(v: unknown): number | null {
  if (v === null || v === undefined) return null;
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  const s = toStr(v);
  if (!s) return null;
  const parsed = parseSmartNumber(s);
  return Number.isFinite(parsed) ? parsed : null;
}

function toNum(v: unknown, fb = 0): number {
  const parsed = parseExcelNumber(v);
  return parsed !== null ? parsed : fb;
}

interface UnitLookup {
  byNewCode: Map<string, DonVi>;
  byOldCode: Map<string, DonVi>;
}

function buildUnitLookup(donVis: ReadonlyArray<DonVi>): UnitLookup {
  const byNewCode = new Map<string, DonVi>();
  const byOldCode = new Map<string, DonVi>();
  for (const d of donVis) {
    const oldCode = d.maDonVi.trim().toUpperCase();
    if (oldCode) byOldCode.set(oldCode, d);
    const newCode = (d.maDonViMoi ?? '').trim().toUpperCase();
    if (newCode) byNewCode.set(newCode, d);
  }
  return { byNewCode, byOldCode };
}

function resolveUnitByNewCode(
  rawCode: string,
  lookup: UnitLookup
): { donVi?: DonVi; warning?: string; error?: string } {
  const code = rawCode.trim().toUpperCase();
  if (!code) return { error: 'Thiếu Mã đơn vị mới' };
  const byNew = lookup.byNewCode.get(code);
  if (byNew) return { donVi: byNew };
  const byOld = lookup.byOldCode.get(code);
  if (byOld) {
    return {
      donVi: byOld,
      warning: 'Khớp theo Mã ĐV cũ (nên dùng Mã ĐV mới)',
    };
  }
  return { error: 'Không tìm thấy Mã đơn vị mới trong Danh mục đơn vị' };
}

interface StandardUnitCols {
  isDual: boolean;
  colOld?: number;
  colNew?: number;
  colSingle?: number;
  offset: number;
}

function isUnitCodeHeader(headerLower: string): boolean {
  return (
    (headerLower.includes('mã') && headerLower.includes('đơn vị')) ||
    headerLower === 'madonvi' ||
    headerLower === 'madonvimoi'
  );
}

function detectStandardUnitCols(ws: ExcelJS.Worksheet): StandardUnitCols | null {
  const h1 = toStr(readCell(ws.getCell(1, 1))).toLowerCase();
  const h2 = toStr(readCell(ws.getCell(1, 2))).toLowerCase();
  if (!isUnitCodeHeader(h1)) return null;
  if (isUnitCodeHeader(h2)) {
    if (h1.includes('mới') && h2.includes('cũ')) {
      return { isDual: true, colOld: 2, colNew: 1, offset: 1 };
    }
    return { isDual: true, colOld: 1, colNew: 2, offset: 1 };
  }
  return { isDual: false, colSingle: 1, offset: 0 };
}

function readStandardUnitCodes(
  ws: ExcelJS.Worksheet,
  row: number,
  cols: StandardUnitCols
): { rawOld: string; rawNew: string } {
  if (cols.isDual) {
    return {
      rawOld: cols.colOld ? toStr(readCell(ws.getCell(row, cols.colOld))) : '',
      rawNew: cols.colNew ? toStr(readCell(ws.getCell(row, cols.colNew))) : '',
    };
  }
  const rawSingle = cols.colSingle ? toStr(readCell(ws.getCell(row, cols.colSingle))) : '';
  return { rawOld: '', rawNew: rawSingle };
}

function resolveUnitCodes(
  rawOld: string,
  rawNew: string,
  lookup: UnitLookup,
  isDual: boolean
): { donVi?: DonVi; displayOld: string; displayNew: string; warning?: string; error?: string } {
  const oldCode = rawOld.trim().toUpperCase();
  const newCode = rawNew.trim().toUpperCase();

  if (!isDual) {
    const res = resolveUnitByNewCode(newCode, lookup);
    return {
      ...res,
      displayOld: res.donVi?.maDonVi ?? '',
      displayNew: newCode || res.donVi?.maDonViMoi || '',
    };
  }

  if (!oldCode && !newCode) {
    return {
      displayOld: '',
      displayNew: '',
      error: 'Thiếu Mã đơn vị cũ và Mã đơn vị mới',
    };
  }

  if (oldCode && newCode) {
    const byOld = lookup.byOldCode.get(oldCode);
    const byNew = lookup.byNewCode.get(newCode);
    if (!byOld && !byNew) {
      return {
        displayOld: oldCode,
        displayNew: newCode,
        error: 'Không tìm thấy Mã ĐV cũ và Mã ĐV mới trong Danh mục đơn vị',
      };
    }
    if (!byOld) {
      return {
        displayOld: oldCode,
        displayNew: newCode,
        error: `Không tìm thấy Mã ĐV cũ "${oldCode}" trong Danh mục đơn vị`,
      };
    }
    if (!byNew) {
      return {
        displayOld: oldCode,
        displayNew: newCode,
        error: `Không tìm thấy Mã ĐV mới "${newCode}" trong Danh mục đơn vị`,
      };
    }
    if (byOld.maDonVi !== byNew.maDonVi) {
      return {
        displayOld: oldCode,
        displayNew: newCode,
        error: `Mã ĐV cũ (${oldCode}) và Mã ĐV mới (${newCode}) không cùng thuộc 1 đơn vị`,
      };
    }
    return {
      donVi: byOld,
      displayOld: byOld.maDonVi,
      displayNew: byOld.maDonViMoi ?? newCode,
    };
  }

  if (oldCode) {
    const byOld = lookup.byOldCode.get(oldCode);
    if (byOld) {
      return {
        donVi: byOld,
        displayOld: byOld.maDonVi,
        displayNew: byOld.maDonViMoi ?? '',
      };
    }
    return {
      displayOld: oldCode,
      displayNew: '',
      error: `Không tìm thấy Mã ĐV cũ "${oldCode}" trong Danh mục đơn vị`,
    };
  }

  const byNew = lookup.byNewCode.get(newCode);
  if (byNew) {
    return {
      donVi: byNew,
      displayOld: byNew.maDonVi,
      displayNew: byNew.maDonViMoi ?? newCode,
    };
  }
  return {
    displayOld: '',
    displayNew: newCode,
    error: `Không tìm thấy Mã ĐV mới "${newCode}" trong Danh mục đơn vị`,
  };
}

export interface StandardImportFileInput {
  name: string;
  buffer: ArrayBuffer;
}

export interface D11DiffSummary {
  newCount: number;
  unchangedCount: number;
  changedCount: number;
  onlyExistingCount: number;
  lockedSkippedUnits: Array<{ maDonVi: string; tenDonVi: string; rowCount: number }>;
}

export interface StandardImportValidationResult<TData> {
  fileError?: string;
  data: TData;
  validRowCount: number;
  previewRows: ImportPreviewRow[];
  detectedMonths?: number[];
  d11DiffSummary?: D11DiffSummary;
}

export async function downloadWorkbookBuffer(wb: ExcelJS.Workbook, fileName: string): Promise<void> {
  const buf = await wb.xlsx.writeBuffer();
  const blob = new Blob([buf], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

/**
 * Tạo & tải file mẫu Excel chuẩn cho từng loại Import.
 */
export async function downloadStandardTemplate(
  kind:
    | 'sl_nam_truoc'
    | 'd11'
    | 'c12'
    | 'da_trich_csskbd'
    | 'da_chi_thu_lao'
    | 'don_vi_phan_cong'
): Promise<void> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Mau_Import');

  if (kind === 'sl_nam_truoc') {
    ws.addRow([
      'Mã đơn vị cũ',
      'Mã đơn vị mới',
      'Năm PS',
      'Tháng PS',
      'Đợt PS',
      'Loại PS',
      'Mức đóng',
      'Số lượng',
      'Từ tháng',
      'Từ năm',
      'Đến tháng',
      'Đến năm',
    ]);
    ws.addRow([
      'AL0001Z',
      '6001326842SN6624169',
      2024,
      12,
      1,
      'Tăng cấp thẻ',
      68445,
      100,
      1,
      2025,
      12,
      2025,
    ]);
  } else if (kind === 'd11') {
    ws.addRow(['Mã đơn vị cũ', 'Mã đơn vị mới', 'Mã đợt PS', 'Thù lao']);
    ws.addRow(['AL0001Z', '6001326842SN6624169', '2025.01.000028', 4256308]);
  } else if (kind === 'c12') {
    ws.addRow(['Mã đơn vị cũ', 'Mã đơn vị mới', 'Tháng', 'Năm', 'Số thẻ', 'Tiền cuối kỳ']);
    ws.addRow(['AL0001Z', '6001326842SN6624169', 12, 2025, 5753, -3093761385]);
  } else if (kind === 'da_trich_csskbd') {
    ws.addRow(['Mã đơn vị cũ', 'Mã đơn vị mới', 'Đã trích CSSKBĐ']);
    ws.addRow(['AL0001Z', '6001326842SN6624169', 150000000]);
  } else if (kind === 'da_chi_thu_lao') {
    ws.addRow(['Mã đơn vị cũ', 'Mã đơn vị mới', 'Đã chi thù lao']);
    ws.addRow(['AL0001Z', '6001326842SN6624169', 50000000]);
  } else {
    ws.addRow(['Mã đơn vị cũ', 'Mã đơn vị mới', 'Tên đơn vị', 'User chuyên quản']);
    ws.addRow(['AL0001Z', '6001326842SN6624169', 'Trường Đại học Tây Nguyên', 'kimtoan']);
  }

  const templateFileNames: Record<typeof kind, string> = {
    don_vi_phan_cong: '1_Danh_muc_don_vi.xlsx',
    sl_nam_truoc: '2_SL_nam_truoc.xlsx',
    d11: '3_D11.xlsx',
    c12: '4_C12.xlsx',
    da_trich_csskbd: '5_CSSKBD.xlsx',
    da_chi_thu_lao: '6_Thu_lao.xlsx',
  };

  ws.getRow(1).font = { bold: true };
  await downloadWorkbookBuffer(wb, templateFileNames[kind]);
}

function matchMucDong(
  raw: unknown,
  mucDongs: ReadonlyArray<MucDongConfig>
): MucDongConfig | undefined {
  const numVal = parseExcelNumber(raw);
  if (numVal !== null) {
    const rounded = Math.round(numVal);
    const byPrice = mucDongs.find(
      (m) => m.donGiaDt === rounded || m.donGiaTong === rounded
    );
    if (byPrice) return byPrice;
  }
  const text = toStr(raw).toLowerCase();
  if (!text) return undefined;
  return mucDongs.find(
    (m) => m.maMuc.toLowerCase() === text || m.tenMuc.toLowerCase() === text
  );
}

export async function importStandardSlNamTruocValidated(
  buffer: ArrayBuffer,
  donVis: ReadonlyArray<DonVi>,
  mucDongs: ReadonlyArray<MucDongConfig>,
  separator: ThousandSeparator = '.'
): Promise<StandardImportValidationResult<Map<string, PhatSinhInput[]>>> {
  const wb = await loadExcelWorkbook(buffer);
  const ws = wb.worksheets[0];
  const data = new Map<string, PhatSinhInput[]>();
  if (!ws || ws.rowCount < 1) {
    return {
      fileError: 'File Excel trống hoặc không tìm thấy trang tính dữ liệu.',
      data,
      validRowCount: 0,
      previewRows: [],
    };
  }

  const unitCols = detectStandardUnitCols(ws);
  const off = unitCols?.offset ?? 0;
  const hNam = toStr(readCell(ws.getCell(1, 2 + off))).toLowerCase();
  const hThang = toStr(readCell(ws.getCell(1, 3 + off))).toLowerCase();
  const hMuc = toStr(readCell(ws.getCell(1, 6 + off))).toLowerCase();
  const hSl = toStr(readCell(ws.getCell(1, 7 + off))).toLowerCase();
  const headerValid =
    unitCols !== null &&
    hNam.includes('năm') &&
    hThang.includes('tháng') &&
    (hMuc.includes('mức') || hMuc.includes('đơn giá')) &&
    hSl.includes('số lượng');
  if (!headerValid || !unitCols) {
    return {
      fileError:
        'Cấu trúc tiêu đề cột dòng 1 không khớp mẫu "2. SL nam truoc.xlsx" (12 cột: Mã đơn vị cũ | Mã đơn vị mới | Năm PS | Tháng PS | Đợt PS | Loại PS | Mức đóng | Số lượng | Từ tháng | Từ năm | Đến tháng | Đến năm).',
      data,
      validRowCount: 0,
      previewRows: [],
    };
  }

  const lookup = buildUnitLookup(donVis);
  const previewRows: ImportPreviewRow[] = [];
  let validRowCount = 0;

  for (let r = 2; r <= ws.rowCount; r++) {
    const { rawOld, rawNew } = readStandardUnitCodes(ws, r, unitCols);
    const rawNamPs = readCell(ws.getCell(r, 2 + off));
    const rawThangPs = readCell(ws.getCell(r, 3 + off));
    const rawDotPs = readCell(ws.getCell(r, 4 + off));
    const rawLoaiPs = toStr(readCell(ws.getCell(r, 5 + off)));
    const rawMucDong = readCell(ws.getCell(r, 6 + off));
    const rawSoLuong = readCell(ws.getCell(r, 7 + off));
    const rawTuThang = readCell(ws.getCell(r, 8 + off));
    const rawTuNam = readCell(ws.getCell(r, 9 + off));
    const rawDenThang = readCell(ws.getCell(r, 10 + off));
    const rawDenNam = readCell(ws.getCell(r, 11 + off));

    if (
      !rawOld &&
      !rawNew &&
      toStr(rawNamPs) === '' &&
      toStr(rawThangPs) === '' &&
      toStr(rawSoLuong) === ''
    ) {
      continue;
    }

    const errors: string[] = [];
    const warnings: string[] = [];

    const unitRes = resolveUnitCodes(rawOld, rawNew, lookup, unitCols.isDual);
    if (unitRes.error) errors.push(unitRes.error);
    if (unitRes.warning) warnings.push(unitRes.warning);

    const namPsNum = parseExcelNumber(rawNamPs);
    const thangPsNum = parseExcelNumber(rawThangPs);
    const dotPsNum = parseExcelNumber(rawDotPs);
    const soLuongNum = parseExcelNumber(rawSoLuong);
    const tuThangNum = parseExcelNumber(rawTuThang);
    const tuNamNum = parseExcelNumber(rawTuNam);
    const denThangNum = parseExcelNumber(rawDenThang);
    const denNamNum = parseExcelNumber(rawDenNam);

    const namPs = namPsNum !== null ? Math.trunc(namPsNum) : NaN;
    const thangPs = thangPsNum !== null ? Math.trunc(thangPsNum) : NaN;
    const dotPs = dotPsNum !== null ? Math.trunc(dotPsNum) : NaN;
    const soLuong = soLuongNum !== null ? Math.trunc(soLuongNum) : NaN;
    const tuThang = tuThangNum !== null ? Math.trunc(tuThangNum) : NaN;
    const tuNam = tuNamNum !== null ? Math.trunc(tuNamNum) : NaN;
    const denThang = denThangNum !== null ? Math.trunc(denThangNum) : NaN;
    const denNam = denNamNum !== null ? Math.trunc(denNamNum) : NaN;

    if (!Number.isInteger(namPs) || namPs < 2000 || namPs > 2100) errors.push('Năm PS không hợp lệ');
    if (!Number.isInteger(thangPs) || thangPs < 1 || thangPs > 12) errors.push('Tháng PS không hợp lệ (1-12)');
    if (!Number.isInteger(dotPs) || dotPs < 1) errors.push('Đợt PS phải >= 1');

    const loaiPs = normalizeLoaiPs(rawLoaiPs);
    if (!loaiPs) errors.push(`Loại PS không hợp lệ ("${rawLoaiPs || 'trống'}")`);

    const md = matchMucDong(rawMucDong, mucDongs);
    if (!md) errors.push(`Không tìm thấy Mức đóng ("${toStr(rawMucDong) || 'trống'}")`);

    if (!Number.isInteger(soLuong) || soLuong === 0) errors.push('Số lượng phải khác 0');

    const validTuDen =
      Number.isInteger(tuThang) &&
      tuThang >= 1 &&
      tuThang <= 12 &&
      Number.isInteger(tuNam) &&
      tuNam >= 2000 &&
      tuNam <= 2100 &&
      Number.isInteger(denThang) &&
      denThang >= 1 &&
      denThang <= 12 &&
      Number.isInteger(denNam) &&
      denNam >= 2000 &&
      denNam <= 2100;

    if (!validTuDen) {
      errors.push('Từ/Đến tháng năm không hợp lệ');
    } else if (denNam * 12 + denThang < tuNam * 12 + tuThang) {
      errors.push('Đến tháng/năm nhỏ hơn Từ tháng/năm');
    }

    const status: ImportPreviewRow['status'] =
      errors.length > 0 ? 'error' : warnings.length > 0 ? 'warning' : 'valid';

    previewRows.push({
      rowNum: r,
      cells: {
        maDonVi: unitRes.displayOld,
        maDonViMoi: unitRes.displayNew,
        tenDonVi: unitRes.donVi?.tenDonVi ?? '—',
        dotPs:
          Number.isFinite(namPs) && Number.isFinite(thangPs) && Number.isFinite(dotPs)
            ? `${namPs}.${String(thangPs).padStart(2, '0')}.${dotPs}`
            : '—',
        loaiPs: loaiPs ?? rawLoaiPs,
        mucDong: md ? formatCurrency(md.donGiaDt, separator) : toStr(rawMucDong),
        soLuong: Number.isFinite(soLuong) ? formatCurrency(soLuong, separator) : toStr(rawSoLuong),
        hsd:
          Number.isFinite(tuThang) && Number.isFinite(denThang)
            ? `${tuThang}/${tuNam} → ${denThang}/${denNam}`
            : '—',
      },
      status,
      messages: errors.length > 0 ? errors : warnings,
    });

    if (errors.length === 0 && unitRes.donVi && loaiPs && md) {
      const targetCode = unitRes.donVi.maDonVi;
      const list = data.get(targetCode) ?? [];
      list.push({
        id: `imp_nt_${targetCode}_${r}`,
        nguon: 'NAM_TRUOC',
        thangPs,
        namPs,
        dotPs,
        loaiPs,
        mucDongId: md.id,
        soLuong,
        tuThang,
        tuNam,
        denThang,
        denNam,
      });
      data.set(targetCode, list);
      validRowCount++;
    }
  }

  return { data, validRowCount, previewRows };
}

function parseTstCommaMoney(v: unknown): number | null {
  if (v === null || v === undefined) return null;
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  let s = toStr(v);
  if (!s || s === '-' || s === '—') return null;

  s = s.replace(/[\s\u00a0]/g, '').replace(/(?:đ|₫|vnd)$/i, '');
  let negative = false;
  if (s.startsWith('(') && s.endsWith(')')) {
    negative = true;
    s = s.slice(1, -1);
  }
  s = s.replace(/,/g, '');
  if (!s || !/^[+-]?\d+(?:\.\d+)?$/.test(s)) return null;
  const n = Number(s);
  if (!Number.isFinite(n)) return null;
  return negative ? -Math.abs(n) : n;
}

function getRowMergedFreeText(ws: ExcelJS.Worksheet, row: number, maxCol = 26): string {
  const parts: string[] = [];
  let prev = '';
  for (let c = 1; c <= maxCol; c++) {
    const val = toStr(readCell(ws.getCell(row, c)));
    if (val && val !== prev) {
      parts.push(val);
      prev = val;
    }
  }
  return parts.join(' ').trim();
}

function isTstD11DetailSheet(ws: ExcelJS.Worksheet): boolean {
  let hasD11Title = false;
  let hasPhaiChiHeader = false;
  let hasThuHoiHeader = false;
  const maxScanRow = Math.min(ws.rowCount, 12);
  for (let r = 1; r <= maxScanRow; r++) {
    for (let c = 1; c <= 26; c++) {
      const txt = toStr(readCell(ws.getCell(r, c))).toLowerCase();
      if (!txt) continue;
      if (
        r <= 6 &&
        (txt.includes('mẫu d11') ||
          txt.includes('d11-ts') ||
          txt.includes('d11a-ts') ||
          txt.includes('bảng chi tiết số phải chi thù lao'))
      ) {
        hasD11Title = true;
      }
      if (r >= 7 && r <= 12) {
        if (txt.includes('phải chi thù lao')) hasPhaiChiHeader = true;
        if (txt.includes('thu hồi thù lao')) hasThuHoiHeader = true;
      }
    }
  }
  return hasD11Title || (hasPhaiChiHeader && hasThuHoiHeader);
}

function findTstD11DataStartRow(ws: ExcelJS.Worksheet): number {
  const maxScanRow = Math.min(ws.rowCount, 15);
  for (let r = 8; r <= maxScanRow; r++) {
    const colA = toStr(readCell(ws.getCell(r, 1))).toUpperCase();
    const colD = toStr(readCell(ws.getCell(r, 4)));
    const colZ = toStr(readCell(ws.getCell(r, 26)));
    if (colA === 'A' && colD === '1' && (colZ === '21' || colZ === '')) {
      return r + 1;
    }
  }
  return 12;
}

function extractUnitCodeFromTstD11(ws: ExcelJS.Worksheet): { rawCode: string; rawLine: string } {
  const candidateRows = [7, 6, 8, 5, 4, 3, 2, 1, 9, 10];
  for (const r of candidateRows) {
    if (r > ws.rowCount) continue;
    const line = getRowMergedFreeText(ws, r, 26);
    if (!line || !/mã\s*đơn\s*vị/i.test(line)) continue;
    const match = line.match(
      /mã\s*đơn\s*vị\s*[:：]?\s*([^;,\n\r]+?)(?:\s*[;,]\s*tên\s*đơn\s*vị|\s*[-–]\s*tên\s*đơn\s*vị|\s+tên\s*đơn\s*vị|$)/i
    );
    const extracted = (match?.[1] ?? '').trim().replace(/[;,:]+$/, '').trim();
    if (!extracted || /^[.\u2026_\-\s]+$/.test(extracted)) {
      return { rawCode: '', rawLine: line };
    }
    return { rawCode: extracted, rawLine: line };
  }
  return { rawCode: '', rawLine: '' };
}

function resolveSingleUnitCode(rawCode: string, lookup: UnitLookup): DonVi | undefined {
  const code = rawCode.trim().toUpperCase();
  if (!code) return undefined;
  return lookup.byOldCode.get(code) ?? lookup.byNewCode.get(code);
}

interface AggregatedD11Bucket {
  donVi: DonVi;
  namPs: number;
  thangPs: number;
  dotPs: number;
  dotKey: string;
  dotGoc: string;
  phaiChi: Decimal;
  thuHoi: Decimal;
  rowCount: number;
}

async function importLegacySingleD11Validated(
  ws: ExcelJS.Worksheet,
  unitCols: StandardUnitCols,
  donVis: ReadonlyArray<DonVi>,
  separator: ThousandSeparator,
  existingUnits?: ReadonlyArray<DonViKyInput>
): Promise<StandardImportValidationResult<Map<string, D11RecordInput[]>>> {
  const data = new Map<string, D11RecordInput[]>();
  const off = unitCols.offset;
  const lookup = buildUnitLookup(donVis);
  const existingUnitMap = new Map<string, DonViKyInput>();
  const existingRecordMap = new Map<string, D11RecordInput>();
  if (existingUnits) {
    for (const u of existingUnits) {
      existingUnitMap.set(u.maDonVi, u);
      for (const rec of u.d11Records) {
        existingRecordMap.set(`${u.maDonVi}__${buildDotKey(rec.namPs, rec.thangPs, rec.dotPs)}`, rec);
      }
    }
  }

  const previewRows: ImportPreviewRow[] = [];
  const seenBatchPerUnit = new Map<string, number>();
  const unitsInFile = new Set<string>();
  const matchedKeys = new Set<string>();
  const lockedSkippedMap = new Map<string, { maDonVi: string; tenDonVi: string; rowCount: number }>();
  let newCount = 0;
  let unchangedCount = 0;
  let changedCount = 0;
  let validRowCount = 0;

  for (let r = 2; r <= ws.rowCount; r++) {
    const { rawOld, rawNew } = readStandardUnitCodes(ws, r, unitCols);
    const dotGoc = toStr(readCell(ws.getCell(r, 2 + off)));
    const rawThuLao = readCell(ws.getCell(r, 3 + off));

    if (!rawOld && !rawNew && !dotGoc && toStr(rawThuLao) === '') continue;

    const errors: string[] = [];
    const warnings: string[] = [];

    const unitRes = resolveUnitCodes(rawOld, rawNew, lookup, unitCols.isDual);
    if (unitRes.error) errors.push(unitRes.error);
    if (unitRes.warning) warnings.push(unitRes.warning);

    let parsed: { namPs: number; thangPs: number; dotPs: number; dotKey: string } | null = null;
    if (!dotGoc) {
      errors.push('Thiếu Mã đợt PS');
    } else {
      try {
        parsed = normalizeDotPhatSinh(dotGoc);
      } catch {
        errors.push(`Mã đợt PS không đúng định dạng (${dotGoc})`);
      }
    }

    const thuLaoNum = parseExcelNumber(rawThuLao);
    if (thuLaoNum === null) {
      errors.push('Số tiền thù lao không hợp lệ');
    }

    if (unitRes.donVi && parsed) {
      const key = `${unitRes.donVi.maDonVi}__${parsed.dotKey}`;
      const prevRow = seenBatchPerUnit.get(key);
      if (prevRow !== undefined) {
        warnings.push(`Trùng Mã đợt PS với dòng ${prevRow}`);
      } else {
        seenBatchPerUnit.set(key, r);
      }
    }

    const thuLaoD11 = thuLaoNum !== null ? Math.round(thuLaoNum) : 0;
    const phaiChiNum = thuLaoD11 >= 0 ? thuLaoD11 : 0;
    const thuHoiNum = thuLaoD11 < 0 ? thuLaoD11 : 0;
    const targetUnitKy = unitRes.donVi ? existingUnitMap.get(unitRes.donVi.maDonVi) : undefined;
    const isLockedUnit = targetUnitKy?.trangThai === 'locked';
    if (isLockedUnit && unitRes.donVi) {
      errors.push('Đơn vị đã khóa số liệu — bỏ qua không ghi đè');
      const prev = lockedSkippedMap.get(unitRes.donVi.maDonVi);
      if (prev) prev.rowCount += 1;
      else {
        lockedSkippedMap.set(unitRes.donVi.maDonVi, {
          maDonVi: unitRes.donVi.maDonVi,
          tenDonVi: unitRes.donVi.tenDonVi,
          rowCount: 1,
        });
      }
    }

    let badge: string | undefined;
    let soSanh = '—';
    if (errors.length === 0 && unitRes.donVi && parsed && thuLaoNum !== null) {
      const targetCode = unitRes.donVi.maDonVi;
      unitsInFile.add(targetCode);
      if (existingUnits) {
        const key = `${targetCode}__${parsed.dotKey}`;
        matchedKeys.add(key);
        const prevRec = existingRecordMap.get(key);
        if (!prevRec) {
          newCount++;
          badge = 'Thêm mới';
          soSanh = 'Chưa có trên hệ thống';
        } else if (prevRec.thuLaoD11 === thuLaoD11) {
          unchangedCount++;
          badge = 'Trùng khớp';
          soSanh = `Khớp hiện có (${formatCurrency(prevRec.thuLaoD11, separator)})`;
        } else {
          changedCount++;
          badge = 'Đổi số tiền';
          soSanh = `Cũ: ${formatCurrency(prevRec.thuLaoD11, separator)} → Mới: ${formatCurrency(thuLaoD11, separator)}`;
          warnings.push('Thù lao thay đổi so với dữ liệu hiện có (giữ nguyên giải trình chuyên quản)');
        }
      }
    } else if (isLockedUnit) {
      soSanh = 'Đơn vị đã khóa';
    }

    const status: ImportPreviewRow['status'] =
      errors.length > 0 ? 'error' : warnings.length > 0 ? 'warning' : 'valid';

    previewRows.push({
      rowNum: r,
      cells: {
        maDonVi: unitRes.displayOld,
        maDonViMoi: unitRes.displayNew,
        tenDonVi: unitRes.donVi?.tenDonVi ?? '—',
        dotGoc,
        phaiChi: thuLaoNum !== null ? formatCurrency(phaiChiNum, separator) : '—',
        thuHoi: thuLaoNum !== null ? formatCurrency(thuHoiNum, separator) : '—',
        thuLaoD11: thuLaoNum !== null ? formatCurrency(thuLaoD11, separator) : toStr(rawThuLao),
        soSanh,
      },
      status,
      badge,
      messages: errors.length > 0 ? errors : warnings,
    });

    if (errors.length === 0 && unitRes.donVi && parsed && thuLaoNum !== null) {
      const targetCode = unitRes.donVi.maDonVi;
      const list = data.get(targetCode) ?? [];
      list.push({
        id: `imp_d11_${targetCode}_${r}`,
        maDonVi: targetCode,
        dotGoc,
        namPs: parsed.namPs,
        thangPs: parsed.thangPs,
        dotPs: parsed.dotPs,
        thuLaoD11,
      });
      data.set(targetCode, list);
      validRowCount++;
    }
  }

  let d11DiffSummary: D11DiffSummary | undefined;
  if (existingUnits) {
    let onlyExistingCount = 0;
    let sysRowNum = -1;
    for (const u of existingUnits) {
      if (u.trangThai === 'locked' || !unitsInFile.has(u.maDonVi)) continue;
      for (const rec of u.d11Records) {
        const key = `${u.maDonVi}__${buildDotKey(rec.namPs, rec.thangPs, rec.dotPs)}`;
        if (!matchedKeys.has(key)) {
          onlyExistingCount++;
          previewRows.push({
            rowNum: sysRowNum--,
            isSystemOnly: true,
            cells: {
              maDonVi: u.maDonVi,
              maDonViMoi: u.maDonViMoi ?? '',
              tenDonVi: u.tenDonVi,
              dotGoc: rec.dotGoc,
              phaiChi: formatCurrency(rec.thuLaoD11 >= 0 ? rec.thuLaoD11 : 0, separator),
              thuHoi: formatCurrency(rec.thuLaoD11 < 0 ? rec.thuLaoD11 : 0, separator),
              thuLaoD11: formatCurrency(rec.thuLaoD11, separator),
              soSanh: 'Chỉ có trên hệ thống',
            },
            status: 'warning',
            badge: 'Chỉ có trên hệ thống',
            messages: [
              'Đợt PS đang có trên hệ thống nhưng không có trong file (Gộp & Cập nhật: giữ lại; Thay thế theo đơn vị: xóa bỏ)',
            ],
          });
        }
      }
    }
    d11DiffSummary = {
      newCount,
      unchangedCount,
      changedCount,
      onlyExistingCount,
      lockedSkippedUnits: Array.from(lockedSkippedMap.values()),
    };
  }

  return { data, validRowCount, previewRows, d11DiffSummary };
}

export async function importStandardD11FilesValidated(
  files: ReadonlyArray<StandardImportFileInput>,
  donVis: ReadonlyArray<DonVi>,
  separator: ThousandSeparator = '.',
  existingUnits?: ReadonlyArray<DonViKyInput>
): Promise<StandardImportValidationResult<Map<string, D11RecordInput[]>>> {
  const data = new Map<string, D11RecordInput[]>();
  if (files.length === 0) {
    return {
      fileError: 'Chưa chọn file Excel nào để import D11a-TS.',
      data,
      validRowCount: 0,
      previewRows: [],
    };
  }

  // Giữ tương thích ngược trọn vẹn nếu chỉ chọn 1 file mẫu 3/4 cột cũ
  if (files.length === 1) {
    const singleFile = files[0]!;
    const wb = await loadExcelWorkbook(singleFile.buffer);
    const ws = wb.worksheets[0];
    if (!ws || ws.rowCount < 1) {
      return {
        fileError: 'File Excel trống hoặc không tìm thấy trang tính dữ liệu.',
        data,
        validRowCount: 0,
        previewRows: [],
      };
    }
    if (!isTstD11DetailSheet(ws)) {
      const unitCols = detectStandardUnitCols(ws);
      const off = unitCols?.offset ?? 0;
      const hDot = toStr(readCell(ws.getCell(1, 2 + off))).toLowerCase();
      const hThuLao = toStr(readCell(ws.getCell(1, 3 + off))).toLowerCase();
      if (unitCols && hDot.includes('đợt') && hThuLao.includes('thù lao')) {
        return importLegacySingleD11Validated(ws, unitCols, donVis, separator, existingUnits);
      }
      return {
        fileError:
          'File không khớp cấu trúc mẫu D11a-TS xuất từ TST hoặc mẫu 4 cột chuẩn (Mã ĐV cũ | Mã ĐV mới | Mã đợt PS | Thù lao).',
        data,
        validRowCount: 0,
        previewRows: [],
      };
    }
  }

  const lookup = buildUnitLookup(donVis);
  const existingUnitMap = new Map<string, DonViKyInput>();
  const existingRecordMap = new Map<string, D11RecordInput>();
  if (existingUnits) {
    for (const u of existingUnits) {
      existingUnitMap.set(u.maDonVi, u);
      for (const rec of u.d11Records) {
        existingRecordMap.set(`${u.maDonVi}__${buildDotKey(rec.namPs, rec.thangPs, rec.dotPs)}`, rec);
      }
    }
  }

  const aggregatedMap = new Map<string, AggregatedD11Bucket>();
  const errorPreviewRows: ImportPreviewRow[] = [];
  const lockedSkippedMap = new Map<string, { maDonVi: string; tenDonVi: string; rowCount: number }>();

  const accumulateBucket = (
    donVi: DonVi,
    parsed: { namPs: number; thangPs: number; dotPs: number; dotKey: string },
    dotGoc: string,
    phaiChiAdd: Decimal,
    thuHoiAdd: Decimal
  ) => {
    const key = `${donVi.maDonVi}__${parsed.dotKey}`;
    const existing = aggregatedMap.get(key);
    if (existing) {
      existing.phaiChi = existing.phaiChi.plus(phaiChiAdd);
      existing.thuHoi = existing.thuHoi.plus(thuHoiAdd);
      existing.rowCount += 1;
    } else {
      aggregatedMap.set(key, {
        donVi,
        namPs: parsed.namPs,
        thangPs: parsed.thangPs,
        dotPs: parsed.dotPs,
        dotKey: parsed.dotKey,
        dotGoc,
        phaiChi: phaiChiAdd,
        thuHoi: thuHoiAdd,
        rowCount: 1,
      });
    }
  };

  let errRowSeq = 1;
  for (const file of files) {
    let wb: ExcelJS.Workbook;
    try {
      wb = await loadExcelWorkbook(file.buffer);
    } catch (err) {
      errorPreviewRows.push({
        rowNum: errRowSeq++,
        cells: {
          maDonVi: '—',
          maDonViMoi: '',
          tenDonVi: `File: ${file.name}`,
          dotGoc: '—',
          phaiChi: '—',
          thuHoi: '—',
          thuLaoD11: '—',
          soSanh: 'Lỗi đọc file',
        },
        status: 'error',
        badge: 'Lỗi file',
        messages: [`File "${file.name}": ${(err as Error).message}`],
      });
      continue;
    }

    const ws = wb.worksheets[0];
    if (!ws || ws.rowCount < 1) {
      errorPreviewRows.push({
        rowNum: errRowSeq++,
        cells: {
          maDonVi: '—',
          maDonViMoi: '',
          tenDonVi: `File: ${file.name}`,
          dotGoc: '—',
          phaiChi: '—',
          thuHoi: '—',
          thuLaoD11: '—',
          soSanh: 'File trống',
        },
        status: 'error',
        badge: 'Lỗi file',
        messages: [`File "${file.name}": Trang tính trống.`],
      });
      continue;
    }

    if (isTstD11DetailSheet(ws)) {
      const { rawCode } = extractUnitCodeFromTstD11(ws);
      if (!rawCode) {
        errorPreviewRows.push({
          rowNum: errRowSeq++,
          cells: {
            maDonVi: '—',
            maDonViMoi: '',
            tenDonVi: `File: ${file.name}`,
            dotGoc: '—',
            phaiChi: '—',
            thuHoi: '—',
            thuLaoD11: '—',
            soSanh: 'Thiếu mã ĐV dòng 7',
          },
          status: 'error',
          badge: 'Lỗi mã ĐV',
          messages: [
            `File "${file.name}": Không trích xuất được Mã đơn vị tại dòng 7 (định dạng "Mã đơn vị: ...").`,
          ],
        });
        continue;
      }

      const donVi = resolveSingleUnitCode(rawCode, lookup);
      if (!donVi) {
        errorPreviewRows.push({
          rowNum: errRowSeq++,
          cells: {
            maDonVi: rawCode,
            maDonViMoi: '',
            tenDonVi: `File: ${file.name}`,
            dotGoc: '—',
            phaiChi: '—',
            thuHoi: '—',
            thuLaoD11: '—',
            soSanh: 'Không thấy trong danh mục',
          },
          status: 'error',
          badge: 'Không khớp ĐV',
          messages: [
            `File "${file.name}": Mã đơn vị "${rawCode}" tại dòng 7 chưa có trong Danh mục đơn vị.`,
          ],
        });
        continue;
      }

      const isLocked = existingUnitMap.get(donVi.maDonVi)?.trangThai === 'locked';
      if (isLocked) {
        const prev = lockedSkippedMap.get(donVi.maDonVi);
        if (prev) prev.rowCount += 1;
        else {
          lockedSkippedMap.set(donVi.maDonVi, {
            maDonVi: donVi.maDonVi,
            tenDonVi: donVi.tenDonVi,
            rowCount: 1,
          });
        }
        errorPreviewRows.push({
          rowNum: errRowSeq++,
          cells: {
            maDonVi: donVi.maDonVi,
            maDonViMoi: donVi.maDonViMoi ?? '',
            tenDonVi: donVi.tenDonVi,
            dotGoc: '—',
            phaiChi: '—',
            thuHoi: '—',
            thuLaoD11: '—',
            soSanh: 'Đơn vị đã khóa',
          },
          status: 'error',
          badge: 'Đã khóa',
          messages: [`File "${file.name}": Đơn vị ${donVi.maDonVi} đã khóa số liệu — bỏ qua không ghi đè.`],
        });
        continue;
      }

      const startRow = findTstD11DataStartRow(ws);
      let hasDataRowInFile = false;
      for (let r = startRow; r <= ws.rowCount; r++) {
        const colA = toStr(readCell(ws.getCell(r, 1)));
        const colB = toStr(readCell(ws.getCell(r, 2)));
        const colC = toStr(readCell(ws.getCell(r, 3)));
        const colD = toStr(readCell(ws.getCell(r, 4)));
        const rawO = readCell(ws.getCell(r, 15));
        const rawY = readCell(ws.getCell(r, 25));
        const rawZ = toStr(readCell(ws.getCell(r, 26)));

        const oStr = toStr(rawO);
        const yStr = toStr(rawY);
        if (!colA && !colB && !colC && !colD && !oStr && !yStr && !rawZ) continue;

        const headText = [colA, colB, colC].join(' ').trim().toLowerCase();
        if (
          /^(tổng\s*cộng|tổng\s*số|cộng(\s|$)|người\s*lập|kế\s*toán|giám\s*đốc|thủ\s*trưởng|ngày\s+\d)/i.test(
            headText
          )
        ) {
          continue;
        }
        if (!rawZ && !colD && !/^\d+$/.test(colA)) continue;

        const oVal = parseTstCommaMoney(rawO);
        const yVal = parseTstCommaMoney(rawY);
        const badO = oStr !== '' && oStr !== '-' && oStr !== '—' && oVal === null;
        const badY = yStr !== '' && yStr !== '-' && yStr !== '—' && yVal === null;

        if (badO || badY) {
          errorPreviewRows.push({
            rowNum: r,
            cells: {
              maDonVi: donVi.maDonVi,
              maDonViMoi: donVi.maDonViMoi ?? '',
              tenDonVi: donVi.tenDonVi,
              dotGoc: rawZ || '—',
              phaiChi: oStr || '0',
              thuHoi: yStr || '0',
              thuLaoD11: '—',
              soSanh: `Lỗi dòng ${r}`,
            },
            status: 'error',
            badge: 'Lỗi số tiền',
            messages: [
              `File "${file.name}" - dòng ${r}: Số tiền cột O/Y không hợp lệ (${badO ? `O="${oStr}"` : `Y="${yStr}"`}).`,
            ],
          });
          continue;
        }

        if (oVal === null && yVal === null) continue;

        if (!rawZ) {
          errorPreviewRows.push({
            rowNum: r,
            cells: {
              maDonVi: donVi.maDonVi,
              maDonViMoi: donVi.maDonViMoi ?? '',
              tenDonVi: donVi.tenDonVi,
              dotGoc: '—',
              phaiChi: oVal !== null ? formatCurrency(oVal, separator) : '0',
              thuHoi: yVal !== null ? formatCurrency(yVal === 0 ? 0 : -Math.abs(yVal), separator) : '0',
              thuLaoD11: '—',
              soSanh: `Thiếu cột Z dòng ${r}`,
            },
            status: 'error',
            badge: 'Thiếu đợt PS',
            messages: [`File "${file.name}" - dòng ${r}: Thiếu Mã đợt phát sinh tại cột Z.`],
          });
          continue;
        }

        let parsed: { namPs: number; thangPs: number; dotPs: number; dotKey: string };
        try {
          parsed = normalizeDotPhatSinh(rawZ);
        } catch {
          errorPreviewRows.push({
            rowNum: r,
            cells: {
              maDonVi: donVi.maDonVi,
              maDonViMoi: donVi.maDonViMoi ?? '',
              tenDonVi: donVi.tenDonVi,
              dotGoc: rawZ,
              phaiChi: oVal !== null ? formatCurrency(oVal, separator) : '0',
              thuHoi: yVal !== null ? formatCurrency(yVal === 0 ? 0 : -Math.abs(yVal), separator) : '0',
              thuLaoD11: '—',
              soSanh: `Lỗi cột Z dòng ${r}`,
            },
            status: 'error',
            badge: 'Sai mã đợt',
            messages: [
              `File "${file.name}" - dòng ${r}: Mã đợt phát sinh cột Z không đúng định dạng (${rawZ}).`,
            ],
          });
          continue;
        }

        hasDataRowInFile = true;
        const phaiChiAdd = oVal !== null ? new Decimal(oVal) : new Decimal(0);
        const thuHoiNum = yVal !== null ? (yVal === 0 ? 0 : -Math.abs(yVal)) : 0;
        const thuHoiAdd = new Decimal(thuHoiNum);
        accumulateBucket(
          donVi,
          parsed,
          formatDotPhatSinh(parsed.namPs, parsed.thangPs, parsed.dotPs),
          phaiChiAdd,
          thuHoiAdd
        );
      }

      if (!hasDataRowInFile) {
        errorPreviewRows.push({
          rowNum: errRowSeq++,
          cells: {
            maDonVi: donVi.maDonVi,
            maDonViMoi: donVi.maDonViMoi ?? '',
            tenDonVi: donVi.tenDonVi,
            dotGoc: '—',
            phaiChi: '0',
            thuHoi: '0',
            thuLaoD11: '0',
            soSanh: 'Không có dòng phát sinh',
          },
          status: 'warning',
          badge: 'File rỗng PS',
          messages: [
            `File "${file.name}": Không có dòng số tiền phát sinh hợp lệ nào (cột O / cột Y).`,
          ],
        });
      }
      continue;
    }

    // Hỗ trợ file mẫu 3/4 cột cũ nằm chung trong đợt chọn nhiều file
    const unitCols = detectStandardUnitCols(ws);
    const off = unitCols?.offset ?? 0;
    const hDot = toStr(readCell(ws.getCell(1, 2 + off))).toLowerCase();
    const hThuLao = toStr(readCell(ws.getCell(1, 3 + off))).toLowerCase();
    if (unitCols && hDot.includes('đợt') && hThuLao.includes('thù lao')) {
      for (let r = 2; r <= ws.rowCount; r++) {
        const { rawOld, rawNew } = readStandardUnitCodes(ws, r, unitCols);
        const dotGoc = toStr(readCell(ws.getCell(r, 2 + off)));
        const rawThuLao = readCell(ws.getCell(r, 3 + off));
        if (!rawOld && !rawNew && !dotGoc && toStr(rawThuLao) === '') continue;

        const unitRes = resolveUnitCodes(rawOld, rawNew, lookup, unitCols.isDual);
        const thuLaoNum = parseExcelNumber(rawThuLao);
        let parsed: { namPs: number; thangPs: number; dotPs: number; dotKey: string } | null = null;
        let dotErr = '';
        if (!dotGoc) dotErr = 'Thiếu Mã đợt PS';
        else {
          try {
            parsed = normalizeDotPhatSinh(dotGoc);
          } catch {
            dotErr = `Mã đợt PS không đúng định dạng (${dotGoc})`;
          }
        }

        const errs: string[] = [];
        if (unitRes.error) errs.push(`File "${file.name}" - dòng ${r}: ${unitRes.error}`);
        if (dotErr) errs.push(`File "${file.name}" - dòng ${r}: ${dotErr}`);
        if (thuLaoNum === null) errs.push(`File "${file.name}" - dòng ${r}: Số tiền thù lao không hợp lệ`);

        if (unitRes.donVi && existingUnitMap.get(unitRes.donVi.maDonVi)?.trangThai === 'locked') {
          errs.push(`File "${file.name}" - dòng ${r}: Đơn vị đã khóa số liệu — bỏ qua không ghi đè`);
          const prev = lockedSkippedMap.get(unitRes.donVi.maDonVi);
          if (prev) prev.rowCount += 1;
          else {
            lockedSkippedMap.set(unitRes.donVi.maDonVi, {
              maDonVi: unitRes.donVi.maDonVi,
              tenDonVi: unitRes.donVi.tenDonVi,
              rowCount: 1,
            });
          }
        }

        if (errs.length > 0 || !unitRes.donVi || !parsed || thuLaoNum === null) {
          errorPreviewRows.push({
            rowNum: r,
            cells: {
              maDonVi: unitRes.displayOld,
              maDonViMoi: unitRes.displayNew,
              tenDonVi: unitRes.donVi?.tenDonVi ?? `File: ${file.name}`,
              dotGoc: dotGoc || '—',
              phaiChi: '—',
              thuHoi: '—',
              thuLaoD11: toStr(rawThuLao) || '—',
              soSanh: 'Lỗi dòng',
            },
            status: 'error',
            messages: errs,
          });
          continue;
        }

        const rounded = Math.round(thuLaoNum);
        accumulateBucket(
          unitRes.donVi,
          parsed,
          dotGoc,
          rounded >= 0 ? new Decimal(rounded) : new Decimal(0),
          rounded < 0 ? new Decimal(rounded) : new Decimal(0)
        );
      }
      continue;
    }

    errorPreviewRows.push({
      rowNum: errRowSeq++,
      cells: {
        maDonVi: '—',
        maDonViMoi: '',
        tenDonVi: `File: ${file.name}`,
        dotGoc: '—',
        phaiChi: '—',
        thuHoi: '—',
        thuLaoD11: '—',
        soSanh: 'Sai cấu trúc file',
      },
      status: 'error',
      badge: 'Sai mẫu',
      messages: [
        `File "${file.name}": Không khớp cấu trúc mẫu D11a-TS xuất từ TST hoặc mẫu 4 cột chuẩn.`,
      ],
    });
  }

  const buckets = Array.from(aggregatedMap.values()).sort((a, b) => {
    const unitCmp = a.donVi.maDonVi.localeCompare(b.donVi.maDonVi, 'vi');
    if (unitCmp !== 0) return unitCmp;
    if (a.namPs !== b.namPs) return a.namPs - b.namPs;
    if (a.thangPs !== b.thangPs) return a.thangPs - b.thangPs;
    return a.dotPs - b.dotPs;
  });

  const previewRows: ImportPreviewRow[] = errorPreviewRows.map((row, i) => ({
    ...row,
    rowNum: i + 1,
  }));
  const unitsInFile = new Set<string>();
  const matchedKeys = new Set<string>();
  let newCount = 0;
  let unchangedCount = 0;
  let changedCount = 0;
  let validRowCount = 0;

  buckets.forEach((b, idx) => {
    const phaiChiNum = roundHalfAwayFromZero(b.phaiChi);
    const thuHoiNum = roundHalfAwayFromZero(b.thuHoi);
    const thuLaoD11 = roundHalfAwayFromZero(b.phaiChi.plus(b.thuHoi));
    const targetCode = b.donVi.maDonVi;
    const key = `${targetCode}__${b.dotKey}`;

    unitsInFile.add(targetCode);
    const warnings: string[] = [];
    let badge: string | undefined;
    let soSanh = `${b.rowCount} lượt`;

    if (existingUnits) {
      matchedKeys.add(key);
      const prevRec = existingRecordMap.get(key);
      if (!prevRec) {
        newCount++;
        badge = 'Thêm mới';
        soSanh = `Chưa có (${b.rowCount} lượt)`;
      } else if (prevRec.thuLaoD11 === thuLaoD11) {
        unchangedCount++;
        badge = 'Trùng khớp';
        soSanh = `Khớp hiện có (${formatCurrency(prevRec.thuLaoD11, separator)}) • ${b.rowCount} lượt`;
      } else {
        changedCount++;
        badge = 'Đổi số tiền';
        soSanh = `Cũ: ${formatCurrency(prevRec.thuLaoD11, separator)} → Mới: ${formatCurrency(thuLaoD11, separator)} (${b.rowCount} lượt)`;
        warnings.push('Thù lao thay đổi so với dữ liệu hiện có (giữ nguyên giải trình chuyên quản)');
      }
    }

    previewRows.push({
      rowNum: errorPreviewRows.length + idx + 1,
      cells: {
        maDonVi: b.donVi.maDonVi,
        maDonViMoi: b.donVi.maDonViMoi ?? '',
        tenDonVi: b.donVi.tenDonVi,
        dotGoc: b.dotGoc,
        phaiChi: formatCurrency(phaiChiNum, separator),
        thuHoi: formatCurrency(thuHoiNum, separator),
        thuLaoD11: formatCurrency(thuLaoD11, separator),
        soSanh,
      },
      status: warnings.length > 0 ? 'warning' : 'valid',
      badge,
      messages: warnings,
    });

    const list = data.get(targetCode) ?? [];
    list.push({
      id: `imp_d11_${targetCode}_${b.dotKey.replace(/\./g, '_')}`,
      maDonVi: targetCode,
      dotGoc: b.dotGoc,
      namPs: b.namPs,
      thangPs: b.thangPs,
      dotPs: b.dotPs,
      thuLaoD11,
    });
    data.set(targetCode, list);
    validRowCount++;
  });

  let d11DiffSummary: D11DiffSummary | undefined;
  if (existingUnits) {
    let onlyExistingCount = 0;
    let sysRowNum = -1;
    for (const u of existingUnits) {
      if (u.trangThai === 'locked' || !unitsInFile.has(u.maDonVi)) continue;
      for (const rec of u.d11Records) {
        const key = `${u.maDonVi}__${buildDotKey(rec.namPs, rec.thangPs, rec.dotPs)}`;
        if (!matchedKeys.has(key)) {
          onlyExistingCount++;
          previewRows.push({
            rowNum: sysRowNum--,
            isSystemOnly: true,
            cells: {
              maDonVi: u.maDonVi,
              maDonViMoi: u.maDonViMoi ?? '',
              tenDonVi: u.tenDonVi,
              dotGoc: rec.dotGoc,
              phaiChi: formatCurrency(rec.thuLaoD11 >= 0 ? rec.thuLaoD11 : 0, separator),
              thuHoi: formatCurrency(rec.thuLaoD11 < 0 ? rec.thuLaoD11 : 0, separator),
              thuLaoD11: formatCurrency(rec.thuLaoD11, separator),
              soSanh: 'Chỉ có trên hệ thống',
            },
            status: 'warning',
            badge: 'Chỉ có trên hệ thống',
            messages: [
              'Đợt PS đang có trên hệ thống nhưng không có trong file (Gộp & Cập nhật: giữ lại; Thay thế theo đơn vị: xóa bỏ)',
            ],
          });
        }
      }
    }
    d11DiffSummary = {
      newCount,
      unchangedCount,
      changedCount,
      onlyExistingCount,
      lockedSkippedUnits: Array.from(lockedSkippedMap.values()),
    };
  }

  return { data, validRowCount, previewRows, d11DiffSummary };
}

export async function importStandardD11Validated(
  buffer: ArrayBuffer,
  donVis: ReadonlyArray<DonVi>,
  separator: ThousandSeparator = '.',
  existingUnits?: ReadonlyArray<DonViKyInput>
): Promise<StandardImportValidationResult<Map<string, D11RecordInput[]>>> {
  return importStandardD11FilesValidated(
    [{ name: 'D11.xlsx', buffer }],
    donVis,
    separator,
    existingUnits
  );
}

export async function importStandardC12Validated(
  buffer: ArrayBuffer,
  donVis: ReadonlyArray<DonVi>,
  activeNamHienTai?: number,
  separator: ThousandSeparator = '.'
): Promise<StandardImportValidationResult<Map<string, C12ImportInput[]>>> {
  const wb = await loadExcelWorkbook(buffer);
  const ws = wb.worksheets[0];
  const data = new Map<string, C12ImportInput[]>();
  if (!ws || ws.rowCount < 1) {
    return {
      fileError: 'File Excel trống hoặc không tìm thấy trang tính dữ liệu.',
      data,
      validRowCount: 0,
      previewRows: [],
      detectedMonths: [],
    };
  }

  const unitCols = detectStandardUnitCols(ws);
  const off = unitCols?.offset ?? 0;
  const hThang = toStr(readCell(ws.getCell(1, 2 + off))).toLowerCase();
  const hNam = toStr(readCell(ws.getCell(1, 3 + off))).toLowerCase();
  const hSoThe = toStr(readCell(ws.getCell(1, 4 + off))).toLowerCase();
  const hTien = toStr(readCell(ws.getCell(1, 5 + off))).toLowerCase();
  const headerValid =
    unitCols !== null &&
    hThang.includes('tháng') &&
    hNam.includes('năm') &&
    hSoThe.includes('số thẻ') &&
    hTien.includes('tiền');
  if (!headerValid || !unitCols) {
    return {
      fileError:
        'Cấu trúc tiêu đề cột dòng 1 không khớp mẫu "4. C12.xlsx" (6 cột: Mã đơn vị cũ | Mã đơn vị mới | Tháng | Năm | Số thẻ | Tiền cuối kỳ).',
      data,
      validRowCount: 0,
      previewRows: [],
      detectedMonths: [],
    };
  }

  const lookup = buildUnitLookup(donVis);
  const previewRows: ImportPreviewRow[] = [];
  const seenMonthPerUnit = new Map<string, number>();
  const monthsSet = new Set<number>();
  let validRowCount = 0;

  for (let r = 2; r <= ws.rowCount; r++) {
    const { rawOld, rawNew } = readStandardUnitCodes(ws, r, unitCols);
    const rawThang = readCell(ws.getCell(r, 2 + off));
    const rawNam = readCell(ws.getCell(r, 3 + off));
    const rawSoThe = readCell(ws.getCell(r, 4 + off));
    const rawTien = readCell(ws.getCell(r, 5 + off));

    if (
      !rawOld &&
      !rawNew &&
      toStr(rawThang) === '' &&
      toStr(rawNam) === '' &&
      toStr(rawSoThe) === '' &&
      toStr(rawTien) === ''
    ) {
      continue;
    }

    const errors: string[] = [];
    const warnings: string[] = [];

    const unitRes = resolveUnitCodes(rawOld, rawNew, lookup, unitCols.isDual);
    if (unitRes.error) errors.push(unitRes.error);
    if (unitRes.warning) warnings.push(unitRes.warning);

    const thangNum = parseExcelNumber(rawThang);
    const namNum = parseExcelNumber(rawNam);
    const soTheNum = parseExcelNumber(rawSoThe);
    const tienNum = parseExcelNumber(rawTien);

    const thangKt = thangNum !== null ? Math.trunc(thangNum) : NaN;
    const nam = namNum !== null ? Math.trunc(namNum) : NaN;
    const soTheC12 = soTheNum !== null ? Math.trunc(soTheNum) : NaN;

    if (!Number.isInteger(thangKt) || thangKt < 1 || thangKt > 12) {
      errors.push('Tháng phải từ 1 đến 12');
    }
    if (!Number.isInteger(nam) || nam < 2000 || nam > 2100) {
      errors.push('Năm không hợp lệ');
    } else if (activeNamHienTai !== undefined && nam !== activeNamHienTai) {
      errors.push(`Năm ${nam} khác kỳ báo cáo hiện tại (${activeNamHienTai})`);
    }
    if (!Number.isInteger(soTheC12) || soTheC12 < 0) {
      errors.push('Số thẻ C12 phải là số nguyên >= 0');
    }
    if (tienNum === null) {
      errors.push('Tiền cuối kỳ không hợp lệ');
    }

    if (unitRes.donVi && Number.isInteger(thangKt) && thangKt >= 1 && thangKt <= 12) {
      const dupKey = `${unitRes.donVi.maDonVi}__${thangKt}`;
      const prevRow = seenMonthPerUnit.get(dupKey);
      if (prevRow !== undefined) {
        errors.push(`Trùng Mã ĐV và Tháng với dòng ${prevRow}`);
      } else {
        seenMonthPerUnit.set(dupKey, r);
      }
    }

    const tienCuoiKyGoc = tienNum !== null ? Math.round(tienNum) : 0;
    // Quy ước C12: âm = thừa tiền, dương = thiếu tiền -> đổi dấu để khớp số tiền còn lại (dương)
    const soDuDoiChieu = tienCuoiKyGoc === 0 ? 0 : -tienCuoiKyGoc;
    if (tienNum !== null && tienCuoiKyGoc > 0) {
      warnings.push('Tiền cuối kỳ dương (C12 thiếu tiền) -> Đổi dấu âm khi đối chiếu');
    }

    const status: ImportPreviewRow['status'] =
      errors.length > 0 ? 'error' : warnings.length > 0 ? 'warning' : 'valid';

    previewRows.push({
      rowNum: r,
      cells: {
        maDonVi: unitRes.displayOld,
        maDonViMoi: unitRes.displayNew,
        tenDonVi: unitRes.donVi?.tenDonVi ?? '—',
        thangNam:
          Number.isFinite(thangKt) && Number.isFinite(nam)
            ? `T${thangKt}/${nam}`
            : toStr(rawThang),
        soTheC12: Number.isFinite(soTheC12)
          ? formatCurrency(soTheC12, separator)
          : toStr(rawSoThe),
        tienCuoiKyGoc:
          tienNum !== null ? formatCurrency(tienCuoiKyGoc, separator) : toStr(rawTien),
        soDuDoiChieu:
          tienNum !== null ? formatCurrency(soDuDoiChieu, separator) : '—',
      },
      status,
      messages: errors.length > 0 ? errors : warnings,
    });

    if (errors.length === 0 && unitRes.donVi && tienNum !== null) {
      const targetCode = unitRes.donVi.maDonVi;
      const list = data.get(targetCode) ?? [];
      list.push({
        thangKt,
        soTheC12,
        soDuCuoiKy: soDuDoiChieu,
      });
      data.set(targetCode, list);
      monthsSet.add(thangKt);
      validRowCount++;
    }
  }

  return {
    data,
    validRowCount,
    previewRows,
    detectedMonths: Array.from(monthsSet).sort((a, b) => a - b),
  };
}

async function importSingleAmountValidated(
  buffer: ArrayBuffer,
  donVis: ReadonlyArray<DonVi>,
  separator: ThousandSeparator,
  headerCheck: (hAmount: string) => boolean,
  fileErrorMsg: string
): Promise<StandardImportValidationResult<Map<string, number>>> {
  const wb = await loadExcelWorkbook(buffer);
  const ws = wb.worksheets[0];
  const data = new Map<string, number>();
  if (!ws || ws.rowCount < 1) {
    return {
      fileError: 'File Excel trống hoặc không tìm thấy trang tính dữ liệu.',
      data,
      validRowCount: 0,
      previewRows: [],
    };
  }

  const unitCols = detectStandardUnitCols(ws);
  const off = unitCols?.offset ?? 0;
  const hAmount = toStr(readCell(ws.getCell(1, 2 + off))).toLowerCase();
  if (!unitCols || !headerCheck(hAmount)) {
    return {
      fileError: fileErrorMsg,
      data,
      validRowCount: 0,
      previewRows: [],
    };
  }

  const lookup = buildUnitLookup(donVis);
  const previewRows: ImportPreviewRow[] = [];
  const seenUnits = new Map<string, number>();
  let validRowCount = 0;

  for (let r = 2; r <= ws.rowCount; r++) {
    const { rawOld, rawNew } = readStandardUnitCodes(ws, r, unitCols);
    const rawAmount = readCell(ws.getCell(r, 2 + off));
    if (!rawOld && !rawNew && toStr(rawAmount) === '') continue;

    const errors: string[] = [];
    const warnings: string[] = [];

    const unitRes = resolveUnitCodes(rawOld, rawNew, lookup, unitCols.isDual);
    if (unitRes.error) errors.push(unitRes.error);
    if (unitRes.warning) warnings.push(unitRes.warning);

    const amountNum = parseExcelNumber(rawAmount);
    if (amountNum === null) {
      errors.push('Số tiền không hợp lệ');
    } else if (amountNum < 0) {
      errors.push('Số tiền không được âm');
    }

    if (unitRes.donVi) {
      const prevRow = seenUnits.get(unitRes.donVi.maDonVi);
      if (prevRow !== undefined) {
        errors.push(`Trùng Mã ĐV với dòng ${prevRow}`);
      } else {
        seenUnits.set(unitRes.donVi.maDonVi, r);
      }
    }

    const amount = amountNum !== null ? Math.round(amountNum) : 0;
    const status: ImportPreviewRow['status'] =
      errors.length > 0 ? 'error' : warnings.length > 0 ? 'warning' : 'valid';

    previewRows.push({
      rowNum: r,
      cells: {
        maDonVi: unitRes.displayOld,
        maDonViMoi: unitRes.displayNew,
        tenDonVi: unitRes.donVi?.tenDonVi ?? '—',
        soTien: amountNum !== null ? formatCurrency(amount, separator) : toStr(rawAmount),
      },
      status,
      messages: errors.length > 0 ? errors : warnings,
    });

    if (errors.length === 0 && unitRes.donVi && amountNum !== null) {
      data.set(unitRes.donVi.maDonVi, amount);
      validRowCount++;
    }
  }

  return { data, validRowCount, previewRows };
}

export async function importStandardDaTrichCsskbdValidated(
  buffer: ArrayBuffer,
  donVis: ReadonlyArray<DonVi>,
  separator: ThousandSeparator = '.'
): Promise<StandardImportValidationResult<Map<string, number>>> {
  return importSingleAmountValidated(
    buffer,
    donVis,
    separator,
    (hAmount) => hAmount.includes('csskbđ') || hAmount.includes('csskbd') || hAmount.includes('đã trích'),
    'Cấu trúc tiêu đề cột dòng 1 không khớp mẫu "5. CSSKBD.xlsx" (3 cột: Mã đơn vị cũ | Mã đơn vị mới | Đã trích CSSKBĐ).'
  );
}

export async function importStandardDaChiThuLaoValidated(
  buffer: ArrayBuffer,
  donVis: ReadonlyArray<DonVi>,
  separator: ThousandSeparator = '.'
): Promise<StandardImportValidationResult<Map<string, number>>> {
  return importSingleAmountValidated(
    buffer,
    donVis,
    separator,
    (hAmount) => hAmount.includes('thù lao') || hAmount.includes('đã chi'),
    'Cấu trúc tiêu đề cột dòng 1 không khớp mẫu "6. Thu lao.xlsx" (3 cột: Mã đơn vị cũ | Mã đơn vị mới | Đã chi thù lao).'
  );
}

export async function importStandardSlNamTruoc(
  buffer: ArrayBuffer,
  mucDongs: ReadonlyArray<MucDongConfig>
): Promise<Map<string, PhatSinhInput[]>> {
  const wb = await loadExcelWorkbook(buffer);
  const ws = wb.worksheets[0];
  const map = new Map<string, PhatSinhInput[]>();
  if (!ws) return map;

  for (let r = 2; r <= ws.rowCount; r++) {
    const code = toStr(readCell(ws.getCell(r, 1)));
    if (!code) continue;
    const namPs = Math.trunc(toNum(readCell(ws.getCell(r, 2)), 2024));
    const thangPs = Math.trunc(toNum(readCell(ws.getCell(r, 3)), 12));
    const dotPs = Math.trunc(toNum(readCell(ws.getCell(r, 4)), 1));
    const loaiPs = normalizeLoaiPs(toStr(readCell(ws.getCell(r, 5)))) ?? 'Tăng cấp thẻ';
    const md = matchMucDong(readCell(ws.getCell(r, 6)), mucDongs) ?? mucDongs[0];
    const soLuong = Math.trunc(toNum(readCell(ws.getCell(r, 7)), 0));
    const tuThang = Math.trunc(toNum(readCell(ws.getCell(r, 8)), 1));
    const tuNam = Math.trunc(toNum(readCell(ws.getCell(r, 9)), 2025));
    const denThang = Math.trunc(toNum(readCell(ws.getCell(r, 10)), 12));
    const denNam = Math.trunc(toNum(readCell(ws.getCell(r, 11)), 2025));

    if (soLuong === 0 || denNam * 12 + denThang < tuNam * 12 + tuThang) continue;
    if (!md) continue;

    const list = map.get(code) ?? [];
    list.push({
      id: `imp_nt_${code}_${r}`,
      nguon: 'NAM_TRUOC',
      thangPs,
      namPs,
      dotPs,
      loaiPs,
      mucDongId: md.id,
      soLuong,
      tuThang,
      tuNam,
      denThang,
      denNam,
    });
    map.set(code, list);
  }
  return map;
}

export async function importStandardD11(
  buffer: ArrayBuffer
): Promise<Map<string, D11RecordInput[]>> {
  const wb = await loadExcelWorkbook(buffer);
  const ws = wb.worksheets[0];
  const map = new Map<string, D11RecordInput[]>();
  if (!ws) return map;

  for (let r = 2; r <= ws.rowCount; r++) {
    const code = toStr(readCell(ws.getCell(r, 1)));
    const dotGoc = toStr(readCell(ws.getCell(r, 2)));
    const thuLaoD11 = Math.round(toNum(readCell(ws.getCell(r, 3)), 0));
    if (!code || !dotGoc) continue;
    let parsed;
    try {
      parsed = normalizeDotPhatSinh(dotGoc);
    } catch {
      continue;
    }

    const list = map.get(code) ?? [];
    list.push({
      id: `imp_d11_${code}_${r}`,
      maDonVi: code,
      dotGoc,
      namPs: parsed.namPs,
      thangPs: parsed.thangPs,
      dotPs: parsed.dotPs,
      thuLaoD11,
    });
    map.set(code, list);
  }
  return map;
}

export async function importStandardC12(
  buffer: ArrayBuffer,
  overrideThangKt?: number
): Promise<Map<string, C12ImportInput[]>> {
  const wb = await loadExcelWorkbook(buffer);
  const ws = wb.worksheets[0];
  const map = new Map<string, C12ImportInput[]>();
  if (!ws) return map;

  for (let r = 2; r <= ws.rowCount; r++) {
    const code = toStr(readCell(ws.getCell(r, 1)));
    const thangKt =
      overrideThangKt && overrideThangKt >= 1 && overrideThangKt <= 12
        ? overrideThangKt
        : Math.trunc(toNum(readCell(ws.getCell(r, 2)), 12));
    const soTheC12 = Math.trunc(toNum(readCell(ws.getCell(r, 4)), 0));
    const tienCuoiKyGoc = Math.round(toNum(readCell(ws.getCell(r, 5)), 0));
    const soDuCuoiKy = tienCuoiKyGoc === 0 ? 0 : -tienCuoiKyGoc;
    if (!code || thangKt < 1 || thangKt > 12) continue;

    const list = map.get(code) ?? [];
    list.push({ thangKt, soTheC12, soDuCuoiKy });
    map.set(code, list);
  }
  return map;
}

export async function importStandardDaChi(
  buffer: ArrayBuffer
): Promise<Map<string, { csskbdDaChi: number; thuLaoDaChi: number }>> {
  const wb = await loadExcelWorkbook(buffer);
  const ws = wb.worksheets[0];
  const map = new Map<string, { csskbdDaChi: number; thuLaoDaChi: number }>();
  if (!ws) return map;

  for (let r = 2; r <= ws.rowCount; r++) {
    const code = toStr(readCell(ws.getCell(r, 1)));
    if (!code) continue;
    map.set(code, {
      csskbdDaChi: Math.round(toNum(readCell(ws.getCell(r, 2)), 0)),
      thuLaoDaChi: Math.round(toNum(readCell(ws.getCell(r, 3)), 0)),
    });
  }
  return map;
}

export async function importStandardDaTrichCsskbd(
  buffer: ArrayBuffer
): Promise<Map<string, number>> {
  const wb = await loadExcelWorkbook(buffer);
  const ws = wb.worksheets[0];
  const map = new Map<string, number>();
  if (!ws) return map;

  for (let r = 2; r <= ws.rowCount; r++) {
    const code = toStr(readCell(ws.getCell(r, 1)));
    if (!code) continue;
    map.set(code, Math.round(toNum(readCell(ws.getCell(r, 2)), 0)));
  }
  return map;
}

export async function importStandardDaChiThuLao(
  buffer: ArrayBuffer
): Promise<Map<string, number>> {
  const wb = await loadExcelWorkbook(buffer);
  const ws = wb.worksheets[0];
  const map = new Map<string, number>();
  if (!ws) return map;

  for (let r = 2; r <= ws.rowCount; r++) {
    const code = toStr(readCell(ws.getCell(r, 1)));
    if (!code) continue;
    map.set(code, Math.round(toNum(readCell(ws.getCell(r, 2)), 0)));
  }
  return map;
}

export interface StandardUnitImportRow {
  maDonVi: string;
  maDonViMoi?: string;
  tenDonVi: string;
  chuyenQuanUsername: string;
  trangThai: 'active' | 'merged' | 'dissolved';
  ghiChu?: string;
}

export async function importStandardUnits(buffer: ArrayBuffer): Promise<StandardUnitImportRow[]> {
  const res = await importStandardUnitsValidated(buffer, new Set(), new Set());
  if (res.fileError) throw new Error(res.fileError);
  return res.validRows;
}

export async function importStandardUnitsValidated(
  buffer: ArrayBuffer,
  existingDonViCodes: ReadonlySet<string>,
  existingUsernames: ReadonlySet<string>,
  existingNewCodeToOld?: ReadonlyMap<string, string>
): Promise<{
  fileError?: string;
  validRows: StandardUnitImportRow[];
  previewRows: ImportPreviewRow[];
}> {
  const wb = await loadExcelWorkbook(buffer);
  const ws = wb.worksheets[0];
  if (!ws || ws.rowCount < 1) {
    return {
      fileError: 'File Excel trống hoặc không tìm thấy trang tính dữ liệu.',
      validRows: [],
      previewRows: [],
    };
  }

  const h1 = toStr(readCell(ws.getCell(1, 1))).toLowerCase();
  const h2 = toStr(readCell(ws.getCell(1, 2))).toLowerCase();
  const h3 = toStr(readCell(ws.getCell(1, 3))).toLowerCase();
  const h4 = toStr(readCell(ws.getCell(1, 4))).toLowerCase();
  const headerValid =
    (h1.includes('mã') && h1.includes('đơn vị')) ||
    (h3.includes('tên') && h3.includes('đơn vị')) ||
    (h2.includes('mã') && h4.includes('chuyên quản'));
  if (!headerValid) {
    return {
      fileError:
        'Cấu trúc tiêu đề cột dòng 1 không khớp mẫu "1. Danh muc don vi.xlsx" (4 cột: Mã đơn vị cũ | Mã đơn vị mới | Tên đơn vị | User chuyên quản).',
      validRows: [],
      previewRows: [],
    };
  }

  const validRows: StandardUnitImportRow[] = [];
  const previewRows: ImportPreviewRow[] = [];
  const seenOldCodes = new Map<string, number>();
  const seenNewCodes = new Map<string, number>();
  const seenResolvedKeys = new Map<string, number>();

  for (let r = 2; r <= ws.rowCount; r++) {
    const maCu = toStr(readCell(ws.getCell(r, 1))).toUpperCase();
    const maMoi = toStr(readCell(ws.getCell(r, 2))).toUpperCase();
    const tenDonVi = toStr(readCell(ws.getCell(r, 3)));
    const chuyenQuanUsername = toStr(readCell(ws.getCell(r, 4)));

    if (!maCu && !maMoi && !tenDonVi && !chuyenQuanUsername) continue;

    const errors: string[] = [];
    const warnings: string[] = [];

    if (!maCu && !maMoi) {
      errors.push('Thiếu Mã đơn vị (cần có ít nhất Mã ĐV cũ hoặc Mã ĐV mới)');
    }
    if (!tenDonVi) errors.push('Thiếu Tên đơn vị');

    if (maCu) {
      const prevRow = seenOldCodes.get(maCu);
      if (prevRow !== undefined) {
        errors.push(`Trùng Mã ĐV cũ với dòng ${prevRow}`);
      } else {
        seenOldCodes.set(maCu, r);
      }
    }

    if (maMoi) {
      const prevNewRow = seenNewCodes.get(maMoi);
      if (prevNewRow !== undefined) {
        errors.push(`Trùng Mã ĐV mới với dòng ${prevNewRow}`);
      } else {
        seenNewCodes.set(maMoi, r);
      }
    }

    const matchedOld = !maCu && maMoi ? existingNewCodeToOld?.get(maMoi) : undefined;
    const resolvedMaDonVi = maCu || matchedOld || maMoi;

    if (resolvedMaDonVi) {
      const prevKeyRow = seenResolvedKeys.get(resolvedMaDonVi);
      if (prevKeyRow !== undefined) {
        if (!errors.some((msg) => msg.includes('Trùng Mã ĐV'))) {
          errors.push(`Trùng mã định danh đơn vị với dòng ${prevKeyRow}`);
        }
      } else {
        seenResolvedKeys.set(resolvedMaDonVi, r);
      }
    }

    if (chuyenQuanUsername && !existingUsernames.has(chuyenQuanUsername.toLowerCase())) {
      warnings.push('User mới (sẽ tự tạo tài khoản mặc định)');
    } else if (!chuyenQuanUsername) {
      warnings.push('Chưa gán chuyên quản');
    }

    const isUpdate = Boolean(resolvedMaDonVi && existingDonViCodes.has(resolvedMaDonVi));
    const status: ImportPreviewRow['status'] =
      errors.length > 0 ? 'error' : warnings.length > 0 ? 'warning' : 'valid';

    previewRows.push({
      rowNum: r,
      cells: {
        maDonVi: maCu || matchedOld || '',
        maDonViMoi: maMoi,
        tenDonVi,
        chuyenQuanUsername,
      },
      status,
      messages: errors.length > 0 ? errors : warnings,
      badge: errors.length === 0 ? (isUpdate ? 'Cập nhật' : 'Thêm mới') : undefined,
    });

    if (errors.length === 0 && resolvedMaDonVi) {
      validRows.push({
        maDonVi: resolvedMaDonVi,
        maDonViMoi: maMoi || undefined,
        tenDonVi,
        chuyenQuanUsername,
        trangThai: 'active',
      });
    }
  }

  return { validRows, previewRows };
}

export async function downloadUnitImportTemplate(
  kind: 'd03a' | 'phat_sinh_tg' | 'unc' | 'ds_thang12_nam_truoc'
): Promise<void> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Sheet1');
  let fileName = `mau_import_donvi_${kind}.xlsx`;

  if (kind === 'unc') {
    ws.addRow(['Số UNC', 'Ngày UNC', 'Mã đơn vị cũ', 'Mã đơn vị mới', 'Số tiền', 'Loại UNC']);
    ws.addRow(['0001', '15/01/2025', 'AL0001Z', '6001326842SN6624169', 82134000, 'Thu']);
    ws.getCell('A2').numFmt = '@';
    fileName = '7_Mau_UNC.xlsx';
  } else if (kind === 'phat_sinh_tg') {
    ws.addRow([
      'Mã đơn vị cũ',
      'Mã đơn vị mới',
      'Họ tên',
      'Mã số BHXH',
      'Mức lương cũ',
      'Mức lương mới',
      'Từ tháng năm',
      'Đến tháng năm',
      'Ghi chú PS',
      'Ngày PS',
    ]);
    ws.addRow([
      'AL0001Z',
      '6001326842SN6624169',
      'Nguyễn Văn A',
      '6600000001',
      2340000,
      0,
      '03/2025',
      '03/2025',
      '202503; GHSố hồ sơ: 00001/2025/066.',
      '05/03/2025',
    ]);
    fileName = '8_Mau_PS_tang_giam.xlsx';
  } else if (kind === 'ds_thang12_nam_truoc') {
    ws.addRow(['maDvi', 'soBhxh', 'hoTen', 'mucLuong', 'maQt', 'pa', 'tuThang', 'soThang']);
    ws.addRow(['6001326842SN6624169', '6600000001', 'Nguyễn Văn A', 2340000, '202501000006', 'TM', '202501', 12]);
    fileName = '9_Mau_DSTG_thang12_nam_truoc.xlsx';
  } else {
    ws.addRow([
      'HO_VA_TEN',
      'SO_SO_BHXH',
      'MUC_LUONG',
      'MA_DON_VI',
      'GHI_CHU',
      'TY_LE_NSNN',
      'TU_THANG',
      'DEN_THANG',
      'SO_THANG',
      'MA_QT',
      'TYPE',
    ]);
    ws.addRow([
      'Nguyễn Văn A',
      '6600000001',
      2340000,
      '6001326842SN6624169',
      'TM',
      35,
      '202501',
      '202501',
      12,
      '202501000001',
      'T',
    ]);
    fileName = '10_Mau_D03a_TS.xlsx';
  }

  ws.getRow(1).font = { bold: true };
  await downloadWorkbookBuffer(wb, fileName);
}

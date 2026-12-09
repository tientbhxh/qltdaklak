import type ExcelJS from 'exceljs';
import { loadExcelWorkbook } from '@core/io/excel-loader';
import type { DonVi, KyBaoCao, MucDongConfig, PhanCong, UserProfile } from '@core/types';
import { computeMucDongUnitPrices } from '../engine/muc-dong';
import { normalizeDotPhatSinh } from '../engine/d11-reconcile';
import { normalizeLoaiPs, normalizeLoaiUnc, parseSmartDate } from './smart-paste';
import type {
  CumDoiChieuInput,
  D11RecordInput,
  DonViKyInput,
  PhatSinhInput,
  UncInput,
} from '../types';

export interface LegacyImportResult {
  ky: KyBaoCao;
  mucDongs: MucDongConfig[];
  donVis: DonVi[];
  profiles: UserProfile[];
  phanCongs: PhanCong[];
  donViKys: DonViKyInput[];
  stats: {
    unitCount: number;
    cumCount: number;
    uncCount: number;
    psCount: number;
    slNamTruocCount: number;
    d11Count: number;
    c12Count: number;
    specialistCount: number;
  };
}

function cellVal(cell: ExcelJS.Cell): unknown {
  const v = cell.value;
  if (v && typeof v === 'object' && 'result' in v) {
    return (v as { result?: unknown }).result;
  }
  if (v && typeof v === 'object' && 'richText' in v) {
    return (v as { richText: Array<{ text: string }> }).richText.map((r) => r.text).join('');
  }
  return v;
}

function toNum(v: unknown, fallback = 0): number {
  if (typeof v === 'number') return Number.isFinite(v) ? v : fallback;
  if (typeof v === 'string') {
    const n = Number(v.replace(/\s+/g, ''));
    return Number.isFinite(n) ? n : fallback;
  }
  return fallback;
}

function toStr(v: unknown): string {
  if (v === null || v === undefined) return '';
  return String(v).trim();
}

function excelDateToIso(v: unknown, fallbackYear: number): string {
  if (v instanceof Date && !Number.isNaN(v.getTime())) {
    return v.toISOString().slice(0, 10);
  }
  if (typeof v === 'number' && v > 30000 && v < 80000) {
    return parseSmartDate(String(Math.round(v))) ?? `${fallbackYear}-01-01`;
  }
  const s = toStr(v);
  return parseSmartDate(s) ?? `${fallbackYear}-01-01`;
}

const SYSTEM_SHEETS = new Set(['BANGTACH', 'CSSKBD', 'THULAO', 'DM', 'SL_NAMTRUOC', 'D11']);

/**
 * PA A — Import chuyển tiếp trực tiếp từ file Excel mẫu cũ (Tach so thu HSSV.xlsx).
 * Admin có thể khóa/tắt chức năng này trong Cấu hình hệ thống khi không còn sử dụng.
 */
export async function importLegacyWorkbook(
  buffer: ArrayBuffer,
  existingProfiles: ReadonlyArray<UserProfile>
): Promise<LegacyImportResult> {
  const wb = await loadExcelWorkbook(buffer);

  // 1. Đọc DM để lấy năm học Y1, Y2 và danh mục mức đóng
  const dmSheet = wb.getWorksheet('DM');
  const y1 = dmSheet ? Math.trunc(toNum(cellVal(dmSheet.getCell('J2')), 2025)) : 2025;
  const y2 = dmSheet ? Math.trunc(toNum(cellVal(dmSheet.getCell('K2')), y1 + 1)) : y1 + 1;

  const ky: KyBaoCao = {
    id: `ky-${y1}-${y2}`,
    maKy: `${y1}-${y2}`,
    namHienTai: y1,
    namSau: y2,
    trangThai: 'open',
  };

  const mucDongs: MucDongConfig[] = [
    computeMucDongUnitPrices({
      id: `md-${y1}-65`,
      kyId: ky.id,
      maMuc: 'HSSV_2340_65',
      tenMuc: 'LCS 2.340.000 (ĐT 65% / TW 30% / ĐP 5%)',
      luongCoSo: 2340000,
      tyLeBhyt: 0.045,
      tyLeDt: 0.65,
      tyLeNsTw: 0.3,
      tyLeNsDp: 0.05,
    }),
    computeMucDongUnitPrices({
      id: `md-${y1}-45`,
      kyId: ky.id,
      maMuc: 'HSSV_2340_45',
      tenMuc: 'LCS 2.340.000 (ĐT 45% / TW 50% / ĐP 5%)',
      luongCoSo: 2340000,
      tyLeBhyt: 0.045,
      tyLeDt: 0.45,
      tyLeNsTw: 0.5,
      tyLeNsDp: 0.05,
    }),
    computeMucDongUnitPrices({
      id: `md-${y1}-1800`,
      kyId: ky.id,
      maMuc: 'HSSV_1800_65',
      tenMuc: 'LCS 1.800.000 (ĐT 65% / TW 30% / ĐP 5%)',
      luongCoSo: 1800000,
      tyLeBhyt: 0.045,
      tyLeDt: 0.65,
      tyLeNsTw: 0.3,
      tyLeNsDp: 0.05,
    }),
  ];

  const findMucDongByPrice = (price: number): MucDongConfig => {
    const rounded = Math.round(price);
    return (
      mucDongs.find((m) => m.donGiaDt === rounded) ??
      mucDongs.find((m) => Math.abs(m.donGiaDt - rounded) <= 5) ??
      mucDongs[0]!
    );
  };

  // 2. Đọc BANGTACH để lấy danh sách Đơn vị + Chuyên quản + Số thu không chi thù lao + Thù lao đã chi
  const btSheet = wb.getWorksheet('BANGTACH');
  const donVis: DonVi[] = [];
  const cqMapByUnit = new Map<string, string>();
  const btExtrasByUnit = new Map<string, { thuLaoDaChi: number }>();

  const profileMap = new Map<string, UserProfile>();
  for (const p of existingProfiles) {
    profileMap.set(p.username.toLowerCase(), p);
  }

  const ensureSpecialist = (rawUsername: string): UserProfile | null => {
    const clean = rawUsername.trim();
    if (!clean || clean === '#N/A') return null;
    const key = clean.toLowerCase();
    const found = profileMap.get(key);
    if (found) return found;
    const created: UserProfile = {
      id: `usr_${key}`,
      username: clean,
      fullName: clean,
      role: 'specialist',
      mustChangePassword: true,
      isActive: true,
    };
    profileMap.set(key, created);
    return created;
  };

  if (btSheet) {
    for (let r = 9; r <= btSheet.rowCount; r++) {
      const code = toStr(cellVal(btSheet.getCell(r, 2))); // B
      const name = toStr(cellVal(btSheet.getCell(r, 3))); // C
      if (!code || code === 'Tổng cộng') continue;
      const cqRaw = toStr(cellVal(btSheet.getCell(r, 18))); // R
      const thuLaoDaChi = Math.round(toNum(cellVal(btSheet.getCell(r, 21)), 0)); // U

      donVis.push({
        maDonVi: code,
        tenDonVi: name || code,
        trangThai: 'active',
      });

      const sp = ensureSpecialist(cqRaw);
      if (sp) cqMapByUnit.set(code, sp.id);
      btExtrasByUnit.set(code, { thuLaoDaChi });
    }
  }

  // 3. Đọc CSSKBD để lấy 4 cột bổ sung, Đã trích, và Ghi chú trạng thái (sáp nhập...)
  const csskSheet = wb.getWorksheet('CSSKBD');
  const csskExtrasByUnit = new Map<
    string,
    {
      treEmNoi: number;
      treEmNgoai: number;
      khacNoi: number;
      khacNgoai: number;
      daChi: number;
      ghiChu: string;
    }
  >();

  if (csskSheet) {
    for (let r = 11; r <= csskSheet.rowCount; r++) {
      const code = toStr(cellVal(csskSheet.getCell(r, 2))); // B
      if (!code || code === 'Tổng cộng') continue;
      csskExtrasByUnit.set(code, {
        treEmNoi: Math.round(toNum(cellVal(csskSheet.getCell(r, 14)), 0)), // N
        treEmNgoai: Math.round(toNum(cellVal(csskSheet.getCell(r, 15)), 0)), // O
        khacNoi: Math.round(toNum(cellVal(csskSheet.getCell(r, 16)), 0)), // P
        khacNgoai: Math.round(toNum(cellVal(csskSheet.getCell(r, 17)), 0)), // Q
        daChi: Math.round(toNum(cellVal(csskSheet.getCell(r, 19)), 0)), // S
        ghiChu: toStr(cellVal(csskSheet.getCell(r, 21))), // U
      });
    }
  }

  // Cập nhật ghi chú sáp nhập lên danh mục đơn vị nếu có
  for (const dv of donVis) {
    const extra = csskExtrasByUnit.get(dv.maDonVi);
    if (extra?.ghiChu) {
      dv.ghiChu = extra.ghiChu;
      if (extra.ghiChu.toLowerCase().includes('sáp nhập')) {
        dv.trangThai = 'merged';
      }
    }
  }

  // 4. Đọc SL_NAMTRUOC và quy đổi sang cấu trúc PhatSinhInput (nguon = 'NAM_TRUOC')
  const slSheet = wb.getWorksheet('SL_NAMTRUOC');
  const slByUnit = new Map<string, PhatSinhInput[]>();
  let slNamTruocCount = 0;

  if (slSheet) {
    for (let r = 3; r <= slSheet.rowCount; r++) {
      const code = toStr(cellVal(slSheet.getCell(r, 1))); // A
      if (!code) continue;
      const list: PhatSinhInput[] = [];
      for (let m = 1; m <= 12; m++) {
        const qty = Math.trunc(toNum(cellVal(slSheet.getCell(r, 1 + m)), 0)); // B..M
        const lcsPrice = toNum(cellVal(slSheet.getCell(r, 25 + m)), 68445); // Z..AK
        if (qty !== 0) {
          const md = findMucDongByPrice(lcsPrice || 68445);
          list.push({
            id: `nt_${code}_m${m}`,
            nguon: 'NAM_TRUOC',
            thangPs: 12,
            namPs: y1 - 1,
            dotPs: m,
            loaiPs: 'Tăng cấp thẻ',
            mucDongId: md.id,
            soLuong: qty,
            tuThang: 1,
            tuNam: y1,
            denThang: m,
            denNam: y1,
            ghiChu: `Chuyển tiếp năm ${y1 - 1} hết hạn T${m}/${y1}`,
          });
          slNamTruocCount++;
        }
      }
      if (list.length > 0) {
        slByUnit.set(code, list);
      }
    }
  }

  // 5. Đọc D11 (tối ưu chuẩn hóa đợt)
  const d11Sheet = wb.getWorksheet('D11');
  const d11ByUnit = new Map<string, D11RecordInput[]>();
  let d11Count = 0;

  if (d11Sheet) {
    for (let r = 2; r <= d11Sheet.rowCount; r++) {
      const code = toStr(cellVal(d11Sheet.getCell(r, 1))); // A
      const dotGoc = toStr(cellVal(d11Sheet.getCell(r, 2))); // B
      const thuLaoD11 = Math.round(toNum(cellVal(d11Sheet.getCell(r, 3)), 0)); // C
      if (!code || !dotGoc) continue;

      let parsedDot: { namPs: number; thangPs: number; dotPs: number };
      try {
        parsedDot = normalizeDotPhatSinh(dotGoc);
      } catch {
        continue;
      }

      const flagNamTruoc = toStr(cellVal(d11Sheet.getCell(r, 5))).toUpperCase() === 'X';
      const flagNamSau = toStr(cellVal(d11Sheet.getCell(r, 6))).toUpperCase() === 'X';
      const flagPsSai = toStr(cellVal(d11Sheet.getCell(r, 7))).toUpperCase() === 'X';

      let nguyenNhanOnlyD11: D11RecordInput['nguyenNhanOnlyD11'];
      if (flagNamTruoc) nguyenNhanOnlyD11 = 'Thu năm trước';
      else if (flagNamSau) nguyenNhanOnlyD11 = 'Thu năm sau';
      else if (flagPsSai) nguyenNhanOnlyD11 = 'PS sai/Tăng lại';

      const arr = d11ByUnit.get(code) ?? [];
      arr.push({
        id: `d11_${code}_${r}`,
        maDonVi: code,
        dotGoc,
        namPs: parsedDot.namPs,
        thangPs: parsedDot.thangPs,
        dotPs: parsedDot.dotPs,
        thuLaoD11,
        nguyenNhanOnlyD11,
      });
      d11ByUnit.set(code, arr);
      d11Count++;
    }
  }

  // 6. Đọc từng sheet đơn vị
  const donViKys: DonViKyInput[] = [];
  let cumCount = 0;
  let uncCount = 0;
  let psCount = 0;
  let c12Count = 0;

  for (const dv of donVis) {
    const ws = wb.getWorksheet(dv.maDonVi);
    const cqId = cqMapByUnit.get(dv.maDonVi);
    const cqUsername = cqId
      ? Array.from(profileMap.values()).find((p) => p.id === cqId)?.username
      : undefined;

    const csskbdThang: boolean[] = Array<boolean>(12).fill(false);
    const cums: CumDoiChieuInput[] = [];
    const c12Imports: DonViKyInput['c12Imports'] = [];

    if (ws) {
      // B6:M6 là 12 tháng đủ ĐK CSSKBĐ
      for (let m = 1; m <= 12; m++) {
        const mark = toStr(cellVal(ws.getCell(6, 1 + m)));
        csskbdThang[m - 1] = mark.length > 0;
      }

      // AB7 là Tháng KT, AC10 là Số dư cuối kỳ C12-TS
      const thangKt = Math.trunc(toNum(cellVal(ws.getCell('AB7')), 12));
      const ac10Raw = cellVal(ws.getCell('AC10'));
      if (ac10Raw !== null && ac10Raw !== undefined && toStr(ac10Raw) !== '') {
        const c12Val = Math.round(toNum(ac10Raw, 0));
        c12Imports.push({
          thangKt: thangKt >= 1 && thangKt <= 12 ? thangKt : 12,
          soDuCuoiKy: c12Val,
        });
        c12Count++;
      }

      // Gom các dòng 11+ thành Cụm đối chiếu: mỗi khi cột A hoặc B/C bắt đầu 1 UNC mới (hoặc chưa có cụm nào), mở cụm mới
      let currentCum: CumDoiChieuInput | null = null;
      const maxRow = Math.min(ws.rowCount, 500);

      for (let r = 11; r <= maxRow; r++) {
        const aRaw = cellVal(ws.getCell(r, 1)); // Số tiền UNC
        const bRaw = cellVal(ws.getCell(r, 2)); // Ngày UNC
        const cRaw = toStr(cellVal(ws.getCell(r, 3))); // Loại UNC

        const dRaw = toNum(cellVal(ws.getCell(r, 4)), 0); // Tháng PS
        const eRaw = toNum(cellVal(ws.getCell(r, 5)), 0); // Năm PS
        const fRaw = toNum(cellVal(ws.getCell(r, 6)), 0); // Đợt PS
        const gRaw = toStr(cellVal(ws.getCell(r, 7))); // Loại PS
        const hRaw = toNum(cellVal(ws.getCell(r, 8)), 0); // Đơn giá (Lương CS)
        const iRaw = toNum(cellVal(ws.getCell(r, 9)), 0); // Số lượng
        const jRaw = toNum(cellVal(ws.getCell(r, 10)), 0); // Từ tháng
        const kRaw = toNum(cellVal(ws.getCell(r, 11)), 0); // Từ năm
        const lRaw = toNum(cellVal(ws.getCell(r, 12)), 0); // Đến tháng
        const mRaw = toNum(cellVal(ws.getCell(r, 13)), 0); // Đến năm
        const uRaw = toStr(cellVal(ws.getCell(r, 21))); // Lý do chênh lệch
        const zRaw = toStr(cellVal(ws.getCell(r, 26))); // Ghi chú

        const hasUnc =
          (aRaw !== null && aRaw !== undefined && toStr(aRaw) !== '') ||
          cRaw.length > 0;
        const hasPs = gRaw.length > 0 && iRaw !== 0 && kRaw >= 2000 && mRaw >= 2000;

        if (!hasUnc && !hasPs) continue;

        if (hasUnc || !currentCum) {
          // Trường hợp có 2 dòng UNC liên tiếp (vd hoàn ứng +/- ở dòng 11, 12 AL0001Z) trước khi tới phát sinh:
          // Nếu cụm hiện tại vừa mới mở và chưa có dòng PS nào, gộp thêm UNC vào cùng cụm!
          if (
            hasUnc &&
            currentCum &&
            currentCum.phatSinhs.length === 0 &&
            !hasPs
          ) {
            const uncItem: UncInput = {
              id: `unc_${dv.maDonVi}_${r}`,
              soTienUnc: Math.round(toNum(aRaw, 0)),
              ngayUnc: excelDateToIso(bRaw, y1),
              loaiUnc: normalizeLoaiUnc(cRaw) ?? 'Thu',
            };
            currentCum.uncs.push(uncItem);
            uncCount++;
          } else {
            currentCum = {
              id: `cum_${dv.maDonVi}_${cums.length + 1}`,
              stt: cums.length + 1,
              uncs: [],
              phatSinhs: [],
            };
            cums.push(currentCum);
            cumCount++;

            if (hasUnc) {
              currentCum.uncs.push({
                id: `unc_${dv.maDonVi}_${r}`,
                soTienUnc: Math.round(toNum(aRaw, 0)),
                ngayUnc: excelDateToIso(bRaw, y1),
                loaiUnc: normalizeLoaiUnc(cRaw) ?? 'Thu',
              });
              uncCount++;
            }
          }
        }

        if (hasPs && currentCum) {
          const loaiPs = normalizeLoaiPs(gRaw) ?? 'Tăng cấp thẻ';
          const md = findMucDongByPrice(hRaw || 68445);
          const tuThang = Math.max(1, Math.min(12, Math.trunc(jRaw || 1)));
          const tuNam = Math.trunc(kRaw);
          const denThang = Math.max(1, Math.min(12, Math.trunc(lRaw || 12)));
          const denNam = Math.trunc(mRaw);

          if (denNam * 12 + denThang >= tuNam * 12 + tuThang) {
            currentCum.phatSinhs.push({
              id: `ps_${dv.maDonVi}_${r}`,
              cumId: currentCum.id,
              nguon: 'NAM_NAY',
              thangPs: Math.max(1, Math.min(12, Math.trunc(dRaw || 1))),
              namPs: Math.trunc(eRaw || y1),
              dotPs: Math.max(1, Math.trunc(fRaw || 1)),
              loaiPs,
              mucDongId: md.id,
              soLuong: Math.trunc(iRaw),
              tuThang,
              tuNam,
              denThang,
              denNam,
              lyDoChenhLech: uRaw || undefined,
              ghiChu: zRaw || undefined,
            });
            psCount++;
          }
        }
      }
    }

    const csskExtra = csskExtrasByUnit.get(dv.maDonVi);
    const btExtra = btExtrasByUnit.get(dv.maDonVi);

    donViKys.push({
      ky,
      maDonVi: dv.maDonVi,
      tenDonVi: dv.tenDonVi,
      chuyenQuanUsername: cqUsername,
      csskbdThang,
      tyLeCsskbd: 0.05,
      csskbdTreEmNoiTinh: csskExtra?.treEmNoi ?? 0,
      csskbdTreEmNgoaiTinh: csskExtra?.treEmNgoai ?? 0,
      csskbdKhacNoiTinh: csskExtra?.khacNoi ?? 0,
      csskbdKhacNgoaiTinh: csskExtra?.khacNgoai ?? 0,
      csskbdGhiChu: csskExtra?.ghiChu || undefined,
      csskbdDaChi: csskExtra?.daChi ?? 0,
      thuLaoDaChi: btExtra?.thuLaoDaChi ?? 0,
      thuLaoDieuChinh: 0,
      trangThai: 'draft',
      cums,
      slNamTruoc: slByUnit.get(dv.maDonVi) ?? [],
      d11Records: d11ByUnit.get(dv.maDonVi) ?? [],
      c12Imports,
    });
  }

  // Loại bỏ các sheet không nằm trong BANGTACH (nếu có) — chỉ giữ danh sách chính thức
  const phanCongs: PhanCong[] = [];
  for (const [maDonVi, chuyenQuanId] of cqMapByUnit.entries()) {
    phanCongs.push({
      id: `pc_${ky.id}_${maDonVi}`,
      kyId: ky.id,
      maDonVi,
      chuyenQuanId,
    });
  }

  // Đếm chuyên quản mới
  const specialistCount = Array.from(profileMap.values()).filter(
    (p) => p.role === 'specialist'
  ).length;

  // Giữ biến SYSTEM_SHEETS tránh warning nếu mở rộng sau
  void SYSTEM_SHEETS;

  return {
    ky,
    mucDongs,
    donVis,
    profiles: Array.from(profileMap.values()),
    phanCongs,
    donViKys,
    stats: {
      unitCount: donViKys.length,
      cumCount,
      uncCount,
      psCount,
      slNamTruocCount,
      d11Count,
      c12Count,
      specialistCount,
    },
  };
}

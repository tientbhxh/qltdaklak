import { sumExact } from '@core/math/decimal';
import { summarizeD11ExplainedDiff } from './d11-reconcile';
import type { D11BatchReconcileItem, UnitSummaryResult } from '../types';

/**
 * Mẫu 1: 1. Mau Bang tach.xlsx (17 cột A -> Q, không có cột phụ lục)
 */
export interface BangTachReportRow {
  stt: number;
  maDonVi: string;
  maDonViMoi?: string;
  tenDonVi: string;
  chuyenQuan?: string;
  tongSoThe: number; // 1=2+3
  theY1: number; // 2
  theY2: number; // 3
  tongThucThu: number; // 4=5+6
  thucThuY1: number; // 5
  thucThuY2: number; // 6
  tongHoanTra: number; // 7=8+9
  hoanTraY1: number; // 8
  hoanTraY2: number; // 9
  sauTruHoanTra: number; // 10=4-7=11+12
  hssvDongY1: number; // 11
  hssvDongY2: number; // 12
  nsHoTroY1: number; // 13
  nsHoTroY2: number; // 14
}

/**
 * Mẫu 2: 2. Mau CSSKBD.xlsx (21 cột A -> U)
 */
export interface CsskbdReportRow {
  stt: number;
  maDonVi: string;
  maDonViMoi?: string;
  tenDonVi: string;
  chuyenQuan?: string;
  cot1DtNamTruoc: number; // 1 (Từ SL_NAMTRUOC)
  cot2NsNamTruoc: number; // 2 (Từ SL_NAMTRUOC)
  cot3DtNamNayY1: number; // 3
  cot4NsNamNayY1: number; // 4
  cot5DtNamNayY2: number; // 5
  cot6NsNamNayY2: number; // 6
  cot7PhaiTrichChuan: number; // 7=(1+2+3+4)*5%
  cot7aSoThang: number; // 7a
  cot7bCanCuTrich: number; // 7b (Sau lọc tháng đủ ĐK)
  cot7cSauDieuChinh: number; // 7c
  cot8TreEmNoiTinh: number; // 8
  cot9TreEmNgoaiTinh: number; // 9
  cot10KhacNoiTinh: number; // 10
  cot11KhacNgoaiTinh: number; // 11
  cot12TongPhaiTrich: number; // 12=7c+8+9+10+11
  cot13DaTrich: number; // 13
  cot14ConPhaiTrich: number; // 14=12-13
  cot15GhiChu: string; // 15
}

/**
 * Mẫu 3: 3. Mau Thu lao.xlsx (16 cột A -> P)
 * Cột 9 ("Điều chỉnh thù lao (Đối với trường hợp đóng liên tục từ 12 tháng trở lên)") mặc định = 0 trên mẫu biểu.
 */
export interface ThuLaoReportRow {
  stt: number;
  maDonVi: string;
  maDonViMoi?: string;
  tenDonVi: string;
  chuyenQuan?: string;
  tongSoThe: number; // 1=3+5+7
  tongThucThu: number; // 2=4+6+8
  duoi6The: number; // 3
  duoi6Tien: number; // 4
  tu6Den11The: number; // 5
  tu6Den11Tien: number; // 6
  tu12The: number; // 7
  tu12Tien: number; // 8
  dieuChinh12Thang: number; // 9 (Mặc định = 0 trên mẫu biểu)
  phaiChi: number; // 10
  daChi: number; // 11
  conPhaiChi: number; // 12=10-11
  ghiChu: string; // 13
}

export interface D11ReportRow extends D11BatchReconcileItem {
  maDonVi: string;
  maDonViMoi?: string;
  tenDonVi: string;
  chuyenQuan?: string;
}

export interface C12ReportRow {
  stt: number;
  maDonVi: string;
  maDonViMoi?: string;
  tenDonVi: string;
  chuyenQuan?: string;
  thangKt: number;
  soTheConHsd: number;
  c12SoThe: number | null;
  chenhLechThe: number | null;
  tongTienConLai: number;
  c12SoDuCuoiKy: number | null;
  chenhLech: number | null;
  datYeuCau: boolean | null;
}

export interface ReviewStatusBySpecialistRow {
  stt: number;
  chuyenQuan: string;
  hoTen: string;
  tongDonVi: number;
  dangRaSoat: number;
  dangRaSoatConVanDe: number;
  dangRaSoatLechUnc: number;
  dangRaSoatLechC12: number;
  dangRaSoatChuaTmD11: number;
  choDuyet: number;
  daChotKhoa: number;
  tyLeHoanThanh: number;
}

export interface BuildReportsOptions {
  d11Reasons?: ReadonlyArray<{ label: string; requireDetail: boolean }>;
  fullNameByUsername?: ReadonlyMap<string, string>;
}

export interface FiveReportsBundle {
  bangTach: {
    rows: BangTachReportRow[];
    totals: Omit<BangTachReportRow, 'stt' | 'maDonVi' | 'maDonViMoi' | 'tenDonVi' | 'chuyenQuan'>;
  };
  csskbd: {
    rows: CsskbdReportRow[];
    totals: Omit<
      CsskbdReportRow,
      'stt' | 'maDonVi' | 'maDonViMoi' | 'tenDonVi' | 'chuyenQuan' | 'cot7aSoThang' | 'cot15GhiChu'
    >;
  };
  thuLao: {
    rows: ThuLaoReportRow[];
    totals: Omit<ThuLaoReportRow, 'stt' | 'maDonVi' | 'maDonViMoi' | 'tenDonVi' | 'chuyenQuan' | 'ghiChu'>;
  };
  d11Reconcile: D11ReportRow[];
  c12Reconcile: C12ReportRow[];
  reviewStatusBySpecialist: {
    rows: ReviewStatusBySpecialistRow[];
    totals: Omit<ReviewStatusBySpecialistRow, 'stt' | 'chuyenQuan' | 'hoTen'>;
  };
}

const UNASSIGNED_SPECIALIST = '(Chưa phân công)';

/**
 * Sinh trọn bộ Báo cáo đầu ra chuẩn của Module 1 từ danh sách kết quả các đơn vị.
 */
export function buildFiveReports(
  units: ReadonlyArray<UnitSummaryResult>,
  c12ThangKt = 12,
  options?: BuildReportsOptions
): FiveReportsBundle {
  const bangTachRows: BangTachReportRow[] = units.map((u, idx) => ({
    stt: idx + 1,
    maDonVi: u.maDonVi,
    maDonViMoi: u.maDonViMoi,
    tenDonVi: u.tenDonVi,
    chuyenQuan: u.chuyenQuanUsername,
    tongSoThe: u.tongSoThe,
    theY1: u.soTheY1,
    theY2: u.soTheY2,
    tongThucThu: u.tongThucThu,
    thucThuY1: u.thucThuY1,
    thucThuY2: u.thucThuY2,
    tongHoanTra: u.tongHoanTra,
    hoanTraY1: u.hoanTraY1,
    hoanTraY2: u.hoanTraY2,
    sauTruHoanTra: u.sauTruHoanTra,
    hssvDongY1: u.hssvDongY1,
    hssvDongY2: u.hssvDongY2,
    nsHoTroY1: u.nsHoTroY1,
    nsHoTroY2: u.nsHoTroY2,
  }));

  const csskbdRows: CsskbdReportRow[] = units.map((u, idx) => ({
    stt: idx + 1,
    maDonVi: u.maDonVi,
    maDonViMoi: u.maDonViMoi,
    tenDonVi: u.tenDonVi,
    chuyenQuan: u.chuyenQuanUsername,
    cot1DtNamTruoc: u.slNamTruocDtY1,
    cot2NsNamTruoc: u.slNamTruocNsY1,
    cot3DtNamNayY1: u.hssvDongY1,
    cot4NsNamNayY1: u.nsHoTroY1,
    cot5DtNamNayY2: u.hssvDongY2,
    cot6NsNamNayY2: u.nsHoTroY2,
    cot7PhaiTrichChuan: u.csskbdChuan12Thang,
    cot7aSoThang: u.soThangDuDkCsskbd,
    cot7bCanCuTrich: u.canCuCsskbdNamTruoc + u.canCuCsskbdNamNay,
    cot7cSauDieuChinh: u.csskbdHssvPhaiTrich,
    cot8TreEmNoiTinh: u.csskbdTreEmNoiTinh,
    cot9TreEmNgoaiTinh: u.csskbdTreEmNgoaiTinh,
    cot10KhacNoiTinh: u.csskbdKhacNoiTinh,
    cot11KhacNgoaiTinh: u.csskbdKhacNgoaiTinh,
    cot12TongPhaiTrich: u.csskbdTongPhaiTrich,
    cot13DaTrich: u.csskbdDaTrich,
    cot14ConPhaiTrich: u.csskbdConPhaiTrich,
    cot15GhiChu: u.csskbdGhiChu ?? '',
  }));

  const thuLaoRows: ThuLaoReportRow[] = units.map((u, idx) => ({
    stt: idx + 1,
    maDonVi: u.maDonVi,
    maDonViMoi: u.maDonViMoi,
    tenDonVi: u.tenDonVi,
    chuyenQuan: u.chuyenQuanUsername,
    tongSoThe:
      u.thuLaoKhungDuoi6.soThe + u.thuLaoKhung6Den11.soThe + u.thuLaoKhungTu12.soThe,
    tongThucThu:
      u.thuLaoKhungDuoi6.tienThucThu +
      u.thuLaoKhung6Den11.tienThucThu +
      u.thuLaoKhungTu12.tienThucThu,
    duoi6The: u.thuLaoKhungDuoi6.soThe,
    duoi6Tien: u.thuLaoKhungDuoi6.tienThucThu,
    tu6Den11The: u.thuLaoKhung6Den11.soThe,
    tu6Den11Tien: u.thuLaoKhung6Den11.tienThucThu,
    tu12The: u.thuLaoKhungTu12.soThe,
    tu12Tien: u.thuLaoKhungTu12.tienThucThu,
    dieuChinh12Thang: 0, // Cột 9 mặc định = 0 trên mẫu biểu
    phaiChi: u.thuLaoPhaiChi,
    daChi: u.thuLaoDaChi,
    conPhaiChi: u.thuLaoConPhaiChi,
    ghiChu: '',
  }));

  const d11Reconcile: D11ReportRow[] = [];
  for (const u of units) {
    for (const item of u.d11Reconcile.items) {
      if (item.status !== 'matched_exact') {
        d11Reconcile.push({
          ...item,
          maDonVi: u.maDonVi,
          maDonViMoi: u.maDonViMoi,
          tenDonVi: u.tenDonVi,
          chuyenQuan: u.chuyenQuanUsername,
        });
      }
    }
  }

  const c12Reconcile: C12ReportRow[] = units.map((u, idx) => {
    const res = u.c12ByMonth[c12ThangKt];
    return {
      stt: idx + 1,
      maDonVi: u.maDonVi,
      maDonViMoi: u.maDonViMoi,
      tenDonVi: u.tenDonVi,
      chuyenQuan: u.chuyenQuanUsername,
      thangKt: c12ThangKt,
      soTheConHsd: res?.soTheConHsd ?? 0,
      c12SoThe: res?.c12SoThe ?? null,
      chenhLechThe: res?.chenhLechThe ?? null,
      tongTienConLai: res?.tongTienConLai ?? 0,
      c12SoDuCuoiKy: res?.c12SoDuCuoiKy ?? null,
      chenhLech: res?.chenhLech ?? null,
      datYeuCau: res?.datYeuCau ?? null,
    };
  });

  const reviewMap = new Map<
    string,
    {
      tongDonVi: number;
      dangRaSoat: number;
      dangRaSoatConVanDe: number;
      dangRaSoatLechUnc: number;
      dangRaSoatLechC12: number;
      dangRaSoatChuaTmD11: number;
      choDuyet: number;
      daChotKhoa: number;
    }
  >();

  for (const u of units) {
    const cq = u.chuyenQuanUsername?.trim() || UNASSIGNED_SPECIALIST;
    let bucket = reviewMap.get(cq);
    if (!bucket) {
      bucket = {
        tongDonVi: 0,
        dangRaSoat: 0,
        dangRaSoatConVanDe: 0,
        dangRaSoatLechUnc: 0,
        dangRaSoatLechC12: 0,
        dangRaSoatChuaTmD11: 0,
        choDuyet: 0,
        daChotKhoa: 0,
      };
      reviewMap.set(cq, bucket);
    }

    bucket.tongDonVi++;
    if (u.trangThai === 'submitted') {
      bucket.choDuyet++;
    } else if (u.trangThai === 'locked') {
      bucket.daChotKhoa++;
    } else {
      bucket.dangRaSoat++;
      const hasUncDiff = u.tongChenhLechUnc !== 0;
      const c12 = u.c12ByMonth[c12ThangKt];
      const hasC12Diff = Boolean(
        c12 && c12.datYeuCau === false && (c12.chenhLech !== null || c12.chenhLechThe !== null)
      );
      const unexplainedD11 = options?.d11Reasons
        ? summarizeD11ExplainedDiff(u.d11Reconcile.items, options.d11Reasons).unexplainedCount
        : u.d11Reconcile.missingExplanationsCount;
      const hasChuaTmD11 = unexplainedD11 > 0;

      if (hasUncDiff) bucket.dangRaSoatLechUnc++;
      if (hasC12Diff) bucket.dangRaSoatLechC12++;
      if (hasChuaTmD11) bucket.dangRaSoatChuaTmD11++;
      if (hasUncDiff || hasC12Diff || hasChuaTmD11) {
        bucket.dangRaSoatConVanDe++;
      }
    }
  }

  const sortedCqs = Array.from(reviewMap.keys()).sort((a, b) => {
    if (a === UNASSIGNED_SPECIALIST) return 1;
    if (b === UNASSIGNED_SPECIALIST) return -1;
    return a.localeCompare(b, 'vi');
  });

  const reviewRows: ReviewStatusBySpecialistRow[] = sortedCqs.map((cq, idx) => {
    const b = reviewMap.get(cq)!;
    const tyLeHoanThanh =
      b.tongDonVi > 0
        ? Math.round(((b.choDuyet + b.daChotKhoa) / b.tongDonVi) * 1000) / 10
        : 0;
    return {
      stt: idx + 1,
      chuyenQuan: cq,
      hoTen: options?.fullNameByUsername?.get(cq) ?? '',
      ...b,
      tyLeHoanThanh,
    };
  });

  const totalDonViAll = sumExact(reviewRows.map((r) => r.tongDonVi));
  const totalChoDuyetAll = sumExact(reviewRows.map((r) => r.choDuyet));
  const totalDaChotAll = sumExact(reviewRows.map((r) => r.daChotKhoa));

  return {
    bangTach: {
      rows: bangTachRows,
      totals: {
        tongSoThe: sumExact(bangTachRows.map((r) => r.tongSoThe)),
        theY1: sumExact(bangTachRows.map((r) => r.theY1)),
        theY2: sumExact(bangTachRows.map((r) => r.theY2)),
        tongThucThu: sumExact(bangTachRows.map((r) => r.tongThucThu)),
        thucThuY1: sumExact(bangTachRows.map((r) => r.thucThuY1)),
        thucThuY2: sumExact(bangTachRows.map((r) => r.thucThuY2)),
        tongHoanTra: sumExact(bangTachRows.map((r) => r.tongHoanTra)),
        hoanTraY1: sumExact(bangTachRows.map((r) => r.hoanTraY1)),
        hoanTraY2: sumExact(bangTachRows.map((r) => r.hoanTraY2)),
        sauTruHoanTra: sumExact(bangTachRows.map((r) => r.sauTruHoanTra)),
        hssvDongY1: sumExact(bangTachRows.map((r) => r.hssvDongY1)),
        hssvDongY2: sumExact(bangTachRows.map((r) => r.hssvDongY2)),
        nsHoTroY1: sumExact(bangTachRows.map((r) => r.nsHoTroY1)),
        nsHoTroY2: sumExact(bangTachRows.map((r) => r.nsHoTroY2)),
      },
    },
    csskbd: {
      rows: csskbdRows,
      totals: {
        cot1DtNamTruoc: sumExact(csskbdRows.map((r) => r.cot1DtNamTruoc)),
        cot2NsNamTruoc: sumExact(csskbdRows.map((r) => r.cot2NsNamTruoc)),
        cot3DtNamNayY1: sumExact(csskbdRows.map((r) => r.cot3DtNamNayY1)),
        cot4NsNamNayY1: sumExact(csskbdRows.map((r) => r.cot4NsNamNayY1)),
        cot5DtNamNayY2: sumExact(csskbdRows.map((r) => r.cot5DtNamNayY2)),
        cot6NsNamNayY2: sumExact(csskbdRows.map((r) => r.cot6NsNamNayY2)),
        cot7PhaiTrichChuan: sumExact(csskbdRows.map((r) => r.cot7PhaiTrichChuan)),
        cot7bCanCuTrich: sumExact(csskbdRows.map((r) => r.cot7bCanCuTrich)),
        cot7cSauDieuChinh: sumExact(csskbdRows.map((r) => r.cot7cSauDieuChinh)),
        cot8TreEmNoiTinh: sumExact(csskbdRows.map((r) => r.cot8TreEmNoiTinh)),
        cot9TreEmNgoaiTinh: sumExact(csskbdRows.map((r) => r.cot9TreEmNgoaiTinh)),
        cot10KhacNoiTinh: sumExact(csskbdRows.map((r) => r.cot10KhacNoiTinh)),
        cot11KhacNgoaiTinh: sumExact(csskbdRows.map((r) => r.cot11KhacNgoaiTinh)),
        cot12TongPhaiTrich: sumExact(csskbdRows.map((r) => r.cot12TongPhaiTrich)),
        cot13DaTrich: sumExact(csskbdRows.map((r) => r.cot13DaTrich)),
        cot14ConPhaiTrich: sumExact(csskbdRows.map((r) => r.cot14ConPhaiTrich)),
      },
    },
    thuLao: {
      rows: thuLaoRows,
      totals: {
        tongSoThe: sumExact(thuLaoRows.map((r) => r.tongSoThe)),
        tongThucThu: sumExact(thuLaoRows.map((r) => r.tongThucThu)),
        duoi6The: sumExact(thuLaoRows.map((r) => r.duoi6The)),
        duoi6Tien: sumExact(thuLaoRows.map((r) => r.duoi6Tien)),
        tu6Den11The: sumExact(thuLaoRows.map((r) => r.tu6Den11The)),
        tu6Den11Tien: sumExact(thuLaoRows.map((r) => r.tu6Den11Tien)),
        tu12The: sumExact(thuLaoRows.map((r) => r.tu12The)),
        tu12Tien: sumExact(thuLaoRows.map((r) => r.tu12Tien)),
        dieuChinh12Thang: 0,
        phaiChi: sumExact(thuLaoRows.map((r) => r.phaiChi)),
        daChi: sumExact(thuLaoRows.map((r) => r.daChi)),
        conPhaiChi: sumExact(thuLaoRows.map((r) => r.conPhaiChi)),
      },
    },
    d11Reconcile,
    c12Reconcile,
    reviewStatusBySpecialist: {
      rows: reviewRows,
      totals: {
        tongDonVi: totalDonViAll,
        dangRaSoat: sumExact(reviewRows.map((r) => r.dangRaSoat)),
        dangRaSoatConVanDe: sumExact(reviewRows.map((r) => r.dangRaSoatConVanDe)),
        dangRaSoatLechUnc: sumExact(reviewRows.map((r) => r.dangRaSoatLechUnc)),
        dangRaSoatLechC12: sumExact(reviewRows.map((r) => r.dangRaSoatLechC12)),
        dangRaSoatChuaTmD11: sumExact(reviewRows.map((r) => r.dangRaSoatChuaTmD11)),
        choDuyet: totalChoDuyetAll,
        daChotKhoa: totalDaChotAll,
        tyLeHoanThanh:
          totalDonViAll > 0
            ? Math.round(((totalChoDuyetAll + totalDaChotAll) / totalDonViAll) * 1000) / 10
            : 0,
      },
    },
  };
}

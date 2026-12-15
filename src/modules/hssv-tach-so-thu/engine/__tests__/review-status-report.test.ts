import { describe, expect, it } from 'vitest';
import type { KyBaoCao } from '@core/types';
import { buildFiveReports } from '../reports';
import type { D11BatchReconcileItem, UnitSummaryResult } from '../../types';

const mockKy: KyBaoCao = {
  id: 'ky-2026',
  maKy: '2026',
  namHienTai: 2026,
  namSau: 2027,
  trangThai: 'open',
  slNamTruocMode: 'import',
};

function makeMockSummary(overrides: Partial<UnitSummaryResult>): UnitSummaryResult {
  const zeroBracket = { soThe: 0, tienThucThu: 0, thuLaoTinhToan: 0 };
  return {
    ky: mockKy,
    maDonVi: 'DV001',
    tenDonVi: 'Trường Test',
    trangThai: 'draft',
    cums: [],
    slNamTruocRows: [],
    soTheY1: 0,
    soTheY2: 0,
    tongSoThe: 0,
    thucThuY1: 0,
    thucThuY2: 0,
    tongThucThu: 0,
    hoanTraY1: 0,
    hoanTraY2: 0,
    tongHoanTra: 0,
    hssvDongY1: 0,
    hssvDongY2: 0,
    sauTruHoanTra: 0,
    hasTongOverride: false,
    nsHoTroY1: 0,
    nsHoTroY2: 0,
    nsY1Nhom35: 0,
    nsY1Nhom55: 0,
    nsY1Tw30: 0,
    nsY1Tw50: 0,
    nsY1Dp5: 0,
    nsY2Tw30: 0,
    nsY2Tw50: 0,
    nsY2Dp5: 0,
    soThuChiThuLao: 0,
    soThuKhongChiThuLao: 0,
    thuLaoKhungDuoi6: zeroBracket,
    thuLaoKhung6Den11: zeroBracket,
    thuLaoKhungTu12: zeroBracket,
    thuLaoTongTheoPs: 0,
    thuLaoDieuChinh: 0,
    thuLaoPhaiChi: 0,
    thuLaoDaChi: 0,
    thuLaoConPhaiChi: 0,
    slNamTruocDtY1: 0,
    slNamTruocNsY1: 0,
    csskbdChuan12Thang: 0,
    soThangDuDkCsskbd: 0,
    canCuCsskbdNamTruoc: 0,
    canCuCsskbdNamNay: 0,
    csskbdHssvPhaiTrich: 0,
    csskbdTreEmNoiTinh: 0,
    csskbdTreEmNgoaiTinh: 0,
    csskbdKhacNoiTinh: 0,
    csskbdKhacNgoaiTinh: 0,
    csskbdBoSungTong: 0,
    csskbdTongPhaiTrich: 0,
    csskbdDaTrich: 0,
    csskbdConPhaiTrich: 0,
    tongChenhLechUnc: 0,
    d11Reconcile: {
      items: [],
      tongThuLaoTinhToan: 0,
      tongThuLaoD11: 0,
      tongThuLaoChot: 0,
      countAutoAdjusted: 0,
      countMismatchOverThreshold: 0,
      countOnlyOnPs: 0,
      countOnlyOnD11: 0,
      missingExplanationsCount: 0,
    },
    c12ByMonth: {},
    ...overrides,
  };
}

function makeD11Item(overrides: Partial<D11BatchReconcileItem>): D11BatchReconcileItem {
  return {
    namPs: 2026,
    thangPs: 1,
    dotPs: 1,
    dotKey: '2026.1.1',
    soTheDot: 10,
    thuLaoTinhToan: 100_000,
    thuLaoD11: 80_000,
    thuLaoChot: 100_000,
    chenhLech: 20_000,
    nguongDungSai: 100,
    status: 'mismatch_over_threshold',
    chiTheoD11: false,
    autoAdjustedToD11: false,
    requiresExplanation: true,
    ...overrides,
  };
}

describe('reviewStatusBySpecialist report', () => {
  it('groups by specialist, tracks draft discrepancy counts without double-counting distinct units, and puts unassigned last', () => {
    const d11Reasons = [
      { label: 'Chênh lệch kỳ trước', requireDetail: false },
      { label: 'Khác', requireDetail: true },
    ];
    const fullNameByUsername = new Map<string, string>([
      ['an_cq', 'Nguyễn Văn An'],
      ['binh_cq', 'Trần Thị Bình'],
    ]);

    const units: UnitSummaryResult[] = [
      // an_cq: 1 draft with BOTH UNC diff & C12 diff -> distinct ConVanDe = 1
      makeMockSummary({
        maDonVi: 'DV01',
        chuyenQuanUsername: 'an_cq',
        trangThai: 'draft',
        tongChenhLechUnc: 50_000,
        c12ByMonth: {
          12: {
            thangKt: 12,
            checkMonthIdx: 12,
            soTheConHsd: 10,
            c12SoThe: 10,
            chenhLechThe: 0,
            tongTienConLai: 1_000_000,
            c12SoDuCuoiKy: 900_000,
            chenhLech: 100_000,
            datYeuCau: false,
            details: [],
          },
        },
      }),
      // an_cq: 1 draft with D11 diff that IS explained -> ConVanDe = 0
      makeMockSummary({
        maDonVi: 'DV02',
        chuyenQuanUsername: 'an_cq',
        trangThai: 'draft',
        d11Reconcile: {
          items: [makeD11Item({ nguyenNhan: 'Chênh lệch kỳ trước' })],
          tongThuLaoTinhToan: 100_000,
          tongThuLaoD11: 80_000,
          tongThuLaoChot: 100_000,
          countAutoAdjusted: 0,
          countMismatchOverThreshold: 1,
          countOnlyOnPs: 0,
          countOnlyOnD11: 0,
          missingExplanationsCount: 0,
        },
      }),
      // an_cq: 1 submitted & 1 locked (even if they had stale diff fields, submitted/locked must not count as dangRaSoat)
      makeMockSummary({
        maDonVi: 'DV03',
        chuyenQuanUsername: 'an_cq',
        trangThai: 'submitted',
      }),
      makeMockSummary({
        maDonVi: 'DV04',
        chuyenQuanUsername: 'an_cq',
        trangThai: 'locked',
      }),
      // binh_cq: 1 draft with unexplained D11 diff (selected 'Khác' without detail)
      makeMockSummary({
        maDonVi: 'DV05',
        chuyenQuanUsername: 'binh_cq',
        trangThai: 'draft',
        d11Reconcile: {
          items: [makeD11Item({ nguyenNhan: 'Khác', thuyetMinh: '' })],
          tongThuLaoTinhToan: 100_000,
          tongThuLaoD11: 80_000,
          tongThuLaoChot: 100_000,
          countAutoAdjusted: 0,
          countMismatchOverThreshold: 1,
          countOnlyOnPs: 0,
          countOnlyOnD11: 0,
          missingExplanationsCount: 1,
        },
      }),
      // unassigned unit with C12 diff
      makeMockSummary({
        maDonVi: 'DV06',
        chuyenQuanUsername: undefined,
        trangThai: 'draft',
        c12ByMonth: {
          12: {
            thangKt: 12,
            checkMonthIdx: 12,
            soTheConHsd: 5,
            c12SoThe: 4,
            chenhLechThe: 1,
            tongTienConLai: 500_000,
            c12SoDuCuoiKy: 500_000,
            chenhLech: 0,
            datYeuCau: false,
            details: [],
          },
        },
      }),
    ];

    const bundle = buildFiveReports(units, 12, { d11Reasons, fullNameByUsername });
    const { rows, totals } = bundle.reviewStatusBySpecialist;

    expect(rows.map((r) => r.chuyenQuan)).toEqual(['an_cq', 'binh_cq', '(Chưa phân công)']);

    expect(rows[0]).toMatchObject({
      stt: 1,
      chuyenQuan: 'an_cq',
      hoTen: 'Nguyễn Văn An',
      tongDonVi: 4,
      dangRaSoat: 2,
      dangRaSoatConVanDe: 1,
      dangRaSoatLechUnc: 1,
      dangRaSoatLechC12: 1,
      dangRaSoatChuaTmD11: 0,
      choDuyet: 1,
      daChotKhoa: 1,
      tyLeHoanThanh: 50,
    });

    expect(rows[1]).toMatchObject({
      stt: 2,
      chuyenQuan: 'binh_cq',
      hoTen: 'Trần Thị Bình',
      tongDonVi: 1,
      dangRaSoat: 1,
      dangRaSoatConVanDe: 1,
      dangRaSoatLechUnc: 0,
      dangRaSoatLechC12: 0,
      dangRaSoatChuaTmD11: 1,
      choDuyet: 0,
      daChotKhoa: 0,
      tyLeHoanThanh: 0,
    });

    expect(rows[2]).toMatchObject({
      stt: 3,
      chuyenQuan: '(Chưa phân công)',
      tongDonVi: 1,
      dangRaSoat: 1,
      dangRaSoatConVanDe: 1,
      dangRaSoatLechC12: 1,
    });

    expect(totals).toEqual({
      tongDonVi: 6,
      dangRaSoat: 4,
      dangRaSoatConVanDe: 3,
      dangRaSoatLechUnc: 1,
      dangRaSoatLechC12: 2,
      dangRaSoatChuaTmD11: 1,
      choDuyet: 1,
      daChotKhoa: 1,
      tyLeHoanThanh: 33.3,
    });
  });
});

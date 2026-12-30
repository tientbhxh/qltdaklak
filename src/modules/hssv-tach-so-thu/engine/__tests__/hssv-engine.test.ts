import { describe, expect, it } from 'vitest';
import type { KyBaoCao, ThuLaoRuleConfig } from '@core/types';
import {
  buildFiveReports,
  calculateCumDoiChieu,
  calculatePhatSinhRow,
  calculateUnitSummary,
  carryForwardToNextPeriod,
  computeMucDongUnitPrices,
  normalizeDotPhatSinh,
  reconcileC12AtMonth,
  reconcileD11TwoWay,
  resolveEffectiveSlNamTruoc,
  resolveAdjustmentDefaultFlags,
  validateThuLaoGroupEffectiveRange,
} from '../index';
import type { DonViKyInput, EngineContext } from '../../types';

const KY_2025: KyBaoCao = {
  id: 'ky-2025',
  maKy: '2025-2026',
  namHienTai: 2025,
  namSau: 2026,
  trangThai: 'open',
};

// Mức đóng làm tròn tại danh mục trước (Mục 1.2)
const MUC_65_35 = computeMucDongUnitPrices({
  id: 'md-65',
  kyId: 'ky-2025',
  maMuc: 'HSSV_65_35',
  tenMuc: 'LCS 2.340.000 (65% ĐT / 30% TW / 5% ĐP)',
  luongCoSo: 2340000,
  tyLeBhyt: 0.045,
  tyLeDt: 0.65,
  tyLeNsTw: 0.3,
  tyLeNsDp: 0.05,
});

const MUC_45_55 = computeMucDongUnitPrices({
  id: 'md-45',
  kyId: 'ky-2025',
  maMuc: 'HSSV_45_55',
  tenMuc: 'LCS 2.340.000 (45% ĐT / 50% TW / 5% ĐP)',
  luongCoSo: 2340000,
  tyLeBhyt: 0.045,
  tyLeDt: 0.45,
  tyLeNsTw: 0.5,
  tyLeNsDp: 0.05,
});

const MUC_CU_1800 = computeMucDongUnitPrices({
  id: 'md-1800',
  kyId: 'ky-2025',
  maMuc: 'HSSV_1800_65',
  tenMuc: 'LCS 1.800.000 (65% ĐT / 30% TW / 5% ĐP)',
  luongCoSo: 1800000,
  tyLeBhyt: 0.045,
  tyLeDt: 0.65,
  tyLeNsTw: 0.3,
  tyLeNsDp: 0.05,
});

// Quy tắc thù lao theo mốc thời kỳ (Mục 2.1, 2.2)
const THU_LAO_RULES: ThuLaoRuleConfig[] = [
  // Trước 01/07/2025: Giảm hoàn trả không khấu trừ thù lao (khauTruGiamHoanTra = false)
  {
    id: 'tl-old-1',
    tenQuyDinh: 'Trước 07/2025 (<6 tháng)',
    hieuLucTu: '2025-01-01',
    hieuLucDen: '2025-06-30',
    tuThang: 1,
    denThang: 5,
    tyLe: 0.021,
    khauTruGiamHoanTra: false,
    nguongLechD11MoiThe: 10,
  },
  {
    id: 'tl-old-2',
    tenQuyDinh: 'Trước 07/2025 (6-11 tháng)',
    hieuLucTu: '2025-01-01',
    hieuLucDen: '2025-06-30',
    tuThang: 6,
    denThang: 11,
    tyLe: 0.0252,
    khauTruGiamHoanTra: false,
    nguongLechD11MoiThe: 10,
  },
  {
    id: 'tl-old-3',
    tenQuyDinh: 'Trước 07/2025 (>=12 tháng)',
    hieuLucTu: '2025-01-01',
    hieuLucDen: '2025-06-30',
    tuThang: 12,
    denThang: null,
    tyLe: 0.028,
    khauTruGiamHoanTra: false,
    nguongLechD11MoiThe: 10,
  },
  // Từ 01/07/2025: Quy định mới — Giảm hoàn trả bị khấu trừ âm thù lao
  {
    id: 'tl-new-1',
    tenQuyDinh: 'Từ 07/2025 (<6 tháng)',
    hieuLucTu: '2025-07-01',
    hieuLucDen: null,
    tuThang: 1,
    denThang: 5,
    tyLe: 0.021,
    khauTruGiamHoanTra: true,
    nguongLechD11MoiThe: 10,
  },
  {
    id: 'tl-new-2',
    tenQuyDinh: 'Từ 07/2025 (6-11 tháng)',
    hieuLucTu: '2025-07-01',
    hieuLucDen: null,
    tuThang: 6,
    denThang: 11,
    tyLe: 0.0252,
    khauTruGiamHoanTra: true,
    nguongLechD11MoiThe: 10,
  },
  {
    id: 'tl-new-3',
    tenQuyDinh: 'Từ 07/2025 (>=12 tháng)',
    hieuLucTu: '2025-07-01',
    hieuLucDen: null,
    tuThang: 12,
    denThang: null,
    tyLe: 0.028,
    khauTruGiamHoanTra: true,
    nguongLechD11MoiThe: 10,
  },
];

const CTX: EngineContext = {
  mucDongMap: new Map([
    [MUC_65_35.id, MUC_65_35],
    [MUC_45_55.id, MUC_45_55],
    [MUC_CU_1800.id, MUC_CU_1800],
  ]),
  thuLaoRules: THU_LAO_RULES,
  defaultEffectiveDate: '2025-01-01',
};

const ALL_12_MONTHS = Array<boolean>(12).fill(true);

describe('1. Danh mục Mức đóng & Làm tròn đơn giá', () => {
  it('tính chính xác đơn giá làm tròn tại danh mục cho 68.445, 47.385 và 52.650', () => {
    expect(MUC_65_35.donGiaDt).toBe(68445);
    expect(MUC_65_35.donGiaNsTw).toBe(31590);
    expect(MUC_65_35.donGiaNsDp).toBe(5265);
    expect(MUC_65_35.donGiaNsTong).toBe(36855);
    expect(MUC_65_35.donGiaTong).toBe(105300);

    expect(MUC_45_55.donGiaDt).toBe(47385);
    expect(MUC_45_55.donGiaNsTw).toBe(52650);
    expect(MUC_45_55.donGiaNsDp).toBe(5265);
    expect(MUC_45_55.donGiaNsTong).toBe(57915);
    expect(MUC_45_55.donGiaTong).toBe(105300);

    expect(MUC_CU_1800.donGiaDt).toBe(52650);
    expect(MUC_CU_1800.donGiaNsTong).toBe(28350);
    expect(MUC_CU_1800.donGiaTong).toBe(81000);
  });
});

describe('2. Tách số thu & Xử lý các tháng ngoài khung (<Y1, >Y2)', () => {
  it('tách chính xác dòng 15 tháng của BD0001A (10/2025 -> 12/2026, 130 thẻ, ĐG 47.385)', () => {
    const row = calculatePhatSinhRow(
      {
        id: 'r1',
        nguon: 'NAM_NAY',
        thangPs: 10,
        namPs: 2025,
        dotPs: 1,
        loaiPs: 'Tăng cấp thẻ',
        mucDongId: MUC_45_55.id,
        soLuong: 130,
        tuThang: 10,
        tuNam: 2025,
        denThang: 12,
        denNam: 2026,
      },
      {
        ky: KY_2025,
        mucDong: MUC_45_55,
        csskbdThang: ALL_12_MONTHS,
        thuLaoRules: THU_LAO_RULES,
        effectiveDate: '2025-10-01',
      }
    );

    expect(row.tongSoThang).toBe(15);
    expect(row.thangY1).toBe(3);
    expect(row.thangY2).toBe(12);
    expect(row.tienDtGopY1).toBe(18480150); // 3 * 47385 * 130
    expect(row.tienDtGopY2).toBe(73920600); // 12 * 47385 * 130
    expect(row.tienNsTongGopY1).toBe(22586850); // 3 * 57915 * 130
    expect(row.tienNsTongGopY2).toBe(90347400); // 12 * 57915 * 130
    expect(row.tienNsTwGopY1).toBe(20533500);
    expect(row.tienNsDpGopY1).toBe(2053350);
  });

  it('vẫn gộp <= Y1 vào Y1 và >= Y2 vào Y2, đồng thời cảnh báo và tách riêng <Y1, >Y2 để kết chuyển', () => {
    const row = calculatePhatSinhRow(
      {
        id: 'r-out',
        nguon: 'NAM_NAY',
        thangPs: 1,
        namPs: 2025,
        dotPs: 1,
        loaiPs: 'Tăng cấp thẻ',
        mucDongId: MUC_65_35.id,
        soLuong: 2,
        tuThang: 12,
        tuNam: 2024,
        denThang: 2,
        denNam: 2027,
      },
      {
        ky: KY_2025,
        mucDong: MUC_65_35,
        csskbdThang: ALL_12_MONTHS,
        thuLaoRules: THU_LAO_RULES,
        effectiveDate: '2025-01-15',
      }
    );

    expect(row.thangTruocY1).toBe(1);
    expect(row.thangY1).toBe(12);
    expect(row.thangY2).toBe(12);
    expect(row.thangSauY2).toBe(2);
    expect(row.thangGopY1).toBe(13);
    expect(row.thangGopY2).toBe(14);
    expect(row.hasOutOfRangeYears).toBe(true);
    expect(row.warnings.some((w) => w.includes('HSD vắt ngoài khung'))).toBe(true);
  });
});

describe('3. Logic CSSKBĐ 5% & Fix triệt để lỗi mẫu số Excel cũ', () => {
  it('sửa chính xác lỗi BD0001A dòng 11 (đủ ĐK 6 tháng T7-T12, thẻ 10/2025 -> 12/2026 = 41.067.000đ)', () => {
    const last6Months = [
      false, false, false, false, false, false,
      true, true, true, true, true, true,
    ];
    const row = calculatePhatSinhRow(
      {
        id: 'bd0001a-r11',
        nguon: 'NAM_NAY',
        thangPs: 10,
        namPs: 2025,
        dotPs: 1,
        loaiPs: 'Tăng cấp thẻ',
        mucDongId: MUC_45_55.id,
        soLuong: 130,
        tuThang: 10,
        tuNam: 2025,
        denThang: 12,
        denNam: 2026,
      },
      {
        ky: KY_2025,
        mucDong: MUC_45_55,
        csskbdThang: last6Months,
        thuLaoRules: THU_LAO_RULES,
        effectiveDate: '2025-10-01',
      }
    );

    // 3 tháng 10, 11, 12 của 2025 đều đủ ĐK -> 3 * 105300 * 130 = 41.067.000đ (Excel cũ tính sai thành 30.800.250đ!)
    expect(row.soThangDuDkCsskbd).toBe(3);
    expect(row.canCuCsskbdY1).toBe(41067000);
  });

  it('CSSKBĐ không tính tháng thuộc năm < Y1 (2024) và hỗ trợ đa mức đóng trong SL_NAMTRUOC', () => {
    const last6Months = [
      false, false, false, false, false, false,
      true, true, true, true, true, true,
    ];
    const unit: DonViKyInput = {
      ky: KY_2025,
      maDonVi: 'TEST01',
      tenDonVi: 'Trường Test Đa Mức Đóng',
      csskbdThang: last6Months,
      tyLeCsskbd: 0.05,
      csskbdTreEmNoiTinh: 100000,
      csskbdTreEmNgoaiTinh: 50000,
      csskbdKhacNoiTinh: 25000,
      csskbdKhacNgoaiTinh: 0,
      csskbdDaChi: 500000,
      thuLaoDaChi: 0,
      thuLaoDieuChinh: 0,
      trangThai: 'draft',
      cums: [],
      slNamTruoc: [
        // Thẻ năm trước 65/35 từ 01/2025 -> 09/2025 (3 tháng đủ ĐK T7,8,9)
        {
          id: 'nt-1',
          nguon: 'NAM_TRUOC',
          thangPs: 9,
          namPs: 2024,
          dotPs: 1,
          loaiPs: 'Tăng cấp thẻ',
          mucDongId: MUC_65_35.id,
          soLuong: 10,
          tuThang: 1,
          tuNam: 2025,
          denThang: 9,
          denNam: 2025,
        },
        // Thẻ năm trước 45/55 từ 12/2024 -> 08/2025 (chỉ T7, T8 năm 2025 đủ ĐK; T12/2024 không tính)
        {
          id: 'nt-2',
          nguon: 'NAM_TRUOC',
          thangPs: 12,
          namPs: 2024,
          dotPs: 2,
          loaiPs: 'Tăng cấp thẻ',
          mucDongId: MUC_45_55.id,
          soLuong: 5,
          tuThang: 12,
          tuNam: 2024,
          denThang: 8,
          denNam: 2025,
        },
      ],
      d11Records: [],
      c12Imports: [],
    };

    const summary = calculateUnitSummary(unit, CTX);
    // nt-1: 3 * 105300 * 10 = 3.159.000; nt-2: 2 * 105300 * 5 = 1.053.000 -> Tổng = 4.212.000
    expect(summary.canCuCsskbdNamTruoc).toBe(4212000);
    // Cột 1 & 2 Mẫu CSSKBD từ SL_NAMTRUOC (toàn bộ HSD trong năm 2025: nt-1 có 9 tháng, nt-2 có 8 tháng trong 2025)
    expect(summary.slNamTruocDtY1).toBe(9 * 68445 * 10 + 8 * 47385 * 5);
    expect(summary.slNamTruocNsY1).toBe(9 * 36855 * 10 + 8 * 57915 * 5);
    // 5% của 4.212.000 = 210.600 + 175.000 (bổ sung) = 385.600
    expect(summary.csskbdHssvPhaiTrich).toBe(210600);
    expect(summary.csskbdBoSungTong).toBe(175000);
    expect(summary.csskbdTongPhaiTrich).toBe(385600);
    expect(summary.csskbdConPhaiTrich).toBe(385600 - 500000);
  });
});

describe('4. Logic Thù lao (làm tròn từng thẻ, khấu trừ âm, mốc quy định) & Đối chiếu 2 chiều D11a-TS', () => {
  it('làm tròn thù lao 1 thẻ trước, khấu trừ âm Tăng cấp thẻ và Giảm hoàn trả theo mốc hiệu lực', () => {
    // 1. Tăng cấp thẻ số lượng âm (-2 thẻ, 15 tháng, ĐG 47.385, 2.8%)
    // 1 thẻ = ROUND(47385 * 15 * 0.028) = ROUND(19901.7) = 19902 -> -2 thẻ = -39804
    const negIncrease = calculatePhatSinhRow(
      {
        id: 'neg-inc',
        nguon: 'NAM_NAY',
        thangPs: 10,
        namPs: 2025,
        dotPs: 2,
        loaiPs: 'Tăng cấp thẻ',
        mucDongId: MUC_45_55.id,
        soLuong: -2,
        tuThang: 10,
        tuNam: 2025,
        denThang: 12,
        denNam: 2026,
      },
      {
        ky: KY_2025,
        mucDong: MUC_45_55,
        csskbdThang: ALL_12_MONTHS,
        thuLaoRules: THU_LAO_RULES,
        effectiveDate: '2025-10-05',
      }
    );
    expect(negIncrease.thuLao1The).toBe(19902);
    expect(negIncrease.thuLaoTinhToan).toBe(-39804);

    // 2. Giảm hoàn trả trước 01/07/2025 -> không khấu trừ thù lao (0đ)
    const refundOld = calculatePhatSinhRow(
      {
        id: 'ref-old',
        nguon: 'NAM_NAY',
        thangPs: 5,
        namPs: 2025,
        dotPs: 1,
        loaiPs: 'Giảm hoàn trả',
        mucDongId: MUC_65_35.id,
        soLuong: -1,
        tuThang: 1,
        tuNam: 2025,
        denThang: 12,
        denNam: 2025,
      },
      {
        ky: KY_2025,
        mucDong: MUC_65_35,
        csskbdThang: ALL_12_MONTHS,
        thuLaoRules: THU_LAO_RULES,
        effectiveDate: '2025-05-10',
      }
    );
    expect(refundOld.thuLaoTinhToan).toBe(0);

    // 3. Giảm hoàn trả từ 01/07/2025 -> khấu trừ âm thù lao (-ROUND(68445 * 12 * 0.028) = -22998)
    const refundNew = calculatePhatSinhRow(
      {
        id: 'ref-new',
        nguon: 'NAM_NAY',
        thangPs: 8,
        namPs: 2025,
        dotPs: 1,
        loaiPs: 'Giảm hoàn trả',
        mucDongId: MUC_65_35.id,
        soLuong: -1,
        tuThang: 1,
        tuNam: 2025,
        denThang: 12,
        denNam: 2025,
      },
      {
        ky: KY_2025,
        mucDong: MUC_65_35,
        csskbdThang: ALL_12_MONTHS,
        thuLaoRules: THU_LAO_RULES,
        effectiveDate: '2025-08-10',
      }
    );
    expect(refundNew.thuLao1The).toBe(22998);
    expect(refundNew.thuLaoTinhToan).toBe(-22998);

    // 4. Ô tích Không chi thù lao -> = 0
    const noComm = calculatePhatSinhRow(
      {
        id: 'no-comm',
        nguon: 'NAM_NAY',
        thangPs: 9,
        namPs: 2025,
        dotPs: 1,
        loaiPs: 'Tăng cấp thẻ',
        mucDongId: MUC_65_35.id,
        soLuong: 50,
        tuThang: 9,
        tuNam: 2025,
        denThang: 8,
        denNam: 2026,
        khongChiThuLao: true,
        lyDoKhongChi: 'Tặng thẻ',
      },
      {
        ky: KY_2025,
        mucDong: MUC_65_35,
        csskbdThang: ALL_12_MONTHS,
        thuLaoRules: THU_LAO_RULES,
        effectiveDate: '2025-09-10',
      }
    );
    expect(noComm.thuLaoTinhToan).toBe(0);
  });

  it('đối chiếu 2 chiều D11a-TS: tự động khớp khi |lệch| <= 10đ * |số thẻ|, tách đủ 3 nhóm lệch', () => {
    expect(normalizeDotPhatSinh('2025.01.000028').dotKey).toBe('2025.1.28');

    const r1 = calculatePhatSinhRow(
      {
        id: 'd11-p1',
        nguon: 'NAM_NAY',
        thangPs: 10,
        namPs: 2025,
        dotPs: 1,
        loaiPs: 'Tăng cấp thẻ',
        mucDongId: MUC_45_55.id,
        soLuong: 10, // Ngưỡng = 10 * 10 = 100đ
        tuThang: 10,
        tuNam: 2025,
        denThang: 12,
        denNam: 2026,
      },
      {
        ky: KY_2025,
        mucDong: MUC_45_55,
        csskbdThang: ALL_12_MONTHS,
        thuLaoRules: THU_LAO_RULES,
        effectiveDate: '2025-10-01',
      }
    );
    // r1.thuLaoTinhToan = 19902 * 10 = 199020

    const r2 = calculatePhatSinhRow(
      {
        id: 'd11-p2',
        nguon: 'NAM_NAY',
        thangPs: 11,
        namPs: 2025,
        dotPs: 5,
        loaiPs: 'Tăng cấp thẻ',
        mucDongId: MUC_65_35.id,
        soLuong: 2,
        tuThang: 11,
        tuNam: 2025,
        denThang: 10,
        denNam: 2026,
      },
      {
        ky: KY_2025,
        mucDong: MUC_65_35,
        csskbdThang: ALL_12_MONTHS,
        thuLaoRules: THU_LAO_RULES,
        effectiveDate: '2025-11-01',
      }
    );

    const summary = reconcileD11TwoWay(
      [r1, r2],
      [
        // Đợt 2025.10.1 lệch 50đ (<= 100đ) -> tự động lấy số D11 (198970)
        {
          id: 'd11-1',
          maDonVi: 'BD0001A',
          dotGoc: '2025.10.000001',
          namPs: 2025,
          thangPs: 10,
          dotPs: 1,
          thuLaoD11: 198970,
        },
        // Đợt chỉ có trên D11
        {
          id: 'd11-only',
          maDonVi: 'BD0001A',
          dotGoc: '2025.01.000005',
          namPs: 2025,
          thangPs: 1,
          dotPs: 5,
          thuLaoD11: 459960,
          nguyenNhanOnlyD11: 'Thu năm trước',
        },
      ],
      [],
      10
    );

    const item1 = summary.items.find((i) => i.dotKey === '2025.10.1')!;
    expect(item1.status).toBe('matched_within_tolerance');
    // Mặc định tất cả dòng đều chi theo phát sinh
    expect(item1.chiTheoD11).toBe(false);
    expect(item1.autoAdjustedToD11).toBe(false);
    expect(item1.thuLaoChot).toBe(199020);

    // Khi người dùng tick chọn chi theo D11a-TS cho đợt '2025.10.1'
    const summaryWithD11Choice = reconcileD11TwoWay(
      [r1, r2],
      [
        {
          id: 'd11-1',
          maDonVi: 'BD0001A',
          dotGoc: '2025.10.000001',
          namPs: 2025,
          thangPs: 10,
          dotPs: 1,
          thuLaoD11: 198970,
        },
        {
          id: 'd11-only',
          maDonVi: 'BD0001A',
          dotGoc: '2025.01.000005',
          namPs: 2025,
          thangPs: 1,
          dotPs: 5,
          thuLaoD11: 459960,
          nguyenNhanOnlyD11: 'Thu năm trước',
        },
      ],
      [],
      10,
      ['2025.10.1']
    );
    const chosenItem1 = summaryWithD11Choice.items.find((i) => i.dotKey === '2025.10.1')!;
    expect(chosenItem1.chiTheoD11).toBe(true);
    expect(chosenItem1.autoAdjustedToD11).toBe(true);
    expect(chosenItem1.thuLaoChot).toBe(198970);

    const itemOnlyPs = summary.items.find((i) => i.dotKey === '2025.11.5')!;
    expect(itemOnlyPs.status).toBe('only_on_ps');
    expect(itemOnlyPs.nguyenNhan).toBeUndefined();

    const itemOnlyD11 = summary.items.find((i) => i.dotKey === '2025.1.5')!;
    expect(itemOnlyD11.status).toBe('only_on_d11');
    expect(itemOnlyD11.nguyenNhan).toBe('Thu năm trước');
    expect(summary.missingExplanationsCount).toBe(1);
  });
});

describe('5. Logic Đối chiếu C12-TS, Override 2 cấp, Kết chuyển năm sau & 5 Báo cáo', () => {
  it('áp dụng đúng 2 điều kiện lọc C12-TS (bao gồm UNC nộp tháng <= Tháng KT dù PS tháng sau)', () => {
    // Cụm 1: UNC nộp tháng 12/2025, nhưng đợt phát sinh ghi tháng 01/2026 (thẻ 01/2026 -> 12/2026)
    const cum1 = calculateCumDoiChieu(
      {
        id: 'c1',
        stt: 1,
        uncs: [{ id: 'u1', soTienUnc: 68445 * 12 * 10, ngayUnc: '2025-12-28', loaiUnc: 'Thu' }],
        phatSinhs: [
          {
            id: 'p-jan26',
            nguon: 'NAM_NAY',
            thangPs: 1,
            namPs: 2026, // PS tháng 01/2026 (> 12/2025)
            dotPs: 1,
            loaiPs: 'Tăng cấp thẻ',
            mucDongId: MUC_65_35.id,
            soLuong: 10,
            tuThang: 1,
            tuNam: 2026,
            denThang: 12,
            denNam: 2026,
          },
        ],
      },
      KY_2025,
      ALL_12_MONTHS,
      CTX
    );

    // Tại Tháng KT = 9/2025: chưa có UNC tháng 9 & PS tháng 1/2026 -> chưa vào C12 tháng 9
    const c12Sep = reconcileC12AtMonth(2025, 9, [cum1], [], 0);
    expect(c12Sep.tongTienConLai).toBe(0);
    expect(c12Sep.datYeuCau).toBe(true);

    // Tại Tháng KT = 12/2025: thỏa điều kiện (2) UNC nộp 12/2025 -> vào C12 tháng 12!
    const expectedDec = 12 * 68445 * 10; // 8.213.400đ
    const c12Dec = reconcileC12AtMonth(2025, 12, [cum1], [], expectedDec, 0);
    expect(c12Dec.soTheConHsd).toBe(0); // HSD bắt đầu 01/2026 nên tại 12/2025 chưa đếm thẻ
    expect(c12Dec.chenhLechThe).toBe(0);
    expect(c12Dec.tongTienConLai).toBe(expectedDec);
    expect(c12Dec.chenhLech).toBe(0);
    expect(c12Dec.datYeuCau).toBe(true);

    // Nếu số thẻ C12-TS lệch (vd nhập 5 thẻ) thì datYeuCau = false dù tiền khớp
    const c12CardMismatch = reconcileC12AtMonth(2025, 12, [cum1], [], expectedDec, 5);
    expect(c12CardMismatch.chenhLechThe).toBe(-5);
    expect(c12CardMismatch.datYeuCau).toBe(false);
  });

  it('hỗ trợ Override 2 cấp, kết chuyển tự động sang 2026 và sinh đủ 5 báo cáo', () => {
    const unit: DonViKyInput = {
      ky: KY_2025,
      maDonVi: 'AL0001Z',
      tenDonVi: 'Trường Đại học Tây Nguyên',
      chuyenQuanUsername: 'kimtoan',
      csskbdThang: ALL_12_MONTHS,
      tyLeCsskbd: 0.05,
      csskbdTreEmNoiTinh: 0,
      csskbdTreEmNgoaiTinh: 0,
      csskbdKhacNoiTinh: 0,
      csskbdKhacNgoaiTinh: 0,
      csskbdDaChi: 1000000,
      thuLaoDaChi: 500000,
      thuLaoDieuChinh: 0,
      trangThai: 'submitted',
      cums: [
        {
          id: 'cum-ov',
          stt: 1,
          uncs: [{ id: 'unc-1', soTienUnc: 8213400, ngayUnc: '2025-10-15', loaiUnc: 'Thu' }],
          phatSinhs: [
            {
              id: 'ps-1',
              nguon: 'NAM_NAY',
              thangPs: 10,
              namPs: 2025,
              dotPs: 1,
              loaiPs: 'Tăng cấp thẻ',
              mucDongId: MUC_65_35.id,
              soLuong: 10,
              tuThang: 10,
              tuNam: 2025,
              denThang: 12,
              denNam: 2026,
            },
          ],
          // Override cấp cụm: làm tròn chênh lệch 3đ ở năm Y1
          isOverride: true,
          overrideP: 2053350 - 3,
          overrideQ: 8213400,
          overrideReason: 'Điều chỉnh làm tròn 3đ',
        },
      ],
      slNamTruoc: [],
      d11Records: [],
      c12Imports: [{ thangKt: 12, soDuCuoiKy: 8213400 }],
    };

    const summary = calculateUnitSummary(unit, CTX, [12]);
    expect(summary.hssvDongY1).toBe(2053347);
    expect(summary.hssvDongY2).toBe(8213400);
    expect(summary.c12ByMonth[12]?.chenhLech).toBe(0);

    // Kết chuyển sang năm 2026
    const carried = carryForwardToNextPeriod(unit, 2026);
    expect(carried).toHaveLength(1);
    expect(carried[0]?.nguon).toBe('NAM_TRUOC');
    expect(carried[0]?.denNam).toBe(2026);

    // Sinh đủ 5 báo cáo
    const reports = buildFiveReports([summary], 12);
    expect(reports.bangTach.rows).toHaveLength(1);
    expect(reports.csskbd.rows).toHaveLength(1);
    expect(reports.thuLao.rows).toHaveLength(1);
    expect(reports.thuLao.rows[0]?.phaiChi).toBe(summary.thuLaoPhaiChi);
    expect(reports.thuLao.rows[0]?.tongChiThuLao).toBe(summary.thuLaoPhaiChi);
    expect(reports.c12Reconcile).toHaveLength(1);
    expect(reports.d11Reconcile).toHaveLength(1); // Đợt 2025.10.1 chỉ có trên PS
  });

  it('tính NSNN theo B02a-TS (không làm tròn ở dòng, chỉ làm tròn số tổng đơn vị) và so khớp QĐ 2222 / QĐ 726 theo tháng/năm', () => {
    const mdD03a = computeMucDongUnitPrices({
      id: 'md-d03a',
      kyId: 'global',
      maMuc: 'D03A_TEST',
      tenMuc: 'D03a Test',
      luongCoSo: 2350000,
      tyLeBhyt: 0.045,
      tyLeDt: 0.65,
      tyLeNs: 0.35,
      nsnnRoundingMode: 'D03a-TS',
    });
    expect(mdD03a.donGiaDt).toBe(68738);
    expect(mdD03a.donGiaNsTong).toBe(37012);

    const mdB02a = computeMucDongUnitPrices({
      id: 'md-b02a',
      kyId: 'global',
      maMuc: 'B02A_TEST',
      tenMuc: 'B02a Test',
      luongCoSo: 2350000,
      tyLeBhyt: 0.045,
      tyLeDt: 0.65,
      tyLeNs: 0.35,
      nsnnRoundingMode: 'B02a-TS',
    });
    expect(mdB02a.donGiaDt).toBe(68738);
    expect(mdB02a.donGiaNsTong).toBeCloseTo((68738 / 0.65) * 0.35, 6);

    const qdRules: ThuLaoRuleConfig[] = [
      {
        id: 'qd2222-1',
        groupId: 'grp-qd2222',
        tenQuyDinh: 'Quyết định 2222/QĐ-BHXH',
        hieuLucTu: '2022-10',
        hieuLucDen: '2026-09',
        tuThang: 1,
        denThang: 5,
        tyLe: 0.021,
        khauTruGiamHoanTra: false,
        nguongLechD11MoiThe: 10,
      },
      {
        id: 'qd726-1',
        groupId: 'grp-qd726',
        tenQuyDinh: 'Quyết định 726/QĐ-BHXH',
        hieuLucTu: '2026-10',
        hieuLucDen: null,
        tuThang: 1,
        denThang: null,
        tyLe: 0.026,
        khauTruGiamHoanTra: true,
        nguongLechD11MoiThe: 10,
      },
    ];

    const customCtx: EngineContext = {
      mucDongMap: new Map([[mdB02a.id, mdB02a]]),
      thuLaoRules: qdRules,
    };

    const unit: DonViKyInput = {
      ky: KY_2025,
      maDonVi: 'TEST_B02A',
      tenDonVi: 'Trường Test B02a',
      csskbdThang: ALL_12_MONTHS,
      tyLeCsskbd: 0.05,
      csskbdTreEmNoiTinh: 0,
      csskbdTreEmNgoaiTinh: 0,
      csskbdKhacNoiTinh: 0,
      csskbdKhacNgoaiTinh: 0,
      csskbdDaChi: 0,
      thuLaoDaChi: 0,
      thuLaoDieuChinh: 0,
      trangThai: 'draft',
      cums: [
        {
          id: 'c-b02a',
          stt: 1,
          uncs: [{ id: 'u1', soTienUnc: 68738, ngayUnc: '2026-10-05', loaiUnc: 'Thu' }],
          phatSinhs: [
            {
              id: 'p1',
              nguon: 'NAM_NAY',
              thangPs: 10,
              namPs: 2026,
              dotPs: 1,
              loaiPs: 'Tăng cấp thẻ',
              mucDongId: mdB02a.id,
              soLuong: 1,
              tuThang: 10,
              tuNam: 2025,
              denThang: 10,
              denNam: 2025,
            },
          ],
        },
      ],
      slNamTruoc: [],
      d11Records: [],
      c12Imports: [],
    };

    const summary = calculateUnitSummary(unit, customCtx);
    const row = summary.cums[0]!.rows[0]!;
    // Theo QĐ 726 từ 10/2026 -> tỷ lệ 2.6%
    expect(row.tyLeThuLao).toBe(0.026);
    // Ở cấp dòng giữ nguyên số thực chưa làm tròn (~37012.769...), cấp tổng đơn vị làm tròn thành 37013
    expect(Number.isInteger(row.tienNsTongGopY1)).toBe(false);
    expect(summary.nsHoTroY1).toBe(37013);
  });

  it('tự động kết chuyển SL năm trước từ cả Đợt đối chiếu lẫn SL năm trước của kỳ trước (kể cả chuỗi nhiều năm, dòng tăng/giảm có denNam >= Y1)', () => {
    const ky2024: KyBaoCao = {
      id: 'ky-2024',
      maKy: '2024-2025',
      namHienTai: 2024,
      namSau: 2025,
      trangThai: 'open',
      slNamTruocMode: 'import',
      sourceKyId: null,
    };
    const ky2025Carry: KyBaoCao = {
      id: 'ky-2025',
      maKy: '2025-2026',
      namHienTai: 2025,
      namSau: 2026,
      trangThai: 'open',
      slNamTruocMode: 'carry_forward',
      sourceKyId: 'ky-2024',
    };
    const ky2026Carry: KyBaoCao = {
      id: 'ky-2026',
      maKy: '2026-2027',
      namHienTai: 2026,
      namSau: 2027,
      trangThai: 'open',
      slNamTruocMode: 'carry_forward',
      sourceKyId: 'ky-2025',
    };

    const makeUnit = (ky: KyBaoCao, partial?: Partial<DonViKyInput>): DonViKyInput => ({
      ky,
      maDonVi: 'TEST_CF',
      tenDonVi: 'Đơn vị Test Kết Chuyển',
      csskbdThang: ALL_12_MONTHS,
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
      ...partial,
    });

    // 1) Kiểm tra carryForwardToNextPeriod trên 1 kỳ nguồn có cả slNamTruoc & cums (tăng/giảm/hết hạn)
    const unit2025Mixed = makeUnit(ky2025Carry, {
      slNamTruoc: [
        {
          id: 'sl-inc-2026',
          nguon: 'NAM_TRUOC',
          thangPs: 11,
          namPs: 2024,
          dotPs: 1,
          loaiPs: 'Tăng cấp thẻ',
          mucDongId: MUC_65_35.id,
          soLuong: 4,
          tuThang: 11,
          tuNam: 2024,
          denThang: 10,
          denNam: 2026,
        },
        {
          id: 'sl-dec-2026',
          nguon: 'NAM_TRUOC',
          thangPs: 12,
          namPs: 2024,
          dotPs: 2,
          loaiPs: 'Giảm hoàn trả',
          mucDongId: MUC_65_35.id,
          soLuong: -1,
          tuThang: 1,
          tuNam: 2025,
          denThang: 6,
          denNam: 2026,
        },
        {
          id: 'sl-expired-2025',
          nguon: 'NAM_TRUOC',
          thangPs: 9,
          namPs: 2024,
          dotPs: 1,
          loaiPs: 'Tăng cấp thẻ',
          mucDongId: MUC_65_35.id,
          soLuong: 10,
          tuThang: 9,
          tuNam: 2024,
          denThang: 12,
          denNam: 2025,
        },
      ],
      cums: [
        {
          id: 'cum-2025',
          stt: 1,
          uncs: [],
          phatSinhs: [
            {
              id: 'ps-inc-2026',
              nguon: 'NAM_NAY',
              thangPs: 9,
              namPs: 2025,
              dotPs: 1,
              loaiPs: 'Tăng cấp thẻ',
              mucDongId: MUC_65_35.id,
              soLuong: 8,
              tuThang: 9,
              tuNam: 2025,
              denThang: 8,
              denNam: 2026,
            },
            {
              id: 'ps-inc-2027-only',
              nguon: 'NAM_NAY',
              thangPs: 12,
              namPs: 2025,
              dotPs: 2,
              loaiPs: 'Tăng cấp thẻ',
              mucDongId: MUC_65_35.id,
              soLuong: 3,
              tuThang: 1,
              tuNam: 2027,
              denThang: 12,
              denNam: 2027,
            },
            {
              id: 'ps-dec-2026',
              nguon: 'NAM_NAY',
              thangPs: 10,
              namPs: 2025,
              dotPs: 1,
              loaiPs: 'Giảm hoàn trả',
              mucDongId: MUC_65_35.id,
              soLuong: -2,
              tuThang: 10,
              tuNam: 2025,
              denThang: 9,
              denNam: 2026,
            },
            {
              id: 'ps-expired-2025',
              nguon: 'NAM_NAY',
              thangPs: 2,
              namPs: 2025,
              dotPs: 1,
              loaiPs: 'Tăng cấp thẻ',
              mucDongId: MUC_65_35.id,
              soLuong: 5,
              tuThang: 2,
              tuNam: 2025,
              denThang: 12,
              denNam: 2025,
            },
          ],
        },
      ],
    });

    const carried2026 = carryForwardToNextPeriod(unit2025Mixed, 2026);
    expect(carried2026).toHaveLength(5);
    expect(carried2026.map((r) => r.id)).toEqual([
      'cf_TEST_CF_2026_sl-inc-2026',
      'cf_TEST_CF_2026_sl-dec-2026',
      'cf_TEST_CF_2026_ps-inc-2026',
      'cf_TEST_CF_2026_ps-inc-2027-only',
      'cf_TEST_CF_2026_ps-dec-2026',
    ]);
    expect(carried2026.every((r) => r.nguon === 'NAM_TRUOC' && r.denNam >= 2026)).toBe(true);

    // 2) Chuỗi nhiều năm liên tiếp: 2024 (import) -> 2025 (carry_forward, slNamTruoc rỗng) -> 2026 (carry_forward, slNamTruoc rỗng)
    const unit2024 = makeUnit(ky2024, {
      slNamTruoc: [
        {
          id: 'sl-2023-den2026',
          nguon: 'NAM_TRUOC',
          thangPs: 12,
          namPs: 2023,
          dotPs: 1,
          loaiPs: 'Tăng cấp thẻ',
          mucDongId: MUC_65_35.id,
          soLuong: 2,
          tuThang: 12,
          tuNam: 2023,
          denThang: 12,
          denNam: 2026,
        },
        {
          id: 'sl-2023-den2025',
          nguon: 'NAM_TRUOC',
          thangPs: 12,
          namPs: 2023,
          dotPs: 2,
          loaiPs: 'Tăng cấp thẻ',
          mucDongId: MUC_65_35.id,
          soLuong: 6,
          tuThang: 12,
          tuNam: 2023,
          denThang: 11,
          denNam: 2025,
        },
      ],
      cums: [
        {
          id: 'cum-2024',
          stt: 1,
          uncs: [],
          phatSinhs: [
            {
              id: 'ps-2024-den2026',
              nguon: 'NAM_NAY',
              thangPs: 10,
              namPs: 2024,
              dotPs: 1,
              loaiPs: 'Giảm hoàn trả',
              mucDongId: MUC_65_35.id,
              soLuong: -1,
              tuThang: 10,
              tuNam: 2024,
              denThang: 5,
              denNam: 2026,
            },
          ],
        },
      ],
    });
    const unit2025EmptySl = makeUnit(ky2025Carry, {
      slNamTruoc: [],
      cums: unit2025Mixed.cums,
    });
    const unit2026EmptySl = makeUnit(ky2026Carry, {
      slNamTruoc: [],
    });

    const kyList = [ky2024, ky2025Carry, ky2026Carry];
    const donViList = [unit2024, unit2025EmptySl, unit2026EmptySl];

    const resolved2026 = resolveEffectiveSlNamTruoc('ky-2026', 'TEST_CF', kyList, donViList);
    expect(resolved2026).toHaveLength(5);
    expect(resolved2026.map((r) => r.soLuong)).toEqual([2, -1, 8, 3, -2]);

    // 3) Kỳ import / kỳ locked / vòng lặp sourceKyId an toàn
    const ky2026Import: KyBaoCao = {
      ...ky2026Carry,
      slNamTruocMode: 'import',
    };
    const unit2026Manual = makeUnit(ky2026Import, {
      slNamTruoc: [unit2025Mixed.slNamTruoc[0]!],
    });
    expect(
      resolveEffectiveSlNamTruoc('ky-2026', 'TEST_CF', [ky2024, ky2025Carry, ky2026Import], [
        unit2024,
        unit2025EmptySl,
        unit2026Manual,
      ])
    ).toHaveLength(1);

    const ky2026Locked: KyBaoCao = {
      ...ky2026Carry,
      trangThai: 'locked',
    };
    expect(
      resolveEffectiveSlNamTruoc('ky-2026', 'TEST_CF', [ky2024, ky2025Carry, ky2026Locked], [
        unit2024,
        unit2025EmptySl,
        { ...unit2026Manual, ky: ky2026Locked },
      ])
    ).toHaveLength(1);

    // Vòng lặp ky-a <-> ky-b
    const kyA: KyBaoCao = {
      id: 'ky-a',
      maKy: '2025-2026',
      namHienTai: 2025,
      namSau: 2026,
      trangThai: 'open',
      slNamTruocMode: 'carry_forward',
      sourceKyId: 'ky-b',
    };
    const kyB: KyBaoCao = {
      id: 'ky-b',
      maKy: '2026-2027',
      namHienTai: 2026,
      namSau: 2027,
      trangThai: 'open',
      slNamTruocMode: 'carry_forward',
      sourceKyId: 'ky-a',
    };
    const resCycle = resolveEffectiveSlNamTruoc(
      'ky-a',
      'TEST_CF',
      [kyA, kyB],
      [makeUnit(kyA), makeUnit(kyB)]
    );
    expect(resCycle).toEqual([]);
  });

  it('chặn bỏ trống Hiệu lực từ và chặn chồng lấn thời gian khi thêm/sửa quy định thù lao', () => {
    const existing: ThuLaoRuleConfig[] = [
      {
        id: 'tl-2222',
        groupId: 'grp-qd2222',
        tenQuyDinh: 'Quyết định 2222/QĐ-BHXH',
        hieuLucTu: '2022-10',
        hieuLucDen: '2026-09',
        tuThang: 1,
        denThang: null,
        tyLe: 0.028,
        khauTruGiamHoanTra: false,
        nguongLechD11MoiThe: 10,
      },
      {
        id: 'tl-726',
        groupId: 'grp-qd726',
        tenQuyDinh: 'Quyết định 726/QĐ-BHXH',
        hieuLucTu: '2026-10',
        hieuLucDen: null,
        tuThang: 1,
        denThang: null,
        tyLe: 0.026,
        khauTruGiamHoanTra: true,
        nguongLechD11MoiThe: 10,
      },
    ];

    // 1. Bỏ trống Hiệu lực từ -> chặn
    const emptyFrom = validateThuLaoGroupEffectiveRange({
      groupId: 'grp-new',
      hieuLucTu: '',
      hieuLucDen: null,
      existingRules: existing,
    });
    expect(emptyFrom.ok).toBe(false);

    // 2. Hiệu lực đến < Hiệu lực từ -> chặn
    const reversed = validateThuLaoGroupEffectiveRange({
      groupId: 'grp-new',
      hieuLucTu: '2027-05',
      hieuLucDen: '2027-04',
      existingRules: existing,
    });
    expect(reversed.ok).toBe(false);

    // 3. Thêm quy định mới khi QĐ 726 đang để Hiện tại (null) -> chặn chồng lấn
    const overlapOpen = validateThuLaoGroupEffectiveRange({
      groupId: 'grp-new',
      hieuLucTu: '2027-01',
      hieuLucDen: null,
      existingRules: existing,
    });
    expect(overlapOpen.ok).toBe(false);
    expect(overlapOpen.error).toContain('726');

    // 4. Chồng lấn biên 1 tháng (QĐ 2222 kết thúc 09/2026, mới bắt đầu 09/2026) -> chặn
    const overlapBoundary = validateThuLaoGroupEffectiveRange({
      groupId: 'grp-new',
      hieuLucTu: '2026-09',
      hieuLucDen: '2026-09',
      existingRules: [existing[0]!],
    });
    expect(overlapBoundary.ok).toBe(false);

    // 5. Sau khi đóng hiệu lực QĐ 726 về 2026-12, thêm quy định mới từ 2027-01 -> hợp lệ
    const closedExisting = existing.map((r) =>
      r.groupId === 'grp-qd726' ? { ...r, hieuLucDen: '2026-12' } : r
    );
    const validNew = validateThuLaoGroupEffectiveRange({
      groupId: 'grp-new',
      hieuLucTu: '2027-01',
      hieuLucDen: null,
      existingRules: closedExisting,
    });
    expect(validNew.ok).toBe(true);

    // 6. Sửa chính QĐ 726 để đóng hiệu lực về 2026-12 -> không tự báo chồng lấn với chính nó
    const selfEdit = validateThuLaoGroupEffectiveRange({
      groupId: 'grp-qd726',
      hieuLucTu: '2026-10',
      hieuLucDen: '2026-12',
      existingRules: existing,
    });
    expect(selfEdit.ok).toBe(true);
  });

  it('cộng điều chỉnh SL năm trước (Y0 -> Y1) và chia 12 theo số tháng đủ ĐK CSSKBĐ', () => {
    const baseSlRow = {
      id: 'sl-1',
      nguon: 'NAM_TRUOC' as const,
      thangPs: 12,
      namPs: 2024,
      dotPs: 1,
      loaiPs: 'Tăng cấp thẻ' as const,
      mucDongId: MUC_65_35.id, // donGiaDt 68.445, donGiaNsTong 36.855
      soLuong: 10,
      tuThang: 1,
      tuNam: 2025,
      denThang: 12,
      denNam: 2025,
    };

    const makeUnit = (csskbdThang: boolean[], adjDt: number, adjNs: number): DonViKyInput => ({
      ky: KY_2025,
      maDonVi: 'ADJ_Y0',
      tenDonVi: 'Đơn vị test điều chỉnh Y0',
      csskbdThang,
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
      slNamTruoc: [baseSlRow],
      slNamTruocDieuChinhDtY1: adjDt,
      slNamTruocDieuChinhNsY1: adjNs,
      d11Records: [],
      c12Imports: [],
    });

    const baseSummary = calculateUnitSummary(makeUnit(ALL_12_MONTHS, 0, 0), CTX);

    // Đủ 12/12 tháng -> cộng đủ 100% (-150.000 ĐT + 50.000 NS = -100.000) vào căn cứ trích CSSKBĐ
    const full12Summary = calculateUnitSummary(makeUnit(ALL_12_MONTHS, -150000, 50000), CTX);
    expect(full12Summary.slNamTruocDtY1).toBe(baseSummary.slNamTruocDtY1 - 150000);
    expect(full12Summary.slNamTruocNsY1).toBe(baseSummary.slNamTruocNsY1 + 50000);
    expect(full12Summary.canCuCsskbdNamTruoc).toBe(baseSummary.canCuCsskbdNamTruoc - 100000);

    // Đủ 6/12 tháng -> cột 1 & 2 vẫn cộng đủ điều chỉnh, còn căn cứ CSSKBĐ cộng (120.000 * 6 / 12 = 60.000)
    const sixMonths = [true, true, true, true, true, true, false, false, false, false, false, false];
    const base6Summary = calculateUnitSummary(makeUnit(sixMonths, 0, 0), CTX);
    const adj6Summary = calculateUnitSummary(makeUnit(sixMonths, 80000, 40000), CTX);
    expect(adj6Summary.slNamTruocDtY1).toBe(base6Summary.slNamTruocDtY1 + 80000);
    expect(adj6Summary.slNamTruocNsY1).toBe(base6Summary.slNamTruocNsY1 + 40000);
    expect(adj6Summary.canCuCsskbdNamTruoc).toBe(base6Summary.canCuCsskbdNamTruoc + 60000);
  });

  it('dòng điều chỉnh theo loại phát sinh: Giảm hoàn trả -> vào cột Hoàn trả, DC làm tròn -> không thù lao', () => {
    const ctxTypes: EngineContext = {
      ...CTX,
      defaultEffectiveDate: '2025-09-01', // giai đoạn Giảm hoàn trả bị khấu trừ thù lao
      phatSinhTypes: [
        { id: 'p1', tenLoai: 'DC (có chi thù lao)', tinhThuLao: true, trichCsskbd: true, isActive: true },
        { id: 'p2', tenLoai: 'Giảm hoàn trả', tinhThuLao: true, trichCsskbd: true, isGiamHoanTra: true, isActive: true },
        { id: 'p3', tenLoai: 'DC làm tròn', tinhThuLao: false, trichCsskbd: true, isActive: true },
      ],
    };
    const baseAdj = {
      mucDongId: MUC_65_35.id,
      soTheY1: -1,
      soTheY2: 0,
      tienDtY1: -1000000,
      tienDtY2: 0,
      soThangThuLao: 12,
      tinhThuLao: false,
      trichCsskbd: false,
      reasonLabel: 'Điều chỉnh',
    };
    const makeUnit = (loaiPs: string, tinhThuLao: boolean): DonViKyInput => ({
      ky: KY_2025,
      maDonVi: 'ADJ_TYPE',
      tenDonVi: 'Đơn vị test điều chỉnh theo loại PS',
      csskbdThang: ALL_12_MONTHS,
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
      overrideTongDetail: { ...baseAdj, loaiPs, tinhThuLao },
      d11Records: [],
      c12Imports: [],
    });

    const giam = calculateUnitSummary(makeUnit('Giảm hoàn trả', true), ctxTypes);
    expect(giam.hoanTraY1).toBe(1000000);
    expect(giam.tongHoanTra).toBe(1000000);
    expect(giam.hssvDongY1).toBe(-1000000);
    expect(giam.thucThuY1).toBe(0);
    expect(giam.tongOverrideCalc?.tinhThuLaoApplied).toBe(true);

    const lamTron = calculateUnitSummary(makeUnit('DC làm tròn', false), ctxTypes);
    expect(lamTron.hoanTraY1).toBeCloseTo(0);
    expect(lamTron.thucThuY1).toBe(-1000000);
    expect(lamTron.tongOverrideCalc?.tinhThuLaoApplied).toBe(false);
    expect(lamTron.tongOverrideCalc?.thuLaoTinhToan).toBe(0);

    // Tick "Có chi thù lao" ép tính thù lao dù loại phát sinh mặc định không tính
    const ep = calculateUnitSummary(makeUnit('DC làm tròn', true), ctxTypes);
    expect(ep.tongOverrideCalc?.tinhThuLaoApplied).toBe(true);
    expect(ep.tongOverrideCalc?.thuLaoTinhToan).toBeLessThan(0);

    // Gợi ý mặc định theo loại phát sinh
    expect(resolveAdjustmentDefaultFlags('DC làm tròn', ctxTypes, '2025-09-01').tinhThuLao).toBe(false);
    expect(resolveAdjustmentDefaultFlags('Giảm hoàn trả', ctxTypes, '2025-09-01').tinhThuLao).toBe(true);
    expect(resolveAdjustmentDefaultFlags('Giảm hoàn trả', ctxTypes, '2025-01-01').tinhThuLao).toBe(false);
  });

  it('tính thu hồi thù lao cho Giảm hoàn trả theo thuLaoGocRuleId (tổng quát cho mọi QĐ trong tương lai)', () => {
    const ky2026: KyBaoCao = {
      id: 'ky-2026',
      maKy: '2026-2027',
      namHienTai: 2026,
      namSau: 2027,
      trangThai: 'open',
    };
    const muc45 = { ...MUC_45_55, kyId: ky2026.id }; // donGiaDt = 47.385
    const futureRules: ThuLaoRuleConfig[] = [
      {
        id: 'tl-2222-1',
        groupId: 'grp-qd2222',
        tenQuyDinh: 'Quyết định 2222/QĐ-BHXH',
        hieuLucTu: '2022-10',
        hieuLucDen: '2026-09',
        tuThang: 1,
        denThang: 5,
        tyLe: 0.021,
        khauTruGiamHoanTra: false,
        nguongLechD11MoiThe: 10,
      },
      {
        id: 'tl-2222-2',
        groupId: 'grp-qd2222',
        tenQuyDinh: 'Quyết định 2222/QĐ-BHXH',
        hieuLucTu: '2022-10',
        hieuLucDen: '2026-09',
        tuThang: 6,
        denThang: 11,
        tyLe: 0.0252,
        khauTruGiamHoanTra: false,
        nguongLechD11MoiThe: 10,
      },
      {
        id: 'tl-2222-3',
        groupId: 'grp-qd2222',
        tenQuyDinh: 'Quyết định 2222/QĐ-BHXH',
        hieuLucTu: '2022-10',
        hieuLucDen: '2026-09',
        tuThang: 12,
        denThang: null,
        tyLe: 0.028,
        khauTruGiamHoanTra: false,
        nguongLechD11MoiThe: 10,
      },
      {
        id: 'tl-726-1',
        groupId: 'grp-qd726',
        tenQuyDinh: 'Quyết định 726/QĐ-BHXH',
        hieuLucTu: '2026-10',
        hieuLucDen: '2027-12',
        tuThang: 1,
        denThang: null,
        tyLe: 0.026,
        khauTruGiamHoanTra: true,
        nguongLechD11MoiThe: 10,
      },
      {
        id: 'tl-9999-1',
        groupId: 'grp-qd9999',
        tenQuyDinh: 'Quyết định 9999/QĐ-BHXH (tương lai)',
        hieuLucTu: '2028-01',
        hieuLucDen: null,
        tuThang: 1,
        denThang: null,
        tyLe: 0.03,
        khauTruGiamHoanTra: true,
        nguongLechD11MoiThe: 10,
      },
    ];

    const baseRow = {
      id: 'giam-1',
      nguon: 'NAM_NAY' as const,
      thangPs: 10,
      namPs: 2026,
      dotPs: 2,
      loaiPs: 'Giảm hoàn trả' as const,
      mucDongId: muc45.id,
      soLuong: -1,
      tuThang: 10,
      tuNam: 2026,
      denThang: 12,
      denNam: 2026, // 3 tháng: 3 * 47.385 = 142.155
    };

    // 1. Giảm 3 tháng nhưng trước đó tăng 12 tháng theo QĐ 2222 -> thu hồi 2,8% => ROUND(142.155 * 0.028) = 3.980 * (-1) = -3.980
    const res28 = calculatePhatSinhRow(
      { ...baseRow, thuLaoGocRuleId: 'tl-2222-3' },
      { ky: ky2026, mucDong: muc45, csskbdThang: ALL_12_MONTHS, thuLaoRules: futureRules, effectiveDate: '2026-10-15' }
    );
    expect(res28.tyLeThuLao).toBe(0.028);
    expect(res28.thuLaoTinhToan).toBe(-3980);
    expect(res28.isMissingThuLaoGoc).toBe(false);

    // 2. Trước đó tăng 6-11 tháng theo QĐ 2222 -> thu hồi 2,52% => ROUND(142.155 * 0.0252) = 3.582 * (-1) = -3.582
    const res252 = calculatePhatSinhRow(
      { ...baseRow, thuLaoGocRuleId: 'tl-2222-2' },
      { ky: ky2026, mucDong: muc45, csskbdThang: ALL_12_MONTHS, thuLaoRules: futureRules, effectiveDate: '2026-10-15' }
    );
    expect(res252.tyLeThuLao).toBe(0.0252);
    expect(res252.thuLaoTinhToan).toBe(-3582);

    // 3. Tăng mới theo QĐ 726 -> thu hồi 2,6% => ROUND(142.155 * 0.026) = 3.696 * (-1) = -3.696
    const res26 = calculatePhatSinhRow(
      { ...baseRow, thuLaoGocRuleId: 'tl-726-1' },
      { ky: ky2026, mucDong: muc45, csskbdThang: ALL_12_MONTHS, thuLaoRules: futureRules, effectiveDate: '2026-10-15' }
    );
    expect(res26.tyLeThuLao).toBe(0.026);
    expect(res26.thuLaoTinhToan).toBe(-3696);

    // 4. Dòng cũ chưa gắn thuLaoGocRuleId -> tạm tính 2,6% theo tháng giảm và đánh dấu isMissingThuLaoGoc = true
    const resMissing = calculatePhatSinhRow(baseRow, {
      ky: ky2026,
      mucDong: muc45,
      csskbdThang: ALL_12_MONTHS,
      thuLaoRules: futureRules,
      effectiveDate: '2026-10-15',
    });
    expect(resMissing.tyLeThuLao).toBe(0.026);
    expect(resMissing.thuLaoTinhToan).toBe(-3696);
    expect(resMissing.isMissingThuLaoGoc).toBe(true);

    // 5. Trong tương lai (02/2028 dưới QĐ 9999 = 3%), giảm thẻ từng tăng dưới QĐ 726 -> thu hồi theo đúng QĐ 726 (2,6%)
    const resFuture = calculatePhatSinhRow(
      { ...baseRow, namPs: 2028, thangPs: 2, tuNam: 2028, tuThang: 2, denNam: 2028, denThang: 4, thuLaoGocRuleId: 'tl-726-1' },
      { ky: ky2026, mucDong: muc45, csskbdThang: ALL_12_MONTHS, thuLaoRules: futureRules, effectiveDate: '2028-02-15' }
    );
    expect(resFuture.tyLeThuLao).toBe(0.026);
    expect(resFuture.thuLaoTinhToan).toBe(-3696);
  });
});

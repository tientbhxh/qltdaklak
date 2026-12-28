import { describe, expect, it } from 'vitest';
import type { KyBaoCao, MucDongConfig } from '@core/types';
import { calculateUnitSummary } from '../../engine/unit-summary';
import { createInitialSeedState } from '../../store/seed-data';
import type { DonViKyInput, EngineContext } from '../../types';
import { buildD11TongHopData, formatMaDotPsD11 } from '../d11-summary-exporter';

const ky2026: KyBaoCao = {
  id: 'ky-2026',
  maKy: '2026-2027',
  namHienTai: 2026,
  namSau: 2027,
  trangThai: 'open',
  slNamTruocMode: 'import',
};

describe('d11-summary-exporter', () => {
  it('formats maDotPs as YYYYMM000001, filters zero-remuneration rows, groups & sorts ascending, applies finalized D11, and flags overrides + colE mismatch', () => {
    const seed = createInitialSeedState();
    const md2340 = seed.mucDongs.find((m) => m.tyLeDt === 0.45)!;
    const mucDongMap = new Map<string, MucDongConfig>(seed.mucDongs.map((m) => [m.id, m]));
    const ctx: EngineContext = {
      mucDongMap,
      thuLaoRules: seed.thuLaoRules,
      uncTypes: seed.uncTypes,
      phatSinhTypes: seed.phatSinhTypes,
    };

    const unit: DonViKyInput = {
      ky: ky2026,
      maDonVi: 'BD0098A',
      maDonViMoi: '6000657050HS24154',
      tenDonVi: 'Trường THPT Lê Duẩn',
      chuyenQuanUsername: 'vuongnt',
      trangThai: 'draft',
      tyLeCsskbd: 0.05,
      csskbdThang: Array(12).fill(true),
      csskbdTreEmNoiTinh: 0,
      csskbdTreEmNgoaiTinh: 0,
      csskbdKhacNoiTinh: 0,
      csskbdKhacNgoaiTinh: 0,
      csskbdDaChi: 0,
      thuLaoDaChi: 0,
      thuLaoDieuChinh: 0,
      slNamTruoc: [],
      d11Records: [
        // Dot 2026.2.1 (11T): tinh = 26270; tick Chi theo D11 = 26274 -> thuLaoChot = 26274
        {
          id: 'd11-1',
          maDonVi: 'BD0098A',
          dotGoc: '202602000001',
          namPs: 2026,
          thangPs: 2,
          dotPs: 1,
          thuLaoD11: 26_274,
        },
      ],
      d11ChiTheoD11Keys: ['2026.2.1'],
      c12Imports: [],
      cums: [
        {
          id: 'c2',
          stt: 1,
          tenCum: 'Đợt #1',
          isOverride: true,
          uncs: [{ id: 'u1', soTienUnc: 500_000, ngayUnc: '2026-10-10', loaiUnc: 'Thu' }],
          overrideDetail: {
            loaiPs: 'Tăng cấp thẻ',
            mucDongId: md2340.id,
            soTheY1: 0,
            soTheY2: 0,
            tienDtY1: 100_000,
            tienDtY2: 0,
            tinhThuLao: true,
            soThangThuLao: 12,
            trichCsskbd: true,
            reasonId: 'rs-dot-1',
            reasonLabel: 'Chênh lệch làm tròn',
          },
          phatSinhs: [
            // Hai dòng cùng tiêu chí trong 2026.10.2 -> phải được gom thành 1 dòng và sắp xếp sau 2026.2.1
            {
              id: 'p1',
              cumId: 'c2',
              nguon: 'NAM_NAY',
              namPs: 2026,
              thangPs: 10,
              dotPs: 2,
              loaiPs: 'Tăng cấp thẻ',
              mucDongId: md2340.id,
              soLuong: 1,
              tuThang: 10,
              tuNam: 2026,
              denThang: 12,
              denNam: 2026,
            },
            {
              id: 'p2',
              cumId: 'c2',
              nguon: 'NAM_NAY',
              namPs: 2026,
              thangPs: 10,
              dotPs: 2,
              loaiPs: 'Tăng cấp thẻ',
              mucDongId: md2340.id,
              soLuong: 2,
              tuThang: 10,
              tuNam: 2026,
              denThang: 12,
              denNam: 2026,
            },
            // Dòng không chi thù lao -> phải bị loại bỏ khỏi Mẫu D11
            {
              id: 'p3',
              cumId: 'c2',
              nguon: 'NAM_NAY',
              namPs: 2026,
              thangPs: 11,
              dotPs: 1,
              loaiPs: 'Tăng cấp thẻ',
              mucDongId: md2340.id,
              soLuong: 5,
              tuThang: 11,
              tuNam: 2026,
              denThang: 12,
              denNam: 2026,
              khongChiThuLao: true,
            },
          ],
        },
        {
          id: 'c1',
          stt: 2,
          tenCum: 'Đợt #2',
          uncs: [],
          phatSinhs: [
            {
              id: 'p0',
              cumId: 'c1',
              nguon: 'NAM_NAY',
              namPs: 2026,
              thangPs: 2,
              dotPs: 1,
              loaiPs: 'Tăng cấp thẻ',
              mucDongId: md2340.id,
              soLuong: 2,
              tuThang: 2,
              tuNam: 2026,
              denThang: 12,
              denNam: 2026,
            },
            // Giảm hoàn trả tháng 11/2026 có thu hồi theo QĐ726 (gắn gốc trước tháng 10 = 2.8%)
            {
              id: 'p_g',
              cumId: 'c1',
              nguon: 'NAM_NAY',
              namPs: 2026,
              thangPs: 11,
              dotPs: 2,
              loaiPs: 'Giảm hoàn trả',
              mucDongId: md2340.id,
              soLuong: -1,
              tuThang: 11,
              tuNam: 2026,
              denThang: 12,
              denNam: 2026,
              thuLaoGocRuleId: 'tl-old-28',
            },
          ],
        },
      ],
      overrideTongDetail: {
        loaiPs: 'Tăng cấp thẻ',
        mucDongId: md2340.id,
        soTheY1: 0,
        soTheY2: 0,
        tienDtY1: 50_000,
        tienDtY2: 0,
        tinhThuLao: false,
        soThangThuLao: 12,
        trichCsskbd: false,
        reasonId: 'rs-tong-1',
        reasonLabel: 'Điều chỉnh tổng test',
      },
    };

    const summary = calculateUnitSummary(unit, ctx);
    const data = buildD11TongHopData({
      unit,
      summary,
      mucDongMap,
      separator: '.',
      specialistFullName: 'Nguyễn Tiến Vượng',
    });

    expect(formatMaDotPsD11(2026, 2, 1)).toBe('202602000001');
    // 3 rows: 202602000001 (tăng), 202610000002 (gom 1+2=3 thẻ), 202611000002 (giảm hoàn trả dương ở cột I,K)
    expect(data.rows.map((r) => r.maDotPs)).toEqual([
      '202602000001',
      '202610000002',
      '202611000002',
    ]);

    // Row 0: 202602000001 đã tự khớp sang thuLaoChot = 26274, tỷ lệ dạng 2.52 (không %)
    expect(data.rows[0]).toMatchObject({
      mucDongLcs: 2_340_000,
      isThuHoi: false,
      soThang: 11,
      tyLePercent: 2.52,
      thuLao: 26_274,
      ghiChu: '',
    });

    // Row 1: 202610000002 thuộc Đợt #1 có override -> phải có cảnh báo Đợt #1 ở cột ghi chú
    expect(data.rows[1]?.soTienNtg).toBe(3 * 3 * 47_385);
    expect(data.rows[1]?.tyLePercent).toBe(2.6);
    expect(data.rows[1]?.ghiChu).toContain('Đợt #1 có điều chỉnh số liệu');

    // Row 2: Giảm hoàn trả -> dấu dương ở cột I & K
    expect(data.rows[2]?.isThuHoi).toBe(true);
    expect(data.rows[2]?.soTienNtg).toBe(2 * 47_385);
    expect(data.rows[2]?.thuLao).toBeGreaterThan(0);

    // Dòng tổng cộng phải cảnh báo cả Điều chỉnh số tổng và lệch Tổng cột E vs Tổng thực thu
    expect(data.totalGhiChu).toContain('Điều chỉnh số tổng');
    expect(data.totalGhiChu).toContain('Tổng cột E');
    expect(data.meta.specialistFullName).toBe('Nguyễn Tiến Vượng');
  });
});

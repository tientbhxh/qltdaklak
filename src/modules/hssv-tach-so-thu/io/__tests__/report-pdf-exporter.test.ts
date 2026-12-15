import { describe, expect, it } from 'vitest';
import type { KyBaoCao, SystemSettings } from '@core/types';
import { buildFiveReports } from '../../engine/reports';
import type { UnitSummaryResult } from '../../types';
import { buildReportPrintHtml } from '../report-pdf-exporter';

const mockKy: KyBaoCao = {
  id: 'ky-2026',
  maKy: '2026',
  namHienTai: 2026,
  namSau: 2027,
  trangThai: 'open',
  slNamTruocMode: 'import',
};

const mockSettings: SystemSettings = {
  thousandSeparator: '.',
  organizationName: 'BHXH TỈNH ĐẮK LẮK',
  departmentName: 'PHÒNG QUẢN LÝ THU & PTNTG',
  enableLegacyImport: false,
};

function makeSummary(): UnitSummaryResult {
  const zeroBracket = { soThe: 0, tienThucThu: 0, thuLaoTinhToan: 0 };
  return {
    ky: mockKy,
    maDonVi: 'DV001',
    maDonViMoi: 'M001',
    tenDonVi: 'Trường THPT <Test> & Mẫu',
    chuyenQuanUsername: 'phuocnm',
    trangThai: 'draft',
    cums: [],
    slNamTruocRows: [],
    soTheY1: 100,
    soTheY2: 20,
    tongSoThe: 120,
    thucThuY1: 10_000_000,
    thucThuY2: 2_000_000,
    tongThucThu: 12_000_000,
    hoanTraY1: 0,
    hoanTraY2: 0,
    tongHoanTra: 0,
    hssvDongY1: 10_000_000,
    hssvDongY2: 2_000_000,
    sauTruHoanTra: 12_000_000,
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
    soThuChiThuLao: 12_000_000,
    soThuKhongChiThuLao: 0,
    thuLaoKhungDuoi6: zeroBracket,
    thuLaoKhung6Den11: zeroBracket,
    thuLaoKhungTu12: { soThe: 120, tienThucThu: 12_000_000, thuLaoTinhToan: 336_000 },
    thuLaoTongTheoPs: 336_000,
    thuLaoDieuChinh: 0,
    thuLaoPhaiChi: 336_000,
    thuLaoDaChi: 100_000,
    thuLaoConPhaiChi: 236_000,
    slNamTruocDtY1: 0,
    slNamTruocNsY1: 0,
    csskbdChuan12Thang: 500_000,
    soThangDuDkCsskbd: 12,
    canCuCsskbdNamTruoc: 0,
    canCuCsskbdNamNay: 10_000_000,
    csskbdHssvPhaiTrich: 500_000,
    csskbdTreEmNoiTinh: 0,
    csskbdTreEmNgoaiTinh: 0,
    csskbdKhacNoiTinh: 0,
    csskbdKhacNgoaiTinh: 0,
    csskbdBoSungTong: 0,
    csskbdTongPhaiTrich: 500_000,
    csskbdDaTrich: 0,
    csskbdConPhaiTrich: 500_000,
    tongChenhLechUnc: 50_000,
    d11Reconcile: {
      items: [],
      tongThuLaoTinhToan: 336_000,
      tongThuLaoD11: 336_000,
      tongThuLaoChot: 336_000,
      countAutoAdjusted: 0,
      countMismatchOverThreshold: 0,
      countOnlyOnPs: 0,
      countOnlyOnD11: 0,
      missingExplanationsCount: 0,
    },
    c12ByMonth: {
      12: {
        thangKt: 12,
        checkMonthIdx: 12,
        soTheConHsd: 120,
        c12SoThe: 120,
        chenhLechThe: 0,
        tongTienConLai: 2_000_000,
        c12SoDuCuoiKy: 2_000_000,
        chenhLech: 0,
        datYeuCau: true,
        details: [],
      },
    },
  };
}

describe('report-pdf-exporter', () => {
  it('renders single report HTML with escaped text and formatted numbers', () => {
    const bundle = buildFiveReports([makeSummary()], 12);
    const html = buildReportPrintHtml('bangtach', bundle, mockKy, mockSettings);

    expect(html).toContain('BẢNG TÁCH SỐ THU ĐỐI TƯỢNG HỌC SINH, SINH VIÊN KỲ BÁO CÁO NĂM 2026');
    expect(html).toContain('Trường THPT &lt;Test&gt; &amp; Mẫu');
    expect(html).toContain('12.000.000');
    expect(html).not.toContain('class="report-section page-break"');
  });

  it('renders all 6 reports with page breaks when target is all', () => {
    const bundle = buildFiveReports([makeSummary()], 12);
    const html = buildReportPrintHtml('all', bundle, mockKy, mockSettings);

    expect(html).toContain('BẢNG TÁCH SỐ THU');
    expect(html).toContain('CHĂM SÓC SỨC KHỎE BAN ĐẦU (5%)');
    expect(html).toContain('CHI THÙ LAO');
    expect(html).toContain('ĐỐI CHIẾU 2 CHIỀU D11a-TS');
    expect(html).toContain('ĐỐI CHIẾU C12-TS');
    expect(html).toContain('TÌNH TRẠNG RÀ SOÁT ĐƠN VỊ THEO CHUYÊN QUẢN');
    expect((html.match(/class="report-section page-break"/g) ?? []).length).toBe(5);
  });
});

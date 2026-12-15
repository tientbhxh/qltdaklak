import { describe, expect, it } from 'vitest';
import type { ContentTable } from 'pdfmake/interfaces';
import type { KyBaoCao, SystemSettings } from '@core/types';
import { buildFiveReports } from '../../engine/reports';
import type { UnitSummaryResult } from '../../types';
import {
  buildReportPdfDocDefinition,
  createPdfMakeInstance,
  type ReportExportTarget,
} from '../report-pdf-exporter';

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

describe('report-pdf-exporter (pdfmake)', () => {
  it('ensures every table row matches table.widths length for all 6 report targets', () => {
    const bundle = buildFiveReports([makeSummary()], 12);
    const targets: ReportExportTarget[] = [
      'bangtach',
      'csskbd',
      'thulao',
      'd11',
      'c12',
      'tinhtrang',
      'all',
    ];

    for (const target of targets) {
      const docDef = buildReportPdfDocDefinition(target, bundle, mockKy, mockSettings);
      const content = Array.isArray(docDef.content) ? docDef.content : [docDef.content];
      for (const item of content) {
        if (item && typeof item === 'object' && 'table' in item) {
          const tbl = (item as ContentTable).table;
          const expectedCols = tbl.widths?.length ?? 0;
          expect(expectedCols).toBeGreaterThan(0);
          for (const row of tbl.body) {
            expect(row.length).toBe(expectedCols);
          }
        }
      }
    }

    const allDoc = buildReportPdfDocDefinition('all', bundle, mockKy, mockSettings);
    const allContent = Array.isArray(allDoc.content) ? allDoc.content : [];
    const pageBreaks = allContent.filter(
      (c) => c && typeof c === 'object' && 'pageBreak' in c && c.pageBreak === 'before'
    );
    expect(pageBreaks).toHaveLength(5);
  });

  it('generates a valid non-empty %PDF- binary buffer for all 6 reports combined', async () => {
    const bundle = buildFiveReports([makeSummary()], 12);
    const docDef = buildReportPdfDocDefinition('all', bundle, mockKy, mockSettings);
    const pdfMake = await createPdfMakeInstance();

    const buffer = await new Promise<Uint8Array>((resolve) => {
      pdfMake.createPdf(docDef).getBuffer((buf) => resolve(buf));
    });

    expect(buffer.byteLength).toBeGreaterThan(5_000);
    const header = new TextDecoder().decode(buffer.slice(0, 5));
    expect(header).toBe('%PDF-');
  });
});

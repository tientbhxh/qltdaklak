import { describe, expect, it } from 'vitest';
import type { ContentTable } from 'pdfmake/interfaces';
import type {
  KyBaoCao,
  PhatSinhTypeConfig,
  SystemSettings,
  ThuLaoRuleConfig,
} from '@core/types';
import { computeMucDongUnitPrices } from '../muc-dong';
import { buildFiveReports, buildThuLaoReport } from '../reports';
import { calculateUnitSummary } from '../unit-summary';
import {
  buildReportPdfDocDefinition,
  createPdfMakeInstance,
} from '../../io/report-pdf-exporter';
import type { DonViKyInput, EngineContext } from '../../types';

const ky2026: KyBaoCao = {
  id: 'ky-2026-2027',
  maKy: '2026-2027',
  namHienTai: 2026,
  namSau: 2027,
  trangThai: 'open',
  slNamTruocMode: 'import',
};

const md65 = computeMucDongUnitPrices({
  id: 'md-2340-65',
  kyId: 'global',
  maMuc: 'HSSV_2340_65',
  tenMuc: 'LCS 2.340.000 (ĐT 65%)',
  luongCoSo: 2340000,
  tyLeBhyt: 0.045,
  tyLeDt: 0.65,
  tyLeNsTw: 0.3,
  tyLeNsDp: 0.05,
});

const thuLaoRules: ThuLaoRuleConfig[] = [
  {
    id: 'tl-2222-duoi6',
    groupId: 'qd-2222',
    tenQuyDinh: 'QĐ 2222/QĐ-BHXH',
    tuThang: 1,
    denThang: 5,
    tyLe: 0.021,
    hieuLucTu: '2020-01',
    hieuLucDen: '2026-09',
    khauTruGiamHoanTra: false,
    nguongLechD11MoiThe: 10,
  },
  {
    id: 'tl-2222-6den11',
    groupId: 'qd-2222',
    tenQuyDinh: 'QĐ 2222/QĐ-BHXH',
    tuThang: 6,
    denThang: 11,
    tyLe: 0.0252,
    hieuLucTu: '2020-01',
    hieuLucDen: '2026-09',
    khauTruGiamHoanTra: false,
    nguongLechD11MoiThe: 10,
  },
  {
    id: 'tl-2222-tu12',
    groupId: 'qd-2222',
    tenQuyDinh: 'QĐ 2222/QĐ-BHXH',
    tuThang: 12,
    denThang: null,
    tyLe: 0.028,
    hieuLucTu: '2020-01',
    hieuLucDen: '2026-09',
    khauTruGiamHoanTra: false,
    nguongLechD11MoiThe: 10,
  },
  {
    id: 'tl-726-all',
    groupId: 'qd-726',
    tenQuyDinh: 'QĐ 726/QĐ-BHXH',
    tuThang: 1,
    denThang: null,
    tyLe: 0.026,
    hieuLucTu: '2026-10',
    hieuLucDen: '2026-11',
    khauTruGiamHoanTra: true,
    nguongLechD11MoiThe: 10,
  },
  {
    id: 'tl-new-all',
    groupId: 'qd-moi',
    tenQuyDinh: 'QĐ mới 2,5%',
    tuThang: 1,
    denThang: null,
    tyLe: 0.025,
    hieuLucTu: '2026-12',
    hieuLucDen: null,
    khauTruGiamHoanTra: true,
    nguongLechD11MoiThe: 10,
  },
];

const phatSinhTypes: PhatSinhTypeConfig[] = [
  { id: 'ps-tang', tenLoai: 'Tăng cấp thẻ', tinhThuLao: true, trichCsskbd: true, isGiamHoanTra: false, isActive: true },
  { id: 'ps-giam-ht', tenLoai: 'Giảm hoàn trả', tinhThuLao: true, trichCsskbd: true, isGiamHoanTra: true, isActive: true },
  { id: 'ps-giam-tt', tenLoai: 'Giảm (trả thừa)', tinhThuLao: false, trichCsskbd: true, isGiamHoanTra: false, isActive: true },
];

const ctx: EngineContext = {
  mucDongMap: new Map([[md65.id, md65]]),
  thuLaoRules,
  phatSinhTypes,
  defaultEffectiveDate: '2026-01-01',
};

const mockSettings: SystemSettings = {
  thousandSeparator: '.',
  organizationName: 'BHXH TỈNH ĐẮK LẮK',
  departmentName: 'PHÒNG QUẢN LÝ THU & PTNTG',
  enableLegacyImport: false,
};

describe('Báo cáo tổng hợp số 3 - Tổng hợp chi thù lao (cấu trúc động theo tỷ lệ)', () => {
  it('tách đúng Phần chi thù lao và Phần thu hồi thù lao theo nhiều tỷ lệ, khớp 100% với bảng đối chiếu', async () => {
    const unit1: DonViKyInput = {
      ky: ky2026,
      maDonVi: 'DV01',
      maDonViMoi: 'M001',
      tenDonVi: 'Trường THPT A',
      trangThai: 'draft',
      tyLeCsskbd: 0.05,
      csskbdThang: Array(12).fill(true),
      csskbdTreEmNoiTinh: 0,
      csskbdTreEmNgoaiTinh: 0,
      csskbdKhacNoiTinh: 0,
      csskbdKhacNgoaiTinh: 0,
      csskbdDaChi: 0,
      thuLaoDaChi: 50000,
      thuLaoDieuChinh: 0,
      slNamTruoc: [],
      cums: [
        {
          id: 'cum-1',
          stt: 1,
          uncs: [],
          phatSinhs: [
            // T03/2026 -> QĐ 2222: 3 tháng (2,1%), 6 tháng (2,52%), 12 tháng (2,8%)
            {
              id: 'ps-1',
              nguon: 'NAM_NAY',
              namPs: 2026,
              thangPs: 3,
              dotPs: 1,
              loaiPs: 'Tăng cấp thẻ',
              mucDongId: md65.id,
              soLuong: 2,
              tuThang: 1,
              tuNam: 2026,
              denThang: 3,
              denNam: 2026,
              khongChiThuLao: false,
            },
            {
              id: 'ps-2',
              nguon: 'NAM_NAY',
              namPs: 2026,
              thangPs: 3,
              dotPs: 1,
              loaiPs: 'Tăng cấp thẻ',
              mucDongId: md65.id,
              soLuong: 3,
              tuThang: 1,
              tuNam: 2026,
              denThang: 6,
              denNam: 2026,
              khongChiThuLao: false,
            },
            {
              id: 'ps-3',
              nguon: 'NAM_NAY',
              namPs: 2026,
              thangPs: 3,
              dotPs: 1,
              loaiPs: 'Tăng cấp thẻ',
              mucDongId: md65.id,
              soLuong: 4,
              tuThang: 1,
              tuNam: 2026,
              denThang: 12,
              denNam: 2026,
              khongChiThuLao: false,
            },
            // Không chi thù lao -> phải bị loại khỏi cả số thẻ và số thu
            {
              id: 'ps-skip',
              nguon: 'NAM_NAY',
              namPs: 2026,
              thangPs: 3,
              dotPs: 1,
              loaiPs: 'Tăng cấp thẻ',
              mucDongId: md65.id,
              soLuong: 5,
              tuThang: 1,
              tuNam: 2026,
              denThang: 12,
              denNam: 2026,
              khongChiThuLao: true,
            },
            // Giảm hoàn trả T08/2026 (trước 10/2026) -> không thu hồi thù lao
            {
              id: 'ps-ght-old',
              nguon: 'NAM_NAY',
              namPs: 2026,
              thangPs: 8,
              dotPs: 1,
              loaiPs: 'Giảm hoàn trả',
              mucDongId: md65.id,
              soLuong: -1,
              tuThang: 9,
              tuNam: 2026,
              denThang: 12,
              denNam: 2026,
              khongChiThuLao: false,
            },
          ],
          // Điều chỉnh cấp Đợt: thêm 1 thẻ (2,1% vì ngày đầu kỳ T01/2026, 3 tháng)
          isOverride: true,
          overrideDetail: {
            reasonLabel: 'Điều chỉnh đợt',
            loaiPs: 'Tăng cấp thẻ',
            mucDongId: md65.id,
            soTheY1: 1,
            soTheY2: 0,
            tienDtY1: 200000,
            tienDtY2: 0,
            tinhThuLao: true,
            trichCsskbd: true,
            soThangThuLao: 3,
          },
        },
        {
          id: 'cum-2',
          stt: 2,
          uncs: [],
          phatSinhs: [
            // T10/2026 -> QĐ 726: 2,6%
            {
              id: 'ps-4',
              nguon: 'NAM_NAY',
              namPs: 2026,
              thangPs: 10,
              dotPs: 1,
              loaiPs: 'Tăng cấp thẻ',
              mucDongId: md65.id,
              soLuong: 5,
              tuThang: 10,
              tuNam: 2026,
              denThang: 12,
              denNam: 2026,
              khongChiThuLao: false,
            },
            // T12/2026 -> QĐ mới: 2,5%
            {
              id: 'ps-5',
              nguon: 'NAM_NAY',
              namPs: 2026,
              thangPs: 12,
              dotPs: 1,
              loaiPs: 'Tăng cấp thẻ',
              mucDongId: md65.id,
              soLuong: 2,
              tuThang: 12,
              tuNam: 2026,
              denThang: 12,
              denNam: 2026,
              khongChiThuLao: false,
            },
            // T11/2026 Giảm hoàn trả thu hồi theo tỷ lệ gốc 2,8% (thẻ cũ QĐ 2222 >= 12T)
            {
              id: 'ps-6',
              nguon: 'NAM_NAY',
              namPs: 2026,
              thangPs: 11,
              dotPs: 1,
              loaiPs: 'Giảm hoàn trả',
              mucDongId: md65.id,
              soLuong: -2,
              tuThang: 11,
              tuNam: 2026,
              denThang: 12,
              denNam: 2026,
              khongChiThuLao: false,
              thuLaoGocRuleId: 'tl-2222-tu12',
            },
            // T11/2026 Giảm hoàn trả thu hồi theo QĐ 726 (2,6%)
            {
              id: 'ps-7',
              nguon: 'NAM_NAY',
              namPs: 2026,
              thangPs: 11,
              dotPs: 2,
              loaiPs: 'Giảm hoàn trả',
              mucDongId: md65.id,
              soLuong: -1,
              tuThang: 11,
              tuNam: 2026,
              denThang: 12,
              denNam: 2026,
              khongChiThuLao: false,
              thuLaoGocRuleId: 'tl-726-all',
            },
          ],
        },
      ],
      // Điều chỉnh cấp Tổng: Giảm hoàn trả 100.000 (defaultEffectiveDate = 2026-01-01 -> 2,1% cho 3 tháng)
      overrideTongDetail: {
        reasonLabel: 'Điều chỉnh tổng',
        loaiPs: 'Giảm hoàn trả',
        mucDongId: md65.id,
        soTheY1: -1,
        soTheY2: 0,
        tienDtY1: -100000,
        tienDtY2: 0,
        tinhThuLao: true,
        trichCsskbd: false,
        soThangThuLao: 3,
      },
      d11Records: [
        // Đợt 2026.10.1 lệch nhỏ <= 10đ/thẻ -> chốt theo D11
        {
          id: 'd11-1',
          maDonVi: 'DV01',
          namPs: 2026,
          thangPs: 10,
          dotPs: 1,
          dotGoc: '202610000001',
          thuLaoD11: 26680,
        },
      ],
      d11ChiTheoD11Keys: ['2026.10.1'],
      c12Imports: [],
    };

    const unit2: DonViKyInput = {
      ...unit1,
      maDonVi: 'DV02',
      maDonViMoi: 'M002',
      tenDonVi: 'Trường THPT B',
      thuLaoDaChi: 10000,
      overrideTongDetail: undefined,
      d11Records: [],
      d11ChiTheoD11Keys: [],
      cums: [
        {
          id: 'cum-2-1',
          stt: 1,
          uncs: [],
          phatSinhs: [
            {
              id: 'ps-u2-1',
              nguon: 'NAM_NAY',
              namPs: 2026,
              thangPs: 10,
              dotPs: 1,
              loaiPs: 'Tăng cấp thẻ',
              mucDongId: md65.id,
              soLuong: 3,
              tuThang: 10,
              tuNam: 2026,
              denThang: 12,
              denNam: 2026,
              khongChiThuLao: false,
            },
          ],
        },
      ],
    };

    const s1 = calculateUnitSummary(unit1, ctx);
    const s2 = calculateUnitSummary(unit2, ctx);

    const report = buildThuLaoReport([s1, s2]);

    // Các tỷ lệ xuất hiện phải được sắp xếp tăng dần
    expect(report.chiRates.map((r) => r.label)).toEqual(['2,1%', '2,5%', '2,52%', '2,6%', '2,8%']);
    expect(report.thuHoiRates.map((r) => r.label)).toEqual(['2,1%', '2,6%', '2,8%']);

    const r1 = report.rows[0]!;
    const r2 = report.rows[1]!;

    // Kiểm tra khớp tuyệt đối với Bảng đối chiếu cho từng đơn vị
    expect(r1.tongChiThuLao - r1.tongThuHoiThuLao).toBe(s1.thuLaoPhaiChi);
    expect(r1.tongTienThu - r1.tongTienHoanTra).toBe(s1.soThuChiThuLao);
    expect(r1.phaiChi).toBe(s1.thuLaoPhaiChi);
    expect(r1.daChi).toBe(s1.thuLaoDaChi);
    expect(r1.conPhaiChi).toBe(s1.thuLaoConPhaiChi);

    // Đợt 2026.10.1 (tỷ lệ 2,6%) đã ăn số chốt D11 (26.680đ)
    expect(r1.chiByRate['2.6']?.soChiThuLao).toBe(26680);

    expect(r2.tongChiThuLao - r2.tongThuHoiThuLao).toBe(s2.thuLaoPhaiChi);
    expect(r2.tongTienThu - r2.tongTienHoanTra).toBe(s2.soThuChiThuLao);
    expect(r2.phaiChi).toBe(s2.thuLaoPhaiChi);
    expect(r2.conPhaiChi).toBe(s2.thuLaoConPhaiChi);

    // Dòng tổng cộng phải khớp tổng các dòng
    expect(report.totals.tongSoThe).toBe(r1.tongSoThe + r2.tongSoThe);
    expect(report.totals.tongTienThu).toBe(r1.tongTienThu + r2.tongTienThu);
    expect(report.totals.tongChiThuLao).toBe(r1.tongChiThuLao + r2.tongChiThuLao);
    expect(report.totals.tongTienHoanTra).toBe(r1.tongTienHoanTra + r2.tongTienHoanTra);
    expect(report.totals.tongThuHoiThuLao).toBe(r1.tongThuHoiThuLao + r2.tongThuHoiThuLao);
    expect(report.totals.phaiChi).toBe(r1.phaiChi + r2.phaiChi);
    expect(report.totals.daChi).toBe(r1.daChi + r2.daChi);
    expect(report.totals.conPhaiChi).toBe(r1.conPhaiChi + r2.conPhaiChi);

    // Kiểm tra xuất PDF với cấu trúc bảng động (đảm bảo độ dài mọi dòng trong body bằng widths.length)
    const bundle = buildFiveReports([s1, s2], 12);
    const docDef = buildReportPdfDocDefinition('thulao', bundle, ky2026, mockSettings);
    const tables = (docDef.content as unknown[]).filter(
      (n): n is ContentTable =>
        Boolean(
          n &&
            typeof n === 'object' &&
            'table' in n &&
            (n as ContentTable).table.headerRows
        )
    );
    expect(tables).toHaveLength(1);
    const t = tables[0]!.table;
    const widthCount = t.widths?.length ?? 0;
    expect(widthCount).toBe(3 + (3 + 5 * 3) + (2 + 3 * 2) + 4);
    for (const row of t.body) {
      expect(row).toHaveLength(widthCount);
    }

    const pdfMake = await createPdfMakeInstance();
    const buffer = await new Promise<Uint8Array>((resolve) => {
      pdfMake.createPdf(docDef).getBuffer((buf: Uint8Array) => resolve(buf));
    });
    expect(buffer.byteLength).toBeGreaterThan(1000);
  });
});

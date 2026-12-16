import ExcelJS from 'exceljs';
import * as XLSX from 'xlsx';
import { describe, expect, it } from 'vitest';
import type { KyBaoCao, MucDongConfig, ThuLaoRuleConfig } from '@core/types';
import type { DonViKyInput } from '../../types';
import {
  analyzeUnitD03aImport,
  BO_SUNG_CUM_NAME,
  GIAM_HOAN_TRA_CUM_NAME,
  mergeImportedPhatSinhRowsIntoCums,
  parseAndReconcileUnitUncFile,
  parseUnitD03aFiles,
  parseUnitDstgThang12File,
  parseUnitPsTangGiamFile,
} from '../unit-importers';

const KY_2025: KyBaoCao = {
  id: 'ky-2025',
  maKy: '2025',
  namHienTai: 2025,
  namSau: 2026,
  trangThai: 'open',
  slNamTruocMode: 'carry_forward',
};

const MUC_DONG_65: MucDongConfig = {
  id: 'md-65',
  kyId: KY_2025.id,
  maMuc: 'HSSV_65',
  tenMuc: 'HSSV 65%',
  luongCoSo: 2340000,
  tyLeBhyt: 0.045,
  tyLeDt: 0.65,
  tyLeNs: 0.35,
  tyLeNsTw: 0.3,
  tyLeNsDp: 0.05,
  donGiaDt: 68445,
  donGiaNsTw: 31590,
  donGiaNsDp: 5265,
  donGiaNsTong: 36855,
  donGiaTong: 105300,
  isActive: true,
};

const MUC_DONG_45: MucDongConfig = {
  id: 'md-45',
  kyId: KY_2025.id,
  maMuc: 'HSSV_45',
  tenMuc: 'HSSV 45%',
  luongCoSo: 2340000,
  tyLeBhyt: 0.045,
  tyLeDt: 0.45,
  tyLeNs: 0.55,
  tyLeNsTw: 0.5,
  tyLeNsDp: 0.05,
  donGiaDt: 47385,
  donGiaNsTw: 52650,
  donGiaNsDp: 5265,
  donGiaNsTong: 57915,
  donGiaTong: 105300,
  isActive: true,
};

const TARGET_UNIT = { maDonVi: 'BD0088A', maDonViMoi: '6001326842SN9999999' };

function makeBaseUnit(): DonViKyInput {
  return {
    ky: KY_2025,
    maDonVi: TARGET_UNIT.maDonVi,
    maDonViMoi: TARGET_UNIT.maDonViMoi,
    tenDonVi: 'Trường mẫu thử',
    csskbdThang: Array<boolean>(12).fill(true),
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
        id: 'cum-existing',
        stt: 1,
        tenCum: 'Đợt sẵn có',
        uncs: [
          {
            id: 'u-ex-1',
            soUnc: '0001',
            soTienUnc: 5000000,
            ngayUnc: '2025-01-10',
            loaiUnc: 'Thu',
          },
        ],
        phatSinhs: [
          {
            id: 'ps-ex-1',
            cumId: 'cum-existing',
            nguon: 'NAM_NAY',
            namPs: 2025,
            thangPs: 1,
            dotPs: 1,
            loaiPs: 'Tăng cấp thẻ',
            mucDongId: MUC_DONG_65.id,
            soLuong: 10,
            tuThang: 1,
            tuNam: 2025,
            denThang: 12,
            denNam: 2025,
          },
        ],
      },
    ],
    slNamTruoc: [],
    d11Records: [],
    c12Imports: [],
  };
}

async function makeBuffer(rows: unknown[][]): Promise<ArrayBuffer> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Sheet1');
  rows.forEach((r) => ws.addRow(r));
  return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
}

describe('unit-importers: UNC & D03a-TS full workflow', () => {
  it('validates 7. UNC types/signs/unit codes and detects 4-field duplicates', async () => {
    const buf = await makeBuffer([
      ['Số UNC', 'Ngày UNC', 'Mã đơn vị mới', 'Số tiền', 'Loại UNC'],
      ['0001', '10/01/2025', '6001326842SN9999999', 5000000, 'Thu'], // duplicate 4 fields
      ['0002', '12/01/2025', 'BD0088A', 8000000, 'Thu'], // new (matches old code too)
      ['0003', '15/01/2025', '6001326842SN9999999', -1200000, 'Thoái thu'], // new valid negative
      ['0004', '16/01/2025', '6001326842SN9999999', 1200000, 'Trả thừa'], // error: > 0
      ['0005', '17/01/2025', '6001326842SN9999999', -500000, 'Thu'], // error: <= 0
      ['0006', '18/01/2025', 'WRONG_UNIT', 100000, 'Thu'], // error: wrong unit
    ]);

    const unit = makeBaseUnit();
    const res = await parseAndReconcileUnitUncFile(buf, TARGET_UNIT, unit.cums.flatMap((c) => c.uncs));
    expect(res.fileError).toBeUndefined();
    expect(res.stats).toEqual({ total: 6, newCount: 2, duplicateCount: 1, errorCount: 3 });
    expect(res.rows[0]?.status).toBe('duplicate');
    expect(res.rows[1]?.status).toBe('new');
    expect(res.rows[2]?.status).toBe('new');
    expect(res.rows[3]?.status).toBe('error');
    expect(res.rows[4]?.status).toBe('error');
    expect(res.rows[5]?.status).toBe('error');
  });

  it('distinguishes DEN_THANG on D03a-TS vs HSD end month on reconciliation board, skips 0 salary, and pairs 2 same-month reductions by ngayPs', async () => {
    const psTgBuf = await makeBuffer([
      ['Mã đơn vị', 'Họ tên', 'Mã số BHXH', 'Mức lương cũ', 'Mức lương mới', 'Từ tháng năm', 'Đến tháng năm', 'Ghi chú PS', 'Ngày PS'],
      // 2 dòng giảm trong tháng 03/2025 cho mã 000001 -> Ngày PS trước (02/03) gán lương 2.340.000 cho đợt trước
      ['BD0088A', 'A', '000001', 2340000, 0, '03/2025', '03/2025', '202503; GHSố HS 1', '02/03/2025'],
      ['BD0088A', 'A', '000001', 1800000, 0, '03/2025', '03/2025', '202503; GHSố HS 2', '20/03/2025'],
      // Mức lương cũ = 0 -> dòng giảm sẽ bị bỏ qua
      ['BD0088A', 'B', '000002', 0, 0, '04/2025', '04/2025', '202504; GHSố HS 3', '05/04/2025'],
    ]);

    const dstgBuf = await makeBuffer([
      ['maDvi', 'soBhxh', 'hoTen', 'mucLuong', 'maQt', 'pa', 'tuThang', 'soThang'],
      ['BD0088A', '000003', 'C (kịp thời)', 2340000, '202410000001', 'TM', '202410', 6], // HSD hết 202503
      ['BD0088A', '000004', 'D (chưa kịp thời)', 2340000, '202410000001', 'TM', '202410', 6], // HSD hết 202503
    ]);

    const d03aBuf = await makeBuffer([
      ['HO_VA_TEN', 'SO_SO_BHXH', 'MUC_LUONG', 'MA_DON_VI', 'GHI_CHU', 'TY_LE_NSNN', 'TU_THANG', 'DEN_THANG', 'SO_THANG', 'MA_QT', 'TYPE'],
      // Trùng khớp bảng đối chiếu (đã có 2025.1.1 Tăng cấp thẻ = 10 thẻ * 12t * 68445 -> tạo 10 dòng thử)
      // Thay vào đó test Tăng mới ở đợt 2025.02.000001: TU_THANG=202502, DEN_THANG=202502, SO_THANG=11 -> Đến tháng Bảng đối chiếu = 12/2025
      ['E', '000005', 2340000, 'BD0088A', 'TM', 35, '202502', '202502', 11, '202502000001', 'T'],
      // Bổ sung tăng (DEN_THANG 202501 < MA_QT 202502) -> cảnh báo, không thêm
      ['F', '000006', 2340000, 'BD0088A', 'TM', 35, '202501', '202501', 1, '202502000001', 'T'],
      // PS tăng lương 0 -> bỏ qua
      ['G', '000007', 0, 'BD0088A', 'TM', 35, '202502', '202502', 11, '202502000001', 'T'],
      // Tăng rồi giảm hoàn trả cho 000001: tăng T01/2025 12 tháng (HSD đến 12/2025, NSNN 55%) -> giảm đợt 03/2025 từ 03/2025 (2.340.000) -> hoàn trả 03/2025..12/2025
      ['A', '000001', 2340000, 'BD0088A', 'TM', 55, '202501', '202501', 12, '202501000005', 'T'],
      ['A', '000001', 0, 'BD0088A', 'GH', '', '202503', '202503', 10, '202503000001', 'G'],
      // Giảm không có lịch sử tăng (nhưng có lương cũ 1.800.000 ghép vào đợt 202503000002)
      ['A', '000001', 0, 'BD0088A', 'GH', '', '202601', '202503', 1, '202503000002', 'G'], // từ 202601 > 202502 + 1 -> giảm chưa kịp thời
      // Dòng giảm có lương cũ = 0 -> bỏ qua
      ['B', '000002', 0, 'BD0088A', 'GH', '', '202504', '202504', 9, '202504000001', 'G'],
      // 000003 (DSTG hết 202503): giảm từ 202504 -> kịp thời (bỏ qua)
      ['C', '000003', 0, 'BD0088A', 'GH', '', '202504', '202504', 1, '202504000001', 'G'],
      // Không tìm thấy lịch sử tăng + cần PS_TG? dùng mã 000008 nhưng ghép psTg để không bị 0
    ]);

    // Bổ sung 000003 vào psTangGiam để không bị skippedZeroSalary
    const psTgWith3 = await makeBuffer([
      ['Mã đơn vị', 'Họ tên', 'Mã số BHXH', 'Mức lương cũ', 'Mức lương mới', 'Từ tháng năm', 'Đến tháng năm', 'Ghi chú PS', 'Ngày PS'],
      ['BD0088A', 'A', '000001', 2340000, 0, '03/2025', '03/2025', '202503; GHSố HS 1', '02/03/2025'],
      ['BD0088A', 'A', '000001', 1800000, 0, '03/2025', '03/2025', '202503; GHSố HS 2', '20/03/2025'],
      ['BD0088A', 'B', '000002', 0, 0, '04/2025', '04/2025', '202504; GHSố HS 3', '05/04/2025'],
      ['BD0088A', 'C', '000003', 2340000, 0, '04/2025', '04/2025', '202504; GHSố HS 4', '05/04/2025'],
    ]);
    void psTgBuf;

    const tgRes = await parseUnitPsTangGiamFile(psTgWith3, TARGET_UNIT);
    const dstgRes = await parseUnitDstgThang12File(dstgBuf, TARGET_UNIT);
    const d03Res = await parseUnitD03aFiles([{ name: 'D03a_T1_3.xlsx', buffer: d03aBuf }], TARGET_UNIT);

    expect(tgRes.fileError).toBeUndefined();
    expect(dstgRes.fileError).toBeUndefined();
    expect(d03Res.fileError).toBeUndefined();

    const analysis = analyzeUnitD03aImport({
      d03aRows: d03Res.rows,
      psTangGiamRows: tgRes.rows,
      dstgThang12Rows: dstgRes.rows,
      unit: makeBaseUnit(),
      mucDongs: [MUC_DONG_65, MUC_DONG_45],
    });

    // Bỏ qua 2 dòng lương 0 (000007 T và 000002 G)
    expect(analysis.stats.skippedZeroSalary).toBe(2);
    // 000003 giảm kịp thời (202504 === 202503 + 1)
    expect(analysis.stats.giamKipThoi).toBe(1);
    // Cảnh báo bổ sung tăng (000006)
    expect(analysis.warnings.boSungTang).toHaveLength(1);
    expect(analysis.warnings.boSungTang[0]?.soBhxh).toBe('000006');
    // Cảnh báo giảm chưa kịp thời (000001 dòng thứ 2: sau khi hoàn trả từ 03/2025 -> HSD rút xuống 02/2025, giảm 202601 > 202503)
    expect(analysis.warnings.giamChuaKipThoi).toHaveLength(1);
    expect(analysis.warnings.giamChuaKipThoi[0]?.mucLuong).toBe(1800000); // Đúng mức lương thứ 2 theo ngày PS muộn hơn

    // Nhóm sẵn sàng đưa vào bảng đối chiếu: 3 nhóm (E tăng 2025.02.1, A tăng 2025.01.5, A giảm hoàn trả 2025.03.1)
    expect(analysis.groups).toHaveLength(3);

    const incGroup = analysis.groups.find((g) => g.dotPs === 1 && g.thangPs === 2)!;
    expect(incGroup).toMatchObject({
      loaiPs: 'Tăng cấp thẻ',
      mucDongId: MUC_DONG_65.id,
      soLuong: 1,
      tuThang: 2,
      tuNam: 2025,
      denThang: 12, // Đến tháng Bảng đối chiếu = 2025/02 + 11 - 1 = 2025/12 (khác DEN_THANG D03a 202502)
      denNam: 2025,
      status: 'ready',
    });

    const retGroup = analysis.groups.find((g) => g.loaiPs === 'Giảm hoàn trả')!;
    expect(retGroup).toMatchObject({
      namPs: 2025,
      thangPs: 3,
      dotPs: 1,
      mucLuong: 2340000, // Đúng mức lương đầu tiên theo ngày PS sớm hơn
      tyLeNsnn: 55, // Kế thừa tỷ lệ NSNN từ dòng PS tăng trước đó
      mucDongId: MUC_DONG_45.id,
      soLuong: -1, // Tự động âm
      tuThang: 3,
      tuNam: 2025,
      denThang: 12,
      denNam: 2025,
      status: 'ready',
    });
  });

  it('ưu tiên khớp mức đóng đã gắn với kỳ báo cáo hiện tại khi có 2 mức trùng đơn giá ĐT', async () => {
    const mdKyOld: MucDongConfig = {
      ...MUC_DONG_65,
      id: 'md-65-old',
      maMuc: 'HSSV_65_OLD',
      appliedKyIds: ['ky-2024'],
      nsnnRoundingMode: 'D03a-TS',
    };
    const mdKy2025: MucDongConfig = {
      ...MUC_DONG_65,
      id: 'md-65-2025',
      maMuc: 'HSSV_65_2025',
      appliedKyIds: [KY_2025.id, 'ky-2026'],
      nsnnRoundingMode: 'B02a-TS',
    };

    const d03aBuf = await makeBuffer([
      ['HO_VA_TEN', 'SO_SO_BHXH', 'MUC_LUONG', 'MA_DON_VI', 'GHI_CHU', 'TY_LE_NSNN', 'TU_THANG', 'DEN_THANG', 'SO_THANG', 'MA_QT', 'TYPE'],
      ['Nguyen A', '000099', 2340000, 'BD0088A', 'TM', 35, '202509', '202509', 12, '202509000001', 'T'],
    ]);
    const d03Res = await parseUnitD03aFiles([{ name: 'D03a_Ky2025.xlsx', buffer: d03aBuf }], TARGET_UNIT);
    expect(d03Res.fileError).toBeUndefined();

    // Đặt mdKyOld đứng trước mdKy2025 trong danh sách để kiểm chứng cơ chế ưu tiên theo kỳ
    const analysis = analyzeUnitD03aImport({
      d03aRows: d03Res.rows,
      psTangGiamRows: [],
      dstgThang12Rows: [],
      unit: makeBaseUnit(),
      mucDongs: [mdKyOld, mdKy2025],
    });

    expect(analysis.groups).toHaveLength(1);
    expect(analysis.groups[0]?.mucDongId).toBe(mdKy2025.id);
  });

  it('supports 2-column unit codes (Mã đơn vị cũ | Mã đơn vị mới) on 7. UNC and 8. PS tang giam', async () => {
    const uncDualBuf = await makeBuffer([
      ['Số UNC', 'Ngày UNC', 'Mã đơn vị cũ', 'Mã đơn vị mới', 'Số tiền', 'Loại UNC'],
      ['0010', '10/01/2025', 'BD0088A', '', 1200000, 'Thu'], // old only
      ['0011', '12/01/2025', '', '6001326842SN9999999', 1500000, 'Thu'], // new only
      ['0012', '15/01/2025', 'BD0088A', '6001326842SN9999999', 1800000, 'Thu'], // both matching
      ['0013', '16/01/2025', 'BD0088A', 'WRONG_NEW', 1000000, 'Thu'], // mismatched new code -> error
    ]);

    const uncRes = await parseAndReconcileUnitUncFile(uncDualBuf, TARGET_UNIT, []);
    expect(uncRes.fileError).toBeUndefined();
    expect(uncRes.stats).toEqual({ total: 4, newCount: 3, duplicateCount: 0, errorCount: 1 });
    expect(uncRes.rows[0]?.status).toBe('new');
    expect(uncRes.rows[1]?.status).toBe('new');
    expect(uncRes.rows[2]?.status).toBe('new');
    expect(uncRes.rows[3]?.status).toBe('error');

    const psDualBuf = await makeBuffer([
      [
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
      ],
      ['BD0088A', '', 'A', '000001', 2340000, 0, '03/2025', '03/2025', '202503; GHSố HS 1', '02/03/2025'],
      ['', '6001326842SN9999999', 'B', '000002', 2340000, 0, '04/2025', '04/2025', '202504; GHSố HS 2', '05/04/2025'],
      ['WRONG_OLD', '6001326842SN9999999', 'C', '000003', 2340000, 0, '04/2025', '04/2025', '202504; GHSố HS 3', '05/04/2025'],
    ]);

    const psRes = await parseUnitPsTangGiamFile(psDualBuf, TARGET_UNIT);
    expect(psRes.fileError).toBeUndefined();
    expect(psRes.rows).toHaveLength(2);
    expect(psRes.rowErrors).toHaveLength(1);
  });

  it('supports legacy .xls binary (BIFF8) and HTML-table .xls exported from TST for DSTG month 12', async () => {
    const wsData = XLSX.utils.aoa_to_sheet([
      ['maDvi', 'soBhxh', 'hoTen', 'mucLuong', 'maQt', 'pa', 'tuThang', 'soThang'],
      ['BD0088A', '000010', 'Nguyễn Văn Bình', 2340000, '202410000001', 'TM', '202410', 6],
    ]);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, wsData, 'Sheet1');
    const biff8Out = XLSX.write(wb, { type: 'array', bookType: 'biff8' }) as ArrayBuffer | Uint8Array;
    const biff8Buf =
      biff8Out instanceof Uint8Array
        ? biff8Out.buffer.slice(biff8Out.byteOffset, biff8Out.byteOffset + biff8Out.byteLength)
        : biff8Out;

    const biffRes = await parseUnitDstgThang12File(biff8Buf as ArrayBuffer, TARGET_UNIT);
    expect(biffRes.fileError).toBeUndefined();
    expect(biffRes.rowErrors).toHaveLength(0);
    expect(biffRes.rows).toHaveLength(1);
    expect(biffRes.rows[0]).toMatchObject({
      maDonVi: 'BD0088A',
      soBhxh: '000010',
      hoTen: 'Nguyễn Văn Bình',
      mucLuong: 2340000,
      soThang: 6,
    });

    const htmlTable = `<html><head><meta charset="utf-8"></head><body><table>
      <tr><th>maDvi</th><th>soBhxh</th><th>hoTen</th><th>mucLuong</th><th>maQt</th><th>pa</th><th>tuThang</th><th>soThang</th></tr>
      <tr><td>BD0088A</td><td>000011</td><td>Trần Thị Cúc</td><td>2340000</td><td>202410000002</td><td>TM</td><td>202410</td><td>12</td></tr>
    </table></body></html>`;
    const htmlBytes = new TextEncoder().encode(htmlTable);
    const htmlBuf = htmlBytes.buffer.slice(htmlBytes.byteOffset, htmlBytes.byteOffset + htmlBytes.byteLength);

    const htmlRes = await parseUnitDstgThang12File(htmlBuf, TARGET_UNIT);
    expect(htmlRes.fileError).toBeUndefined();
    expect(htmlRes.rowErrors).toHaveLength(0);
    expect(htmlRes.rows).toHaveLength(1);
    expect(htmlRes.rows[0]).toMatchObject({
      maDonVi: 'BD0088A',
      soBhxh: '000011',
      hoTen: 'Trần Thị Cúc',
      soThang: 12,
    });
  });

  it('allows TYPE=G with SO_THANG=0/blank to classify as giamKipThoi, separates column errors, and details zero-salary skips', async () => {
    const psTgBuf = await makeBuffer([
      ['Mã đơn vị', 'Họ tên', 'Mã số BHXH', 'Mức lương cũ', 'Mức lương mới', 'Từ tháng năm', 'Đến tháng năm', 'Ghi chú PS', 'Ngày PS'],
      ['BD0088A', 'Đủ điều kiện kịp thời', '000101', 2340000, 0, '04/2025', '04/2025', '202504; GHSố HS 1', '02/04/2025'],
      ['BD0088A', 'Lương cũ 0', '000102', 0, 0, '04/2025', '04/2025', '202504; GHSố HS 2', '02/04/2025'],
    ]);

    const dstgBuf = await makeBuffer([
      ['maDvi', 'soBhxh', 'hoTen', 'mucLuong', 'maQt', 'pa', 'tuThang', 'soThang'],
      ['BD0088A', '000101', 'Đủ điều kiện kịp thời', 2340000, '202410000001', 'TM', '202410', 6], // hết HSD 202503 -> giảm từ 202504 là kịp thời
    ]);

    const d03aBuf = await makeBuffer([
      ['HO_VA_TEN', 'SO_SO_BHXH', 'MUC_LUONG', 'MA_DON_VI', 'GHI_CHU', 'TY_LE_NSNN', 'TU_THANG', 'DEN_THANG', 'SO_THANG', 'MA_QT', 'TYPE'],
      // Giảm kịp thời có SO_THANG = 0 và DEN_THANG trống -> không bị chặn ở bước nạp file
      ['Đủ điều kiện kịp thời', '000101', 0, 'BD0088A', 'GH', '', '202504', '', 0, '202504000001', 'G'],
      // Dòng tăng có MUC_LUONG = 0 -> đưa vào boQuaLuongKhong
      ['Tăng lương 0', '000103', 0, 'BD0088A', 'TM', 35, '202502', '202502', 11, '202502000001', 'T'],
      // Dòng giảm không khớp file 8 -> đưa vào boQuaLuongKhong với lý do chưa tìm thấy dòng khớp
      ['Giảm thiếu file 8', '000104', 0, 'BD0088A', 'GH', '', '202504', '202504', 0, '202504000001', 'G'],
      // Dòng giảm có mức lương cũ = 0 trong file 8 -> đưa vào boQuaLuongKhong với lý do lương cũ = 0
      ['Lương cũ 0', '000102', 0, 'BD0088A', 'GH', '', '202504', '202504', 0, '202504000001', 'G'],
      // Dòng tăng sai SO_THANG = 0 -> báo lỗi rõ cột SO_THANG
      ['Tăng sai số tháng', '000105', 2340000, 'BD0088A', 'TM', 35, '202502', '202502', 0, '202502000002', 'T'],
      // Dòng tăng sai TU_THANG -> báo lỗi rõ cột TU_THANG
      ['Tăng sai từ tháng', '000106', 2340000, 'BD0088A', 'TM', 35, 'BAD_YM', '202502', 11, '202502000002', 'T'],
    ]);

    const tgRes = await parseUnitPsTangGiamFile(psTgBuf, TARGET_UNIT);
    const dstgRes = await parseUnitDstgThang12File(dstgBuf, TARGET_UNIT);
    const d03Res = await parseUnitD03aFiles([{ name: 'D03a_Test.xlsx', buffer: d03aBuf }], TARGET_UNIT);

    expect(d03Res.fileError).toBeUndefined();
    expect(d03Res.rows).toHaveLength(4);
    expect(d03Res.rowErrors).toHaveLength(2);
    expect(d03Res.rowErrors[0]).toContain('SO_THANG phải > 0 đối với dòng tăng');
    expect(d03Res.rowErrors[1]).toContain('TU_THANG không hợp lệ');

    const analysis = analyzeUnitD03aImport({
      d03aRows: d03Res.rows,
      psTangGiamRows: tgRes.rows,
      dstgThang12Rows: dstgRes.rows,
      unit: makeBaseUnit(),
      mucDongs: [MUC_DONG_65, MUC_DONG_45],
    });

    expect(analysis.stats.giamKipThoi).toBe(1);
    expect(analysis.stats.skippedZeroSalary).toBe(3);
    expect(analysis.warnings.boQuaLuongKhong).toHaveLength(3);
    expect(analysis.warnings.boQuaLuongKhong[0]?.lyDo).toContain('MUC_LUONG = 0');
    expect(analysis.warnings.boQuaLuongKhong[1]?.lyDo).toContain('không tìm thấy dòng khớp');
    expect(analysis.warnings.boQuaLuongKhong[2]?.lyDo).toContain('Mức lương cũ = 0');
  });

  it('traces original increase rates for Giảm hoàn trả >= 10/2026, splits cross-period reductions, flags old maQT, and builds recoveryUpgrades', async () => {
    const ky2026: KyBaoCao = {
      id: 'ky-2026',
      maKy: '2026-2027',
      namHienTai: 2026,
      namSau: 2027,
      trangThai: 'open',
      slNamTruocMode: 'carry_forward',
    };
    const muc65Ky26 = { ...MUC_DONG_65, kyId: ky2026.id };
    const rules: ThuLaoRuleConfig[] = [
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
        hieuLucDen: null,
        tuThang: 1,
        denThang: null,
        tyLe: 0.026,
        khauTruGiamHoanTra: true,
        nguongLechD11MoiThe: 10,
      },
    ];

    const psTgBuf = await makeBuffer([
      ['Mã đơn vị', 'Họ tên', 'Mã số BHXH', 'Mức lương cũ', 'Mức lương mới', 'Từ tháng năm', 'Đến tháng năm', 'Ghi chú PS', 'Ngày PS'],
      ['BD0088A', 'A (gốc 12T QĐ2222)', 'BH01', 2340000, 0, '10/2026', '10/2026', '202610; GH', '05/10/2026'],
      ['BD0088A', 'B (gốc 9T QĐ2222)', 'BH02', 2340000, 0, '10/2026', '10/2026', '202610; GH', '05/10/2026'],
      ['BD0088A', 'C (gốc QĐ726)', 'BH03', 2340000, 0, '10/2026', '10/2026', '202610; GH', '05/10/2026'],
      ['BD0088A', 'D (vắt 2 đợt)', 'BH04', 2340000, 0, '11/2026', '11/2026', '202611; GH', '05/11/2026'],
      ['BD0088A', 'E (maQT quá cũ)', 'BH05', 2340000, 0, '10/2026', '10/2026', '202610; GH', '05/10/2026'],
    ]);

    const dstgBuf = await makeBuffer([
      ['maDvi', 'soBhxh', 'hoTen', 'mucLuong', 'maQt', 'pa', 'tuThang', 'soThang', 'tyLeNsnn'],
      // BH01: tăng T12/2025 12T -> QĐ 2222 2.8% (hsd hết 12/2026)
      ['BD0088A', 'BH01', 'A', 2340000, '202512000001', 'TM', '202601', 12, 35],
      // BH04: tăng T12/2025 12T -> QĐ 2222 2.8% (01-12/2026)
      ['BD0088A', 'BH04', 'D', 2340000, '202512000001', 'TM', '202601', 12, 35],
      // BH05: maQT quá cũ (2020) không có trong rules -> để trống chọn tay
      ['BD0088A', 'BH05', 'E', 2340000, '202001000001', 'TM', '202601', 12, 35],
    ]);

    const d03aBuf = await makeBuffer([
      ['HO_VA_TEN', 'SO_SO_BHXH', 'MUC_LUONG', 'MA_DON_VI', 'GHI_CHU', 'TY_LE_NSNN', 'TU_THANG', 'DEN_THANG', 'SO_THANG', 'MA_QT', 'TYPE'],
      // BH02: tăng T04/2026 9 tháng (04-12/2026) -> QĐ 2222 2.52%
      ['B', 'BH02', 2340000, 'BD0088A', 'TM', 35, '202604', '202604', 9, '202604000001', 'T'],
      // BH03: tăng T10/2026 đợt 1 cho 10-12/2026 (3T) -> QĐ 726 2.6%
      ['C', 'BH03', 2340000, 'BD0088A', 'TM', 35, '202610', '202610', 3, '202610000001', 'T'],
      // BH04: tăng nối tiếp ở T10/2026 cho 01-12/2027 (12T) -> QĐ 726 2.6%
      ['D', 'BH04', 2340000, 'BD0088A', 'ON', 35, '202701', '202610', 12, '202610000001', 'T'],
      // Đợt giảm 202610000002 (cùng giảm 10-12/2026): BH01, BH02, BH03, BH05
      ['A', 'BH01', 0, 'BD0088A', 'GH', 35, '202610', '202612', 3, '202610000002', 'G'],
      ['B', 'BH02', 0, 'BD0088A', 'GH', 35, '202610', '202612', 3, '202610000002', 'G'],
      ['C', 'BH03', 0, 'BD0088A', 'GH', 35, '202610', '202612', 3, '202610000002', 'G'],
      ['E', 'BH05', 0, 'BD0088A', 'GH', 35, '202610', '202612', 3, '202610000002', 'G'],
      // Đợt giảm 202611000001: BH04 giảm từ 11/2026 (vắt qua 11-12/2026 ở 2.8% và 01-12/2027 ở 2.6%)
      ['D', 'BH04', 0, 'BD0088A', 'GH', 35, '202611', '202712', 14, '202611000001', 'G'],
    ]);

    const tgRes = await parseUnitPsTangGiamFile(psTgBuf, TARGET_UNIT);
    const dstgRes = await parseUnitDstgThang12File(dstgBuf, TARGET_UNIT);
    const d03Res = await parseUnitD03aFiles([{ name: 'D03a_2026.xlsx', buffer: d03aBuf }], TARGET_UNIT);

    // Giả lập đơn vị đã nhập trước đợt giảm 2026.10.2 gồm 1 dòng gộp -4 thẻ chưa gắn thuLaoGocRuleId
    const unitWithOldInput: DonViKyInput = {
      ...makeBaseUnit(),
      ky: ky2026,
      cums: [
        {
          id: 'cum_old_giam',
          stt: 1,
          tenCum: 'Đợt 2026.10.2 (Giảm hoàn trả)',
          uncs: [],
          phatSinhs: [
            {
              id: 'ps_old_1',
              cumId: 'cum_old_giam',
              nguon: 'NAM_NAY',
              namPs: 2026,
              thangPs: 10,
              dotPs: 2,
              loaiPs: 'Giảm hoàn trả',
              mucDongId: muc65Ky26.id,
              soLuong: -4,
              tuThang: 10,
              tuNam: 2026,
              denThang: 12,
              denNam: 2026,
            },
          ],
        },
      ],
    };

    const analysis = analyzeUnitD03aImport({
      d03aRows: d03Res.rows,
      psTangGiamRows: tgRes.rows,
      dstgThang12Rows: dstgRes.rows,
      unit: unitWithOldInput,
      mucDongs: [muc65Ky26],
      thuLaoRules: rules,
    });

    // Đợt 2026.10.2 phải được tách thành 4 nhóm riêng (tl-2222-3, tl-2222-2, tl-726-1, và UNMATCHED cho BH05)
    const dot10Groups = analysis.groups.filter(
      (g) => g.namPs === 2026 && g.thangPs === 10 && g.dotPs === 2 && g.loaiPs === 'Giảm hoàn trả'
    );
    expect(dot10Groups).toHaveLength(4);
    expect(dot10Groups.map((g) => g.thuLaoGocRuleId).sort()).toEqual([
      'tl-2222-2',
      'tl-2222-3',
      'tl-726-1',
      undefined,
    ]);
    const unmatched = dot10Groups.find((g) => g.thuLaoGocRuleId === undefined);
    expect(unmatched?.thuLaoGocUnmatched).toBe(true);
    // Đợt 2026.10.2 trùng tổng tiền với ps_old_1 (-4 thẻ) -> cả 4 nhóm phải blocked_duplicate & tạo 1 recoveryUpgrade
    expect(dot10Groups.every((g) => g.status === 'blocked_duplicate')).toBe(true);
    expect(analysis.recoveryUpgrades).toHaveLength(1);
    expect(analysis.recoveryUpgrades[0]?.cumId).toBe('cum_old_giam');
    expect(analysis.recoveryUpgrades[0]?.replacementGroups).toHaveLength(4);

    // Đợt 2026.11.1 (BH04) phải tự tách thành 2 đoạn: 11-12/2026 (tl-2222-3) và 01-12/2027 (tl-726-1)
    const dot11Groups = analysis.groups.filter(
      (g) => g.namPs === 2026 && g.thangPs === 11 && g.dotPs === 1 && g.loaiPs === 'Giảm hoàn trả'
    );
    expect(dot11Groups).toHaveLength(2);
    expect(dot11Groups[0]).toMatchObject({
      tuThang: 11,
      tuNam: 2026,
      denThang: 12,
      denNam: 2026,
      soLuong: -1,
      thuLaoGocRuleId: 'tl-2222-3',
      status: 'ready',
    });
    expect(dot11Groups[1]).toMatchObject({
      tuThang: 1,
      tuNam: 2027,
      denThang: 12,
      denNam: 2027,
      soLuong: -1,
      thuLaoGocRuleId: 'tl-726-1',
      status: 'ready',
    });
  });

  it('groups Giảm hoàn trả into 1 batch and allows selecting boSung (DEN_THANG < Tháng PS) into 1 separate batch', async () => {
    // 1. Test mergeImportedPhatSinhRowsIntoCums chế độ default & bo_sung
    const step1 = mergeImportedPhatSinhRowsIntoCums({
      existingCums: [],
      rows: [
        {
          namPs: 2026,
          thangPs: 2,
          dotPs: 1,
          loaiPs: 'Tăng cấp thẻ',
          mucDongId: MUC_DONG_65.id,
          soLuong: 10,
          tuThang: 2,
          tuNam: 2026,
          denThang: 12,
          denNam: 2026,
        },
        {
          namPs: 2026,
          thangPs: 3,
          dotPs: 2,
          loaiPs: 'Tăng cấp thẻ',
          mucDongId: MUC_DONG_65.id,
          soLuong: 5,
          tuThang: 3,
          tuNam: 2026,
          denThang: 12,
          denNam: 2026,
        },
        {
          namPs: 2026,
          thangPs: 4,
          dotPs: 1,
          loaiPs: 'Giảm hoàn trả',
          mucDongId: MUC_DONG_65.id,
          soLuong: -2,
          tuThang: 4,
          tuNam: 2026,
          denThang: 12,
          denNam: 2026,
        },
        {
          namPs: 2026,
          thangPs: 10,
          dotPs: 3,
          loaiPs: 'Giảm hoàn trả',
          mucDongId: MUC_DONG_65.id,
          soLuong: -1,
          tuThang: 10,
          tuNam: 2026,
          denThang: 12,
          denNam: 2026,
        },
      ],
      groupMode: 'default',
      batchStamp: 't1',
    });

    // 2 đợt Tăng cấp thẻ riêng + 1 đợt Giảm hoàn trả duy nhất
    expect(step1).toHaveLength(3);
    const giamCum = step1.find((c) => c.tenCum === GIAM_HOAN_TRA_CUM_NAME);
    expect(giamCum).toBeDefined();
    expect(giamCum?.phatSinhs).toHaveLength(2);

    // Import thêm 1 dòng Giảm hoàn trả ở đợt mới -> vẫn gom vào cùng Đợt Giảm hoàn trả
    const step2 = mergeImportedPhatSinhRowsIntoCums({
      existingCums: step1,
      rows: [
        {
          namPs: 2026,
          thangPs: 11,
          dotPs: 1,
          loaiPs: 'Giảm hoàn trả',
          mucDongId: MUC_DONG_65.id,
          soLuong: -3,
          tuThang: 11,
          tuNam: 2026,
          denThang: 12,
          denNam: 2026,
        },
      ],
      groupMode: 'default',
      batchStamp: 't2',
    });
    expect(step2).toHaveLength(3);
    expect(step2.find((c) => c.tenCum === GIAM_HOAN_TRA_CUM_NAME)?.phatSinhs).toHaveLength(3);

    // Thêm các dòng Phát sinh bổ sung -> gom vào 1 đợt riêng (BO_SUNG_CUM_NAME)
    const step3 = mergeImportedPhatSinhRowsIntoCums({
      existingCums: step2,
      rows: [
        {
          namPs: 2026,
          thangPs: 5,
          dotPs: 1,
          loaiPs: 'Tăng cấp thẻ',
          mucDongId: MUC_DONG_65.id,
          soLuong: 1,
          tuThang: 4,
          tuNam: 2026,
          denThang: 12,
          denNam: 2026,
        },
        {
          namPs: 2026,
          thangPs: 6,
          dotPs: 2,
          loaiPs: 'Giảm hoàn trả',
          mucDongId: MUC_DONG_65.id,
          soLuong: -1,
          tuThang: 4,
          tuNam: 2026,
          denThang: 5,
          denNam: 2026,
        },
      ],
      groupMode: 'bo_sung',
      batchStamp: 't3',
    });
    expect(step3).toHaveLength(4);
    const boSungCum = step3.find((c) => c.tenCum === BO_SUNG_CUM_NAME);
    expect(boSungCum).toBeDefined();
    expect(boSungCum?.phatSinhs).toHaveLength(2);

    // 2. Test analyzeUnitD03aImport điền đủ metadata cho boSungTang & boSungGiam
    const psTgBuf = await makeBuffer([
      ['Mã đơn vị', 'Họ tên', 'Mã số BHXH', 'Mức lương cũ', 'Mức lương mới', 'Từ tháng năm', 'Đến tháng năm', 'Ghi chú PS', 'Ngày PS'],
      ['BD0088A', 'Bổ sung giảm', 'BH_BS_G', 2340000, 0, '03/2026', '04/2026', '202605; GH', '05/05/2026'],
    ]);
    const dstgBuf = await makeBuffer([
      ['maDvi', 'soBhxh', 'hoTen', 'mucLuong', 'maQt', 'pa', 'tuThang', 'soThang', 'tyLeNsnn'],
      ['BD0088A', 'BH_BS_G', 'Bổ sung giảm', 2340000, '202512000001', 'TM', '202601', 12, 35],
    ]);
    const d03aBuf = await makeBuffer([
      ['HO_VA_TEN', 'SO_SO_BHXH', 'MUC_LUONG', 'MA_DON_VI', 'GHI_CHU', 'TY_LE_NSNN', 'TU_THANG', 'DEN_THANG', 'SO_THANG', 'MA_QT', 'TYPE'],
      // boSungTang: DEN_THANG (202604) < Tháng PS (202605)
      ['Bổ sung tăng', 'BH_BS_T', 2340000, 'BD0088A', 'TM', 35, '202604', '202604', 9, '202605000001', 'T'],
      // boSungGiam: DEN_THANG (202604) < Tháng PS (202605), trống TY_LE_NSNN nhưng tra được từ DSTG
      // Đến tháng lấy theo DEN_THANG trên D03a (bỏ qua SO_THANG)
      ['Bổ sung giảm', 'BH_BS_G', 0, 'BD0088A', 'GH', '', '202603', '202604', 5, '202605000002', 'G'],
    ]);

    const analysis = analyzeUnitD03aImport({
      d03aRows: (await parseUnitD03aFiles([{ name: 'D03a_BS.xlsx', buffer: d03aBuf }], TARGET_UNIT)).rows,
      psTangGiamRows: (await parseUnitPsTangGiamFile(psTgBuf, TARGET_UNIT)).rows,
      dstgThang12Rows: (await parseUnitDstgThang12File(dstgBuf, TARGET_UNIT)).rows,
      unit: { ...makeBaseUnit(), ky: { ...KY_2025, namHienTai: 2026, namSau: 2027 } },
      mucDongs: [MUC_DONG_65, MUC_DONG_45],
    });

    expect(analysis.warnings.boSungTang).toHaveLength(1);
    expect(analysis.warnings.boSungTang[0]).toMatchObject({
      namPs: 2026,
      thangPs: 5,
      dotPs: 1,
      loaiPs: 'Tăng cấp thẻ',
      sign: 1,
      tuThang: 4,
      tuNam: 2026,
      denThang: 12,
      denNam: 2026,
      mucDongId: MUC_DONG_65.id,
    });
    expect(analysis.warnings.boSungTang[0]?.itemKey).toBeTruthy();

    expect(analysis.warnings.boSungGiam).toHaveLength(1);
    expect(analysis.warnings.boSungGiam[0]).toMatchObject({
      namPs: 2026,
      thangPs: 5,
      dotPs: 2,
      loaiPs: 'Giảm hoàn trả',
      sign: -1,
      tuThang: 3,
      tuNam: 2026,
      denThang: 4,
      denNam: 2026,
      mucDongId: MUC_DONG_65.id,
    });
    expect(analysis.warnings.boSungGiam[0]?.itemKey).toBeTruthy();
  });

  it('cảnh báo Chưa giảm thẻ hết hạn theo Tháng kiểm tra cho DSTG T12 và D03a TYPE=T', async () => {
    const dstgBuf = await makeBuffer([
      ['maDvi', 'soBhxh', 'hoTen', 'mucLuong', 'maQt', 'pa', 'tuThang', 'soThang'],
      ['BD0088A', '000101', 'Hết HSD T09 chưa giảm', 2340000, '202409000001', 'TM', '202410', 12], // HSD 09/2025 < T10 -> CẢNH BÁO
      ['BD0088A', '000102', 'Hết HSD đúng T10', 2340000, '202410000001', 'TM', '202411', 12], // HSD 10/2025 === T10 -> KHÔNG
      ['BD0088A', '000103', 'Hết HSD T06 nhưng gia hạn', 2340000, '202406000001', 'TM', '202407', 12], // gia hạn T07/2025 6T -> 12/2025 -> KHÔNG
    ]);
    const dstgRes = await parseUnitDstgThang12File(dstgBuf, TARGET_UNIT);
    expect(dstgRes.fileError).toBeUndefined();

    const d03aBuf = await makeBuffer([
      ['HO_VA_TEN', 'SO_SO_BHXH', 'MUC_LUONG', 'MA_DON_VI', 'GHI_CHU', 'TY_LE_NSNN', 'TU_THANG', 'DEN_THANG', 'SO_THANG', 'MA_QT', 'TYPE'],
      ['Gia hạn 000103', '000103', 2340000, 'BD0088A', 'TM', 35, '202507', '202507', 6, '202507000001', 'T'],
      ['Tăng rồi giảm 000104', '000104', 2340000, 'BD0088A', 'TM', 35, '202502', '202502', 6, '202502000001', 'T'],
      ['Tăng rồi giảm 000104', '000104', 0, 'BD0088A', 'GH', 0, '202508', '202508', 0, '202508000001', 'G'],
      ['Tái tăng hết hạn 000105', '000105', 2340000, 'BD0088A', 'TM', 35, '202501', '202501', 3, '202501000001', 'T'],
      ['Tái tăng hết hạn 000105', '000105', 0, 'BD0088A', 'GH', 0, '202504', '202504', 0, '202504000001', 'G'],
      ['Tái tăng hết hạn 000105', '000105', 2340000, 'BD0088A', 'TM', 35, '202506', '202506', 3, '202506000001', 'T'], // HSD 08/2025 < T10 -> CẢNH BÁO
    ]);
    const d03Res = await parseUnitD03aFiles([{ name: 'D03a_Exp.xlsx', buffer: d03aBuf }], TARGET_UNIT);
    expect(d03Res.fileError).toBeUndefined();

    const analysis = analyzeUnitD03aImport({
      d03aRows: d03Res.rows,
      psTangGiamRows: [],
      dstgThang12Rows: dstgRes.rows,
      unit: makeBaseUnit(),
      mucDongs: [MUC_DONG_65],
      checkMonth: 10,
    });

    expect(analysis.warnings.chuaGiamTheHetHan.map((w) => w.soBhxh)).toEqual(['000101', '000105']);
    expect(analysis.warnings.chuaGiamTheHetHan[0]?.hsdEndPrevDisplay).toBe('09/2025');
    expect(analysis.warnings.chuaGiamTheHetHan[1]?.hsdEndPrevDisplay).toBe('08/2025');
  });
});

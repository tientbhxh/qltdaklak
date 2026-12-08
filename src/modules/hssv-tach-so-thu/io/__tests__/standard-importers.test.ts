import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import type { DonVi, MucDongConfig } from '@core/types';
import {
  importStandardC12Validated,
  importStandardD11Validated,
  importStandardDaChiThuLaoValidated,
  importStandardDaTrichCsskbdValidated,
  importStandardSlNamTruocValidated,
} from '../standard-importers';

const SAMPLE_DON_VIS: DonVi[] = [
  {
    maDonVi: 'AL0001Z',
    maDonViMoi: '6001326842SN6624169',
    tenDonVi: 'Trường Đại học Tây Nguyên',
    trangThai: 'active',
  },
];

const SAMPLE_MUC_DONGS: MucDongConfig[] = [
  {
    id: 'md_2025_std',
    kyId: 'ky_2025',
    maMuc: 'HSSV_STD',
    tenMuc: 'HSSV bình thường',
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
  },
];

async function makeBuffer(rows: unknown[][]): Promise<ArrayBuffer> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Sheet1');
  for (const r of rows) {
    ws.addRow(r);
  }
  return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
}

describe('standard-importers validated workflows', () => {
  it('import 2. SL nam truoc maps maDonViMoi, reads Nam PS before Thang PS, and validates rates/ranges', async () => {
    const buf = await makeBuffer([
      [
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
      ],
      ['6001326842SN6624169', 2024, 11, 2, 'Tăng cấp thẻ', 68445, 50, 1, 2025, 8, 2025],
      ['UNKNOWN_CODE', 2024, 12, 1, 'Tăng cấp thẻ', 68445, 10, 1, 2025, 12, 2025],
      ['6001326842SN6624169', 2024, 12, 1, 'Tăng cấp thẻ', 99999, 10, 1, 2025, 12, 2025],
    ]);

    const res = await importStandardSlNamTruocValidated(buf, SAMPLE_DON_VIS, SAMPLE_MUC_DONGS);
    expect(res.fileError).toBeUndefined();
    expect(res.validRowCount).toBe(1);
    expect(res.previewRows).toHaveLength(3);
    expect(res.previewRows[0]?.status).toBe('valid');
    expect(res.previewRows[1]?.status).toBe('error');
    expect(res.previewRows[2]?.status).toBe('error');

    const rows = res.data.get('AL0001Z');
    expect(rows).toHaveLength(1);
    expect(rows?.[0]).toMatchObject({
      nguon: 'NAM_TRUOC',
      namPs: 2024,
      thangPs: 11,
      dotPs: 2,
      mucDongId: 'md_2025_std',
      soLuong: 50,
      tuThang: 1,
      tuNam: 2025,
      denThang: 8,
      denNam: 2025,
    });
  });

  it('import 3. D11 validates 3-column layout and parses dot PS', async () => {
    const buf = await makeBuffer([
      ['Mã đơn vị mới', 'Mã đợt PS', 'Thù lao'],
      ['6001326842SN6624169', '2025.01.000028', 4256308],
      ['6001326842SN6624169', 'BAD_DOT', 100000],
    ]);

    const res = await importStandardD11Validated(buf, SAMPLE_DON_VIS);
    expect(res.fileError).toBeUndefined();
    expect(res.validRowCount).toBe(1);
    expect(res.previewRows[1]?.status).toBe('error');
    expect(res.data.get('AL0001Z')?.[0]).toMatchObject({
      maDonVi: 'AL0001Z',
      namPs: 2025,
      thangPs: 1,
      dotPs: 28,
      thuLaoD11: 4256308,
    });
  });

  it('import 4. C12 flips sign of Tien cuoi ky and checks active year & duplicate months', async () => {
    const buf = await makeBuffer([
      ['Mã đơn vị mới', 'Tháng', 'Năm', 'Số thẻ', 'Tiền cuối kỳ'],
      ['6001326842SN6624169', 12, 2025, 5753, -3093761385],
      ['6001326842SN6624169', 11, 2025, 100, 500000],
      ['6001326842SN6624169', 10, 2024, 100, -100000],
    ]);

    const res = await importStandardC12Validated(buf, SAMPLE_DON_VIS, 2025);
    expect(res.fileError).toBeUndefined();
    expect(res.validRowCount).toBe(2);
    expect(res.detectedMonths).toEqual([11, 12]);
    expect(res.previewRows[0]?.status).toBe('valid');
    expect(res.previewRows[1]?.status).toBe('warning');
    expect(res.previewRows[2]?.status).toBe('error');

    const imported = res.data.get('AL0001Z');
    expect(imported).toEqual([
      { thangKt: 12, soTheC12: 5753, soDuCuoiKy: 3093761385 },
      { thangKt: 11, soTheC12: 100, soDuCuoiKy: -500000 },
    ]);
  });

  it('import 5. CSSKBD and 6. Thu lao reject wrong headers, negative numbers, and duplicates', async () => {
    const csskbdBuf = await makeBuffer([
      ['Mã đơn vị mới', 'Đã trích CSSKBĐ'],
      ['6001326842SN6624169', 150000000],
      ['6001326842SN6624169', 160000000],
    ]);
    const csskbdRes = await importStandardDaTrichCsskbdValidated(csskbdBuf, SAMPLE_DON_VIS);
    expect(csskbdRes.validRowCount).toBe(1);
    expect(csskbdRes.previewRows[1]?.status).toBe('error');
    expect(csskbdRes.data.get('AL0001Z')).toBe(150000000);

    const thuLaoBadHeader = await makeBuffer([
      ['Sai cột 1', 'Sai cột 2'],
      ['6001326842SN6624169', 50000000],
    ]);
    const tlHeaderRes = await importStandardDaChiThuLaoValidated(thuLaoBadHeader, SAMPLE_DON_VIS);
    expect(tlHeaderRes.fileError).toBeDefined();

    const thuLaoNegative = await makeBuffer([
      ['Mã đơn vị mới', 'Đã chi thù lao'],
      ['6001326842SN6624169', -500],
    ]);
    const tlNegRes = await importStandardDaChiThuLaoValidated(thuLaoNegative, SAMPLE_DON_VIS);
    expect(tlNegRes.validRowCount).toBe(0);
    expect(tlNegRes.previewRows[0]?.status).toBe('error');
  });
});

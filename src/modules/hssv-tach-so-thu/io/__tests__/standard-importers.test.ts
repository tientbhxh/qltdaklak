import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import type { DonVi, KyBaoCao, MucDongConfig } from '@core/types';
import { mergeD11RecordsForUnit } from '../../engine/d11-reconcile';
import type { DonViKyInput } from '../../types';
import {
  importStandardC12Validated,
  importStandardD11Validated,
  importStandardDaChiThuLaoValidated,
  importStandardDaTrichCsskbdValidated,
  importStandardSlNamTruocValidated,
  importStandardUnitsValidated,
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

  it('supports 2-column unit codes (Mã đơn vị cũ | Mã đơn vị mới) with old-only, new-only, both matching, and mismatch error', async () => {
    const donVis: DonVi[] = [
      ...SAMPLE_DON_VIS,
      {
        maDonVi: 'BD0002B',
        maDonViMoi: '6001326842SN0000002',
        tenDonVi: 'Trường THPT B',
        trangThai: 'active',
      },
      {
        maDonVi: 'CK0003C',
        maDonViMoi: '',
        tenDonVi: 'Trường Tiểu học C (chưa có mã mới)',
        trangThai: 'active',
      },
    ];

    const slBuf = await makeBuffer([
      [
        'Mã đơn vị cũ',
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
      ['AL0001Z', '', 2024, 12, 1, 'Tăng cấp thẻ', 68445, 10, 1, 2025, 12, 2025], // only old
      ['', '6001326842SN0000002', 2024, 12, 2, 'Tăng cấp thẻ', 68445, 20, 1, 2025, 12, 2025], // only new
      ['CK0003C', '', 2024, 12, 3, 'Tăng cấp thẻ', 68445, 5, 1, 2025, 12, 2025], // old only when unit has no new code
      ['AL0001Z', '6001326842SN0000002', 2024, 12, 4, 'Tăng cấp thẻ', 68445, 15, 1, 2025, 12, 2025], // mismatch old vs new -> error
    ]);
    const slRes = await importStandardSlNamTruocValidated(slBuf, donVis, SAMPLE_MUC_DONGS);
    expect(slRes.fileError).toBeUndefined();
    expect(slRes.validRowCount).toBe(3);
    expect(slRes.previewRows[0]?.status).toBe('valid');
    expect(slRes.previewRows[1]?.status).toBe('valid');
    expect(slRes.previewRows[2]?.status).toBe('valid');
    expect(slRes.previewRows[3]?.status).toBe('error');
    expect(slRes.data.get('AL0001Z')).toHaveLength(1);
    expect(slRes.data.get('BD0002B')).toHaveLength(1);
    expect(slRes.data.get('CK0003C')).toHaveLength(1);

    const c12Buf = await makeBuffer([
      ['Mã đơn vị cũ', 'Mã đơn vị mới', 'Tháng', 'Năm', 'Số thẻ', 'Tiền cuối kỳ'],
      ['AL0001Z', '', 12, 2025, 100, -500000],
      ['', '6001326842SN0000002', 12, 2025, 200, -800000],
    ]);
    const c12Res = await importStandardC12Validated(c12Buf, donVis, 2025);
    expect(c12Res.fileError).toBeUndefined();
    expect(c12Res.validRowCount).toBe(2);
    expect(c12Res.data.get('AL0001Z')?.[0]?.soDuCuoiKy).toBe(500000);
    expect(c12Res.data.get('BD0002B')?.[0]?.soDuCuoiKy).toBe(800000);

    const csskbdBuf = await makeBuffer([
      ['Mã đơn vị cũ', 'Mã đơn vị mới', 'Đã trích CSSKBĐ'],
      ['AL0001Z', '6001326842SN6624169', 1000000],
      ['BD0002B', '', 2000000],
    ]);
    const csskbdRes = await importStandardDaTrichCsskbdValidated(csskbdBuf, donVis);
    expect(csskbdRes.validRowCount).toBe(2);
    expect(csskbdRes.data.get('AL0001Z')).toBe(1000000);
    expect(csskbdRes.data.get('BD0002B')).toBe(2000000);

    const tlBuf = await makeBuffer([
      ['Mã đơn vị cũ', 'Mã đơn vị mới', 'Đã chi thù lao'],
      ['', '6001326842SN6624169', 300000],
    ]);
    const tlRes = await importStandardDaChiThuLaoValidated(tlBuf, donVis);
    expect(tlRes.validRowCount).toBe(1);
    expect(tlRes.data.get('AL0001Z')).toBe(300000);
  });

  it('reconciles D11 against existing records (new/unchanged/changed/system-only), skips locked units, and preserves specialist annotations', async () => {
    const donVis: DonVi[] = [
      ...SAMPLE_DON_VIS,
      {
        maDonVi: 'LOCK01',
        maDonViMoi: '6001326842SN7777777',
        tenDonVi: 'Trường Đã Khóa',
        trangThai: 'active',
      },
    ];
    const ky: KyBaoCao = {
      id: 'ky_2025',
      maKy: '2025',
      namHienTai: 2025,
      namSau: 2026,
      trangThai: 'open',
      slNamTruocMode: 'import',
    };
    const makeUnit = (maDonVi: string, trangThai: 'draft' | 'locked', d11Records: DonViKyInput['d11Records']): DonViKyInput => ({
      ky,
      maDonVi,
      maDonViMoi: donVis.find((d) => d.maDonVi === maDonVi)?.maDonViMoi,
      tenDonVi: donVis.find((d) => d.maDonVi === maDonVi)?.tenDonVi ?? maDonVi,
      csskbdThang: Array<boolean>(12).fill(true),
      tyLeCsskbd: 0.05,
      csskbdTreEmNoiTinh: 0,
      csskbdTreEmNgoaiTinh: 0,
      csskbdKhacNoiTinh: 0,
      csskbdKhacNgoaiTinh: 0,
      csskbdDaChi: 0,
      thuLaoDaChi: 0,
      thuLaoDieuChinh: 0,
      trangThai,
      cums: [],
      slNamTruoc: [],
      d11Records,
      c12Imports: [],
    });

    const existingUnits: DonViKyInput[] = [
      makeUnit('AL0001Z', 'draft', [
        {
          id: 'ex-1',
          maDonVi: 'AL0001Z',
          dotGoc: '2025.01.000001',
          namPs: 2025,
          thangPs: 1,
          dotPs: 1,
          thuLaoD11: 1000000, // unchanged
        },
        {
          id: 'ex-2',
          maDonVi: 'AL0001Z',
          dotGoc: '2025.02.000002',
          namPs: 2025,
          thangPs: 2,
          dotPs: 2,
          thuLaoD11: 2000000, // will change to 2500000
          nguyenNhanOnlyD11: 'Khác',
          thuyetMinh: 'Giải trình chuyên quản cần giữ lại',
        },
        {
          id: 'ex-sys',
          maDonVi: 'AL0001Z',
          dotGoc: '2025.03.000003',
          namPs: 2025,
          thangPs: 3,
          dotPs: 3,
          thuLaoD11: 500000, // only on system
        },
      ]),
      makeUnit('LOCK01', 'locked', [
        {
          id: 'lk-1',
          maDonVi: 'LOCK01',
          dotGoc: '2025.01.000009',
          namPs: 2025,
          thangPs: 1,
          dotPs: 9,
          thuLaoD11: 999000,
        },
      ]),
    ];

    const d11Buf = await makeBuffer([
      ['Mã đơn vị cũ', 'Mã đơn vị mới', 'Mã đợt PS', 'Thù lao'],
      ['AL0001Z', '', '2025.01.000001', 1000000], // unchanged (old code only)
      ['', '6001326842SN6624169', '2025.02.000002', 2500000], // changed (new code only)
      ['AL0001Z', '6001326842SN6624169', '2025.04.000004', 750000], // new (both codes)
      ['LOCK01', '6001326842SN7777777', '2025.01.000009', 111000], // locked unit -> skipped
    ]);

    const res = await importStandardD11Validated(d11Buf, donVis, '.', existingUnits);
    expect(res.fileError).toBeUndefined();
    expect(res.validRowCount).toBe(3);
    expect(res.d11DiffSummary).toEqual({
      newCount: 1,
      unchangedCount: 1,
      changedCount: 1,
      onlyExistingCount: 1,
      lockedSkippedUnits: [{ maDonVi: 'LOCK01', tenDonVi: 'Trường Đã Khóa', rowCount: 1 }],
    });
    expect(res.data.has('LOCK01')).toBe(false);

    const incoming = res.data.get('AL0001Z')!;
    const merged = mergeD11RecordsForUnit(existingUnits[0]!.d11Records, incoming, 'merge');
    expect(merged).toHaveLength(4);
    expect(merged.find((r) => r.dotPs === 3)?.thuLaoD11).toBe(500000);
    const updatedDot2 = merged.find((r) => r.dotPs === 2);
    expect(updatedDot2?.thuLaoD11).toBe(2500000);
    expect(updatedDot2?.nguyenNhanOnlyD11).toBe('Khác');
    expect(updatedDot2?.thuyetMinh).toBe('Giải trình chuyên quản cần giữ lại');

    const replaced = mergeD11RecordsForUnit(existingUnits[0]!.d11Records, incoming, 'replace_units');
    expect(replaced).toHaveLength(3);
    expect(replaced.find((r) => r.dotPs === 3)).toBeUndefined();
    expect(replaced.find((r) => r.dotPs === 2)?.thuyetMinh).toBe('Giải trình chuyên quản cần giữ lại');
  });

  it('allows missing Mã đơn vị cũ when importing unit catalog as long as Mã đơn vị mới is present', async () => {
    const existingCodes = new Set(['AL0001Z']);
    const existingUsers = new Set(['cq_lan']);
    const existingNewCodeToOld = new Map([['6001326842SN6624169', 'AL0001Z']]);

    const buf = await makeBuffer([
      ['Mã đơn vị cũ', 'Mã đơn vị mới', 'Tên đơn vị', 'User chuyên quản'],
      ['', '6001326842SN8888888', 'Trường Mới Chỉ Có Mã Mới', 'cq_lan'], // new unit with no old code
      ['', '6001326842SN6624169', 'Trường ĐH Tây Nguyên (cập nhật)', 'cq_lan'], // matches existing old code via new code
      ['', '', 'Trường Thiếu Cả 2 Mã', 'cq_lan'], // missing both codes -> error
      ['', '6001326842SN8888888', 'Trường Trùng Mã Mới', 'cq_lan'], // duplicate new code -> error
    ]);

    const res = await importStandardUnitsValidated(
      buf,
      existingCodes,
      existingUsers,
      existingNewCodeToOld
    );
    expect(res.fileError).toBeUndefined();
    expect(res.validRows).toHaveLength(2);
    expect(res.validRows[0]).toMatchObject({
      maDonVi: '6001326842SN8888888',
      maDonViMoi: '6001326842SN8888888',
      tenDonVi: 'Trường Mới Chỉ Có Mã Mới',
    });
    expect(res.validRows[1]).toMatchObject({
      maDonVi: 'AL0001Z',
      maDonViMoi: '6001326842SN6624169',
      tenDonVi: 'Trường ĐH Tây Nguyên (cập nhật)',
    });
    expect(res.previewRows[0]?.badge).toBe('Thêm mới');
    expect(res.previewRows[1]?.badge).toBe('Cập nhật');
    expect(res.previewRows[1]?.cells.maDonVi).toBe('AL0001Z');
    expect(res.previewRows[2]?.status).toBe('error');
    expect(res.previewRows[3]?.status).toBe('error');
  });
});

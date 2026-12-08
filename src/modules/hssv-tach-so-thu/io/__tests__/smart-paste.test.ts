import { describe, expect, it } from 'vitest';
import { computeMucDongUnitPrices } from '../../engine/muc-dong';
import { normalizeLoaiPs, normalizeLoaiUnc, parseExcelPaste, parseSmartDate } from '../smart-paste';

const MD_LIST = [
  computeMucDongUnitPrices({
    id: 'md-65',
    kyId: 'ky-2025',
    maMuc: '65',
    tenMuc: '65%',
    luongCoSo: 2340000,
    tyLeBhyt: 0.045,
    tyLeDt: 0.65,
    tyLeNsTw: 0.3,
    tyLeNsDp: 0.05,
  }),
  computeMucDongUnitPrices({
    id: 'md-45',
    kyId: 'ky-2025',
    maMuc: '45',
    tenMuc: '45%',
    luongCoSo: 2340000,
    tyLeBhyt: 0.045,
    tyLeDt: 0.45,
    tyLeNsTw: 0.5,
    tyLeNsDp: 0.05,
  }),
];

describe('Smart Paste Parser (Excel -> Web App)', () => {
  it('chuẩn hóa chữ hoa/thường và các biến thể Loại UNC / Loại PS / Ngày', () => {
    expect(normalizeLoaiUnc('thu')).toBe('Thu');
    expect(normalizeLoaiUnc('  GIẢM (GẠT THỪA) ')).toBe('Trả thừa');
    expect(normalizeLoaiPs('tăng cấp thẻ')).toBe('Tăng cấp thẻ');
    expect(parseSmartDate('10/01/2025')).toBe('2025-01-10');
    expect(parseSmartDate('45667')).toBe('2025-01-10');
  });

  it('dán nhiều dòng từ Excel, tự bỏ dòng tiêu đề và báo lỗi dòng sai khoảng HSD', () => {
    const pasted = [
      'Số tiền\tNgày UNC\tLoại UNC\tTháng PS\tNăm PS\tĐợt PS\tLoại PS\tLương CS\tSố lượng\tTừ tháng\tTừ năm\tĐến tháng\tĐến năm',
      '156.670.605\t10/01/2025\tthu\t1\t2025\t28\tTăng cấp thẻ\t68.445\t7\t1\t2025\t6\t2025',
      '\t\t\t1\t2025\t28\tTăng cấp thẻ\t68445\t71\t10\t2025\t9\t2025',
    ].join('\n');

    const rows = parseExcelPaste(pasted, MD_LIST, 2025);
    expect(rows).toHaveLength(2);
    expect(rows[0]?.errors).toHaveLength(0);
    expect(rows[0]?.unc?.soTienUnc).toBe(156670605);
    expect(rows[0]?.unc?.loaiUnc).toBe('Thu');
    expect(rows[0]?.phatSinh?.mucDongId).toBe('md-65');

    // Dòng 2: Đến tháng/năm < Từ tháng/năm -> phải báo lỗi
    expect(rows[1]?.errors.some((e) => e.includes('Đến tháng/năm'))).toBe(true);
  });
});

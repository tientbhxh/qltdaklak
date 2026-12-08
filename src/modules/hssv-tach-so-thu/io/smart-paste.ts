import { parseSmartNumber } from '@core/math/decimal';
import type { MucDongConfig } from '@core/types';
import type { LoaiPhatSinh, LoaiUnc, PhatSinhInput, UncInput } from '../types';

export interface SmartPasteParsedRow {
  rowIndex: number;
  rawLine: string;
  unc?: Omit<UncInput, 'id'>;
  phatSinh?: Omit<PhatSinhInput, 'id'>;
  errors: string[];
  warnings: string[];
}

const LOAI_UNC_MAP = new Map<string, LoaiUnc>([
  ['thu', 'Thu'],
  ['tra thua', 'Trả thừa'],
  ['trả thừa', 'Trả thừa'],
  ['thoai thu', 'Thoái thu'],
  ['thoái thu', 'Thoái thu'],
  ['thu hoi', 'Thu hồi'],
  ['thu hồi', 'Thu hồi'],
  ['giam (gat thua)', 'Trả thừa'],
  ['giảm (gạt thừa)', 'Trả thừa'],
]);

const LOAI_PS_MAP = new Map<string, LoaiPhatSinh>([
  ['tang cap the', 'Tăng cấp thẻ'],
  ['tăng cấp thẻ', 'Tăng cấp thẻ'],
  ['giam hoan tra', 'Giảm hoàn trả'],
  ['giảm hoàn trả', 'Giảm hoàn trả'],
  ['dc (co chi thu lao)', 'DC (có chi thù lao)'],
  ['dc (có chi thù lao)', 'DC (có chi thù lao)'],
  ['dc lam tron', 'DC làm tròn'],
  ['dc làm tròn', 'DC làm tròn'],
  ['giam (tra thua)', 'Giảm (trả thừa)'],
  ['giảm (trả thừa)', 'Giảm (trả thừa)'],
  ['dc do thu hoi', 'DC do thu hồi'],
  ['dc thu hoi', 'DC do thu hồi'],
]);

function normalizeTextKey(val: string): string {
  return val
    .trim()
    .toLowerCase()
    .replace(/\s+/g, ' ');
}

export function normalizeLoaiUnc(raw: string): LoaiUnc | null {
  return LOAI_UNC_MAP.get(normalizeTextKey(raw)) ?? null;
}

export function normalizeLoaiPs(raw: string): LoaiPhatSinh | null {
  return LOAI_PS_MAP.get(normalizeTextKey(raw)) ?? null;
}

/**
 * Chuẩn hóa ngày tháng từ nhiều định dạng: "2025-01-15", "15/01/2025", "15-01-2025", Excel serial date.
 */
export function parseSmartDate(raw: string): string | null {
  const s = raw.trim();
  if (!s) return null;
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;

  const dmy = /^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{4})$/.exec(s);
  if (dmy) {
    const d = Number(dmy[1]);
    const m = Number(dmy[2]);
    const y = Number(dmy[3]);
    if (d >= 1 && d <= 31 && m >= 1 && m <= 12 && y >= 2000 && y <= 2100) {
      return `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
    }
  }

  // Excel serial date (around 40000 - 60000)
  if (/^\d{5}$/.test(s)) {
    const serial = Number(s);
    const utcDays = Math.floor(serial - 25569);
    const dt = new Date(utcDays * 86400 * 1000);
    if (!Number.isNaN(dt.getTime())) {
      return dt.toISOString().slice(0, 10);
    }
  }

  return null;
}

/**
 * Smart Paste Parser cho dữ liệu dán trực tiếp từ Excel / Google Sheets (13 cột A..M của sheet đơn vị,
 * hoặc 10 cột phát sinh D..M):
 *   13 cột: [Số tiền UNC, Ngày UNC, Loại UNC, Tháng PS, Năm PS, Đợt PS, Loại PS, Lương CS, Số lượng, Từ tháng, Từ năm, Đến tháng, Đến năm]
 *   10 cột: [Tháng PS, Năm PS, Đợt PS, Loại PS, Lương CS, Số lượng, Từ tháng, Từ năm, Đến tháng, Đến năm]
 */
export function parseExcelPaste(
  rawText: string,
  mucDongList: ReadonlyArray<MucDongConfig>,
  defaultYear: number
): SmartPasteParsedRow[] {
  const lines = rawText
    .replace(/\r\n/g, '\n')
    .replace(/\r/g, '\n')
    .split('\n')
    .filter((l) => l.trim().length > 0);

  const results: SmartPasteParsedRow[] = [];

  const findMucDong = (donGiaNum: number): MucDongConfig | undefined => {
    return (
      mucDongList.find((m) => m.donGiaDt === donGiaNum) ??
      mucDongList.find((m) => Math.abs(m.donGiaDt - donGiaNum) <= 1)
    );
  };

  lines.forEach((line, idx) => {
    const cols = line.split('\t').map((c) => c.trim());
    const errors: string[] = [];
    const warnings: string[] = [];

    // Bỏ qua dòng tiêu đề nếu người dùng copy nhầm header
    if (
      idx === 0 &&
      (normalizeTextKey(cols[0] ?? '').includes('số tiền') ||
        normalizeTextKey(cols[0] ?? '').includes('tháng ps'))
    ) {
      return;
    }

    const hasUncCols = cols.length >= 11;
    const offset = hasUncCols ? 3 : 0;

    let unc: Omit<UncInput, 'id'> | undefined;
    if (hasUncCols) {
      const rawTien = cols[0] ?? '';
      const rawNgay = cols[1] ?? '';
      const rawLoai = cols[2] ?? '';
      if (rawTien || rawNgay || rawLoai) {
        const soTienUnc = rawTien ? parseSmartNumber(rawTien) : 0;
        if (rawTien && Number.isNaN(soTienUnc)) {
          errors.push(`Số tiền UNC không hợp lệ: "${rawTien}"`);
        }
        const ngayUnc = parseSmartDate(rawNgay) ?? `${defaultYear}-01-01`;
        if (rawNgay && !parseSmartDate(rawNgay)) {
          warnings.push(`Ngày UNC "${rawNgay}" không chuẩn, tạm lấy ${ngayUnc}.`);
        }
        const loaiUnc = rawLoai ? normalizeLoaiUnc(rawLoai) : 'Thu';
        if (rawLoai && !loaiUnc) {
          errors.push(`Loại UNC không nhận diện được: "${rawLoai}"`);
        }
        if (rawTien || rawLoai) {
          unc = {
            soTienUnc: Number.isNaN(soTienUnc) ? 0 : Math.round(soTienUnc),
            ngayUnc,
            loaiUnc: loaiUnc ?? 'Thu',
          };
        }
      }
    }

    const thangPs = Math.trunc(parseSmartNumber(cols[offset] ?? ''));
    const namPs = Math.trunc(parseSmartNumber(cols[offset + 1] ?? ''));
    const dotPs = Math.trunc(parseSmartNumber(cols[offset + 2] ?? ''));
    const rawLoaiPs = cols[offset + 3] ?? '';
    const rawDonGia = parseSmartNumber(cols[offset + 4] ?? '');
    const soLuong = Math.trunc(parseSmartNumber(cols[offset + 5] ?? ''));
    const tuThang = Math.trunc(parseSmartNumber(cols[offset + 6] ?? ''));
    const tuNam = Math.trunc(parseSmartNumber(cols[offset + 7] ?? ''));
    const denThang = Math.trunc(parseSmartNumber(cols[offset + 8] ?? ''));
    const denNam = Math.trunc(parseSmartNumber(cols[offset + 9] ?? ''));

    // Kiểm tra xem có phần phát sinh hay chỉ là 1 dòng UNC đơn thuần
    const hasPsFields = cols.slice(offset, offset + 10).some((v) => v.length > 0);
    let phatSinh: Omit<PhatSinhInput, 'id'> | undefined;

    if (hasPsFields) {
      if (!(thangPs >= 1 && thangPs <= 12)) errors.push('Tháng PS phải từ 1..12');
      if (!(namPs >= 2000 && namPs <= 2100)) errors.push('Năm PS không hợp lệ');
      if (!(dotPs >= 1)) errors.push('Đợt PS phải >= 1');

      const loaiPs = normalizeLoaiPs(rawLoaiPs);
      if (!loaiPs) errors.push(`Loại PS không hợp lệ: "${rawLoaiPs}"`);

      const mucDong = Number.isNaN(rawDonGia) ? undefined : findMucDong(Math.round(rawDonGia));
      if (!mucDong) {
        errors.push(`Không tìm thấy mức đóng ứng với đơn giá "${cols[offset + 4] ?? ''}"`);
      }

      if (Number.isNaN(soLuong) || soLuong === 0) {
        errors.push('Số lượng thẻ phải khác 0');
      }
      if (!(tuThang >= 1 && tuThang <= 12) || !(tuNam >= 2000 && tuNam <= 2100)) {
        errors.push('Từ tháng / Từ năm không hợp lệ');
      }
      if (!(denThang >= 1 && denThang <= 12) || !(denNam >= 2000 && denNam <= 2100)) {
        errors.push('Đến tháng / Đến năm không hợp lệ');
      }
      if (
        tuNam >= 2000 &&
        denNam >= 2000 &&
        denNam * 12 + denThang < tuNam * 12 + tuThang
      ) {
        errors.push('Đến tháng/năm phải >= Từ tháng/năm');
      }

      if (errors.length === 0 && loaiPs && mucDong) {
        phatSinh = {
          nguon: 'NAM_NAY',
          thangPs,
          namPs,
          dotPs,
          loaiPs,
          mucDongId: mucDong.id,
          soLuong,
          tuThang,
          tuNam,
          denThang,
          denNam,
        };
      }
    }

    if (!unc && !phatSinh && errors.length === 0) {
      errors.push('Dòng không đủ cột dữ liệu UNC hoặc Phát sinh.');
    }

    results.push({
      rowIndex: idx + 1,
      rawLine: line,
      unc,
      phatSinh,
      errors,
      warnings,
    });
  });

  return results;
}

/**
 * Chuyển chuỗi ngày ISO `YYYY-MM-DD` sang định dạng hiển thị `dd/mm/yyyy`.
 * Giữ nguyên chuỗi gốc nếu không đúng định dạng ISO (VD: giá trị thô báo lỗi khi import),
 * trả về `—` nếu rỗng.
 */
export function formatDateVi(value: string | null | undefined): string {
  const trimmed = (value ?? '').trim();
  if (!trimmed) return '—';
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(trimmed);
  if (!m) return trimmed;
  return `${m[3]}/${m[2]}/${m[1]}`;
}

function isValidCalendarDate(year: number, month: number, day: number): boolean {
  if (year < 1900 || year > 2100 || month < 1 || month > 12 || day < 1 || day > 31) {
    return false;
  }
  const dt = new Date(Date.UTC(year, month - 1, day));
  return (
    dt.getUTCFullYear() === year &&
    dt.getUTCMonth() === month - 1 &&
    dt.getUTCDate() === day
  );
}

/**
 * Chuyển ngày người dùng nhập (`dd/mm/yyyy`, `d/m/yyyy`, `dd-mm-yyyy`, `dd.mm.yyyy`
 * hoặc `yyyy-mm-dd`) sang chuẩn ISO `YYYY-MM-DD`. Trả về `null` nếu không hợp lệ.
 */
export function parseDateViToIso(raw: string | null | undefined): string | null {
  const trimmed = (raw ?? '').trim();
  if (!trimmed) return null;

  let year: number;
  let month: number;
  let day: number;

  const isoMatch = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(trimmed);
  if (isoMatch) {
    year = Number(isoMatch[1]);
    month = Number(isoMatch[2]);
    day = Number(isoMatch[3]);
  } else {
    const viMatch = /^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{4})$/.exec(trimmed);
    if (!viMatch) return null;
    day = Number(viMatch[1]);
    month = Number(viMatch[2]);
    year = Number(viMatch[3]);
  }

  if (!isValidCalendarDate(year, month, day)) return null;
  return `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
}

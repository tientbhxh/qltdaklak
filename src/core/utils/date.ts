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

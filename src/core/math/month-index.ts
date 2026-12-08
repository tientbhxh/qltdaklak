/**
 * Thuật toán Chỉ số tháng tuyệt đối (Month-Index Interval):
 * Quy đổi mọi cặp (Năm, Tháng 1..12) thành 1 số nguyên duy nhất:
 *   idx(y, m) = y * 12 + (m - 1)
 * Giúp tính giao đoạn thời gian bằng phép trừ/min/max đơn giản, chính xác 100%.
 */

export function toMonthIndex(year: number, month: number): number {
  if (!Number.isInteger(year) || !Number.isInteger(month) || month < 1 || month > 12) {
    throw new Error(`Tháng/năm không hợp lệ: (${year}, ${month})`);
  }
  return year * 12 + (month - 1);
}

export function fromMonthIndex(idx: number): { year: number; month: number } {
  const year = Math.floor(idx / 12);
  const month = (idx % 12) + 1;
  return { year, month };
}

/**
 * Độ dài đoạn đóng [startIdx, endIdx] tính bằng số tháng.
 * Trả về 0 nếu endIdx < startIdx.
 */
export function intervalLength(startIdx: number, endIdx: number): number {
  return Math.max(0, endIdx - startIdx + 1);
}

/**
 * Số tháng của đoạn [startIdx, endIdx] rơi vào đúng năm dương lịch `year` (T1..T12).
 */
export function monthsInYear(startIdx: number, endIdx: number, year: number): number {
  const yStart = toMonthIndex(year, 1);
  const yEnd = toMonthIndex(year, 12);
  return Math.max(0, Math.min(endIdx, yEnd) - Math.max(startIdx, yStart) + 1);
}

/**
 * Số tháng của đoạn [startIdx, endIdx] rơi vào các năm trước `year` (<= T12 năm year - 1).
 */
export function monthsBeforeYear(startIdx: number, endIdx: number, year: number): number {
  const prevEnd = toMonthIndex(year - 1, 12);
  return Math.max(0, Math.min(endIdx, prevEnd) - startIdx + 1);
}

/**
 * Số tháng của đoạn [startIdx, endIdx] rơi vào các năm sau `year` (>= T1 năm year + 1).
 */
export function monthsAfterYear(startIdx: number, endIdx: number, year: number): number {
  const nextStart = toMonthIndex(year + 1, 1);
  return Math.max(0, endIdx - Math.max(startIdx, nextStart) + 1);
}

/**
 * Số tháng còn lại SAU tháng kiểm tra `checkMonthIdx` (tức từ checkMonthIdx + 1 đến endIdx).
 * Dùng trực tiếp để tính tiền còn lại đối chiếu C12-TS.
 */
export function remainingMonthsAfter(startIdx: number, endIdx: number, checkMonthIdx: number): number {
  return Math.max(0, endIdx - Math.max(startIdx, checkMonthIdx + 1) + 1);
}

/**
 * Kiểm tra thẻ có còn HSD tại đúng tháng `checkMonthIdx` hay không.
 */
export function isActiveInMonth(startIdx: number, endIdx: number, checkMonthIdx: number): boolean {
  return startIdx <= checkMonthIdx && checkMonthIdx <= endIdx;
}

/**
 * Đếm số tháng trong năm `year` vừa nằm trong đoạn HSD [startIdx, endIdx]
 * vừa được đơn vị đánh dấu đủ điều kiện trích CSSKBĐ (`eligibleMonths[0..11]`).
 */
export function countEligibleMonthsInYear(
  startIdx: number,
  endIdx: number,
  year: number,
  eligibleMonths: ReadonlyArray<boolean>
): number {
  let count = 0;
  for (let m = 1; m <= 12; m++) {
    if (!eligibleMonths[m - 1]) continue;
    const mIdx = toMonthIndex(year, m);
    if (mIdx >= startIdx && mIdx <= endIdx) {
      count++;
    }
  }
  return count;
}

import Decimal from 'decimal.js';
import type { ThousandSeparator } from '../types';

Decimal.set({
  precision: 28,
  rounding: Decimal.ROUND_HALF_UP,
});

export { Decimal };

/**
 * Làm tròn thông thường (half away from zero — giống hàm ROUND của Excel).
 */
export function roundHalfAwayFromZero(value: Decimal.Value, decimalPlaces = 0): number {
  const d = new Decimal(value);
  return d.toDecimalPlaces(decimalPlaces, Decimal.ROUND_HALF_UP).toNumber();
}

/**
 * Làm tròn xuống về phía 0 (giống hàm ROUNDDOWN của Excel).
 */
export function roundDownToZero(value: Decimal.Value, decimalPlaces = 0): number {
  const d = new Decimal(value);
  return d.toDecimalPlaces(decimalPlaces, Decimal.ROUND_DOWN).toNumber();
}

/**
 * Cộng chính xác mảng số sử dụng Decimal để tránh sai số dấu phẩy động IEEE-754.
 */
export function sumExact(values: ReadonlyArray<Decimal.Value>): number {
  let acc = new Decimal(0);
  for (const v of values) {
    acc = acc.plus(v);
  }
  return acc.toNumber();
}

/**
 * Định dạng số tiền VNĐ theo quy ước Admin cấu hình:
 * mặc định dấu chấm ('.') ngăn cách hàng nghìn, hoặc dấu phẩy (',').
 */
export function formatCurrency(
  value: number,
  thousandSeparator: ThousandSeparator = '.',
  decimalPlaces = 0
): string {
  const d = new Decimal(value).toDecimalPlaces(decimalPlaces, Decimal.ROUND_HALF_UP);
  const isNeg = d.isNegative();
  const absStr = d.abs().toFixed(decimalPlaces);
  const [intPart = '0', decPart] = absStr.split('.');
  const formattedInt = intPart.replace(/\B(?=(\d{3})+(?!\d))/g, thousandSeparator);
  const decimalSep = thousandSeparator === '.' ? ',' : '.';
  const body = decPart !== undefined ? `${formattedInt}${decimalSep}${decPart}` : formattedInt;
  return isNeg && body !== '0' ? `-${body}` : body;
}

/**
 * Smart Paste Parser cho số tiền từ Excel / Google Sheets:
 * tự nhận diện chuẩn VN ("1.250.000", "1.250.000,5"), chuẩn US ("1,250,000", "1,250,000.5"),
 * dấu cách ngăn cách hoặc ký tự tiền tệ.
 */
export function parseSmartNumber(raw: string | number | null | undefined): number {
  if (typeof raw === 'number') {
    return Number.isFinite(raw) ? raw : NaN;
  }
  if (raw === null || raw === undefined) return NaN;

  const cleaned = String(raw)
    .trim()
    .replace(/\u00a0/g, '')
    .replace(/\s+/g, '')
    .replace(/[đ₫VNDvnd]/g, '');

  if (!cleaned) return NaN;

  // Nếu có cả '.' và ',' -> ký tự xuất hiện sau cùng là dấu thập phân
  const lastDot = cleaned.lastIndexOf('.');
  const lastComma = cleaned.lastIndexOf(',');

  let normalized = cleaned;
  if (lastDot !== -1 && lastComma !== -1) {
    if (lastComma > lastDot) {
      // Kiểu VN: 1.250.000,5
      normalized = cleaned.replace(/\./g, '').replace(',', '.');
    } else {
      // Kiểu US: 1,250,000.5
      normalized = cleaned.replace(/,/g, '');
    }
  } else if (lastDot !== -1) {
    // Chỉ có dấu chấm: nếu nhóm sau dấu chấm cuối cùng có 3 chữ số (hoặc có nhiều dấu chấm) -> phân tách nghìn
    const dotCount = (cleaned.match(/\./g) ?? []).length;
    const afterLastDot = cleaned.slice(lastDot + 1);
    if (dotCount > 1 || (/^\d{3}$/.test(afterLastDot) && !/^-?0\./.test(cleaned))) {
      normalized = cleaned.replace(/\./g, '');
    }
  } else if (lastComma !== -1) {
    const commaCount = (cleaned.match(/,/g) ?? []).length;
    const afterLastComma = cleaned.slice(lastComma + 1);
    if (commaCount > 1 || /^\d{3}$/.test(afterLastComma)) {
      normalized = cleaned.replace(/,/g, '');
    } else {
      normalized = cleaned.replace(',', '.');
    }
  }

  const parsed = Number(normalized);
  return Number.isFinite(parsed) ? parsed : NaN;
}

import { describe, expect, it } from 'vitest';
import {
  formatCurrency,
  parseSmartNumber,
  roundDownToZero,
  roundHalfAwayFromZero,
  sumExact,
} from '../decimal';
import {
  countEligibleMonthsInYear,
  fromMonthIndex,
  intervalLength,
  isActiveInMonth,
  monthsAfterYear,
  monthsBeforeYear,
  monthsInYear,
  remainingMonthsAfter,
  toMonthIndex,
} from '../month-index';
import { LocalAdapter } from '@core/db/adapter';
import { ModuleRegistry } from '@core/registry/module-registry';
import { HSSV_MODULE_MANIFEST } from '@modules/hssv-tach-so-thu/manifest';

describe('Core Math — Decimal & Smart Currency Format', () => {
  it('làm tròn half-away-from-zero và rounddown chính xác kể cả số âm', () => {
    expect(roundHalfAwayFromZero(100.5, 0)).toBe(101);
    expect(roundHalfAwayFromZero(100.49, 0)).toBe(100);
    expect(roundHalfAwayFromZero(-100.5, 0)).toBe(-101);
    expect(roundDownToZero(331660170.99, 0)).toBe(331660170);
    expect(roundDownToZero(-123.99, 0)).toBe(-123);
  });

  it('cộng chính xác tránh lỗi IEEE-754 float (0.1 + 0.2)', () => {
    expect(sumExact([0.1, 0.2])).toBe(0.3);
    expect(sumExact([103337100.6, -0.6])).toBe(103337100);
  });

  it('định dạng số tiền theo dấu chấm mặc định và dấu phẩy khi Admin cấu hình', () => {
    expect(formatCurrency(3712677930, '.')).toBe('3.712.677.930');
    expect(formatCurrency(3712677930, ',')).toBe('3,712,677,930');
    expect(formatCurrency(-821340, '.')).toBe('-821.340');
    expect(formatCurrency(0, '.')).toBe('0');
  });

  it('parseSmartNumber chuẩn hóa được mọi định dạng dán từ Excel/Google Sheets', () => {
    expect(parseSmartNumber('1.250.000')).toBe(1250000);
    expect(parseSmartNumber('1,250,000')).toBe(1250000);
    expect(parseSmartNumber('1.250.000,5')).toBe(1250000.5);
    expect(parseSmartNumber('1,250,000.5')).toBe(1250000.5);
    expect(parseSmartNumber(' 3.640.421.070 đ ')).toBe(3640421070);
    expect(parseSmartNumber('-821.340')).toBe(-821340);
    expect(parseSmartNumber('')).toBeNaN();
  });
});

describe('Core Math — Thuật toán Chỉ số tháng [S, E]', () => {
  it('quy đổi hai chiều toMonthIndex / fromMonthIndex chính xác', () => {
    const idx = toMonthIndex(2025, 10);
    expect(fromMonthIndex(idx)).toEqual({ year: 2025, month: 10 });
    expect(() => toMonthIndex(2025, 13)).toThrow();
    expect(() => toMonthIndex(2025, 0)).toThrow();
  });

  it('đảm bảo bất biến tổng tháng cho mọi khoảng HSD (1 tháng, 15 tháng, 2024 -> 2027)', () => {
    const cases: Array<[number, number, number, number]> = [
      [1, 2025, 1, 2025], // 1 tháng
      [10, 2025, 12, 2026], // 15 tháng
      [9, 2025, 12, 2026], // 16 tháng
      [11, 2024, 3, 2027], // vắt qua 4 năm
    ];
    for (const [m1, y1, m2, y2] of cases) {
      const s = toMonthIndex(y1, m1);
      const e = toMonthIndex(y2, m2);
      const total = intervalLength(s, e);
      const splitSum =
        monthsBeforeYear(s, e, 2025) +
        monthsInYear(s, e, 2025) +
        monthsInYear(s, e, 2026) +
        monthsAfterYear(s, e, 2026);
      expect(splitSum).toBe(total);
    }
  });

  it('tính chính xác số tháng còn lại và trạng thái còn HSD tại tháng KT', () => {
    const tKt = toMonthIndex(2025, 12);
    // Thẻ 01/2025 -> 12/2025: còn HSD ở T12 nhưng còn 0 tháng sau T12
    expect(isActiveInMonth(toMonthIndex(2025, 1), toMonthIndex(2025, 12), tKt)).toBe(true);
    expect(remainingMonthsAfter(toMonthIndex(2025, 1), toMonthIndex(2025, 12), tKt)).toBe(0);

    // Thẻ 10/2025 -> 12/2026: còn HSD ở T12 và còn 12 tháng sau T12
    expect(isActiveInMonth(toMonthIndex(2025, 10), toMonthIndex(2026, 12), tKt)).toBe(true);
    expect(remainingMonthsAfter(toMonthIndex(2025, 10), toMonthIndex(2026, 12), tKt)).toBe(12);

    // Thẻ 01/2026 -> 12/2026: chưa có HSD ở T12/2025, còn 12 tháng sau T12
    expect(isActiveInMonth(toMonthIndex(2026, 1), toMonthIndex(2026, 12), tKt)).toBe(false);
    expect(remainingMonthsAfter(toMonthIndex(2026, 1), toMonthIndex(2026, 12), tKt)).toBe(12);
  });

  it('đếm số tháng đủ ĐK CSSKBĐ trong năm Y1 chính xác khi thiếu tháng', () => {
    // Đủ ĐK 6 tháng cuối năm (T7..T12)
    const eligible = [
      false, false, false, false, false, false,
      true, true, true, true, true, true,
    ];
    // Thẻ 10/2025 -> 12/2026: có 3 tháng trong 2025 (10,11,12), cả 3 đều đủ ĐK
    expect(
      countEligibleMonthsInYear(toMonthIndex(2025, 10), toMonthIndex(2026, 12), 2025, eligible)
    ).toBe(3);
    // Thẻ 05/2025 -> 08/2025: có 4 tháng trong 2025, chỉ T7, T8 đủ ĐK -> 2 tháng
    expect(
      countEligibleMonthsInYear(toMonthIndex(2025, 5), toMonthIndex(2025, 8), 2025, eligible)
    ).toBe(2);
  });
});

describe('Core Registry & LocalAdapter RBAC', () => {
  it('đăng ký và lọc module theo vai trò', () => {
    ModuleRegistry.register(HSSV_MODULE_MANIFEST);
    expect(ModuleRegistry.get('hssv-tach-so-thu')?.shortName).toBe('Tách số thu HSSV');
    expect(ModuleRegistry.listForRole('specialist').length).toBeGreaterThanOrEqual(1);
  });

  it('chỉ Admin được đổi cấu hình dấu ngăn cách hàng nghìn và tự ghi audit log', async () => {
    const adapter = new LocalAdapter();
    const specialist = {
      id: 'u1',
      username: 'kimtoan',
      fullName: 'Kim Toàn',
      role: 'specialist' as const,
      isActive: true,
    };
    const admin = {
      id: 'u0',
      username: 'admin',
      fullName: 'Quản trị',
      role: 'admin' as const,
      isActive: true,
    };

    await expect(
      adapter.updateSettings({ thousandSeparator: ',' }, specialist)
    ).rejects.toThrow();

    const updated = await adapter.updateSettings({ thousandSeparator: ',' }, admin);
    expect(updated.thousandSeparator).toBe(',');

    const logs = await adapter.listAuditLogs('core');
    expect(logs).toHaveLength(1);
    expect(logs[0]?.action).toBe('update');
  });
});

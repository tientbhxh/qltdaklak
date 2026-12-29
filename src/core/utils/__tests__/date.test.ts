import { describe, expect, it } from 'vitest';
import { formatDateVi, parseDateViToIso } from '../date';

describe('formatDateVi', () => {
  it('formats ISO YYYY-MM-DD to dd/mm/yyyy', () => {
    expect(formatDateVi('2026-01-23')).toBe('23/01/2026');
    expect(formatDateVi(' 2025-12-05 ')).toBe('05/12/2025');
  });

  it('returns em-dash for empty inputs and preserves non-ISO raw strings', () => {
    expect(formatDateVi('')).toBe('—');
    expect(formatDateVi(null)).toBe('—');
    expect(formatDateVi(undefined)).toBe('—');
    expect(formatDateVi('31/02/2026')).toBe('31/02/2026');
  });
});

describe('parseDateViToIso', () => {
  it('parses valid dd/mm/yyyy, d/m/yyyy, dd-mm-yyyy, dd.mm.yyyy, and ISO yyyy-mm-dd', () => {
    expect(parseDateViToIso('25/12/2026')).toBe('2026-12-25');
    expect(parseDateViToIso('5/1/2026')).toBe('2026-01-05');
    expect(parseDateViToIso('09-04-2026')).toBe('2026-04-09');
    expect(parseDateViToIso('09.04.2026')).toBe('2026-04-09');
    expect(parseDateViToIso('2026-01-15')).toBe('2026-01-15');
    expect(parseDateViToIso('29/02/2024')).toBe('2024-02-29');
  });

  it('rejects invalid calendar dates and malformed strings', () => {
    expect(parseDateViToIso('')).toBeNull();
    expect(parseDateViToIso('31/02/2026')).toBeNull();
    expect(parseDateViToIso('29/02/2025')).toBeNull();
    expect(parseDateViToIso('32/01/2026')).toBeNull();
    expect(parseDateViToIso('abc')).toBeNull();
  });
});

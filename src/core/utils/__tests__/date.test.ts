import { describe, expect, it } from 'vitest';
import { formatDateVi } from '../date';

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

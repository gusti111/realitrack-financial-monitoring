import { describe, expect, it } from 'vitest';
import { formatCompactCurrency, formatCurrency } from './format';

describe('currency formatting', () => {
  it('keeps whole Rupiah values free from unnecessary decimals', () => {
    expect(formatCurrency(125000)).toContain('125.000');
  });

  it('does not silently round legacy fractional values to a whole Rupiah', () => {
    expect(formatCurrency(1250.5)).toContain('1.250,5');
  });

  it('keeps fractional amounts accurate in compact summaries', () => {
    expect(formatCompactCurrency(1250.5)).toContain('1.250,5');
  });

  it('normalizes non-finite display values safely', () => {
    expect(formatCurrency(Number.POSITIVE_INFINITY)).toContain('0');
  });
});

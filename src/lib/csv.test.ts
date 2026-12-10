import { describe, expect, it } from 'vitest';
import { buildCsv } from './csv';

describe('CSV export', () => {
  it('quotes values and escapes embedded quotes, commas, and line breaks', () => {
    expect(buildCsv(['Name', 'Note'], [['Office supplies', 'He said "ready", then left'], ['Report', 'line 1\nline 2']]))
      .toBe('"Name","Note"\r\n"Office supplies","He said ""ready"", then left"\r\n"Report","line 1\nline 2"');
  });

  it.each(['=1+1', '+SUM(A1:A2)', '-2+3', '@SUM(A1)', '   =HYPERLINK("x")', '\t=1+1', '\r@SUM(A1)'])(
    'neutralizes spreadsheet formula prefix %j',
    (value) => {
      const csv = buildCsv(['Value'], [[value]]);
      const escapedValue = value.replaceAll('"', '""');
      expect(csv).toContain(`"'${escapedValue}"`);
    },
  );

  it('keeps normal codes and numeric values quoted', () => {
    expect(buildCsv(['Code', 'Amount'], [['ACT-01', 2500]])).toBe('"Code","Amount"\r\n"ACT-01","2500"');
  });

  it('rejects an empty header row', () => {
    expect(() => buildCsv([], [])).toThrow('CSV requires at least one header.');
  });
});

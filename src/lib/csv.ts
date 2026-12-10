/**
 * CSV serialization helpers.
 * Values that could be interpreted as spreadsheet formulas are prefixed
 * with an apostrophe before being quoted.
 */
export type CsvValue = string | number | boolean | null | undefined;

function escapeCsvCell(value: CsvValue): string {
  const raw = value == null ? '' : String(value);
  const startsWithControl = /^[\u0000-\u001f\u007f]/.test(raw);
  const startsWithFormulaAfterWhitespace = /^[\s\u0000-\u001f]*[=+\-@]/.test(raw);
  const safe = startsWithControl || startsWithFormulaAfterWhitespace ? `'${raw}` : raw;

  return `"${safe.replaceAll('"', '""')}"`;
}

export function buildCsv(
  headers: readonly CsvValue[],
  rows: readonly (readonly CsvValue[])[],
): string {
  if (headers.length === 0) {
    throw new Error('CSV requires at least one header.');
  }

  return [headers, ...rows]
    .map((row) => row.map(escapeCsvCell).join(','))
    .join('\r\n');
}

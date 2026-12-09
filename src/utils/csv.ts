type CsvCell = string | number | null | undefined;

function encodeCell(value: CsvCell): string {
  let cell = String(value ?? '');
  // Spreadsheet apps can ignore leading whitespace or control characters before a formula.
  if (typeof value === 'string' && /^(?:[\t\r\n]|[\s\u0000-\u001f\u007f\u200b-\u200f\u2060]*[=+\-@])/u.test(cell.normalize('NFKC'))) {
    cell = "'" + cell;
  }
  return /[";,\r\n]/.test(cell) ? '"' + cell.replace(/"/g, '""') + '"' : cell;
}

export function serializeCsv(headers: string[], rows: CsvCell[][]): string {
  return '\uFEFF' + [headers, ...rows].map(row => row.map(encodeCell).join(',')).join('\r\n');
}

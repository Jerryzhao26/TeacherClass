export const EXCEL_LIMITS = {
  bytes: 10 * 1024 * 1024,
  sheets: 50,
  rows: 20_000,
  columns: 512,
  cells: 1_000_000,
  timeoutMs: 15_000,
};

export function checkExcelFileSize(bytes: number): void {
  if (bytes > EXCEL_LIMITS.bytes) throw new Error('Excel 文件超过 10 MB，请拆分后重新导入。');
}

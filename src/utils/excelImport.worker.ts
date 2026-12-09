import * as XLSX from 'xlsx';
import { parseExcelWorkbook } from './parser';

self.onmessage = async ({ data: file }: MessageEvent<File>) => {
  try {
    const workbook = XLSX.read(await file.arrayBuffer(), { type: 'array' });
    self.postMessage({ blocks: parseExcelWorkbook(workbook) });
  } catch (error) {
    self.postMessage({ error: error instanceof Error ? error.message : '无法解析 Excel 文件。' });
  }
};

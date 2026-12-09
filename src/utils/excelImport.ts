import type { ClassBlock } from '../types';
import { checkExcelFileSize, EXCEL_LIMITS } from './excelLimits';

type ImportResult = { blocks: ClassBlock[] } | { error: string };

export async function readExcelFile(file: File, signal: AbortSignal): Promise<ClassBlock[]> {
  checkExcelFileSize(file.size);
  signal.throwIfAborted();

  return new Promise((resolve, reject) => {
    const worker = new Worker(new URL('./excelImport.worker.ts', import.meta.url), { type: 'module' });
    const cleanup = () => {
      clearTimeout(timeout);
      signal.removeEventListener('abort', abort);
      worker.terminate();
    };
    const fail = (error: unknown) => {
      cleanup();
      reject(error);
    };
    const abort = () => fail(signal.reason);
    const timeout = setTimeout(() => fail(new Error('Excel 解析超时，请拆分文件后重试。')), EXCEL_LIMITS.timeoutMs);
    signal.addEventListener('abort', abort, { once: true });
    worker.onerror = () => fail(new Error('Excel 解析失败，请确认文件格式，或拆分文件后重试。'));
    worker.onmessageerror = () => fail(new Error('无法读取 Excel 解析结果。'));
    worker.onmessage = ({ data }: MessageEvent<ImportResult>) => {
      if ('error' in data) {
        fail(new Error(data.error));
      } else {
        cleanup();
        resolve(data.blocks);
      }
    };
    try {
      worker.postMessage(file);
    } catch (error) {
      fail(error);
    }
  });
}

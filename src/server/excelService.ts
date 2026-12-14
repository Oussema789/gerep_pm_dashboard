import type { ProjectBundle } from '../types/project.ts';
import {
  buildGerepWorkbookArrayBuffer,
  parseGerepExcelArrayBuffer,
  type ExcelParseResult,
} from '../utils/excelWorkbook.ts';

export type { ExcelParseResult };

export async function parseGerepExcelBuffer(
  buffer: Buffer,
  originalFilename: string
): Promise<ExcelParseResult> {
  const arrayBuffer = buffer.buffer.slice(buffer.byteOffset, buffer.byteOffset + buffer.byteLength) as ArrayBuffer;
  return parseGerepExcelArrayBuffer(arrayBuffer, originalFilename);
}

export async function buildGerepWorkbookBuffer(bundle?: ProjectBundle): Promise<Buffer> {
  const arrayBuffer = await buildGerepWorkbookArrayBuffer(bundle);
  return Buffer.from(arrayBuffer);
}

import path from 'node:path';
import * as XLSX from 'xlsx';
import Papa from 'papaparse';
import mammoth from 'mammoth';
import type { ParsedSpreadsheetSheet } from '../src/types/workbook.ts';

export const ALLOWED_EXTENSIONS = new Set([
  '.pdf',
  '.jpg',
  '.jpeg',
  '.png',
  '.xlsx',
  '.xls',
  '.csv',
  '.txt',
  '.docx',
]);

export const MAX_FILE_SIZE_BYTES = 15 * 1024 * 1024; // 15 MB per file
export const MAX_TOTAL_UPLOAD_BYTES = 40 * 1024 * 1024; // 40 MB total

export type ExtractedFilePayload =
  | {
      kind: 'multimodal';
      filename: string;
      size: number;
      ext: string;
      mediaType: 'document' | 'image';
      mimeType: string;
      base64Data: string;
    }
  | {
      kind: 'text';
      filename: string;
      size: number;
      ext: string;
      textContent: string;
    }
  | {
      kind: 'spreadsheet';
      filename: string;
      size: number;
      ext: string;
      sheets: ParsedSpreadsheetSheet[];
      previewText: string;
    };

function normalizeCellForPreview(val: unknown): string | number | boolean | null {
  if (val === null || val === undefined) return null;
  if (val instanceof Date) {
    if (Number.isNaN(val.getTime())) return null;
    const dd = String(val.getDate()).padStart(2, '0');
    const mm = String(val.getMonth() + 1).padStart(2, '0');
    const yyyy = val.getFullYear();
    return `${dd}-${mm}-${yyyy}`;
  }
  if (typeof val === 'number' || typeof val === 'boolean') return val;
  const s = String(val).trim();
  return s.length === 0 ? null : s;
}

function buildSpreadsheetPreview(filename: string, sheets: ParsedSpreadsheetSheet[]): string {
  const sections: string[] = [];
  for (const sheet of sheets) {
    const sampleRows = sheet.rows.slice(0, 60);
    const lines = [
      `Sheet: "${sheet.sheetName}" (Total rows: ${sheet.rows.length})`,
      `Columns (${sheet.headers.length}): ${sheet.headers.join(' | ')}`,
      ...sampleRows.map((row, idx) => `Row ${idx + 1}: ${row.map((c) => (c === null ? '' : String(c))).join(' | ')}`),
    ];
    if (sheet.rows.length > sampleRows.length) {
      lines.push(`... (${sheet.rows.length - sampleRows.length} additional rows preserved on server)`);
    }
    sections.push(lines.join('\n'));
  }
  return `File: ${filename}\n${sections.join('\n\n')}`;
}

export function validateUploadedFiles(files: Express.Multer.File[]): void {
  if (!files || files.length === 0) {
    throw new Error('Please upload at least one supported file.');
  }

  let totalSize = 0;
  for (const file of files) {
    const ext = path.extname(file.originalname || '').toLowerCase();
    if (!ALLOWED_EXTENSIONS.has(ext)) {
      throw new Error(
        `Unsupported file format for "${file.originalname}". Allowed formats: PDF, JPG, JPEG, PNG, XLSX, XLS, CSV, TXT, DOCX.`
      );
    }
    if (!file.buffer || file.buffer.length === 0) {
      throw new Error(`The file "${file.originalname}" is empty and cannot be processed.`);
    }
    if (file.size > MAX_FILE_SIZE_BYTES) {
      throw new Error(
        `The file "${file.originalname}" exceeds the 15 MB per-file limit.`
      );
    }
    totalSize += file.size;
  }

  if (totalSize > MAX_TOTAL_UPLOAD_BYTES) {
    throw new Error('Total upload size exceeds the 40 MB batch limit. Please upload fewer or smaller files.');
  }
}

export async function extractFilePayload(file: Express.Multer.File): Promise<ExtractedFilePayload> {
  const filename = path.basename(file.originalname || 'uploaded-file');
  const ext = path.extname(filename).toLowerCase();

  if (ext === '.pdf') {
    const header = file.buffer.subarray(0, 5).toString('ascii');
    if (!header.startsWith('%PDF')) {
      throw new Error(`"${filename}" does not appear to be a valid PDF document.`);
    }
    return {
      kind: 'multimodal',
      filename,
      size: file.size,
      ext,
      mediaType: 'document',
      mimeType: 'application/pdf',
      base64Data: file.buffer.toString('base64'),
    };
  }

  if (ext === '.jpg' || ext === '.jpeg' || ext === '.png') {
    const mimeType = ext === '.png' ? 'image/png' : 'image/jpeg';
    return {
      kind: 'multimodal',
      filename,
      size: file.size,
      ext,
      mediaType: 'image',
      mimeType,
      base64Data: file.buffer.toString('base64'),
    };
  }

  if (ext === '.txt') {
    const textContent = file.buffer.toString('utf8').replace(/\0/g, '').trim();
    if (!textContent) {
      throw new Error(`"${filename}" contains no readable text.`);
    }
    return {
      kind: 'text',
      filename,
      size: file.size,
      ext,
      textContent,
    };
  }

  if (ext === '.docx') {
    try {
      const [htmlResult, textResult] = await Promise.all([
        mammoth.convertToHtml({ buffer: file.buffer }),
        mammoth.extractRawText({ buffer: file.buffer }),
      ]);
      const rawText = (textResult.value || '').trim();
      const htmlText = (htmlResult.value || '').trim();
      if (!rawText && !htmlText) {
        throw new Error(`"${filename}" contains no extractable text or tables.`);
      }
      // Prefer structured HTML when tables exist so Word table columns stay aligned
      const hasTables = htmlText.includes('<table');
      const combined = hasTables
        ? `HTML Structure (preserving tables):\n${htmlText}\n\nPlain Text:\n${rawText}`
        : rawText;
      return {
        kind: 'text',
        filename,
        size: file.size,
        ext,
        textContent: combined,
      };
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Unknown error';
      throw new Error(`Could not read DOCX file "${filename}": ${msg}`);
    }
  }

  if (ext === '.csv') {
    const csvString = file.buffer.toString('utf8').replace(/^\uFEFF/, '').trim();
    if (!csvString) {
      throw new Error(`CSV file "${filename}" is empty.`);
    }
    const parsed = Papa.parse<string[]>(csvString, {
      header: false,
      skipEmptyLines: 'greedy',
    });
    if (parsed.errors.length > 0 && parsed.data.length === 0) {
      throw new Error(`Could not parse CSV file "${filename}": ${parsed.errors[0].message}`);
    }
    const nonEmptyRows = parsed.data.filter((row) =>
      row.some((cell) => cell !== undefined && cell !== null && String(cell).trim() !== '')
    );
    if (nonEmptyRows.length === 0) {
      throw new Error(`CSV file "${filename}" has no data rows.`);
    }
    const rawHeaders = nonEmptyRows[0].map((h, i) => {
      const trimmed = String(h ?? '').trim();
      return trimmed || `Column ${i + 1}`;
    });
    const dataRows = nonEmptyRows.slice(1).map((r) =>
      rawHeaders.map((_, i) => normalizeCellForPreview(r[i]))
    );
    const sheets: ParsedSpreadsheetSheet[] = [
      {
        sheetName: path.basename(filename, ext).slice(0, 31) || 'Sheet1',
        headers: rawHeaders,
        rows: dataRows,
      },
    ];
    return {
      kind: 'spreadsheet',
      filename,
      size: file.size,
      ext,
      sheets,
      previewText: buildSpreadsheetPreview(filename, sheets),
    };
  }

  if (ext === '.xlsx' || ext === '.xls') {
    try {
      const wb = XLSX.read(file.buffer, { type: 'buffer', cellDates: true });
      if (!wb.SheetNames || wb.SheetNames.length === 0) {
        throw new Error(`Spreadsheet "${filename}" contains no worksheets.`);
      }
      const sheets: ParsedSpreadsheetSheet[] = [];
      for (const sheetName of wb.SheetNames) {
        const ws = wb.Sheets[sheetName];
        if (!ws) continue;
        const aoa = XLSX.utils.sheet_to_json<Array<unknown>>(ws, {
          header: 1,
          defval: null,
          blankrows: false,
        });
        const nonEmpty = aoa.filter(
          (row) => Array.isArray(row) && row.some((c) => c !== null && c !== undefined && String(c).trim() !== '')
        );
        if (nonEmpty.length === 0) continue;

        // Find the first row that looks like a header (has at least 1 non-empty cell)
        const maxCols = Math.max(...nonEmpty.map((r) => r.length));
        const headerRow = nonEmpty[0];
        const headers = Array.from({ length: maxCols }, (_, i) => {
          const val = headerRow[i];
          const s = val !== null && val !== undefined ? String(val).trim() : '';
          return s || `Column ${i + 1}`;
        });
        const rows = nonEmpty.slice(1).map((r) =>
          Array.from({ length: maxCols }, (_, i) => normalizeCellForPreview(r[i]))
        );
        sheets.push({
          sheetName,
          headers,
          rows,
        });
      }
      if (sheets.length === 0) {
        throw new Error(`Spreadsheet "${filename}" has no populated worksheets.`);
      }
      return {
        kind: 'spreadsheet',
        filename,
        size: file.size,
        ext,
        sheets,
        previewText: buildSpreadsheetPreview(filename, sheets),
      };
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Unknown error';
      if (msg.includes('contains no') || msg.includes('has no populated')) {
        throw err;
      }
      throw new Error(`Could not read spreadsheet "${filename}": ${msg}`);
    }
  }

  throw new Error(`Unsupported file format: ${ext}`);
}

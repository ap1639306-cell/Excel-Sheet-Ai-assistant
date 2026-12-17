import ExcelJS from 'exceljs';
import Papa from 'papaparse';
import type { CellValue, SheetColumn, SheetData, StructuredWorkbook } from '../src/types/workbook.ts';

function parseDateForExcel(value: CellValue): Date | null {
  if (typeof value !== 'string') return null;
  const s = value.trim();
  const dmy = s.match(/^(\d{2})-(\d{2})-(\d{4})$/);
  if (dmy) {
    const day = Number(dmy[1]);
    const month = Number(dmy[2]);
    const year = Number(dmy[3]);
    const date = new Date(Date.UTC(year, month - 1, day));
    if (
      !Number.isNaN(date.getTime()) &&
      date.getUTCFullYear() === year &&
      date.getUTCMonth() === month - 1 &&
      date.getUTCDate() === day
    ) {
      return date;
    }
  }
  const ymd = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (ymd) {
    const year = Number(ymd[1]);
    const month = Number(ymd[2]);
    const day = Number(ymd[3]);
    const date = new Date(Date.UTC(year, month - 1, day));
    if (!Number.isNaN(date.getTime())) return date;
  }
  return null;
}

function getNumberFormat(col: SheetColumn, rows: Array<Record<string, CellValue>>): string | undefined {
  if (col.type === 'date') {
    return 'dd-mm-yyyy';
  }
  if (col.type === 'currency') {
    const sym = (col.currencySymbol || '$').replace(/"/g, '');
    const hasDecimals = rows.some((r) => {
      const v = r[col.key];
      return typeof v === 'number' && !Number.isInteger(v);
    });
    return hasDecimals ? `"${sym}"#,##0.00` : `"${sym}"#,##0`;
  }
  if (col.type === 'number') {
    const hasDecimals = rows.some((r) => {
      const v = r[col.key];
      return typeof v === 'number' && !Number.isInteger(v);
    });
    return hasDecimals ? '#,##0.00' : '#,##0';
  }
  return undefined;
}

function sanitizeWorksheetTabName(name: string, used: Set<string>): string {
  let clean = (name || 'Sheet')
    .replace(/[\\/*?:[\]]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, 31)
    .trim();
  if (!clean) clean = 'Sheet';

  let candidate = clean;
  let n = 2;
  while (used.has(candidate.toLowerCase())) {
    const suffix = ` ${n++}`;
    candidate = `${clean.slice(0, 31 - suffix.length).trim()}${suffix}`;
  }
  used.add(candidate.toLowerCase());
  return candidate;
}

export async function generateExcelBuffer(workbookData: StructuredWorkbook): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Sheet Genius AI';
  wb.created = new Date();
  wb.modified = new Date();
  wb.title = workbookData.workbookName;
  wb.subject = workbookData.isSampleData
    ? `${workbookData.detectedDataType} (Sample / Fictional Data)`
    : workbookData.detectedDataType;

  const usedNames = new Set<string>();

  for (const sheet of workbookData.sheets) {
    if (!sheet.columns || sheet.columns.length === 0) continue;

    const tabName = sanitizeWorksheetTabName(sheet.name, usedNames);
    const ws = wb.addWorksheet(tabName, {
      views: [{ state: 'frozen', ySplit: 1 }],
    });

    const colWidths = sheet.columns.map((c) => Math.max(12, c.header.length + 5));
    const numFormats = sheet.columns.map((c) => getNumberFormat(c, sheet.rows));

    // Header Row (Row 1)
    const headerRow = ws.addRow(sheet.columns.map((c) => c.header));
    headerRow.height = 28;
    headerRow.eachCell((cell) => {
      cell.font = {
        name: 'Calibri',
        size: 11,
        bold: true,
        color: { argb: 'FFFFFFFF' },
      };
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF0F172A' },
      };
      cell.alignment = {
        vertical: 'middle',
        horizontal: 'left',
        wrapText: true,
      };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FF0F172A' } },
        bottom: { style: 'medium', color: { argb: 'FF0D9488' } },
        left: { style: 'thin', color: { argb: 'FF334155' } },
        right: { style: 'thin', color: { argb: 'FF334155' } },
      };
    });

    // Data Rows
    sheet.rows.forEach((rowObj, rowIndex) => {
      const rowValues = sheet.columns.map((col, colIdx) => {
        const raw = rowObj[col.key];
        if (raw === null || raw === undefined || raw === '') return null;

        if (col.type === 'date') {
          const parsedDate = parseDateForExcel(raw);
          if (parsedDate) {
            colWidths[colIdx] = Math.max(colWidths[colIdx], 14);
            return parsedDate;
          }
        }

        if (col.type === 'number' || col.type === 'currency') {
          if (typeof raw === 'number' && Number.isFinite(raw)) {
            const len = raw.toLocaleString('en-US').length + 4;
            colWidths[colIdx] = Math.max(colWidths[colIdx], len);
            return raw;
          }
        }

        const strVal = String(raw);
        colWidths[colIdx] = Math.max(colWidths[colIdx], Math.min(48, strVal.length + 4));
        return strVal;
      });

      const excelRow = ws.addRow(rowValues);
      let maxLines = 1;

      excelRow.eachCell({ includeEmpty: true }, (cell, colNumber) => {
        const colIdx = colNumber - 1;
        const col = sheet.columns[colIdx];
        if (!col) return;

        const isZebra = rowIndex % 2 === 1;
        const isMissing =
          cell.value === null ||
          cell.value === undefined ||
          String(cell.value).trim() === '' ||
          String(cell.value).trim().toLowerCase() === 'not provided';

        cell.font = {
          name: 'Calibri',
          size: 11,
          italic: isMissing && cell.value !== null,
          color: { argb: isMissing ? 'FF64748B' : 'FF0F172A' },
        };

        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: isZebra ? 'FFF8FAFC' : 'FFFFFFFF' },
        };

        cell.border = {
          top: { style: 'thin', color: { argb: 'FFE2E8F0' } },
          bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
          left: { style: 'thin', color: { argb: 'FFE2E8F0' } },
          right: { style: 'thin', color: { argb: 'FFE2E8F0' } },
        };

        const isNumeric = (col.type === 'number' || col.type === 'currency') && typeof cell.value === 'number';
        cell.alignment = {
          vertical: 'middle',
          horizontal: isNumeric ? 'right' : col.type === 'date' ? 'center' : 'left',
          wrapText: true,
        };

        if (numFormats[colIdx] && (isNumeric || cell.value instanceof Date)) {
          cell.numFmt = numFormats[colIdx];
        }

        if (typeof cell.value === 'string' && cell.value.length > 42) {
          const estimatedLines = Math.ceil(cell.value.length / 42);
          maxLines = Math.max(maxLines, Math.min(5, estimatedLines));
        }
      });

      excelRow.height = Math.max(22, maxLines * 16 + 6);
    });

    // Apply calculated column widths
    sheet.columns.forEach((_, idx) => {
      const column = ws.getColumn(idx + 1);
      column.width = Math.min(50, Math.max(12, colWidths[idx]));
    });

    // Enable AutoFilter across header columns
    if (sheet.columns.length > 0) {
      ws.autoFilter = {
        from: { row: 1, column: 1 },
        to: { row: 1, column: sheet.columns.length },
      };
    }
  }

  // Add a clean metadata sheet if this is Sample / Fictional Data so it is explicitly labeled inside the file
  if (workbookData.isSampleData) {
    const infoName = sanitizeWorksheetTabName('Sample Data Notice', usedNames);
    const infoWs = wb.addWorksheet(infoName);
    infoWs.addRow(['Notice', 'Details']);
    infoWs.addRow(['Dataset Classification', 'Sample / Fictional Data generated for testing and demonstration']);
    infoWs.addRow(['Workbook Title', workbookData.workbookName]);
    infoWs.addRow(['Category', workbookData.detectedDataType]);
    infoWs.addRow(['Generated By', 'Sheet Genius AI']);
    infoWs.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
    infoWs.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F172A' } };
    infoWs.getColumn(1).width = 24;
    infoWs.getColumn(2).width = 64;
  }

  const arrayBuffer = await wb.xlsx.writeBuffer();
  return Buffer.from(arrayBuffer);
}

export function generateCsvString(sheet: SheetData): string {
  const headers = sheet.columns.map((c) => c.header);
  const rows = sheet.rows.map((r) =>
    sheet.columns.map((c) => {
      const v = r[c.key];
      return v === null || v === undefined ? '' : String(v);
    })
  );
  return Papa.unparse({
    fields: headers,
    data: rows,
  });
}

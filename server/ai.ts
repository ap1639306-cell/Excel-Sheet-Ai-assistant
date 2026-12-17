import { GoogleGenAI } from '@google/genai';
import crypto from 'node:crypto';
import type {
  CellValue,
  ColumnDataType,
  ParsedSpreadsheetSheet,
  QualityWarning,
  SampleGenerationRequest,
  SheetColumn,
  SheetData,
  StructuredWorkbook,
} from '../src/types/workbook.ts';
import type { ExtractedFilePayload } from './parsers.ts';

const MODEL_ID = 'gemini-4-hydrogen';

function getAiClient(): GoogleGenAI {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey || !apiKey.trim()) {
    throw new Error(
      'GEMINI_API_KEY is not configured on the server. Please add your Gemini API key in Settings > Secrets.'
    );
  }
  return new GoogleGenAI({
    apiKey,
    httpOptions: { headers: { 'User-Agent': 'aistudio-build' } },
  });
}

interface RawAiColumn {
  header: string;
  type: ColumnDataType;
  currencySymbol?: string;
}

interface RawAiSheet {
  name: string;
  category: string;
  description?: string;
  columns: RawAiColumn[];
  rows: string[][];
}

interface RawAiResponse {
  workbookName: string;
  detectedDataType: string;
  summary: string;
  warnings: Array<{
    severity: 'info' | 'warning';
    sheetName?: string;
    message: string;
    details?: string;
  }>;
  sheets: RawAiSheet[];
}

const WORKBOOK_RESPONSE_SCHEMA = {
  type: 'object',
  properties: {
    workbookName: {
      type: 'string',
      description: 'Clean, descriptive filename-friendly title without .xlsx extension.',
    },
    detectedDataType: {
      type: 'string',
      description: 'Short label describing the type and purpose of the data (e.g., Purchase Invoices, Employee Salary Records).',
    },
    summary: {
      type: 'string',
      description: '1-2 sentence plain-language summary of what was extracted or generated and how sheets are organized.',
    },
    warnings: {
      type: 'array',
      items: {
        type: 'object',
        properties: {
          severity: { type: 'string', enum: ['info', 'warning'] },
          sheetName: { type: 'string' },
          message: { type: 'string' },
          details: { type: 'string' },
        },
        required: ['severity', 'message'],
      },
    },
    sheets: {
      type: 'array',
      items: {
        type: 'object',
        properties: {
          name: {
            type: 'string',
            description: 'Concise Excel worksheet tab name, max 31 characters, no special characters \\ / * ? : [ ].',
          },
          category: { type: 'string' },
          description: { type: 'string' },
          columns: {
            type: 'array',
            items: {
              type: 'object',
              properties: {
                header: { type: 'string' },
                type: {
                  type: 'string',
                  enum: ['text', 'number', 'currency', 'date', 'boolean'],
                },
                currencySymbol: {
                  type: 'string',
                  description: 'Currency symbol such as ₹, $, €, £ if type is currency, otherwise empty string.',
                },
              },
              required: ['header', 'type'],
            },
          },
          rows: {
            type: 'array',
            description: 'Array of rows; each row is an array of string cell values matching columns length in exact order.',
            items: {
              type: 'array',
              items: { type: 'string' },
            },
          },
        },
        required: ['name', 'category', 'columns', 'rows'],
      },
    },
  },
  required: ['workbookName', 'detectedDataType', 'summary', 'warnings', 'sheets'],
};

function sanitizeSheetName(raw: string, usedNames: Set<string>): string {
  let cleaned = (raw || 'Sheet')
    .replace(/[\\/*?:[\]]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!cleaned) cleaned = 'Sheet';
  cleaned = cleaned.slice(0, 31).trim();

  let candidate = cleaned;
  let counter = 2;
  while (usedNames.has(candidate.toLowerCase())) {
    const suffix = ` ${counter}`;
    candidate = `${cleaned.slice(0, 31 - suffix.length).trim()}${suffix}`;
    counter += 1;
  }
  usedNames.add(candidate.toLowerCase());
  return candidate;
}

function parseNumericValue(raw: string): number | null {
  const cleaned = raw
    .replace(/[₹$€£¥,\s]/g, '')
    .replace(/^(INR|USD|EUR|GBP)/i, '')
    .trim();
  if (!cleaned) return null;
  const num = Number(cleaned);
  return Number.isFinite(num) ? num : null;
}

function parseBooleanValue(raw: string): boolean | string {
  const lower = raw.trim().toLowerCase();
  if (['true', 'yes', 'y', '1'].includes(lower)) return true;
  if (['false', 'no', 'n', '0'].includes(lower)) return false;
  return raw.trim();
}

function normalizeDateString(raw: string): string {
  const s = raw.trim();
  if (!s) return '';
  // Match DD-MM-YYYY or DD/MM/YYYY
  const dmy = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
  if (dmy) {
    const [, d, m, y] = dmy;
    return `${d.padStart(2, '0')}-${m.padStart(2, '0')}-${y}`;
  }
  // Match YYYY-MM-DD -> DD-MM-YYYY
  const ymd = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
  if (ymd) {
    const [, y, m, d] = ymd;
    return `${d.padStart(2, '0')}-${m.padStart(2, '0')}-${y}`;
  }
  // Attempt JS Date parse for natural language dates ("12 December 2026")
  const parsed = new Date(s);
  if (!Number.isNaN(parsed.getTime()) && /\d{4}/.test(s)) {
    const dd = String(parsed.getDate()).padStart(2, '0');
    const mm = String(parsed.getMonth() + 1).padStart(2, '0');
    const yyyy = parsed.getFullYear();
    return `${dd}-${mm}-${yyyy}`;
  }
  return s;
}

function coerceCellValue(rawVal: unknown, col: SheetColumn): CellValue {
  if (rawVal === null || rawVal === undefined) return '';
  const str = String(rawVal).trim();
  if (!str) return '';
  if (/^(not provided|n\/a|null|undefined|-)$/i.test(str)) {
    return str.toLowerCase() === 'null' || str.toLowerCase() === 'undefined' ? '' : str;
  }

  if (col.type === 'number' || col.type === 'currency') {
    const num = parseNumericValue(str);
    return num !== null ? num : str;
  }
  if (col.type === 'boolean') {
    return parseBooleanValue(str);
  }
  if (col.type === 'date') {
    return normalizeDateString(str);
  }
  return str;
}

function isMissingCell(val: CellValue): boolean {
  if (val === null || val === undefined) return true;
  if (typeof val === 'string') {
    const t = val.trim().toLowerCase();
    return t === '' || t === 'not provided' || t === 'n/a';
  }
  return false;
}

export function normalizeWorkbook(
  raw: RawAiResponse,
  options: { workbookNameOverride?: string; isSampleData: boolean }
): StructuredWorkbook {
  const usedSheetNames = new Set<string>();
  const warnings: QualityWarning[] = Array.isArray(raw.warnings)
    ? raw.warnings.map((w) => ({
        severity: w.severity === 'warning' ? 'warning' : 'info',
        sheetName: w.sheetName,
        message: w.message,
        details: w.details,
      }))
    : [];

  let totalDuplicates = 0;
  let totalMissing = 0;

  const sheets: SheetData[] = (raw.sheets || [])
    .filter((s) => Array.isArray(s.columns) && s.columns.length > 0)
    .map((rawSheet, sheetIdx) => {
      const sheetName = sanitizeSheetName(rawSheet.name || `Sheet ${sheetIdx + 1}`, usedSheetNames);
      const seenKeys = new Set<string>();
      const columns: SheetColumn[] = rawSheet.columns.map((c, colIdx) => {
        let baseKey = (c.header || `col_${colIdx + 1}`)
          .toLowerCase()
          .replace(/[^a-z0-9]+/g, '_')
          .replace(/^_+|_+$/g, '');
        if (!baseKey) baseKey = `col_${colIdx + 1}`;
        let key = baseKey;
        let kCounter = 2;
        while (seenKeys.has(key)) {
          key = `${baseKey}_${kCounter++}`;
        }
        seenKeys.add(key);

        const validType: ColumnDataType = ['text', 'number', 'currency', 'date', 'boolean'].includes(
          c.type
        )
          ? c.type
          : 'text';

        return {
          key,
          header: (c.header || `Column ${colIdx + 1}`).trim(),
          type: validType,
          currencySymbol: validType === 'currency' ? (c.currencySymbol || '').trim() : undefined,
        };
      });

      const rowFingerprints = new Map<string, number>();
      const duplicateRowIndices: number[] = [];
      let sheetMissingCount = 0;

      const rows = (rawSheet.rows || []).map((rawRow, rowIdx) => {
        const record: Record<string, CellValue> = {};
        const fingerprintParts: string[] = [];

        columns.forEach((col, colIdx) => {
          const rawCell = Array.isArray(rawRow) ? rawRow[colIdx] : '';
          const coerced = coerceCellValue(rawCell, col);
          record[col.key] = coerced;

          if (isMissingCell(coerced)) {
            sheetMissingCount += 1;
          }
          fingerprintParts.push(String(coerced ?? '').trim().toLowerCase());
        });

        const fp = fingerprintParts.join('|');
        const hasAnyContent = fingerprintParts.some((p) => p !== '' && p !== 'not provided');
        if (hasAnyContent) {
          if (rowFingerprints.has(fp)) {
            duplicateRowIndices.push(rowIdx);
          } else {
            rowFingerprints.set(fp, rowIdx);
          }
        }

        return record;
      });

      totalMissing += sheetMissingCount;
      totalDuplicates += duplicateRowIndices.length;

      if (duplicateRowIndices.length > 0 && !warnings.some((w) => w.message.toLowerCase().includes('duplicate'))) {
        warnings.push({
          severity: 'warning',
          sheetName,
          message: `${duplicateRowIndices.length} potential duplicate row${duplicateRowIndices.length > 1 ? 's' : ''} detected in "${sheetName}".`,
          details: 'Highlighted in the preview so you can inspect or remove them before downloading.',
        });
      }

      if (sheetMissingCount > 0 && !warnings.some((w) => w.message.toLowerCase().includes('missing'))) {
        warnings.push({
          severity: 'info',
          sheetName,
          message: `${sheetMissingCount} missing value${sheetMissingCount > 1 ? 's' : ''} detected in "${sheetName}".`,
          details: 'Unprovided fields were left blank or marked "Not Provided" without inventing data.',
        });
      }

      return {
        id: crypto.randomUUID(),
        name: sheetName,
        category: rawSheet.category || 'Extracted Data',
        description: rawSheet.description || undefined,
        columns,
        rows,
        duplicateRowIndices,
        missingCellCount: sheetMissingCount,
      };
    });

  if (sheets.length === 0) {
    throw new Error(
      'No structured tabular data could be extracted from the provided input. Please verify the content and try again.'
    );
  }

  const nonEmptySheets = sheets.filter((s) => s.rows.length > 0);
  if (nonEmptySheets.length === 0) {
    throw new Error(
      'The AI identified column headings, but no data rows could be extracted. Please provide more complete records.'
    );
  }

  const cleanWorkbookName =
    (options.workbookNameOverride || raw.workbookName || 'Sheet_Genius_Workbook')
      .replace(/\.xlsx$/i, '')
      .replace(/[\\/*?:"<>|]/g, '_')
      .trim() || 'Sheet_Genius_Workbook';

  return {
    workbookName: cleanWorkbookName,
    detectedDataType: raw.detectedDataType || 'Structured Spreadsheet',
    isSampleData: options.isSampleData,
    summary: raw.summary || 'Structured workbook generated by Sheet Genius AI.',
    warnings,
    duplicateRowsDetected: totalDuplicates,
    missingValuesDetected: totalMissing,
    sheets,
  };
}

function mapGeminiApiError(err: unknown): Error {
  const message = err instanceof Error ? err.message : String(err);
  if (message.includes('PERMISSION_DENIED') || message.includes('API_KEY_INVALID') || message.includes('401') || message.includes('403')) {
    return new Error(
      'Gemini API authentication failed. Please verify your GEMINI_API_KEY in Settings > Secrets.'
    );
  }
  if (message.includes('RESOURCE_EXHAUSTED') || message.includes('429')) {
    return new Error(
      'Gemini API rate limit or quota exceeded. Please wait a moment or select a billing-enabled API key in Settings > Secrets.'
    );
  }
  if (message.includes('NOT_FOUND') || message.includes('404')) {
    return new Error(
      `Configured AI model (${MODEL_ID}) was not found or is unavailable for your API key.`
    );
  }
  return err instanceof Error ? err : new Error(message);
}

const FALLBACK_MODEL_ID = 'gemini-3.5-flash-lite';

async function callGeminiStructured<T>(
  input: string | Array<Record<string, unknown>>,
  systemInstruction: string,
  schema: Record<string, unknown>,
  thinkingLevel: 'low' | 'medium' | 'high' = 'medium'
): Promise<T> {
  const ai = getAiClient();
  const modelsToTry: Array<{ model: string; useThinkingConfig: boolean }> = [
    { model: MODEL_ID, useThinkingConfig: true },
    { model: FALLBACK_MODEL_ID, useThinkingConfig: false },
  ];
  let lastError: unknown;

  for (const candidate of modelsToTry) {
    const maxAttempts = 2;
    for (let attempt = 1; attempt <= maxAttempts; attempt++) {
      try {
        const interaction = await ai.interactions.create({
          model: candidate.model,
          input: input as never,
          system_instruction: systemInstruction,
          ...(candidate.useThinkingConfig
            ? { generation_config: { thinking_level: thinkingLevel } }
            : {}),
          response_format: {
            type: 'text',
            mime_type: 'application/json',
            schema,
          },
          store: false,
        });

        const rawText = interaction.output_text?.trim();
        if (!rawText) {
          throw new Error('The AI engine returned an empty response. Please try again.');
        }
        return JSON.parse(rawText) as T;
      } catch (err) {
        lastError = err;
        const msg = err instanceof Error ? err.message : String(err);
        const isQuota = msg.includes('429') || msg.includes('RESOURCE_EXHAUSTED');
        const isDailyQuota = isQuota && /per day|daily/i.test(msg);
        const isTransient =
          isQuota ||
          msg.includes('500') ||
          msg.includes('503') ||
          msg.includes('ECONNRESET') ||
          msg.includes('fetch failed');

        // If daily quota is exhausted on primary model, immediately try fallback model
        if (isDailyQuota) {
          break;
        }
        if (isTransient && attempt < maxAttempts) {
          await new Promise((r) => setTimeout(r, 700 * attempt));
          continue;
        }
        if (isQuota) {
          break;
        }
        throw mapGeminiApiError(err);
      }
    }
  }

  throw mapGeminiApiError(lastError);
}

const EXTRACTION_SYSTEM_INSTRUCTION = `You are Sheet Genius AI, an expert data extraction and spreadsheet structuring engine.

Your job is to convert uploaded documents, scanned images, existing spreadsheets, or unstructured written/pasted text into clean, accurate, well-organized multi-sheet Excel data.

STRICT RULES:
1. Understand the meaning and structure of all inputs. Never dump raw paragraphs into single cells.
2. Identify every distinct record and extract all relevant fields (names, products, quantities, prices/amounts, suppliers, customers, dates, invoice/ID numbers, departments, designations, emails, locations, statuses, etc.).
3. Choose clear, professional Title Case column headings.
4. Standardize formats cleanly:
   - Dates: DD-MM-YYYY (e.g. "12-12-2026"). If only month/year exists, preserve it clearly.
   - Numbers & Currency: Extract numeric values cleanly (e.g., "2500", "24000.50") without text words like "rupees" inside numeric cells. Put the currency symbol ("₹", "$", "€", "£") in the column's currencySymbol field.
   - Text: Clean whitespace and consistent capitalization.
5. NEVER INVENT MISSING DATA: If a field value is missing in the input, use an empty string "" (or "Not Provided" when explicitly appropriate) and report it in warnings. Never fabricate amounts, dates, IDs, or names.
6. DUPLICATES & QUALITY: If you detect duplicate or near-duplicate records, keep them faithfully (do not silently drop user data unless clearly instructed) and add a clear warning explaining which records appear duplicated. If the input is ambiguous, incomplete, or unreadable, add a warning explaining the issue.
7. MULTIPLE WORKSHEETS: If the input contains genuinely different datasets or categories (e.g., Employee Records AND Department Expenses, or Invoices AND Inventory), create separate worksheets for each category. Only add a "Summary" worksheet when numeric totals/aggregations are genuinely supported by the extracted data and useful to the user. Never mix unrelated datasets into one sheet.
8. ROW ALIGNMENT: Every row in a sheet's "rows" array MUST be an array of strings with the exact same length and order as that sheet's "columns" array.`;

export async function processUnstructuredText(params: {
  text: string;
  workbookName?: string;
  guidance?: string;
}): Promise<StructuredWorkbook> {
  const trimmed = (params.text || '').trim();
  if (trimmed.length < 5) {
    throw new Error('Please enter or paste meaningful text data before processing.');
  }

  const promptParts = [
    'Analyze the following written/pasted data and convert it into a structured Excel workbook JSON.',
  ];
  if (params.guidance?.trim()) {
    promptParts.push(`User instructions: ${params.guidance.trim()}`);
  }
  if (params.workbookName?.trim()) {
    promptParts.push(`Preferred workbook name: ${params.workbookName.trim()}`);
  }
  promptParts.push(`\n--- INPUT DATA ---\n${trimmed}`);

  const raw = await callGeminiStructured<RawAiResponse>(
    promptParts.join('\n'),
    EXTRACTION_SYSTEM_INSTRUCTION,
    WORKBOOK_RESPONSE_SCHEMA,
    'medium'
  );

  return normalizeWorkbook(raw, {
    workbookNameOverride: params.workbookName,
    isSampleData: false,
  });
}

interface SpreadsheetSchemaMappingResponse {
  workbookName: string;
  detectedDataType: string;
  summary: string;
  warnings: Array<{ severity: 'info' | 'warning'; sheetName?: string; message: string; details?: string }>;
  mappedSheets: Array<{
    sourceIndex: number;
    targetSheetName: string;
    category: string;
    columns: Array<{
      sourceColIndex: number;
      header: string;
      type: ColumnDataType;
      currencySymbol?: string;
    }>;
  }>;
}

const SPREADSHEET_MAPPING_SCHEMA = {
  type: 'object',
  properties: {
    workbookName: { type: 'string' },
    detectedDataType: { type: 'string' },
    summary: { type: 'string' },
    warnings: {
      type: 'array',
      items: {
        type: 'object',
        properties: {
          severity: { type: 'string', enum: ['info', 'warning'] },
          sheetName: { type: 'string' },
          message: { type: 'string' },
          details: { type: 'string' },
        },
        required: ['severity', 'message'],
      },
    },
    mappedSheets: {
      type: 'array',
      items: {
        type: 'object',
        properties: {
          sourceIndex: { type: 'integer' },
          targetSheetName: { type: 'string' },
          category: { type: 'string' },
          columns: {
            type: 'array',
            items: {
              type: 'object',
              properties: {
                sourceColIndex: { type: 'integer' },
                header: { type: 'string' },
                type: { type: 'string', enum: ['text', 'number', 'currency', 'date', 'boolean'] },
                currencySymbol: { type: 'string' },
              },
              required: ['sourceColIndex', 'header', 'type'],
            },
          },
        },
        required: ['sourceIndex', 'targetSheetName', 'category', 'columns'],
      },
    },
  },
  required: ['workbookName', 'detectedDataType', 'summary', 'warnings', 'mappedSheets'],
};

async function processLargeSpreadsheetsPreservingRows(
  spreadsheetPayloads: Array<Extract<ExtractedFilePayload, { kind: 'spreadsheet' }>>,
  params: { workbookName?: string; guidance?: string }
): Promise<StructuredWorkbook> {
  const flattenedSources: Array<{ filename: string; sheet: ParsedSpreadsheetSheet }> = [];
  for (const p of spreadsheetPayloads) {
    for (const s of p.sheets) {
      flattenedSources.push({ filename: p.filename, sheet: s });
    }
  }

  const promptText = [
    'Analyze these uploaded Excel/CSV tables. For each source sheet (indexed 0..N-1), define clean standardized column headings, accurate data types, and currency symbols so all existing rows can be preserved without losing data.',
    params.guidance?.trim() ? `User instructions: ${params.guidance.trim()}` : '',
    ...flattenedSources.map((src, idx) => {
      const sample = src.sheet.rows.slice(0, 25);
      return [
        `\n[Source Index ${idx}] File: ${src.filename} | Sheet: ${src.sheet.sheetName} | Total Rows: ${src.sheet.rows.length}`,
        `Headers: ${src.sheet.headers.map((h, ci) => `${ci}:${h}`).join(' | ')}`,
        ...sample.map((r, ri) => `Row ${ri + 1}: ${r.map((c) => (c ?? '')).join(' | ')}`),
      ].join('\n');
    }),
  ]
    .filter(Boolean)
    .join('\n');

  const mapping = await callGeminiStructured<SpreadsheetSchemaMappingResponse>(
    promptText,
    'You are Sheet Genius AI. Map existing spreadsheet columns to clean, standardized Excel column definitions while preserving every column and row.',
    SPREADSHEET_MAPPING_SCHEMA,
    'low'
  );

  const rawSheets: RawAiSheet[] = mapping.mappedSheets.map((ms) => {
    const src = flattenedSources[ms.sourceIndex] || flattenedSources[0];
    const cols = ms.columns.length > 0
      ? ms.columns
      : src.sheet.headers.map((h, i) => ({
          sourceColIndex: i,
          header: h,
          type: 'text' as ColumnDataType,
          currencySymbol: '',
        }));

    return {
      name: ms.targetSheetName || src.sheet.sheetName,
      category: ms.category || 'Imported Table',
      columns: cols.map((c) => ({
        header: c.header,
        type: c.type,
        currencySymbol: c.currencySymbol,
      })),
      rows: src.sheet.rows.map((r) =>
        cols.map((c) => {
          const val = r[c.sourceColIndex];
          return val === null || val === undefined ? '' : String(val);
        })
      ),
    };
  });

  return normalizeWorkbook(
    {
      workbookName: mapping.workbookName,
      detectedDataType: mapping.detectedDataType,
      summary: mapping.summary,
      warnings: mapping.warnings || [],
      sheets: rawSheets,
    },
    { workbookNameOverride: params.workbookName, isSampleData: false }
  );
}

export async function processUploadedFiles(params: {
  payloads: ExtractedFilePayload[];
  workbookName?: string;
  guidance?: string;
}): Promise<StructuredWorkbook> {
  const { payloads } = params;
  if (!payloads.length) {
    throw new Error('No valid files were provided for processing.');
  }

  // If all files are spreadsheets and total row count is large (> 120), use lossless schema mapping
  const allSpreadsheets = payloads.every((p) => p.kind === 'spreadsheet');
  if (allSpreadsheets) {
    const spreadPayloads = payloads as Array<Extract<ExtractedFilePayload, { kind: 'spreadsheet' }>>;
    const totalRows = spreadPayloads.reduce(
      (acc, f) => acc + f.sheets.reduce((sAcc, s) => sAcc + s.rows.length, 0),
      0
    );
    if (totalRows > 120) {
      return processLargeSpreadsheetsPreservingRows(spreadPayloads, params);
    }
  }

  const contentBlocks: Array<Record<string, unknown>> = [];
  const textSections: string[] = [
    `Process the ${payloads.length} uploaded file(s) and extract all structured data into organized Excel worksheets.`,
    'If different files or sections belong to distinct categories (e.g., employees vs. invoices vs. expenses), place them on separate worksheets rather than mixing unrelated datasets.',
  ];

  if (params.workbookName?.trim()) {
    textSections.push(`Preferred workbook name: ${params.workbookName.trim()}`);
  }
  if (params.guidance?.trim()) {
    textSections.push(`User instructions: ${params.guidance.trim()}`);
  }

  for (const payload of payloads) {
    if (payload.kind === 'multimodal') {
      textSections.push(
        `Attached ${payload.mediaType}: "${payload.filename}" (${payload.mimeType}). Perform thorough OCR and structured extraction on every page/table/line item.`
      );
      contentBlocks.push({
        type: payload.mediaType,
        mime_type: payload.mimeType,
        data: payload.base64Data,
      });
    } else if (payload.kind === 'text') {
      textSections.push(`\n=== FILE: ${payload.filename} ===\n${payload.textContent.slice(0, 60000)}`);
    } else if (payload.kind === 'spreadsheet') {
      // Send full tabular rows (since <= 120 rows total)
      const fullRowsText = payload.sheets
        .map((s) => {
          const lines = [
            `Sheet "${s.sheetName}":`,
            `Headers: ${s.headers.join(' | ')}`,
            ...s.rows.map((r, i) => `Row ${i + 1}: ${r.map((c) => (c ?? '')).join(' | ')}`),
          ];
          return lines.join('\n');
        })
        .join('\n\n');
      textSections.push(`\n=== SPREADSHEET FILE: ${payload.filename} ===\n${fullRowsText}`);
    }
  }

  contentBlocks.push({
    type: 'text',
    text: textSections.join('\n'),
  });

  const raw = await callGeminiStructured<RawAiResponse>(
    contentBlocks,
    EXTRACTION_SYSTEM_INSTRUCTION,
    WORKBOOK_RESPONSE_SCHEMA,
    'medium'
  );

  return normalizeWorkbook(raw, {
    workbookNameOverride: params.workbookName,
    isSampleData: false,
  });
}

const SAMPLE_GENERATION_SYSTEM_INSTRUCTION = `You are Sheet Genius AI, generating realistic, consistent FICTIONAL sample datasets for spreadsheet testing and demonstration.

STRICT RULES:
1. Generate 100% fictional names, companies, emails (e.g., @example.com or fictional corporate domains), addresses, and IDs. NEVER use real people's private information.
2. Generate unique sequential or structured IDs where appropriate (e.g., EMP-001, INV-1001, STU-2026-01, CUST-001).
3. Avoid duplicate records. Ensure realistic diversity across departments, products, cities, dates, and numeric values.
4. Maintain strict data types:
   - Dates: DD-MM-YYYY format.
   - Numbers & Currency: Plain numeric strings ("45000", "1299.50") with currencySymbol set on the column (e.g. "₹" or "$").
5. Every row array MUST have the exact same length and column order as "columns".
6. Label the workbook summary clearly as sample/fictional test data.`;

export async function generateSampleDataset(
  req: SampleGenerationRequest
): Promise<StructuredWorkbook> {
  const datasetName = (req.datasetName || `${req.category} Sample`).trim();
  const count = Math.max(1, Math.min(250, Math.floor(Number(req.recordCount) || 25)));
  const colHint = req.columnCount
    ? `Include exactly ${Math.max(3, Math.min(15, Math.floor(req.columnCount)))} well-chosen columns.`
    : 'Choose 6 to 9 comprehensive, realistic columns appropriate for this category.';

  // Chunk above 90 records to avoid output token truncation and guarantee exact record count
  const firstBatchCount = Math.min(count, 90);
  const firstPrompt = [
    `Generate a realistic fictional sample dataset:`,
    `- Dataset Name: ${datasetName}`,
    `- Category: ${req.category}`,
    `- Number of Records to generate in this batch: ${firstBatchCount} (Total target records: ${count})`,
    `- Columns: ${colHint}`,
    req.customInstructions?.trim() ? `- Custom Instructions: ${req.customInstructions.trim()}` : '',
    `Ensure every row has unique IDs starting from index 1 and zero duplicates. Output exact JSON matching the schema.`,
  ]
    .filter(Boolean)
    .join('\n');

  const firstRaw = await callGeminiStructured<RawAiResponse>(
    firstPrompt,
    SAMPLE_GENERATION_SYSTEM_INSTRUCTION,
    WORKBOOK_RESPONSE_SCHEMA,
    'low'
  );

  if (!firstRaw.sheets || firstRaw.sheets.length === 0) {
    throw new Error('Could not generate sample dataset. Please try again.');
  }

  const primarySheet = firstRaw.sheets[0];
  let accumulatedRows = [...(primarySheet.rows || [])];

  // Fetch additional batches if requested count > firstBatchCount
  let remaining = count - accumulatedRows.length;
  let batchNum = 2;
  while (remaining > 0 && batchNum <= 4) {
    const batchSize = Math.min(remaining, 90);
    const startIdx = accumulatedRows.length + 1;
    const continuationPrompt = [
      `Continue generating fictional sample records for the dataset "${datasetName}" (${req.category}).`,
      `Generate EXACTLY ${batchSize} MORE unique rows using these EXACT columns in the exact same order:`,
      JSON.stringify(primarySheet.columns),
      `Start record numbering / IDs from record #${startIdx} (e.g. if IDs were EMP-001..EMP-${String(startIdx - 1).padStart(3, '0')}, continue from ${startIdx}).`,
      `Do NOT repeat any names, emails, or IDs from previous rows. Last generated row was: ${JSON.stringify(accumulatedRows[accumulatedRows.length - 1] || [])}.`,
      req.customInstructions?.trim() ? `Custom Instructions: ${req.customInstructions.trim()}` : '',
    ]
      .filter(Boolean)
      .join('\n');

    const batchSchema = {
      type: 'object',
      properties: {
        rows: {
          type: 'array',
          items: { type: 'array', items: { type: 'string' } },
        },
      },
      required: ['rows'],
    };

    const batchResult = await callGeminiStructured<{ rows: string[][] }>(
      continuationPrompt,
      SAMPLE_GENERATION_SYSTEM_INSTRUCTION,
      batchSchema,
      'low'
    );

    if (!batchResult.rows || batchResult.rows.length === 0) break;
    accumulatedRows = accumulatedRows.concat(batchResult.rows);
    remaining = count - accumulatedRows.length;
    batchNum += 1;
  }

  // Trim to exact requested count if AI generated slightly more
  primarySheet.rows = accumulatedRows.slice(0, count);
  firstRaw.warnings = [
    {
      severity: 'info',
      sheetName: primarySheet.name,
      message: `Sample / Fictional Dataset (${primarySheet.rows.length} records generated).`,
      details: 'All names, IDs, emails, and figures in this workbook are fictional and intended for testing and demonstration.',
    },
    ...(firstRaw.warnings || []),
  ];

  return normalizeWorkbook(firstRaw, {
    workbookNameOverride: datasetName,
    isSampleData: true,
  });
}

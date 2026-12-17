import 'dotenv/config';
import express, { type NextFunction, type Request, type Response } from 'express';
import multer from 'multer';
import path from 'node:path';
import fs from 'node:fs';
import { fileURLToPath } from 'node:url';
import {
  extractFilePayload,
  MAX_FILE_SIZE_BYTES,
  validateUploadedFiles,
} from './server/parsers.ts';
import {
  generateSampleDataset,
  processUnstructuredText,
  processUploadedFiles,
} from './server/ai.ts';
import { generateCsvString, generateExcelBuffer } from './server/excel.ts';
import type { SampleGenerationRequest, SheetData, StructuredWorkbook } from './src/types/workbook.ts';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

export const app = express();

app.use(express.json({ limit: '25mb' }));

const upload = multer({
  storage: multer.memoryStorage(),
  limits: {
    fileSize: MAX_FILE_SIZE_BYTES,
    files: 10,
  },
});

function sanitizeDownloadFilename(raw: string, ext: string): string {
  const base = (raw || 'Sheet_Genius_Workbook')
    .replace(/\.(xlsx|csv)$/i, '')
    .replace(/[^a-zA-Z0-9 _-]/g, '_')
    .replace(/\s+/g, '_')
    .slice(0, 80)
    .trim();
  return `${base || 'Sheet_Genius_Workbook'}.${ext}`;
}

app.get('/api/health', (_req: Request, res: Response) => {
  res.json({
    ok: true,
    service: 'Sheet Genius AI',
    geminiConfigured: Boolean(process.env.GEMINI_API_KEY?.trim()),
  });
});

app.post('/api/process/text', async (req: Request, res: Response, next: NextFunction) => {
  try {
    const { text, workbookName, guidance } = req.body as {
      text?: string;
      workbookName?: string;
      guidance?: string;
    };

    if (typeof text !== 'string' || text.trim().length < 5) {
      res.status(400).json({
        error: 'Please write or paste at least a short sentence or record to structure.',
      });
      return;
    }

    const workbook = await processUnstructuredText({ text, workbookName, guidance });
    res.json({ workbook });
  } catch (err) {
    next(err);
  }
});

app.post(
  '/api/process/files',
  upload.array('files', 10),
  async (req: Request, res: Response, next: NextFunction) => {
    try {
      const files = (req.files as Express.Multer.File[]) || [];
      validateUploadedFiles(files);

      const workbookName =
        typeof req.body?.workbookName === 'string' ? req.body.workbookName : undefined;
      const guidance =
        typeof req.body?.guidance === 'string' ? req.body.guidance : undefined;

      const payloads = await Promise.all(files.map((f) => extractFilePayload(f)));
      const workbook = await processUploadedFiles({ payloads, workbookName, guidance });

      res.json({ workbook });
    } catch (err) {
      next(err);
    }
  }
);

app.post('/api/generate/sample', async (req: Request, res: Response, next: NextFunction) => {
  try {
    const body = req.body as Partial<SampleGenerationRequest>;
    if (!body || typeof body.category !== 'string' || !body.category.trim()) {
      res.status(400).json({ error: 'Please select a sample data category.' });
      return;
    }

    const recordCount = Number(body.recordCount);
    if (!Number.isFinite(recordCount) || recordCount < 1 || recordCount > 250) {
      res.status(400).json({
        error: 'Number of records must be between 1 and 250.',
      });
      return;
    }

    const workbook = await generateSampleDataset({
      datasetName: typeof body.datasetName === 'string' ? body.datasetName : `${body.category} Sample`,
      category: body.category as SampleGenerationRequest['category'],
      recordCount,
      columnCount: body.columnCount ? Number(body.columnCount) : undefined,
      customInstructions: typeof body.customInstructions === 'string' ? body.customInstructions : undefined,
    });

    res.json({ workbook });
  } catch (err) {
    next(err);
  }
});

app.post('/api/export/xlsx', async (req: Request, res: Response, next: NextFunction) => {
  try {
    const { workbook } = req.body as { workbook?: StructuredWorkbook };
    if (!workbook || !Array.isArray(workbook.sheets) || workbook.sheets.length === 0) {
      res.status(400).json({ error: 'A valid workbook with at least one worksheet is required for export.' });
      return;
    }

    const buffer = await generateExcelBuffer(workbook);
    const filename = sanitizeDownloadFilename(workbook.workbookName, 'xlsx');

    res.setHeader(
      'Content-Type',
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    );
    res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
    res.setHeader('Content-Length', String(buffer.length));
    res.send(buffer);
  } catch (err) {
    next(err);
  }
});

app.post('/api/export/csv', (req: Request, res: Response, next: NextFunction) => {
  try {
    const { sheet, filename } = req.body as { sheet?: SheetData; filename?: string };
    if (!sheet || !Array.isArray(sheet.columns) || sheet.columns.length === 0) {
      res.status(400).json({ error: 'A valid worksheet is required for CSV export.' });
      return;
    }

    const csv = generateCsvString(sheet);
    const safeName = sanitizeDownloadFilename(filename || sheet.name, 'csv');

    res.setHeader('Content-Type', 'text/csv; charset=utf-8');
    res.setHeader('Content-Disposition', `attachment; filename="${safeName}"`);
    res.send(csv);
  } catch (err) {
    next(err);
  }
});

// Error handler (including Multer upload validation errors)
app.use((err: unknown, _req: Request, res: Response, _next: NextFunction) => {
  if (err instanceof multer.MulterError) {
    if (err.code === 'LIMIT_FILE_SIZE') {
      res.status(400).json({ error: 'One or more files exceed the 15 MB per-file limit.' });
      return;
    }
    if (err.code === 'LIMIT_FILE_COUNT') {
      res.status(400).json({ error: 'You can upload up to 10 files per batch.' });
      return;
    }
    res.status(400).json({ error: err.message });
    return;
  }

  const message =
    err instanceof Error ? err.message : 'An unexpected error occurred while processing your request.';
  const status = message.includes('Unsupported') || message.includes('empty') || message.includes('Please ')
    ? 400
    : 500;
  res.status(status).json({ error: message });
});

async function startServer() {
  const isProd = process.env.NODE_ENV === 'production';

  if (!isProd) {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(__dirname, 'dist');
    if (fs.existsSync(distDir)) {
      app.use(express.static(distDir));
      app.get('*', (_req: Request, res: Response) => {
        res.sendFile(path.join(distDir, 'index.html'));
      });
    }
  }

  const port = Number(process.env.PORT) || 3000;
  app.listen(port, '0.0.0.0', () => {
    console.log(`Sheet Genius AI server listening on http://0.0.0.0:${port}`);
  });
}

if (!process.env.VERCEL) {
  startServer().catch((err) => {
    console.error('Failed to start server:', err);
    process.exit(1);
  });
}

export default app;

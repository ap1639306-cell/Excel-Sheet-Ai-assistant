import React, { useRef, useState } from 'react';
import { FileSpreadsheet, Upload, AlignLeft, Database, Download } from 'lucide-react';
import { FileUploadPanel } from './components/FileUploadPanel';
import { TextInputPanel } from './components/TextInputPanel';
import { SampleGeneratorPanel } from './components/SampleGeneratorPanel';
import { SpreadsheetPreview } from './components/SpreadsheetPreview';
import type { StructuredWorkbook } from './types/workbook';

type WorkspaceMode = 'upload' | 'text' | 'sample';

export default function App() {
  const [mode, setMode] = useState<WorkspaceMode>('upload');
  const [workbook, setWorkbook] = useState<StructuredWorkbook | null>(null);
  const previewRef = useRef<HTMLDivElement>(null);

  const handleWorkbookReady = (nextWorkbook: StructuredWorkbook) => {
    setWorkbook(nextWorkbook);
    setTimeout(() => {
      previewRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }, 80);
  };

  const scrollToWorkspace = (targetMode: WorkspaceMode) => {
    setMode(targetMode);
    document.getElementById('workspace')?.scrollIntoView({ behavior: 'smooth', block: 'start' });
  };

  const handleHeaderPrimaryAction = async () => {
    if (workbook) {
      previewRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' });
      return;
    }
    scrollToWorkspace('upload');
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 flex flex-col">
      {/* Three-Zone Top Bar */}
      <header className="sticky top-0 z-30 border-b border-slate-200 bg-white/95 backdrop-blur-sm">
        <div className="mx-auto flex max-w-6xl items-center justify-between gap-8 px-6 py-3.5">
          {/* Zone 1: Brand Wordmark */}
          <a
            href="#top"
            className="flex items-center gap-2.5 font-display text-lg font-bold tracking-tight text-slate-900 whitespace-nowrap shrink-0"
          >
            <svg
              width="22"
              height="22"
              viewBox="0 0 24 24"
              fill="none"
              aria-hidden="true"
              className="text-teal-700 shrink-0"
            >
              <rect x="3" y="3" width="18" height="18" rx="3" stroke="currentColor" strokeWidth="2" />
              <path d="M3 9H21M9 9V21M15 9V21M3 15H21" stroke="currentColor" strokeWidth="1.75" />
            </svg>
            Sheet Genius AI
          </a>

          {/* Zone 2: Concise Single-Line Navigation Links */}
          <nav className="hidden md:flex items-center gap-6 text-sm font-medium text-slate-600">
            <button
              type="button"
              onClick={() => scrollToWorkspace('upload')}
              className="hover:text-slate-900 hover:underline underline-offset-4 transition-colors whitespace-nowrap shrink-0"
            >
              Upload Files
            </button>
            <button
              type="button"
              onClick={() => scrollToWorkspace('text')}
              className="hover:text-slate-900 hover:underline underline-offset-4 transition-colors whitespace-nowrap shrink-0"
            >
              Write or Paste
            </button>
            <button
              type="button"
              onClick={() => scrollToWorkspace('sample')}
              className="hover:text-slate-900 hover:underline underline-offset-4 transition-colors whitespace-nowrap shrink-0"
            >
              Sample Data
            </button>
            <a
              href="#formats"
              className="hover:text-slate-900 hover:underline underline-offset-4 transition-colors whitespace-nowrap shrink-0"
            >
              Supported Formats
            </a>
          </nav>

          {/* Zone 3: Single Primary Action */}
          <div className="shrink-0">
            <button
              type="button"
              onClick={handleHeaderPrimaryAction}
              className="inline-flex items-center gap-2 rounded-lg bg-slate-900 px-4 py-2 text-xs font-semibold text-white hover:bg-slate-800 transition-colors whitespace-nowrap shrink-0"
            >
              {workbook ? (
                <>
                  <Download className="h-3.5 w-3.5" aria-hidden="true" />
                  View & Download
                </>
              ) : (
                'Create Spreadsheet'
              )}
            </button>
          </div>
        </div>
      </header>

      <main id="top" className="mx-auto w-full max-w-6xl flex-1 px-6 py-10 space-y-10">
        {/* Hero / Dashboard Heading */}
        <section className="max-w-3xl space-y-3">
          <h1
            className="font-display text-3xl font-bold tracking-tight text-slate-900 sm:text-4xl"
            style={{ textWrap: 'balance' }}
          >
            Create Your Excel Spreadsheet
          </h1>
          <p className="text-base leading-relaxed text-slate-600">
            Convert uploaded documents, scanned images, existing spreadsheets, or unstructured notes into clean, multi-sheet Excel workbooks automatically — or generate realistic fictional datasets for testing.
          </p>
        </section>

        {/* Main Workspace Card with 3 Separate Input Modes */}
        <section id="workspace" className="rounded-xl border border-slate-200 bg-white">
          <div className="border-b border-slate-200 px-5 pt-4 pb-4 sm:flex sm:items-center sm:justify-between sm:gap-4">
            <div
              role="tablist"
              aria-label="Data input method"
              className="inline-flex flex-wrap items-center gap-1 rounded-lg bg-slate-100 p-1"
            >
              <button
                type="button"
                role="tab"
                aria-selected={mode === 'upload'}
                onClick={() => setMode('upload')}
                className={`inline-flex items-center gap-2 rounded-md px-3.5 py-2 text-sm font-medium transition-colors whitespace-nowrap shrink-0 ${
                  mode === 'upload'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <Upload className="h-4 w-4" aria-hidden="true" />
                Upload Files
              </button>

              <button
                type="button"
                role="tab"
                aria-selected={mode === 'text'}
                onClick={() => setMode('text')}
                className={`inline-flex items-center gap-2 rounded-md px-3.5 py-2 text-sm font-medium transition-colors whitespace-nowrap shrink-0 ${
                  mode === 'text'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <AlignLeft className="h-4 w-4" aria-hidden="true" />
                Write or Paste Data
              </button>

              <button
                type="button"
                role="tab"
                aria-selected={mode === 'sample'}
                onClick={() => setMode('sample')}
                className={`inline-flex items-center gap-2 rounded-md px-3.5 py-2 text-sm font-medium transition-colors whitespace-nowrap shrink-0 ${
                  mode === 'sample'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <Database className="h-4 w-4" aria-hidden="true" />
                Generate Random Sample Data
              </button>
            </div>

            <div className="mt-2 sm:mt-0 text-xs text-slate-500">
              {mode === 'upload' && 'Option A · Documents, Images & Spreadsheets'}
              {mode === 'text' && 'Option B · Free-Form Text Extraction'}
              {mode === 'sample' && 'Testing Utility · Fictional Sample Generator'}
            </div>
          </div>

          <div className="p-6">
            {mode === 'upload' && <FileUploadPanel onWorkbookReady={handleWorkbookReady} />}
            {mode === 'text' && <TextInputPanel onWorkbookReady={handleWorkbookReady} />}
            {mode === 'sample' && <SampleGeneratorPanel onWorkbookReady={handleWorkbookReady} />}
          </div>
        </section>

        {/* Interactive Spreadsheet Preview Section */}
        <div ref={previewRef}>
          {workbook ? (
            <SpreadsheetPreview workbook={workbook} onChange={setWorkbook} />
          ) : (
            <section className="rounded-xl border border-slate-200 bg-white p-10 text-center">
              <div className="mx-auto flex h-11 w-11 items-center justify-center rounded-lg border border-slate-200 bg-slate-50 text-slate-500">
                <FileSpreadsheet className="h-5 w-5" aria-hidden="true" />
              </div>
              <h2 className="mt-4 font-display text-base font-semibold text-slate-900">
                Interactive Spreadsheet Preview
              </h2>
              <p className="mx-auto mt-1.5 max-w-lg text-sm text-slate-600">
                Upload files, paste unstructured text, or generate sample records above. Your structured worksheets will appear here for inspection, inline editing, and Excel download.
              </p>
            </section>
          )}
        </div>

        {/* Supported Formats & Capabilities Reference */}
        <section id="formats" className="border-t border-slate-200 pt-8">
          <div className="mb-5">
            <h2 className="font-display text-lg font-semibold text-slate-900">
              Supported Inputs & Automated Formatting
            </h2>
            <p className="mt-1 text-sm text-slate-600">
              Built for mixed business documents, scanned receipts, legacy spreadsheets, and raw notes.
            </p>
          </div>

          <div className="grid grid-cols-1 gap-6 md:grid-cols-3">
            <div className="rounded-xl border border-slate-200 bg-white p-5">
              <h3 className="text-sm font-semibold text-slate-900">Documents & Vision OCR</h3>
              <p className="mt-1.5 text-sm leading-relaxed text-slate-600">
                PDF, Scanned PDF, JPG, JPEG, PNG, DOCX, and TXT files are parsed with document extraction and vision OCR to capture invoices, tables, and handwritten or printed line items.
              </p>
            </div>

            <div className="rounded-xl border border-slate-200 bg-white p-5">
              <h3 className="text-sm font-semibold text-slate-900">Spreadsheets & Standardization</h3>
              <p className="mt-1.5 text-sm leading-relaxed text-slate-600">
                Existing XLSX, XLS, and CSV files are analyzed and normalized without dropping existing rows, while flagging missing cells and potential duplicate entries.
              </p>
            </div>

            <div className="rounded-xl border border-slate-200 bg-white p-5">
              <h3 className="text-sm font-semibold text-slate-900">Production Excel Output</h3>
              <p className="mt-1.5 text-sm leading-relaxed text-slate-600">
                Downloaded .xlsx files include bold headers, frozen top rows, column auto-filters, fitted widths, borders, typed date/currency formats, and separated category worksheets.
              </p>
            </div>
          </div>
        </section>
      </main>

      <footer className="border-t border-slate-200 bg-white">
        <div className="mx-auto flex max-w-6xl flex-wrap items-center justify-between gap-4 px-6 py-4 text-xs text-slate-500">
          <span>Sheet Genius AI — Intelligent Excel Generator</span>
          <span>Stateless Processing · No Account Required</span>
        </div>
      </footer>
    </div>
  );
}

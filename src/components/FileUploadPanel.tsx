import React, { useRef, useState } from 'react';
import { Upload, FileText, FileSpreadsheet, Image as ImageIcon, X, AlertCircle, Loader2 } from 'lucide-react';
import type { StructuredWorkbook } from '../types/workbook';

const ACCEPTED_EXTENSIONS = ['.pdf', '.jpg', '.jpeg', '.png', '.xlsx', '.xls', '.csv', '.txt', '.docx'];
const MAX_FILE_SIZE_BYTES = 15 * 1024 * 1024;
const MAX_TOTAL_SIZE_BYTES = 40 * 1024 * 1024;
const MAX_FILES = 10;

interface FileUploadPanelProps {
  onWorkbookReady: (workbook: StructuredWorkbook) => void;
}

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function getFileExtension(name: string): string {
  const idx = name.lastIndexOf('.');
  return idx >= 0 ? name.slice(idx).toLowerCase() : '';
}

function getFileIcon(ext: string) {
  if (['.xlsx', '.xls', '.csv'].includes(ext)) {
    return <FileSpreadsheet className="w-4 h-4 text-teal-700 shrink-0" aria-hidden="true" />;
  }
  if (['.jpg', '.jpeg', '.png'].includes(ext)) {
    return <ImageIcon className="w-4 h-4 text-slate-600 shrink-0" aria-hidden="true" />;
  }
  return <FileText className="w-4 h-4 text-slate-600 shrink-0" aria-hidden="true" />;
}

export const FileUploadPanel: React.FC<FileUploadPanelProps> = ({ onWorkbookReady }) => {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [files, setFiles] = useState<File[]>([]);
  const [workbookName, setWorkbookName] = useState('');
  const [guidance, setGuidance] = useState('');
  const [isDragging, setIsDragging] = useState(false);
  const [isProcessing, setIsProcessing] = useState(false);
  const [uploadProgress, setUploadProgress] = useState(0);
  const [stageLabel, setStageLabel] = useState('');
  const [error, setError] = useState<string | null>(null);

  const addFiles = (incoming: FileList | File[]) => {
    setError(null);
    const list = Array.from(incoming);
    if (list.length === 0) return;

    const nextFiles = [...files];
    const errors: string[] = [];

    for (const file of list) {
      const ext = getFileExtension(file.name);
      if (!ACCEPTED_EXTENSIONS.includes(ext)) {
        errors.push(`"${file.name}" has an unsupported format (${ext || 'unknown'}).`);
        continue;
      }
      if (file.size === 0) {
        errors.push(`"${file.name}" is empty (0 bytes).`);
        continue;
      }
      if (file.size > MAX_FILE_SIZE_BYTES) {
        errors.push(`"${file.name}" exceeds the 15 MB per-file limit.`);
        continue;
      }
      const alreadyExists = nextFiles.some(
        (f) => f.name === file.name && f.size === file.size && f.lastModified === file.lastModified
      );
      if (alreadyExists) continue;

      if (nextFiles.length >= MAX_FILES) {
        errors.push(`Maximum of ${MAX_FILES} files per batch reached.`);
        break;
      }
      nextFiles.push(file);
    }

    const totalSize = nextFiles.reduce((acc, f) => acc + f.size, 0);
    if (totalSize > MAX_TOTAL_SIZE_BYTES) {
      setError('Total batch size exceeds 40 MB. Please remove one or more files.');
      return;
    }

    if (errors.length > 0) {
      setError(errors.join(' '));
    }
    setFiles(nextFiles);
  };

  const removeFile = (index: number) => {
    setError(null);
    setFiles((prev) => prev.filter((_, i) => i !== index));
  };

  const handleDrop = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setIsDragging(false);
    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
      addFiles(e.dataTransfer.files);
    }
  };

  const handleProcessFiles = async (e: React.FormEvent) => {
    e.preventDefault();
    if (files.length === 0) {
      setError('Please upload at least one file to process.');
      return;
    }

    setError(null);
    setIsProcessing(true);
    setUploadProgress(0);
    setStageLabel('Uploading files to server...');

    try {
      const formData = new FormData();
      files.forEach((f) => formData.append('files', f));
      if (workbookName.trim()) formData.append('workbookName', workbookName.trim());
      if (guidance.trim()) formData.append('guidance', guidance.trim());

      const data = await new Promise<{ workbook: StructuredWorkbook }>((resolve, reject) => {
        const xhr = new XMLHttpRequest();
        xhr.open('POST', '/api/process/files');

        xhr.upload.onprogress = (evt) => {
          if (evt.lengthComputable) {
            const pct = Math.round((evt.loaded / evt.total) * 100);
            setUploadProgress(pct);
            if (pct >= 100) {
              setStageLabel('Extracting tables, running OCR, and structuring worksheets...');
            }
          }
        };

        xhr.onload = () => {
          try {
            const parsed = JSON.parse(xhr.responseText || '{}');
            if (xhr.status >= 200 && xhr.status < 300 && parsed.workbook) {
              resolve(parsed);
            } else {
              reject(new Error(parsed.error || `Processing failed (HTTP ${xhr.status}).`));
            }
          } catch {
            reject(new Error('Unexpected response from server while processing files.'));
          }
        };

        xhr.onerror = () => {
          reject(new Error('Network error while uploading files. Please check your connection and try again.'));
        };

        xhr.send(formData);
      });

      onWorkbookReady(data.workbook);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Unable to process uploaded files.');
    } finally {
      setIsProcessing(false);
      setStageLabel('');
      setUploadProgress(0);
    }
  };

  const totalBytes = files.reduce((acc, f) => acc + f.size, 0);

  return (
    <form onSubmit={handleProcessFiles} className="space-y-6">
      <div
        onDragOver={(e) => {
          e.preventDefault();
          setIsDragging(true);
        }}
        onDragLeave={() => setIsDragging(false)}
        onDrop={handleDrop}
        className={`relative rounded-xl border-2 border-dashed p-8 text-center transition-colors ${
          isDragging
            ? 'border-teal-600 bg-teal-50/60'
            : 'border-slate-300 bg-slate-50/60 hover:border-slate-400'
        }`}
      >
        <input
          ref={fileInputRef}
          type="file"
          multiple
          accept={ACCEPTED_EXTENSIONS.join(',')}
          className="sr-only"
          onChange={(e) => {
            if (e.target.files) addFiles(e.target.files);
            e.target.value = '';
          }}
        />

        <div className="mx-auto flex h-11 w-11 items-center justify-center rounded-lg border border-slate-200 bg-white text-teal-700">
          <Upload className="h-5 w-5" aria-hidden="true" />
        </div>

        <h3 className="mt-4 text-base font-semibold text-slate-900">
          Drag and drop documents, images, or spreadsheets
        </h3>
        <p className="mt-1 text-sm text-slate-600">
          Supports PDF, Scanned PDF, JPG, JPEG, PNG, XLSX, XLS, CSV, TXT, and DOCX · Up to 10 files (15 MB each)
        </p>

        <div className="mt-5 flex items-center justify-center gap-3">
          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            disabled={isProcessing}
            className="inline-flex items-center gap-2 rounded-lg border border-slate-300 bg-white px-4 py-2 text-sm font-medium text-slate-800 hover:bg-slate-50 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-700 disabled:opacity-50 whitespace-nowrap shrink-0"
          >
            Browse Files
          </button>
          {files.length > 0 && (
            <button
              type="button"
              onClick={() => {
                setFiles([]);
                setError(null);
              }}
              disabled={isProcessing}
              className="text-sm font-medium text-slate-500 hover:text-slate-800 px-2 py-2 whitespace-nowrap shrink-0"
            >
              Clear All
            </button>
          )}
        </div>
      </div>

      {files.length > 0 && (
        <div className="rounded-xl border border-slate-200 bg-white overflow-hidden">
          <div className="flex items-center justify-between border-b border-slate-200 bg-slate-50 px-4 py-2.5 text-xs font-medium text-slate-600">
            <span>Selected Files</span>
            <span className="font-mono tabular-nums">
              {files.length} {files.length === 1 ? 'file' : 'files'} · {formatBytes(totalBytes)}
            </span>
          </div>
          <ul className="divide-y divide-slate-100">
            {files.map((file, idx) => {
              const ext = getFileExtension(file.name);
              return (
                <li
                  key={`${file.name}-${file.size}-${idx}`}
                  className="flex items-center justify-between gap-4 px-4 py-2.5 text-sm"
                >
                  <div className="flex min-w-0 items-center gap-3">
                    {getFileIcon(ext)}
                    <span className="truncate font-medium text-slate-800">{file.name}</span>
                    <span className="text-xs text-slate-400 uppercase font-mono shrink-0">
                      {ext.replace('.', '')}
                    </span>
                  </div>
                  <div className="flex items-center gap-3 shrink-0">
                    <span className="text-xs font-mono tabular-nums text-slate-500">
                      {formatBytes(file.size)}
                    </span>
                    <button
                      type="button"
                      onClick={() => removeFile(idx)}
                      disabled={isProcessing}
                      aria-label={`Remove ${file.name}`}
                      className="rounded-md p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700 disabled:opacity-40"
                    >
                      <X className="h-4 w-4" />
                    </button>
                  </div>
                </li>
              );
            })}
          </ul>
        </div>
      )}

      <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
        <div>
          <label htmlFor="upload-workbook-name" className="block text-sm font-medium text-slate-700">
            Workbook Name (Optional)
          </label>
          <input
            id="upload-workbook-name"
            type="text"
            value={workbookName}
            onChange={(e) => setWorkbookName(e.target.value)}
            placeholder="e.g., Q4_Vendor_Invoices"
            disabled={isProcessing}
            className="mt-1.5 w-full rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-teal-700 focus:outline-none focus:ring-1 focus:ring-teal-700 disabled:bg-slate-50"
          />
        </div>
        <div>
          <label htmlFor="upload-guidance" className="block text-sm font-medium text-slate-700">
            Extraction Instructions (Optional)
          </label>
          <input
            id="upload-guidance"
            type="text"
            value={guidance}
            onChange={(e) => setGuidance(e.target.value)}
            placeholder="e.g., Split employees and expenses into separate sheets"
            disabled={isProcessing}
            className="mt-1.5 w-full rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-teal-700 focus:outline-none focus:ring-1 focus:ring-teal-700 disabled:bg-slate-50"
          />
        </div>
      </div>

      {isProcessing && (
        <div className="rounded-xl border border-teal-200 bg-teal-50/70 p-4">
          <div className="flex items-center justify-between text-sm font-medium text-teal-900">
            <span className="flex items-center gap-2">
              <Loader2 className="h-4 w-4 animate-spin text-teal-700" aria-hidden="true" />
              {stageLabel || 'Processing uploaded files...'}
            </span>
            <span className="font-mono tabular-nums text-xs text-teal-800">{uploadProgress}%</span>
          </div>
          <div className="mt-2.5 h-1.5 w-full overflow-hidden rounded-full bg-teal-100">
            <div
              className="h-full bg-teal-700 transition-all duration-200"
              style={{ width: `${Math.max(uploadProgress, 8)}%` }}
            />
          </div>
        </div>
      )}

      {error && (
        <div
          role="alert"
          className="flex items-start gap-2.5 rounded-xl border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-800"
        >
          <AlertCircle className="h-4 w-4 mt-0.5 shrink-0 text-red-600" aria-hidden="true" />
          <span>{error}</span>
        </div>
      )}

      <div className="flex items-center justify-between pt-1">
        <p className="text-xs text-slate-500">
          Files are processed statelessly in memory and never retained on disk.
        </p>
        <button
          type="submit"
          disabled={isProcessing || files.length === 0}
          className="inline-flex items-center gap-2 rounded-lg bg-teal-700 px-5 py-2.5 text-sm font-semibold text-white hover:bg-teal-800 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-700 disabled:cursor-not-allowed disabled:opacity-50 whitespace-nowrap shrink-0"
        >
          {isProcessing ? 'Processing Data...' : 'Process Data'}
        </button>
      </div>
    </form>
  );
};

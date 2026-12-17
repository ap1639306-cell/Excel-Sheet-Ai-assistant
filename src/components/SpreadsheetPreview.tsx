import React, { useMemo, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  Info,
  Plus,
  RefreshCw,
  Search,
  Trash2,
} from 'lucide-react';
import type {
  CellValue,
  ColumnDataType,
  SheetColumn,
  SheetData,
  StructuredWorkbook,
} from '../types/workbook';

interface SpreadsheetPreviewProps {
  workbook: StructuredWorkbook;
  onChange: (updated: StructuredWorkbook) => void;
}

function recalculateSheetDiagnostics(sheet: SheetData): SheetData {
  const rowFingerprints = new Map<string, number>();
  const duplicateRowIndices: number[] = [];
  let missingCellCount = 0;

  const coercedRows = sheet.rows.map((row, rowIdx) => {
    const nextRow: Record<string, CellValue> = { ...row };
    const fpParts: string[] = [];

    sheet.columns.forEach((col) => {
      const raw = nextRow[col.key];
      let val: CellValue = raw ?? '';

      if (typeof val === 'string') {
        const trimmed = val.trim();
        if (trimmed === '') {
          val = '';
        } else if (col.type === 'number' || col.type === 'currency') {
          const cleaned = trimmed.replace(/[₹$€£¥,\s]/g, '');
          const num = Number(cleaned);
          val = cleaned !== '' && Number.isFinite(num) ? num : trimmed;
        }
      }

      nextRow[col.key] = val;

      const str = String(val ?? '').trim().toLowerCase();
      if (str === '' || str === 'not provided' || str === 'n/a') {
        missingCellCount += 1;
      }
      fpParts.push(str);
    });

    const fp = fpParts.join('|');
    const hasContent = fpParts.some((p) => p !== '' && p !== 'not provided');
    if (hasContent) {
      if (rowFingerprints.has(fp)) {
        duplicateRowIndices.push(rowIdx);
      } else {
        rowFingerprints.set(fp, rowIdx);
      }
    }

    return nextRow;
  });

  return {
    ...sheet,
    rows: coercedRows,
    duplicateRowIndices,
    missingCellCount,
  };
}

export const SpreadsheetPreview: React.FC<SpreadsheetPreviewProps> = ({ workbook, onChange }) => {
  const [activeSheetIdx, setActiveSheetIdx] = useState(0);
  const [searchQuery, setSearchQuery] = useState('');
  const [isDownloadingXlsx, setIsDownloadingXlsx] = useState(false);
  const [isDownloadingCsv, setIsDownloadingCsv] = useState(false);
  const [downloadError, setDownloadError] = useState<string | null>(null);
  const [regenStatus, setRegenStatus] = useState<string | null>(null);
  const [editingSheetNameIdx, setEditingSheetNameIdx] = useState<number | null>(null);

  const safeSheetIdx = Math.min(activeSheetIdx, Math.max(0, workbook.sheets.length - 1));
  const activeSheet = workbook.sheets[safeSheetIdx];

  const totalRowsAcrossWorkbook = useMemo(
    () => workbook.sheets.reduce((sum, s) => sum + s.rows.length, 0),
    [workbook.sheets]
  );

  const filteredRowEntries = useMemo(() => {
    if (!activeSheet) return [];
    const q = searchQuery.trim().toLowerCase();
    return activeSheet.rows
      .map((row, originalIndex) => ({ row, originalIndex }))
      .filter(({ row }) => {
        if (!q) return true;
        return activeSheet.columns.some((col) =>
          String(row[col.key] ?? '')
            .toLowerCase()
            .includes(q)
        );
      });
  }, [activeSheet, searchQuery]);

  if (!activeSheet) return null;

  const updateActiveSheet = (updater: (sheet: SheetData) => SheetData) => {
    setRegenStatus(null);
    const nextSheets = workbook.sheets.map((s, idx) => (idx === safeSheetIdx ? updater(s) : s));
    onChange({
      ...workbook,
      sheets: nextSheets,
    });
  };

  const handleCellChange = (rowIdx: number, colKey: string, rawValue: string) => {
    updateActiveSheet((sheet) => {
      const nextRows = sheet.rows.map((r, i) => (i === rowIdx ? { ...r, [colKey]: rawValue } : r));
      return { ...sheet, rows: nextRows };
    });
  };

  const handleHeaderChange = (colIdx: number, nextHeader: string) => {
    updateActiveSheet((sheet) => {
      const nextCols = sheet.columns.map((c, i) => (i === colIdx ? { ...c, header: nextHeader } : c));
      return { ...sheet, columns: nextCols };
    });
  };

  const handleColumnTypeChange = (colIdx: number, nextType: ColumnDataType) => {
    updateActiveSheet((sheet) => {
      const nextCols = sheet.columns.map((c, i) =>
        i === colIdx
          ? {
              ...c,
              type: nextType,
              currencySymbol: nextType === 'currency' ? c.currencySymbol || '₹' : undefined,
            }
          : c
      );
      return recalculateSheetDiagnostics({ ...sheet, columns: nextCols });
    });
  };

  const handleAddRow = () => {
    updateActiveSheet((sheet) => {
      const emptyRow: Record<string, CellValue> = {};
      sheet.columns.forEach((c) => {
        emptyRow[c.key] = '';
      });
      return { ...sheet, rows: [...sheet.rows, emptyRow] };
    });
  };

  const handleDeleteRow = (rowIdx: number) => {
    updateActiveSheet((sheet) => {
      const nextRows = sheet.rows.filter((_, i) => i !== rowIdx);
      return recalculateSheetDiagnostics({ ...sheet, rows: nextRows });
    });
  };

  const handleRemoveDuplicatesInSheet = () => {
    const dupSet = new Set(activeSheet.duplicateRowIndices || []);
    if (dupSet.size === 0) return;
    updateActiveSheet((sheet) => {
      const nextRows = sheet.rows.filter((_, i) => !dupSet.has(i));
      return recalculateSheetDiagnostics({ ...sheet, rows: nextRows });
    });
    setRegenStatus(`Removed ${dupSet.size} duplicate row(s) from "${activeSheet.name}".`);
  };

  const handleAddColumn = () => {
    updateActiveSheet((sheet) => {
      const newKey = `col_${Date.now().toString(36)}`;
      const newCol: SheetColumn = {
        key: newKey,
        header: `Column ${sheet.columns.length + 1}`,
        type: 'text',
      };
      const nextRows = sheet.rows.map((r) => ({ ...r, [newKey]: '' }));
      return {
        ...sheet,
        columns: [...sheet.columns, newCol],
        rows: nextRows,
      };
    });
  };

  const handleDeleteColumn = (colIdx: number) => {
    if (activeSheet.columns.length <= 1) return;
    updateActiveSheet((sheet) => {
      const targetKey = sheet.columns[colIdx].key;
      const nextCols = sheet.columns.filter((_, i) => i !== colIdx);
      const nextRows = sheet.rows.map((r) => {
        const copy = { ...r };
        delete copy[targetKey];
        return copy;
      });
      return recalculateSheetDiagnostics({ ...sheet, columns: nextCols, rows: nextRows });
    });
  };

  const handleAddSheet = () => {
    const nextIdx = workbook.sheets.length + 1;
    const newSheet: SheetData = {
      id: `sheet-${Date.now()}`,
      name: `Sheet ${nextIdx}`,
      category: 'Custom',
      columns: [
        { key: 'item', header: 'Item', type: 'text' },
        { key: 'value', header: 'Value', type: 'text' },
      ],
      rows: [{ item: '', value: '' }],
      duplicateRowIndices: [],
      missingCellCount: 2,
    };
    onChange({
      ...workbook,
      sheets: [...workbook.sheets, newSheet],
    });
    setActiveSheetIdx(workbook.sheets.length);
  };

  const handleRenameSheet = (idx: number, nextName: string) => {
    const cleaned = nextName.replace(/[\\/*?:[\]]/g, '').slice(0, 31);
    const nextSheets = workbook.sheets.map((s, i) =>
      i === idx ? { ...s, name: cleaned || `Sheet ${i + 1}` } : s
    );
    onChange({ ...workbook, sheets: nextSheets });
  };

  const handleRegenerateWorkbook = () => {
    const recalculatedSheets = workbook.sheets.map((s) => recalculateSheetDiagnostics(s));
    const totalDups = recalculatedSheets.reduce(
      (sum, s) => sum + (s.duplicateRowIndices?.length || 0),
      0
    );
    const totalMissing = recalculatedSheets.reduce((sum, s) => sum + (s.missingCellCount || 0), 0);

    onChange({
      ...workbook,
      sheets: recalculatedSheets,
      duplicateRowsDetected: totalDups,
      missingValuesDetected: totalMissing,
    });
    setRegenStatus('Workbook refreshed with your latest edits and validated for Excel export.');
  };

  const handleDownloadExcel = async () => {
    setDownloadError(null);
    setIsDownloadingXlsx(true);
    try {
      // Ensure latest coerced values are exported
      const syncedSheets = workbook.sheets.map((s) => recalculateSheetDiagnostics(s));
      const payloadWorkbook: StructuredWorkbook = { ...workbook, sheets: syncedSheets };

      const response = await fetch('/api/export/xlsx', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ workbook: payloadWorkbook }),
      });

      if (!response.ok) {
        const errBody = await response.json().catch(() => ({}));
        throw new Error(errBody.error || 'Failed to generate Excel workbook.');
      }

      const blob = await response.blob();
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      const safeName = (workbook.workbookName || 'Sheet_Genius_Workbook')
        .replace(/\.xlsx$/i, '')
        .replace(/[^a-zA-Z0-9 _-]/g, '_');
      a.download = `${safeName}.xlsx`;
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
    } catch (err) {
      setDownloadError(err instanceof Error ? err.message : 'Unable to download Excel file.');
    } finally {
      setIsDownloadingXlsx(false);
    }
  };

  const handleDownloadCsv = async () => {
    setDownloadError(null);
    setIsDownloadingCsv(true);
    try {
      const response = await fetch('/api/export/csv', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          sheet: activeSheet,
          filename: `${workbook.workbookName}_${activeSheet.name}`,
        }),
      });
      if (!response.ok) {
        const errBody = await response.json().catch(() => ({}));
        throw new Error(errBody.error || 'Failed to export CSV.');
      }
      const blob = await response.blob();
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `${workbook.workbookName}_${activeSheet.name}.csv`.replace(/\s+/g, '_');
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
    } catch (err) {
      setDownloadError(err instanceof Error ? err.message : 'Unable to download CSV file.');
    } finally {
      setIsDownloadingCsv(false);
    }
  };

  const dupIndicesSet = new Set(activeSheet.duplicateRowIndices || []);

  return (
    <section id="preview" className="rounded-xl border border-slate-200 bg-white">
      {/* Preview Top Bar */}
      <div className="flex flex-col gap-4 border-b border-slate-200 p-5 lg:flex-row lg:items-center lg:justify-between">
        <div className="min-w-0 space-y-1.5">
          <div className="flex flex-wrap items-center gap-3">
            <FileSpreadsheet className="h-5 w-5 text-teal-700 shrink-0" aria-hidden="true" />
            <input
              type="text"
              aria-label="Workbook filename"
              value={workbook.workbookName}
              onChange={(e) => onChange({ ...workbook, workbookName: e.target.value })}
              className="min-w-[200px] max-w-md rounded-md border border-transparent bg-transparent px-1.5 py-0.5 font-display text-lg font-semibold text-slate-900 hover:border-slate-300 focus:border-teal-700 focus:bg-white focus:outline-none"
            />
            <span className="text-xs font-mono text-slate-400">.xlsx</span>
          </div>

          <div className="flex flex-wrap items-center gap-2 text-xs text-slate-500 pl-8">
            <span className="font-medium text-slate-700">{workbook.detectedDataType}</span>
            <span aria-hidden="true">·</span>
            <span className="font-mono tabular-nums">
              {workbook.sheets.length} {workbook.sheets.length === 1 ? 'worksheet' : 'worksheets'}
            </span>
            <span aria-hidden="true">·</span>
            <span className="font-mono tabular-nums">{totalRowsAcrossWorkbook} total rows</span>
            {workbook.isSampleData && (
              <>
                <span aria-hidden="true">·</span>
                <span className="font-medium text-amber-700">Sample / Fictional Data</span>
              </>
            )}
          </div>
          {workbook.summary && (
            <p className="text-sm text-slate-600 pl-8 max-w-3xl">{workbook.summary}</p>
          )}
        </div>

        <div className="flex flex-wrap items-center gap-2.5 shrink-0">
          <button
            type="button"
            onClick={handleRegenerateWorkbook}
            className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0"
          >
            <RefreshCw className="h-4 w-4 text-slate-500" aria-hidden="true" />
            Regenerate Workbook
          </button>

          <button
            type="button"
            onClick={handleDownloadCsv}
            disabled={isDownloadingCsv}
            className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap shrink-0"
          >
            <Download className="h-4 w-4 text-slate-500" aria-hidden="true" />
            {isDownloadingCsv ? 'Exporting CSV...' : 'Export CSV'}
          </button>

          <button
            type="button"
            onClick={handleDownloadExcel}
            disabled={isDownloadingXlsx}
            className="inline-flex items-center gap-2 rounded-lg bg-teal-700 px-4 py-2 text-sm font-semibold text-white hover:bg-teal-800 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-700 disabled:opacity-50 whitespace-nowrap shrink-0"
          >
            <Download className="h-4 w-4" aria-hidden="true" />
            {isDownloadingXlsx ? 'Preparing Excel...' : 'Download Excel'}
          </button>
        </div>
      </div>

      {/* Notices & Quality Warnings */}
      {(workbook.warnings.length > 0 || regenStatus || downloadError || dupIndicesSet.size > 0) && (
        <div className="border-b border-slate-200 bg-slate-50/80 px-5 py-3 space-y-2">
          {downloadError && (
            <div className="flex items-center gap-2 text-sm text-red-700">
              <AlertTriangle className="h-4 w-4 shrink-0" aria-hidden="true" />
              <span>{downloadError}</span>
            </div>
          )}

          {regenStatus && (
            <div className="flex items-center gap-2 text-sm text-teal-800">
              <CheckCircle2 className="h-4 w-4 shrink-0 text-teal-700" aria-hidden="true" />
              <span>{regenStatus}</span>
            </div>
          )}

          {workbook.warnings.map((w, i) => (
            <div
              key={`${w.message}-${i}`}
              className={`flex flex-wrap items-center justify-between gap-2 text-xs ${
                w.severity === 'warning' ? 'text-amber-800' : 'text-slate-600'
              }`}
            >
              <div className="flex items-start gap-2">
                {w.severity === 'warning' ? (
                  <AlertTriangle className="h-3.5 w-3.5 mt-0.5 shrink-0 text-amber-600" aria-hidden="true" />
                ) : (
                  <Info className="h-3.5 w-3.5 mt-0.5 shrink-0 text-slate-500" aria-hidden="true" />
                )}
                <span>
                  <strong className="font-medium">{w.message}</strong>
                  {w.details ? ` — ${w.details}` : ''}
                </span>
              </div>
            </div>
          ))}

          {dupIndicesSet.size > 0 && (
            <div className="flex items-center justify-between pt-1">
              <span className="text-xs font-medium text-amber-800">
                {dupIndicesSet.size} duplicate row{dupIndicesSet.size > 1 ? 's' : ''} highlighted in &ldquo;{activeSheet.name}&rdquo;.
              </span>
              <button
                type="button"
                onClick={handleRemoveDuplicatesInSheet}
                className="text-xs font-semibold text-amber-900 underline hover:text-amber-700 whitespace-nowrap shrink-0"
              >
                Remove Duplicates in Active Sheet
              </button>
            </div>
          )}
        </div>
      )}

      {/* Worksheet Tabs & Grid Toolbar */}
      <div className="flex flex-col gap-3 border-b border-slate-200 px-5 py-3 sm:flex-row sm:items-center sm:justify-between">
        <div className="flex items-center gap-1 overflow-x-auto pb-1 sm:pb-0">
          {workbook.sheets.map((sheet, idx) => {
            const isActive = idx === safeSheetIdx;
            return (
              <div key={sheet.id} className="flex items-center shrink-0">
                {editingSheetNameIdx === idx ? (
                  <input
                    autoFocus
                    type="text"
                    value={sheet.name}
                    onChange={(e) => handleRenameSheet(idx, e.target.value)}
                    onBlur={() => setEditingSheetNameIdx(null)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter' || e.key === 'Escape') setEditingSheetNameIdx(null);
                    }}
                    className="w-36 rounded-md border border-teal-700 bg-white px-2.5 py-1 text-xs font-medium text-slate-900 focus:outline-none"
                  />
                ) : (
                  <button
                    type="button"
                    onClick={() => {
                      setActiveSheetIdx(idx);
                      setSearchQuery('');
                    }}
                    onDoubleClick={() => setEditingSheetNameIdx(idx)}
                    title="Click to switch worksheet, double-click to rename"
                    className={`rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                      isActive
                        ? 'bg-slate-900 text-white'
                        : 'bg-slate-100 text-slate-600 hover:bg-slate-200 hover:text-slate-900'
                    }`}
                  >
                    {sheet.name} ({sheet.rows.length})
                  </button>
                )}
              </div>
            );
          })}
          <button
            type="button"
            onClick={handleAddSheet}
            title="Add worksheet"
            className="inline-flex items-center gap-1 rounded-md px-2.5 py-1.5 text-xs font-medium text-slate-600 hover:bg-slate-100 hover:text-slate-900 whitespace-nowrap shrink-0"
          >
            <Plus className="h-3.5 w-3.5" aria-hidden="true" />
            Add Sheet
          </button>
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <div className="relative">
            <Search
              className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400"
              aria-hidden="true"
            />
            <input
              type="search"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="Filter rows..."
              className="w-44 rounded-lg border border-slate-300 bg-white pl-8 pr-3 py-1.5 text-xs text-slate-800 placeholder:text-slate-400 focus:border-teal-700 focus:outline-none"
            />
          </div>

          <button
            type="button"
            onClick={handleAddColumn}
            className="inline-flex items-center gap-1 rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0"
          >
            <Plus className="h-3.5 w-3.5" aria-hidden="true" />
            Add Column
          </button>

          <button
            type="button"
            onClick={handleAddRow}
            className="inline-flex items-center gap-1 rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0"
          >
            <Plus className="h-3.5 w-3.5" aria-hidden="true" />
            Add Row
          </button>
        </div>
      </div>

      {/* Interactive Spreadsheet Table */}
      <div className="overflow-x-auto max-h-[540px] overflow-y-auto">
        <table className="w-full border-collapse text-left text-sm">
          <thead className="sticky top-0 z-10 bg-slate-100 text-xs font-semibold text-slate-800 border-b border-slate-200">
            <tr>
              <th className="w-12 border-r border-slate-200 px-3 py-2.5 text-center font-mono tabular-nums text-slate-500">
                #
              </th>
              {activeSheet.columns.map((col, colIdx) => (
                <th
                  key={col.key}
                  className="min-w-[160px] border-r border-slate-200 px-2.5 py-2 align-top"
                >
                  <div className="flex items-center justify-between gap-1">
                    <input
                      type="text"
                      aria-label={`Column ${colIdx + 1} heading`}
                      value={col.header}
                      onChange={(e) => handleHeaderChange(colIdx, e.target.value)}
                      className="w-full rounded px-1 py-0.5 text-xs font-semibold text-slate-900 bg-transparent hover:bg-white focus:bg-white focus:outline-none focus:ring-1 focus:ring-teal-700"
                    />
                    {activeSheet.columns.length > 1 && (
                      <button
                        type="button"
                        onClick={() => handleDeleteColumn(colIdx)}
                        title={`Remove column ${col.header}`}
                        className="rounded p-0.5 text-slate-400 hover:bg-slate-200 hover:text-red-600 shrink-0"
                      >
                        <Trash2 className="h-3 w-3" />
                      </button>
                    )}
                  </div>
                  <div className="mt-1 flex items-center gap-1.5 px-1">
                    <select
                      aria-label={`Column type for ${col.header}`}
                      value={col.type}
                      onChange={(e) => handleColumnTypeChange(colIdx, e.target.value as ColumnDataType)}
                      className="rounded border border-slate-200 bg-white px-1.5 py-0.5 text-[11px] font-normal text-slate-600 focus:border-teal-700 focus:outline-none"
                    >
                      <option value="text">Text</option>
                      <option value="number">Number</option>
                      <option value="currency">
                        Currency {col.currencySymbol ? `(${col.currencySymbol})` : ''}
                      </option>
                      <option value="date">Date</option>
                      <option value="boolean">Boolean</option>
                    </select>
                  </div>
                </th>
              ))}
              <th className="w-12 px-2 py-2 text-center text-slate-500">Row</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-200">
            {filteredRowEntries.length === 0 ? (
              <tr>
                <td
                  colSpan={activeSheet.columns.length + 2}
                  className="px-4 py-10 text-center text-sm text-slate-500"
                >
                  {searchQuery
                    ? `No rows match "${searchQuery}".`
                    : 'This worksheet currently has no rows. Click "Add Row" to insert an entry.'}
                </td>
              </tr>
            ) : (
              filteredRowEntries.map(({ row, originalIndex }) => {
                const isDup = dupIndicesSet.has(originalIndex);
                return (
                  <tr
                    key={originalIndex}
                    className={`group transition-colors ${
                      isDup
                        ? 'bg-amber-50/70 hover:bg-amber-100/60'
                        : originalIndex % 2 === 1
                          ? 'bg-slate-50/50 hover:bg-teal-50/30'
                          : 'bg-white hover:bg-teal-50/30'
                    }`}
                  >
                    <td className="border-r border-slate-200 px-3 py-1.5 text-center font-mono text-xs tabular-nums text-slate-500">
                      {originalIndex + 1}
                      {isDup && (
                        <span className="block text-[10px] font-sans font-medium text-amber-700">
                          Dup
                        </span>
                      )}
                    </td>
                    {activeSheet.columns.map((col) => {
                      const cellVal = row[col.key];
                      const displayVal = cellVal === null || cellVal === undefined ? '' : String(cellVal);
                      const isNumericCol = col.type === 'number' || col.type === 'currency';
                      const isDateCol = col.type === 'date';

                      return (
                        <td key={col.key} className="border-r border-slate-200 p-0">
                          <input
                            type="text"
                            aria-label={`${col.header} row ${originalIndex + 1}`}
                            value={displayVal}
                            placeholder="Empty"
                            onChange={(e) => handleCellChange(originalIndex, col.key, e.target.value)}
                            className={`w-full bg-transparent px-3 py-2 text-sm text-slate-900 placeholder:text-slate-300 focus:bg-white focus:outline-none focus:ring-2 focus:ring-inset focus:ring-teal-700 ${
                              isNumericCol
                                ? 'text-right font-mono tabular-nums'
                                : isDateCol
                                  ? 'text-center font-mono tabular-nums'
                                  : 'text-left'
                            }`}
                          />
                        </td>
                      );
                    })}
                    <td className="px-2 py-1.5 text-center">
                      <button
                        type="button"
                        onClick={() => handleDeleteRow(originalIndex)}
                        title={`Delete row ${originalIndex + 1}`}
                        className="rounded p-1 text-slate-400 hover:bg-red-50 hover:text-red-600"
                      >
                        <Trash2 className="h-3.5 w-3.5" />
                      </button>
                    </td>
                  </tr>
                );
              })
            )}
          </tbody>
        </table>
      </div>

      {/* Footer note inside preview */}
      <div className="flex flex-wrap items-center justify-between gap-2 border-t border-slate-200 bg-slate-50 px-5 py-2.5 text-xs text-slate-500">
        <span>
          Click any cell or column header to edit directly. Double-click a sheet tab to rename it.
        </span>
        <span className="font-mono tabular-nums">
          Showing {filteredRowEntries.length} of {activeSheet.rows.length} rows in &ldquo;{activeSheet.name}&rdquo;
        </span>
      </div>
    </section>
  );
};

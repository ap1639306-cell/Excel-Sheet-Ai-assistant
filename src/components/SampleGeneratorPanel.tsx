import React, { useState } from 'react';
import { AlertCircle, Loader2 } from 'lucide-react';
import type { SampleCategory, StructuredWorkbook } from '../types/workbook';

const SAMPLE_CATEGORIES: SampleCategory[] = [
  'Employee and Salary Data',
  'Student Records',
  'Purchase Invoices',
  'Sales Transactions',
  'Product Inventory',
  'Customer Records',
  'Monthly Expenses',
  'Attendance Records',
  'Business Reports',
  'Custom Dataset',
];

const RECORD_PRESETS = [25, 50, 100, 150];

interface SampleGeneratorPanelProps {
  onWorkbookReady: (workbook: StructuredWorkbook) => void;
}

export const SampleGeneratorPanel: React.FC<SampleGeneratorPanelProps> = ({ onWorkbookReady }) => {
  const [category, setCategory] = useState<SampleCategory>('Employee and Salary Data');
  const [datasetName, setDatasetName] = useState('Employee Salary Records');
  const [nameManuallyEdited, setNameManuallyEdited] = useState(false);
  const [recordCount, setRecordCount] = useState<number>(25);
  const [columnCount, setColumnCount] = useState<string>('auto');
  const [customInstructions, setCustomInstructions] = useState('');
  const [isGenerating, setIsGenerating] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const handleCategoryChange = (nextCategory: SampleCategory) => {
    setCategory(nextCategory);
    if (!nameManuallyEdited) {
      setDatasetName(`${nextCategory} Sample`);
    }
  };

  const handleGenerate = async (e: React.FormEvent) => {
    e.preventDefault();
    if (recordCount < 1 || recordCount > 250) {
      setError('Number of records must be between 1 and 250.');
      return;
    }

    setError(null);
    setIsGenerating(true);

    try {
      const response = await fetch('/api/generate/sample', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          datasetName: datasetName.trim() || `${category} Sample`,
          category,
          recordCount,
          columnCount: columnCount === 'auto' ? undefined : Number(columnCount),
          customInstructions: customInstructions.trim() || undefined,
        }),
      });
      const data = await response.json();
      if (!response.ok || !data.workbook) {
        throw new Error(data.error || 'Failed to generate sample dataset.');
      }
      onWorkbookReady(data.workbook);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Unable to generate sample data.');
    } finally {
      setIsGenerating(false);
    }
  };

  return (
    <form onSubmit={handleGenerate} className="space-y-5">
      <div className="rounded-xl border border-slate-200 bg-slate-50 px-4 py-3 text-sm text-slate-700">
        Generate realistic fictional datasets for testing and demonstration. All generated workbooks are clearly labeled as Sample / Fictional Data and never use real personal information.
      </div>

      <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
        <div>
          <label htmlFor="sample-category" className="block text-sm font-medium text-slate-700">
            Data Category
          </label>
          <select
            id="sample-category"
            value={category}
            onChange={(e) => handleCategoryChange(e.target.value as SampleCategory)}
            disabled={isGenerating}
            className="mt-1.5 w-full rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm text-slate-900 focus:border-teal-700 focus:outline-none focus:ring-1 focus:ring-teal-700 disabled:bg-slate-50"
          >
            {SAMPLE_CATEGORIES.map((cat) => (
              <option key={cat} value={cat}>
                {cat}
              </option>
            ))}
          </select>
        </div>

        <div>
          <label htmlFor="sample-dataset-name" className="block text-sm font-medium text-slate-700">
            Dataset Name
          </label>
          <input
            id="sample-dataset-name"
            type="text"
            value={datasetName}
            onChange={(e) => {
              setDatasetName(e.target.value);
              setNameManuallyEdited(true);
            }}
            placeholder="e.g., Employee Salary Records"
            disabled={isGenerating}
            className="mt-1.5 w-full rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-teal-700 focus:outline-none focus:ring-1 focus:ring-teal-700 disabled:bg-slate-50"
          />
        </div>
      </div>

      <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
        <div>
          <div className="flex items-center justify-between">
            <label htmlFor="sample-record-count" className="block text-sm font-medium text-slate-700">
              Number of Records
            </label>
            <div className="flex items-center gap-1.5">
              {RECORD_PRESETS.map((preset) => (
                <button
                  key={preset}
                  type="button"
                  onClick={() => setRecordCount(preset)}
                  disabled={isGenerating}
                  className={`rounded px-2 py-0.5 text-xs font-mono tabular-nums transition-colors ${
                    recordCount === preset
                      ? 'bg-slate-900 text-white'
                      : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                  }`}
                >
                  {preset}
                </button>
              ))}
            </div>
          </div>
          <input
            id="sample-record-count"
            type="number"
            min={1}
            max={250}
            value={recordCount}
            onChange={(e) => setRecordCount(Math.max(1, Math.min(250, Number(e.target.value) || 1)))}
            disabled={isGenerating}
            className="mt-1.5 w-full rounded-lg border border-slate-300 bg-white px-3.5 py-2 font-mono tabular-nums text-sm text-slate-900 focus:border-teal-700 focus:outline-none focus:ring-1 focus:ring-teal-700 disabled:bg-slate-50"
          />
          <p className="mt-1 text-xs text-slate-500">Supports 1 to 250 unique fictional rows.</p>
        </div>

        <div>
          <label htmlFor="sample-column-count" className="block text-sm font-medium text-slate-700">
            Number of Columns
          </label>
          <select
            id="sample-column-count"
            value={columnCount}
            onChange={(e) => setColumnCount(e.target.value)}
            disabled={isGenerating}
            className="mt-1.5 w-full rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm text-slate-900 focus:border-teal-700 focus:outline-none focus:ring-1 focus:ring-teal-700 disabled:bg-slate-50"
          >
            <option value="auto">Automatic (Recommended for Category)</option>
            <option value="5">5 Columns</option>
            <option value="6">6 Columns</option>
            <option value="7">7 Columns</option>
            <option value="8">8 Columns</option>
            <option value="10">10 Columns</option>
            <option value="12">12 Columns</option>
          </select>
        </div>
      </div>

      <div>
        <label htmlFor="sample-instructions" className="block text-sm font-medium text-slate-700">
          Custom Instructions (Optional)
        </label>
        <textarea
          id="sample-instructions"
          rows={3}
          value={customInstructions}
          onChange={(e) => setCustomInstructions(e.target.value)}
          disabled={isGenerating}
          placeholder="e.g., Include Employee ID, Employee Name, Department, Designation, Joining Date, Monthly Salary in INR, Email, and Location across Bengaluru, Mumbai, and Pune."
          className="mt-1.5 w-full rounded-xl border border-slate-300 bg-white px-3.5 py-2.5 text-sm text-slate-900 placeholder:text-slate-400 focus:border-teal-700 focus:outline-none focus:ring-1 focus:ring-teal-700 disabled:bg-slate-50"
        />
      </div>

      {isGenerating && (
        <div className="flex items-center gap-2.5 rounded-xl border border-teal-200 bg-teal-50/70 px-4 py-3 text-sm font-medium text-teal-900">
          <Loader2 className="h-4 w-4 animate-spin text-teal-700 shrink-0" aria-hidden="true" />
          <span>
            Generating {recordCount} unique fictional records for &ldquo;{datasetName || category}&rdquo;...
          </span>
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

      <div className="flex items-center justify-end pt-1">
        <button
          type="submit"
          disabled={isGenerating}
          className="inline-flex items-center gap-2 rounded-lg bg-teal-700 px-5 py-2.5 text-sm font-semibold text-white hover:bg-teal-800 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-700 disabled:cursor-not-allowed disabled:opacity-50 whitespace-nowrap shrink-0"
        >
          {isGenerating ? 'Generating Dataset...' : 'Generate Random Sample Data'}
        </button>
      </div>
    </form>
  );
};

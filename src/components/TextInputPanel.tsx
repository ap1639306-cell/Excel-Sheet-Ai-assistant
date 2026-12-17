import React, { useState } from 'react';
import { AlertCircle, Loader2 } from 'lucide-react';
import type { StructuredWorkbook } from '../types/workbook';

interface TextInputPanelProps {
  onWorkbookReady: (workbook: StructuredWorkbook) => void;
}

const EXAMPLE_INVOICE_PARAGRAPH = `Rahul purchased 5 keyboards for 2500 rupees from ABC Electronics on 12 December 2026. Invoice number INV101. Meera purchased 2 ergonomic monitors for 24000 rupees from ABC Electronics on 13 December 2026. Invoice number INV102. Arjun ordered 3 USB-C docking stations from TechHub Supplies on 14 December 2026, invoice INV103 (amount pending).`;

const EXAMPLE_MIXED_NOTES = `Employees:
- E101: Priya Nair, Senior Accountant, Finance, Salary 68000 INR, joined 14-03-2023, priya.nair@northstar.example
- E102: Rohan Verma, Operations Lead, Logistics, Salary 82000 INR, joined 01-08-2022, rohan.verma@northstar.example
- E103: Sneha Kulkarni, HR Coordinator, People Ops, joined 19-01-2025 (salary not provided)

Department Expenses (December 2026):
- Finance: Audit software renewal ₹14,500 on 05 Dec 2026 (Bill B-409)
- Logistics: Fleet fuel reimbursement ₹28,400 on 09 Dec 2026 (Bill B-412)
- Finance: Audit software renewal ₹14,500 on 05 Dec 2026 (Bill B-409)`;

export const TextInputPanel: React.FC<TextInputPanelProps> = ({ onWorkbookReady }) => {
  const [text, setText] = useState('');
  const [workbookName, setWorkbookName] = useState('');
  const [guidance, setGuidance] = useState('');
  const [isProcessing, setIsProcessing] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (text.trim().length < 5) {
      setError('Please write or paste some information before processing.');
      return;
    }

    setError(null);
    setIsProcessing(true);

    try {
      const response = await fetch('/api/process/text', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          text,
          workbookName: workbookName.trim() || undefined,
          guidance: guidance.trim() || undefined,
        }),
      });
      const data = await response.json();
      if (!response.ok || !data.workbook) {
        throw new Error(data.error || 'Failed to process the written data.');
      }
      onWorkbookReady(data.workbook);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Unable to process text input.');
    } finally {
      setIsProcessing(false);
    }
  };

  return (
    <form onSubmit={handleSubmit} className="space-y-5">
      <div>
        <div className="flex flex-wrap items-center justify-between gap-2 mb-2">
          <label htmlFor="raw-data-textarea" className="block text-sm font-medium text-slate-800">
            Write or Paste Any Structured or Unstructured Information
          </label>
          <div className="flex items-center gap-3 text-xs">
            <button
              type="button"
              onClick={() => {
                setText(EXAMPLE_INVOICE_PARAGRAPH);
                setWorkbookName('Purchase_Invoices');
                setError(null);
              }}
              className="font-medium text-teal-700 hover:text-teal-900 hover:underline whitespace-nowrap shrink-0"
            >
              Load Invoice Example
            </button>
            <span className="text-slate-300" aria-hidden="true">·</span>
            <button
              type="button"
              onClick={() => {
                setText(EXAMPLE_MIXED_NOTES);
                setWorkbookName('Company_Records');
                setError(null);
              }}
              className="font-medium text-teal-700 hover:text-teal-900 hover:underline whitespace-nowrap shrink-0"
            >
              Load Multi-Category Example
            </button>
            {text.length > 0 && (
              <>
                <span className="text-slate-300" aria-hidden="true">·</span>
                <button
                  type="button"
                  onClick={() => {
                    setText('');
                    setError(null);
                  }}
                  className="font-medium text-slate-500 hover:text-slate-800 whitespace-nowrap shrink-0"
                >
                  Clear
                </button>
              </>
            )}
          </div>
        </div>

        <textarea
          id="raw-data-textarea"
          rows={9}
          value={text}
          onChange={(e) => setText(e.target.value)}
          disabled={isProcessing}
          placeholder="Paste invoices, employee salary details, attendance lists, inventory counts, expense notes, or plain English paragraphs in any format..."
          className="w-full rounded-xl border border-slate-300 bg-white px-4 py-3 text-sm leading-relaxed text-slate-900 placeholder:text-slate-400 focus:border-teal-700 focus:outline-none focus:ring-1 focus:ring-teal-700 disabled:bg-slate-50"
        />
        <div className="mt-1.5 flex items-center justify-between text-xs text-slate-500">
          <span>No fixed template required — paragraphs, bullet lists, and pasted tables all work.</span>
          <span className="font-mono tabular-nums">{text.length.toLocaleString()} chars</span>
        </div>
      </div>

      <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
        <div>
          <label htmlFor="text-workbook-name" className="block text-sm font-medium text-slate-700">
            Workbook Name (Optional)
          </label>
          <input
            id="text-workbook-name"
            type="text"
            value={workbookName}
            onChange={(e) => setWorkbookName(e.target.value)}
            placeholder="e.g., December_Purchases"
            disabled={isProcessing}
            className="mt-1.5 w-full rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-teal-700 focus:outline-none focus:ring-1 focus:ring-teal-700 disabled:bg-slate-50"
          />
        </div>
        <div>
          <label htmlFor="text-guidance" className="block text-sm font-medium text-slate-700">
            Formatting Preference (Optional)
          </label>
          <input
            id="text-guidance"
            type="text"
            value={guidance}
            onChange={(e) => setGuidance(e.target.value)}
            placeholder="e.g., Include a summary sheet of totals by supplier"
            disabled={isProcessing}
            className="mt-1.5 w-full rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-teal-700 focus:outline-none focus:ring-1 focus:ring-teal-700 disabled:bg-slate-50"
          />
        </div>
      </div>

      {isProcessing && (
        <div className="flex items-center gap-2.5 rounded-xl border border-teal-200 bg-teal-50/70 px-4 py-3 text-sm font-medium text-teal-900">
          <Loader2 className="h-4 w-4 animate-spin text-teal-700 shrink-0" aria-hidden="true" />
          <span>Analyzing text, detecting fields, standardizing values, and building sheets...</span>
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
          Missing fields remain blank or marked &ldquo;Not Provided&rdquo; without inventing data.
        </p>
        <button
          type="submit"
          disabled={isProcessing || text.trim().length < 5}
          className="inline-flex items-center gap-2 rounded-lg bg-teal-700 px-5 py-2.5 text-sm font-semibold text-white hover:bg-teal-800 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-700 disabled:cursor-not-allowed disabled:opacity-50 whitespace-nowrap shrink-0"
        >
          {isProcessing ? 'Processing Data...' : 'Process Data'}
        </button>
      </div>
    </form>
  );
};

export type ColumnDataType = 'text' | 'number' | 'currency' | 'date' | 'boolean';

export type CellValue = string | number | boolean | null;

export interface SheetColumn {
  key: string;
  header: string;
  type: ColumnDataType;
  currencySymbol?: string;
}

export interface SheetData {
  id: string;
  name: string;
  category: string;
  description?: string;
  columns: SheetColumn[];
  rows: Array<Record<string, CellValue>>;
  duplicateRowIndices?: number[];
  missingCellCount?: number;
}

export interface QualityWarning {
  severity: 'info' | 'warning';
  sheetName?: string;
  message: string;
  details?: string;
}

export interface StructuredWorkbook {
  workbookName: string;
  detectedDataType: string;
  isSampleData: boolean;
  summary: string;
  warnings: QualityWarning[];
  duplicateRowsDetected: number;
  missingValuesDetected: number;
  sheets: SheetData[];
}

export type SampleCategory =
  | 'Employee and Salary Data'
  | 'Student Records'
  | 'Purchase Invoices'
  | 'Sales Transactions'
  | 'Product Inventory'
  | 'Customer Records'
  | 'Monthly Expenses'
  | 'Attendance Records'
  | 'Business Reports'
  | 'Custom Dataset';

export interface SampleGenerationRequest {
  datasetName: string;
  category: SampleCategory;
  recordCount: number;
  columnCount?: number;
  customInstructions?: string;
}

export interface ParsedSpreadsheetSheet {
  sheetName: string;
  headers: string[];
  rows: Array<Array<string | number | boolean | null>>;
}

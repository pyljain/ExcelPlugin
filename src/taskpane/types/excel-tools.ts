// Type definitions for Excel tools

export interface ReadRangeInput {
  range: string;
}

export interface WriteRangeInput {
  range: string;
  formulas?: any[][];
  values?: any[][];
}

export interface ToolResult<T = any> {
  success: boolean;
  data?: T;
  error?: string;
}

export type ToolExecutor<TInput = any, TOutput = any> = (input: TInput) => Promise<ToolResult<TOutput>>;

// Worksheet Management
export interface SetActiveSheetInput {
  sheet_name: string;
}

export interface CreateSheetInput {
  name?: string;
  position?: "first" | "last" | number;
}

export interface RenameSheetInput {
  old_name: string;
  new_name: string;
}

export interface DeleteSheetInput {
  sheet_name: string;
}

export interface CopySheetInput {
  source_sheet: string;
  new_name?: string;
  position?: "first" | "last" | number;
}

export interface HideUnhideSheetInput {
  sheet_name: string;
  visible: boolean;
}

export interface GetSheetInfoInput {
  sheet_name: string;
}

// Range Operations
export interface CopyRangeInput {
  source_range: string;
  destination_range: string;
  source_sheet?: string;
  destination_sheet?: string;
  copy_option?: "all" | "values" | "formulas" | "formats";
}

export interface ClearRangeInput {
  range: string;
  sheet_name?: string;
  clear_type?: "contents" | "formats" | "all";
}

export interface InsertDeleteCellsInput {
  range: string;
  operation: "insert" | "delete";
  shift: "down" | "right" | "up" | "left";
}

export interface GetUsedRangeInput {
  sheet_name?: string;
}

export interface FindCellsInput {
  search_value: string;
  sheet_name?: string;
  search_in?: "values" | "formulas";
  match_case?: boolean;
}

export interface GetSpecialCellsInput {
  range: string;
  cell_type: "formulas" | "constants" | "blanks" | "errors";
}

// Formula & Named Range
export interface InsertFormulaInput {
  range: string;
  formula: string;
}

export interface EvaluateFormulaInput {
  formula: string;
}

export interface CreateNamedRangeInput {
  name: string;
  refers_to: string;
  scope?: "workbook" | string; // workbook or sheet name
}

export interface DeleteNamedRangeInput {
  name: string;
}

export interface GetFormulaErrorsInput {
  range: string;
  sheet_name?: string;
}

// Table Operations
export interface CreateTableInput {
  range: string;
  has_headers?: boolean;
  table_name?: string;
  table_style?: string;
}

export interface ListTablesInput {
  sheet_name?: string;
}

export interface GetTableDataInput {
  table_name: string;
  include_headers?: boolean;
}

export interface AddTableColumnInput {
  table_name: string;
  column_name: string;
  formula?: string;
}

export interface DeleteTableInput {
  table_name: string;
}

export interface FilterTableInput {
  table_name: string;
  column_name: string;
  filter_values: any[];
}

// Pivot Table
export interface CreatePivotTableInput {
  name: string;
  source_range: string;
  destination_cell: string;
  rows?: string[]; // Field names for row hierarchy
  columns?: string[]; // Field names for column hierarchy
  values?: Array<{ field: string; aggregation?: string }>; // Value fields with aggregation function
  filters?: string[]; // Field names for filters
}

export interface UpdatePivotTableInput {
  pivot_table_name: string;
  rows?: string[]; // Update row fields
  columns?: string[]; // Update column fields
  values?: Array<{ field: string; aggregation?: string }>; // Update value fields
  filters?: string[]; // Update filter fields
}

export interface RefreshPivotTableInput {
  pivot_table_name?: string; // if not provided, refresh all
}

export interface ListPivotTablesInput {
  sheet_name?: string;
}

export interface GetPivotTableInfoInput {
  pivot_table_name: string;
}

// Chart Operations
export interface CreateChartInput {
  chart_type: string;
  source_range: string;
  chart_title?: string;
  destination_sheet?: string;
}

export interface ListChartsInput {
  sheet_name?: string;
}

export interface DeleteChartInput {
  chart_name: string;
  sheet_name?: string;
}

// Data Manipulation
export interface SortRangeInput {
  range: string;
  sort_fields: Array<{ column: number; ascending: boolean }>;
  has_headers?: boolean;
}

export interface RemoveDuplicatesInput {
  range: string;
  columns: number[];
  has_headers?: boolean;
}

export interface TransposeDataInput {
  source_range: string;
  destination_range: string;
}

export interface FindReplaceInput {
  find_what: string;
  replace_with: string;
  range?: string;
  match_case?: boolean;
  match_entire_cell?: boolean;
  search_formulas?: boolean;
}

// Formatting
export interface ApplyNumberFormatInput {
  range: string;
  format_string: string;
}

export interface SetCellFormatInput {
  range: string;
  format: {
    font?: {
      name?: string;
      size?: number;
      bold?: boolean;
      italic?: boolean;
      color?: string;
    };
    fill?: {
      color?: string;
    };
    border?: {
      style?: string;
      color?: string;
    };
    alignment?: {
      horizontal?: string;
      vertical?: string;
    };
  };
}

export interface AutoFitInput {
  range: string;
  dimension: "columns" | "rows";
}

export interface SetCellColorInput {
  range: string;
  color: string;
  sheet_name?: string;
}

export interface SetFontColorInput {
  range: string;
  color: string;
  sheet_name?: string;
}

export interface SetFontStyleInput {
  range: string;
  bold?: boolean;
  italic?: boolean;
  underline?: string;
  sheet_name?: string;
}

export interface SetFontSizeInput {
  range: string;
  size: number;
  sheet_name?: string;
}

export interface SetTextAlignmentInput {
  range: string;
  horizontal?: string;
  vertical?: string;
  sheet_name?: string;
}

// Data Validation
export interface AddValidationInput {
  range: string;
  validation_type: "list" | "whole" | "decimal" | "date" | "text_length";
  criteria: any;
}

export interface GetValidationRulesInput {
  range: string;
}

export interface RemoveValidationInput {
  range: string;
}

// Search & Analysis
export interface SearchWorkbookInput {
  search_term: string;
  search_in?: "values" | "formulas";
  match_case?: boolean;
}

export interface GetStatisticsInput {
  range: string;
  sheet_name?: string;
}

export interface DetectDataTypesInput {
  range: string;
  has_headers?: boolean;
}

// Comments
export interface AddCommentInput {
  cell_address: string;
  comment_text: string;
}

export interface GetCommentsInput {
  range?: string;
  sheet_name?: string;
}

export interface DeleteCommentInput {
  cell_address: string;
}

// Protection
export interface ProtectSheetInput {
  sheet_name: string;
  protect: boolean;
  password?: string;
}

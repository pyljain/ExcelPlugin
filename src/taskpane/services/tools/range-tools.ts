// Excel tool implementations

import { ToolDefinition } from "../../types/anthropic";
import * as Types from "../../types/excel-tools";

// ============================================================================
// RANGE OPERATIONS
// ============================================================================

export const readRangeTool: ToolDefinition = {
  name: "read_range",
  description: "Read values and formulas from a range of cells in the active Excel worksheet. Returns both the cell content (formulas/text) and calculated values. Supports full column/row references like 'A:A' or '1:1' which will read all data in that column/row.",
  input_schema: {
    type: "object",
    properties: {
      range: {
        type: "string",
        description: "The Excel range to read from (e.g., 'A1', 'A1:B5', 'A:A' for entire column A, '1:1' for entire row 1)",
      },
    },
    required: ["range"],
  },
};

export async function executeReadRange(input: Types.ReadRangeInput): Promise<Types.ToolResult<{ formulas: any[][], values: any[][] }>> {
  try {
    let formulas: any[][] = [];
    let values: any[][] = [];

    await Excel.run(async (context) => {
      // Parse sheet name from range if present (e.g., "Sheet1!A1:B5")
      let sheetName: string | undefined;
      let rangeAddress: string = input.range;

      const sheetSeparatorIndex = input.range.indexOf('!');
      if (sheetSeparatorIndex !== -1) {
        sheetName = input.range.substring(0, sheetSeparatorIndex).replace(/'/g, ''); // Remove quotes
        rangeAddress = input.range.substring(sheetSeparatorIndex + 1);
      }

      // Get the appropriate sheet
      const sheet = sheetName
        ? context.workbook.worksheets.getItem(sheetName)
        : context.workbook.worksheets.getActiveWorksheet();

      let range: Excel.Range;

      // Handle full column/row references like "A:A", "1:1", etc.
      if (rangeAddress.match(/^[A-Z]+:[A-Z]+$/i) || rangeAddress.match(/^\d+:\d+$/)) {
        const usedRange = sheet.getUsedRange();
        range = usedRange.getIntersection(sheet.getRange(rangeAddress));
      } else {
        range = sheet.getRange(rangeAddress);
      }

      range.load("formulas");
      range.load("values");
      await context.sync();
      formulas = range.formulas;
      values = range.values;
    });

    return {
      success: true,
      data: {
        formulas: formulas,
        values: values,
      },
    };
  } catch (error) {
    return {
      success: false,
      error: `Failed to read range '${input.range}': ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const writeRangeTool: ToolDefinition = {
  name: "write_range",
  description: "Write values or formulas to a range of cells in the active Excel worksheet. You can specify 'formulas' to write formulas/text, 'values' to write calculated values, or both. Arrays must be 2D and match the range dimensions.",
  input_schema: {
    type: "object",
    properties: {
      range: {
        type: "string",
        description: "The Excel range to write to (e.g., 'A1', 'A1:B5', or 'Sheet1!A1:B5')",
      },
      formulas: {
        type: "array",
        description: "2D array of formulas/text to write. Each inner array represents a row. Strings starting with '=' are treated as formulas (e.g., '=SUM(A1:A5)'). For a single cell, use [[value]].",
        items: {
          type: "array",
        },
      },
      values: {
        type: "array",
        description: "2D array of calculated values to write. Each inner array represents a row. This writes the raw values and will overwrite any formulas. For a single cell, use [[value]].",
        items: {
          type: "array",
        },
      },
    },
    required: ["range"],
  },
};

export async function executeWriteRange(input: Types.WriteRangeInput): Promise<Types.ToolResult<void>> {
  try {
    if (!input.formulas && !input.values) {
      return {
        success: false,
        error: "Must provide either 'formulas' or 'values' parameter",
      };
    }

    // Validate formulas for external references
    if (input.formulas) {
      const formulaStr = JSON.stringify(input.formulas);
      if (formulaStr.includes('http://') || formulaStr.includes('https://') || formulaStr.includes('[') && formulaStr.includes(']') && formulaStr.includes('.xlsx')) {
        return {
          success: false,
          error: "ERROR: Formulas contain external workbook references (URLs or file paths). Only use references within the current workbook. Use format: 'SheetName'!Range or just Range for current sheet.",
        };
      }
    }

    await Excel.run(async (context) => {
      // Parse sheet name from range if present (e.g., "Sheet1!A1:B5")
      let sheetName: string | undefined;
      let rangeAddress: string = input.range;

      const sheetSeparatorIndex = input.range.indexOf('!');
      if (sheetSeparatorIndex !== -1) {
        sheetName = input.range.substring(0, sheetSeparatorIndex).replace(/'/g, ''); // Remove quotes
        rangeAddress = input.range.substring(sheetSeparatorIndex + 1);
      }

      // Get the appropriate sheet
      const sheet = sheetName
        ? context.workbook.worksheets.getItem(sheetName)
        : context.workbook.worksheets.getActiveWorksheet();

      const range = sheet.getRange(rangeAddress);

      if (input.formulas) {
        range.formulas = input.formulas;
      }
      if (input.values) {
        range.values = input.values;
      }

      await context.sync();
    });

    return {
      success: true,
    };
  } catch (error) {
    return {
      success: false,
      error: `Failed to write to range '${input.range}': ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const copyRangeTool: ToolDefinition = {
  name: "copy_range",
  description: "Copy a range of cells to another location. Can copy to same or different sheet.",
  input_schema: {
    type: "object",
    properties: {
      source_range: {
        type: "string",
        description: "Source range address (e.g., 'A1:B10')",
      },
      destination_range: {
        type: "string",
        description: "Destination range address (e.g., 'D1')",
      },
      source_sheet: {
        type: "string",
        description: "Source sheet name (optional, uses active sheet if not provided)",
      },
      destination_sheet: {
        type: "string",
        description: "Destination sheet name (optional, uses active sheet if not provided)",
      },
      copy_option: {
        type: "string",
        description: "What to copy: 'all' (default), 'values', 'formulas', 'formats'",
      },
    },
    required: ["source_range", "destination_range"],
  },
};

export async function executeCopyRange(input: Types.CopyRangeInput): Promise<Types.ToolResult<void>> {
  try {
    await Excel.run(async (context) => {
      const sourceSheet = input.source_sheet
        ? context.workbook.worksheets.getItem(input.source_sheet)
        : context.workbook.worksheets.getActiveWorksheet();

      const destSheet = input.destination_sheet
        ? context.workbook.worksheets.getItem(input.destination_sheet)
        : context.workbook.worksheets.getActiveWorksheet();

      const sourceRange = sourceSheet.getRange(input.source_range);
      const destRange = destSheet.getRange(input.destination_range);

      const copyType = input.copy_option || "all";

      if (copyType === "all") {
        sourceRange.copyFrom(sourceRange, Excel.RangeCopyType.all);
        destRange.copyFrom(sourceRange, Excel.RangeCopyType.all);
      } else if (copyType === "values") {
        sourceRange.load("values");
        await context.sync();
        destRange.values = sourceRange.values;
      } else if (copyType === "formulas") {
        sourceRange.load("formulas");
        await context.sync();
        destRange.formulas = sourceRange.formulas;
      } else if (copyType === "formats") {
        destRange.copyFrom(sourceRange, Excel.RangeCopyType.formats);
      }

      await context.sync();
    });

    return { success: true };
  } catch (error) {
    return {
      success: false,
      error: `Failed to copy range: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const clearRangeTool: ToolDefinition = {
  name: "clear_range",
  description: "Clear contents, formats, or both from a range of cells.",
  input_schema: {
    type: "object",
    properties: {
      range: {
        type: "string",
        description: "Range to clear (e.g., 'A1:B10')",
      },
      sheet_name: {
        type: "string",
        description: "Sheet name (optional, uses active sheet if not provided)",
      },
      clear_type: {
        type: "string",
        description: "'contents', 'formats', or 'all' (default is 'all')",
      },
    },
    required: ["range"],
  },
};

export async function executeClearRange(input: Types.ClearRangeInput): Promise<Types.ToolResult<void>> {
  try {
    await Excel.run(async (context) => {
      const sheet = input.sheet_name
        ? context.workbook.worksheets.getItem(input.sheet_name)
        : context.workbook.worksheets.getActiveWorksheet();

      const range = sheet.getRange(input.range);
      const clearType = input.clear_type || "all";

      if (clearType === "contents") {
        range.clear(Excel.ClearApplyTo.contents);
      } else if (clearType === "formats") {
        range.clear(Excel.ClearApplyTo.formats);
      } else {
        range.clear(Excel.ClearApplyTo.all);
      }

      await context.sync();
    });

    return { success: true };
  } catch (error) {
    return {
      success: false,
      error: `Failed to clear range: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const getUsedRangeTool: ToolDefinition = {
  name: "get_used_range",
  description: "Get the used range (non-empty cells) of a worksheet. Returns the address and dimensions.",
  input_schema: {
    type: "object",
    properties: {
      sheet_name: {
        type: "string",
        description: "Sheet name (optional, uses active sheet if not provided)",
      },
    },
    required: [],
  },
};

export async function executeGetUsedRange(input: Types.GetUsedRangeInput): Promise<Types.ToolResult<any>> {
  try {
    let rangeInfo: any = {};
    await Excel.run(async (context) => {
      const sheet = input.sheet_name
        ? context.workbook.worksheets.getItem(input.sheet_name)
        : context.workbook.worksheets.getActiveWorksheet();

      const usedRange = sheet.getUsedRange();
      usedRange.load("address, rowCount, columnCount");
      await context.sync();

      rangeInfo = {
        address: usedRange.address,
        rowCount: usedRange.rowCount,
        columnCount: usedRange.columnCount,
      };
    });

    return { success: true, data: rangeInfo };
  } catch (error) {
    return {
      success: false,
      error: `Failed to get used range: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const findCellsTool: ToolDefinition = {
  name: "find_cells",
  description: "Find cells that match a search value. Can search in values or formulas.",
  input_schema: {
    type: "object",
    properties: {
      search_value: {
        type: "string",
        description: "Value to search for",
      },
      sheet_name: {
        type: "string",
        description: "Sheet name (optional, searches active sheet if not provided)",
      },
      search_in: {
        type: "string",
        description: "'values' or 'formulas' (default: 'values')",
      },
      match_case: {
        type: "boolean",
        description: "Case-sensitive search (default: false)",
      },
    },
    required: ["search_value"],
  },
};

export async function executeFindCells(input: Types.FindCellsInput): Promise<Types.ToolResult<any[]>> {
  try {
    let matches: any[] = [];
    await Excel.run(async (context) => {
      const sheet = input.sheet_name
        ? context.workbook.worksheets.getItem(input.sheet_name)
        : context.workbook.worksheets.getActiveWorksheet();

      const usedRange = sheet.getUsedRange();
      usedRange.load("address, values");
      await context.sync();

      // Manual search through values
      const values = usedRange.values;
      const searchValue = input.match_case ? input.search_value : input.search_value.toLowerCase();

      for (let row = 0; row < values.length; row++) {
        for (let col = 0; col < values[row].length; col++) {
          const cellValue = String(values[row][col]);
          const compareValue = input.match_case ? cellValue : cellValue.toLowerCase();

          if (compareValue.includes(searchValue)) {
            matches.push({
              address: `R${row + 1}C${col + 1}`,
              value: cellValue,
            });
          }
        }
      }
    });

    return { success: true, data: matches };
  } catch (error) {
    return {
      success: false,
      error: `Failed to find cells: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

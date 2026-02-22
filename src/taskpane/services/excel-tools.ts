// Excel tool implementations

import { ToolDefinition } from "../types/anthropic";
import * as Types from "../types/excel-tools";

// ============================================================================
// WORKSHEET MANAGEMENT TOOLS
// ============================================================================

export const listSheetsTool: ToolDefinition = {
  name: "list_sheets",
  description: "List all worksheets in the workbook with their properties (name, visibility, index, position).",
  input_schema: {
    type: "object",
    properties: {},
    required: [],
  },
};

export async function executeListSheets(): Promise<Types.ToolResult<any[]>> {
  try {
    let sheets: any[] = [];
    await Excel.run(async (context) => {
      const worksheets = context.workbook.worksheets;
      worksheets.load("items/name, items/position, items/visibility");
      await context.sync();

      sheets = worksheets.items.map((sheet, index) => ({
        name: sheet.name,
        position: sheet.position,
        visibility: sheet.visibility,
        index: index,
      }));
    });

    return { success: true, data: sheets };
  } catch (error) {
    return {
      success: false,
      error: `Failed to list sheets: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const getActiveSheetTool: ToolDefinition = {
  name: "get_active_sheet",
  description: "Get the currently active worksheet name and properties.",
  input_schema: {
    type: "object",
    properties: {},
    required: [],
  },
};

export async function executeGetActiveSheet(): Promise<Types.ToolResult<any>> {
  try {
    let sheetInfo: any = {};
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      sheet.load("name, position, visibility");
      await context.sync();

      sheetInfo = {
        name: sheet.name,
        position: sheet.position,
        visibility: sheet.visibility,
      };
    });

    return { success: true, data: sheetInfo };
  } catch (error) {
    return {
      success: false,
      error: `Failed to get active sheet: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const setActiveSheetTool: ToolDefinition = {
  name: "set_active_sheet",
  description: "Switch to a specific worksheet by name, making it the active sheet.",
  input_schema: {
    type: "object",
    properties: {
      sheet_name: {
        type: "string",
        description: "The name of the sheet to activate",
      },
    },
    required: ["sheet_name"],
  },
};

export async function executeSetActiveSheet(input: Types.SetActiveSheetInput): Promise<Types.ToolResult<void>> {
  try {
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getItem(input.sheet_name);
      sheet.activate();
      await context.sync();
    });

    return { success: true };
  } catch (error) {
    return {
      success: false,
      error: `Failed to activate sheet '${input.sheet_name}': ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const createSheetTool: ToolDefinition = {
  name: "create_sheet",
  description: "Create a new worksheet with optional name and position.",
  input_schema: {
    type: "object",
    properties: {
      name: {
        type: "string",
        description: "Name for the new sheet (optional, will auto-generate if not provided)",
      },
      position: {
        type: ["string", "number"],
        description: "Position: 'first', 'last', or a number for index (optional, defaults to end)",
      },
    },
    required: [],
  },
};

export async function executeCreateSheet(input: Types.CreateSheetInput): Promise<Types.ToolResult<any>> {
  try {
    let newSheetInfo: any = {};
    await Excel.run(async (context) => {
      const sheets = context.workbook.worksheets;
      let newSheet: Excel.Worksheet;

      if (input.name) {
        newSheet = sheets.add(input.name);
      } else {
        newSheet = sheets.add();
      }

      // Set position if specified
      if (input.position === "first") {
        newSheet.position = 0;
      } else if (typeof input.position === "number") {
        newSheet.position = input.position;
      }
      // "last" is default behavior

      newSheet.load("name, position");
      await context.sync();

      newSheetInfo = {
        name: newSheet.name,
        position: newSheet.position,
      };
    });

    return { success: true, data: newSheetInfo };
  } catch (error) {
    return {
      success: false,
      error: `Failed to create sheet: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const renameSheetTool: ToolDefinition = {
  name: "rename_sheet",
  description: "Rename an existing worksheet.",
  input_schema: {
    type: "object",
    properties: {
      old_name: {
        type: "string",
        description: "Current name of the sheet",
      },
      new_name: {
        type: "string",
        description: "New name for the sheet",
      },
    },
    required: ["old_name", "new_name"],
  },
};

export async function executeRenameSheet(input: Types.RenameSheetInput): Promise<Types.ToolResult<void>> {
  try {
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getItem(input.old_name);
      sheet.name = input.new_name;
      await context.sync();
    });

    return { success: true };
  } catch (error) {
    return {
      success: false,
      error: `Failed to rename sheet: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const deleteSheetTool: ToolDefinition = {
  name: "delete_sheet",
  description: "Delete a worksheet by name. Warning: This cannot be undone!",
  input_schema: {
    type: "object",
    properties: {
      sheet_name: {
        type: "string",
        description: "Name of the sheet to delete",
      },
    },
    required: ["sheet_name"],
  },
};

export async function executeDeleteSheet(input: Types.DeleteSheetInput): Promise<Types.ToolResult<void>> {
  try {
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getItem(input.sheet_name);
      sheet.delete();
      await context.sync();
    });

    return { success: true };
  } catch (error) {
    return {
      success: false,
      error: `Failed to delete sheet '${input.sheet_name}': ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const copySheetTool: ToolDefinition = {
  name: "copy_sheet",
  description: "Create a copy of an existing worksheet.",
  input_schema: {
    type: "object",
    properties: {
      source_sheet: {
        type: "string",
        description: "Name of the sheet to copy",
      },
      new_name: {
        type: "string",
        description: "Name for the copied sheet (optional)",
      },
      position: {
        type: ["string", "number"],
        description: "Position: 'first', 'last', or index number (optional)",
      },
    },
    required: ["source_sheet"],
  },
};

export async function executeCopySheet(input: Types.CopySheetInput): Promise<Types.ToolResult<any>> {
  try {
    let copiedSheetInfo: any = {};
    await Excel.run(async (context) => {
      const sourceSheet = context.workbook.worksheets.getItem(input.source_sheet);
      const copiedSheet = sourceSheet.copy(Excel.WorksheetPositionType.end);

      if (input.new_name) {
        copiedSheet.name = input.new_name;
      }

      if (input.position === "first") {
        copiedSheet.position = 0;
      } else if (typeof input.position === "number") {
        copiedSheet.position = input.position;
      }

      copiedSheet.load("name, position");
      await context.sync();

      copiedSheetInfo = {
        name: copiedSheet.name,
        position: copiedSheet.position,
      };
    });

    return { success: true, data: copiedSheetInfo };
  } catch (error) {
    return {
      success: false,
      error: `Failed to copy sheet: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const hideUnhideSheetTool: ToolDefinition = {
  name: "hide_unhide_sheet",
  description: "Hide or unhide a worksheet.",
  input_schema: {
    type: "object",
    properties: {
      sheet_name: {
        type: "string",
        description: "Name of the sheet",
      },
      visible: {
        type: "boolean",
        description: "true to show, false to hide",
      },
    },
    required: ["sheet_name", "visible"],
  },
};

export async function executeHideUnhideSheet(input: Types.HideUnhideSheetInput): Promise<Types.ToolResult<void>> {
  try {
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getItem(input.sheet_name);
      sheet.visibility = input.visible ? Excel.SheetVisibility.visible : Excel.SheetVisibility.hidden;
      await context.sync();
    });

    return { success: true };
  } catch (error) {
    return {
      success: false,
      error: `Failed to change sheet visibility: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const getSheetInfoTool: ToolDefinition = {
  name: "get_sheet_info",
  description: "Get detailed information about a worksheet including used range, row/column count.",
  input_schema: {
    type: "object",
    properties: {
      sheet_name: {
        type: "string",
        description: "Name of the sheet",
      },
    },
    required: ["sheet_name"],
  },
};

export async function executeGetSheetInfo(input: Types.GetSheetInfoInput): Promise<Types.ToolResult<any>> {
  try {
    let info: any = {};
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getItem(input.sheet_name);
      sheet.load("name, position, visibility");

      const usedRange = sheet.getUsedRange();
      usedRange.load("address, rowCount, columnCount");

      await context.sync();

      info = {
        name: sheet.name,
        position: sheet.position,
        visibility: sheet.visibility,
        usedRange: usedRange.address,
        rowCount: usedRange.rowCount,
        columnCount: usedRange.columnCount,
      };
    });

    return { success: true, data: info };
  } catch (error) {
    return {
      success: false,
      error: `Failed to get sheet info: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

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

// ============================================================================
// FORMULA & NAMED RANGE TOOLS
// ============================================================================

export const insertFormulaTool: ToolDefinition = {
  name: "insert_formula",
  description: "Insert a formula into a range of cells. Formulas will automatically adjust references when copied.",
  input_schema: {
    type: "object",
    properties: {
      range: {
        type: "string",
        description: "Target range (e.g., 'A1' or 'A1:A10')",
      },
      formula: {
        type: "string",
        description: "Formula to insert (must start with '=')",
      },
    },
    required: ["range", "formula"],
  },
};

export async function executeInsertFormula(input: Types.InsertFormulaInput): Promise<Types.ToolResult<void>> {
  try {
    // Validate formula for external references
    if (input.formula.includes('http://') || input.formula.includes('https://') ||
        (input.formula.includes('[') && input.formula.includes(']') && input.formula.includes('.xlsx'))) {
      return {
        success: false,
        error: "ERROR: Formula contains external workbook references (URLs or file paths). Only use references within the current workbook. Use format: 'SheetName'!Range or just Range for current sheet.",
      };
    }

    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const range = sheet.getRange(input.range);
      range.formulas = [[input.formula]];
      await context.sync();
    });

    return { success: true };
  } catch (error) {
    return {
      success: false,
      error: `Failed to insert formula: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const createNamedRangeTool: ToolDefinition = {
  name: "create_named_range",
  description: "Create a named range that can be referenced in formulas by name.",
  input_schema: {
    type: "object",
    properties: {
      name: {
        type: "string",
        description: "Name for the range (e.g., 'SalesData')",
      },
      refers_to: {
        type: "string",
        description: "Range address (e.g., 'Sheet1!A1:B10')",
      },
      scope: {
        type: "string",
        description: "'workbook' or sheet name (default: 'workbook')",
      },
    },
    required: ["name", "refers_to"],
  },
};

export async function executeCreateNamedRange(input: Types.CreateNamedRangeInput): Promise<Types.ToolResult<void>> {
  try {
    await Excel.run(async (context) => {
      const scope = input.scope === "workbook" || !input.scope
        ? context.workbook
        : context.workbook.worksheets.getItem(input.scope);

      scope.names.add(input.name, input.refers_to);
      await context.sync();
    });

    return { success: true };
  } catch (error) {
    return {
      success: false,
      error: `Failed to create named range: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const listNamedRangesTool: ToolDefinition = {
  name: "list_named_ranges",
  description: "List all named ranges in the workbook with their definitions.",
  input_schema: {
    type: "object",
    properties: {},
    required: [],
  },
};

export async function executeListNamedRanges(): Promise<Types.ToolResult<any[]>> {
  try {
    let namedRanges: any[] = [];
    await Excel.run(async (context) => {
      const names = context.workbook.names;
      names.load("items/name, items/formula, items/type");
      await context.sync();

      namedRanges = names.items.map((name) => ({
        name: name.name,
        formula: name.formula,
        type: name.type,
      }));
    });

    return { success: true, data: namedRanges };
  } catch (error) {
    return {
      success: false,
      error: `Failed to list named ranges: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const deleteNamedRangeTool: ToolDefinition = {
  name: "delete_named_range",
  description: "Delete a named range by name.",
  input_schema: {
    type: "object",
    properties: {
      name: {
        type: "string",
        description: "Name of the range to delete",
      },
    },
    required: ["name"],
  },
};

export async function executeDeleteNamedRange(input: Types.DeleteNamedRangeInput): Promise<Types.ToolResult<void>> {
  try {
    await Excel.run(async (context) => {
      const namedItem = context.workbook.names.getItem(input.name);
      namedItem.delete();
      await context.sync();
    });

    return { success: true };
  } catch (error) {
    return {
      success: false,
      error: `Failed to delete named range: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

// ============================================================================
// TABLE OPERATIONS
// ============================================================================

export const createTableTool: ToolDefinition = {
  name: "create_table",
  description: "Convert a range into an Excel Table with headers and optional styling.",
  input_schema: {
    type: "object",
    properties: {
      range: {
        type: "string",
        description: "Range to convert to table (e.g., 'A1:D10')",
      },
      has_headers: {
        type: "boolean",
        description: "Whether the first row contains headers (default: true)",
      },
      table_name: {
        type: "string",
        description: "Name for the table (optional)",
      },
      table_style: {
        type: "string",
        description: "Table style name (optional, e.g., 'TableStyleMedium2')",
      },
    },
    required: ["range"],
  },
};

export async function executeCreateTable(input: Types.CreateTableInput): Promise<Types.ToolResult<any>> {
  try {
    let tableInfo: any = {};
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const range = sheet.getRange(input.range);

      const table = sheet.tables.add(range, input.has_headers !== false);

      if (input.table_name) {
        table.name = input.table_name;
      }

      if (input.table_style) {
        table.style = input.table_style;
      }

      table.load("name, id");
      await context.sync();

      tableInfo = {
        name: table.name,
        id: table.id,
      };
    });

    return { success: true, data: tableInfo };
  } catch (error) {
    return {
      success: false,
      error: `Failed to create table: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const listTablesTool: ToolDefinition = {
  name: "list_tables",
  description: "List all Excel Tables in the workbook or a specific sheet.",
  input_schema: {
    type: "object",
    properties: {
      sheet_name: {
        type: "string",
        description: "Sheet name (optional, lists all tables if not provided)",
      },
    },
    required: [],
  },
};

export async function executeListTables(input: Types.ListTablesInput): Promise<Types.ToolResult<any[]>> {
  try {
    let tables: any[] = [];
    await Excel.run(async (context) => {
      let tableCollection: Excel.TableCollection;

      if (input.sheet_name) {
        const sheet = context.workbook.worksheets.getItem(input.sheet_name);
        tableCollection = sheet.tables;
      } else {
        tableCollection = context.workbook.tables;
      }

      tableCollection.load("items/name, items/id");
      await context.sync();

      for (const table of tableCollection.items) {
        const range = table.getRange();
        const worksheet = table.worksheet;
        range.load("address, rowCount, columnCount");
        worksheet.load("name");
      }
      await context.sync();

      tables = tableCollection.items.map((table) => ({
        name: table.name,
        id: table.id,
        range: table.getRange().address,
        sheet: table.worksheet.name,
        rowCount: table.getRange().rowCount,
        columnCount: table.getRange().columnCount,
      }));
    });

    return { success: true, data: tables };
  } catch (error) {
    return {
      success: false,
      error: `Failed to list tables: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const getTableDataTool: ToolDefinition = {
  name: "get_table_data",
  description: "Read all data from an Excel Table, optionally including headers.",
  input_schema: {
    type: "object",
    properties: {
      table_name: {
        type: "string",
        description: "Name of the table",
      },
      include_headers: {
        type: "boolean",
        description: "Include header row in results (default: true)",
      },
    },
    required: ["table_name"],
  },
};

export async function executeGetTableData(input: Types.GetTableDataInput): Promise<Types.ToolResult<any>> {
  try {
    let tableData: any = {};
    await Excel.run(async (context) => {
      const table = context.workbook.tables.getItem(input.table_name);

      const dataRange = table.getDataBodyRange();
      dataRange.load("values");

      if (input.include_headers !== false) {
        const headerRange = table.getHeaderRowRange();
        headerRange.load("values");
        await context.sync();

        tableData = {
          headers: headerRange.values[0],
          data: dataRange.values,
        };
      } else {
        await context.sync();
        tableData = {
          data: dataRange.values,
        };
      }
    });

    return { success: true, data: tableData };
  } catch (error) {
    return {
      success: false,
      error: `Failed to get table data: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const deleteTableTool: ToolDefinition = {
  name: "delete_table",
  description: "Delete an Excel Table (converts back to normal range).",
  input_schema: {
    type: "object",
    properties: {
      table_name: {
        type: "string",
        description: "Name of the table to delete",
      },
    },
    required: ["table_name"],
  },
};

export async function executeDeleteTable(input: Types.DeleteTableInput): Promise<Types.ToolResult<void>> {
  try {
    await Excel.run(async (context) => {
      const table = context.workbook.tables.getItem(input.table_name);
      table.delete();
      await context.sync();
    });

    return { success: true };
  } catch (error) {
    return {
      success: false,
      error: `Failed to delete table: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

// ============================================================================
// PIVOT TABLE OPERATIONS
// ============================================================================

export const createPivotTableTool: ToolDefinition = {
  name: "create_pivot_table",
  description: "Create a new pivot table from a data range with specified rows, columns, values, and filters. This is a powerful tool for data analysis and summarization.",
  input_schema: {
    type: "object",
    properties: {
      name: {
        type: "string",
        description: "Name for the pivot table (must be unique)",
      },
      source_range: {
        type: "string",
        description: "Source data range including headers (e.g., 'Sheet1!A1:E100' or 'DataTable')",
      },
      destination_cell: {
        type: "string",
        description: "Where to place the pivot table (e.g., 'Sheet2!A1')",
      },
      rows: {
        type: "array",
        description: "Field names to use as row labels (array of column header names)",
        items: {
          type: "string",
        },
      },
      columns: {
        type: "array",
        description: "Field names to use as column labels (array of column header names)",
        items: {
          type: "string",
        },
      },
      values: {
        type: "array",
        description: "Value fields to aggregate. Each object has 'field' (column name) and optional 'aggregation' (sum/count/average/max/min)",
        items: {
          type: "object",
        },
      },
      filters: {
        type: "array",
        description: "Field names to use as filters (array of column header names)",
        items: {
          type: "string",
        },
      },
    },
    required: ["name", "source_range", "destination_cell"],
  },
};

export async function executeCreatePivotTable(input: Types.CreatePivotTableInput): Promise<Types.ToolResult<any>> {
  try {
    let pivotInfo: any = {};
    await Excel.run(async (context) => {
      const workbook = context.workbook;

      // Parse source range
      let sourceSheet: string | undefined;
      let sourceAddress: string = input.source_range;
      const sourceSeparatorIndex = input.source_range.indexOf('!');
      if (sourceSeparatorIndex !== -1) {
        sourceSheet = input.source_range.substring(0, sourceSeparatorIndex).replace(/'/g, '');
        sourceAddress = input.source_range.substring(sourceSeparatorIndex + 1);
      }

      // Get source range
      const sheet = sourceSheet
        ? workbook.worksheets.getItem(sourceSheet)
        : workbook.worksheets.getActiveWorksheet();
      const sourceRange = sheet.getRange(sourceAddress);

      // Parse destination
      let destSheet: string | undefined;
      let destAddress: string = input.destination_cell;
      const destSeparatorIndex = input.destination_cell.indexOf('!');
      if (destSeparatorIndex !== -1) {
        destSheet = input.destination_cell.substring(0, destSeparatorIndex).replace(/'/g, '');
        destAddress = input.destination_cell.substring(destSeparatorIndex + 1);
      }

      const destinationSheet = destSheet
        ? workbook.worksheets.getItem(destSheet)
        : workbook.worksheets.getActiveWorksheet();
      const destination = destinationSheet.getRange(destAddress);

      // Create pivot table
      const pivotTable = workbook.pivotTables.add(input.name, sourceRange, destination);

      // Add row hierarchies
      if (input.rows) {
        for (const rowField of input.rows) {
          pivotTable.rowHierarchies.add(pivotTable.hierarchies.getItem(rowField));
        }
      }

      // Add column hierarchies
      if (input.columns) {
        for (const colField of input.columns) {
          pivotTable.columnHierarchies.add(pivotTable.hierarchies.getItem(colField));
        }
      }

      // Add value hierarchies
      if (input.values) {
        for (const valueField of input.values) {
          const dataHierarchy = pivotTable.dataHierarchies.add(pivotTable.hierarchies.getItem(valueField.field));

          // Set aggregation function if specified
          if (valueField.aggregation) {
            const aggFunction = valueField.aggregation.toLowerCase();
            if (aggFunction === 'sum') {
              dataHierarchy.summarizeBy = Excel.AggregationFunction.sum;
            } else if (aggFunction === 'count') {
              dataHierarchy.summarizeBy = Excel.AggregationFunction.count;
            } else if (aggFunction === 'average') {
              dataHierarchy.summarizeBy = Excel.AggregationFunction.average;
            } else if (aggFunction === 'max') {
              dataHierarchy.summarizeBy = Excel.AggregationFunction.max;
            } else if (aggFunction === 'min') {
              dataHierarchy.summarizeBy = Excel.AggregationFunction.min;
            }
          }
        }
      }

      // Add filter hierarchies
      if (input.filters) {
        for (const filterField of input.filters) {
          pivotTable.filterHierarchies.add(pivotTable.hierarchies.getItem(filterField));
        }
      }

      pivotTable.load("name, id");
      await context.sync();

      pivotInfo = {
        name: pivotTable.name,
        id: pivotTable.id,
      };
    });

    return { success: true, data: pivotInfo };
  } catch (error) {
    return {
      success: false,
      error: `Failed to create pivot table: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const getPivotTableInfoTool: ToolDefinition = {
  name: "get_pivot_table_info",
  description: "Get detailed information about a pivot table including its structure (rows, columns, values, filters).",
  input_schema: {
    type: "object",
    properties: {
      pivot_table_name: {
        type: "string",
        description: "Name of the pivot table",
      },
    },
    required: ["pivot_table_name"],
  },
};

export async function executeGetPivotTableInfo(input: Types.GetPivotTableInfoInput): Promise<Types.ToolResult<any>> {
  try {
    let info: any = {};
    await Excel.run(async (context) => {
      const pivotTable = context.workbook.pivotTables.getItem(input.pivot_table_name);

      pivotTable.load("name, id");

      const rowHierarchies = pivotTable.rowHierarchies;
      rowHierarchies.load("items/name");

      const columnHierarchies = pivotTable.columnHierarchies;
      columnHierarchies.load("items/name");

      const dataHierarchies = pivotTable.dataHierarchies;
      dataHierarchies.load("items/name, items/summarizeBy");

      const filterHierarchies = pivotTable.filterHierarchies;
      filterHierarchies.load("items/name");

      const worksheet = pivotTable.worksheet;
      worksheet.load("name");

      await context.sync();

      info = {
        name: pivotTable.name,
        id: pivotTable.id,
        sheet: worksheet.name,
        rows: rowHierarchies.items.map(h => h.name),
        columns: columnHierarchies.items.map(h => h.name),
        values: dataHierarchies.items.map(h => ({
          field: h.name,
          aggregation: h.summarizeBy,
        })),
        filters: filterHierarchies.items.map(h => h.name),
      };
    });

    return { success: true, data: info };
  } catch (error) {
    return {
      success: false,
      error: `Failed to get pivot table info: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const refreshPivotTableTool: ToolDefinition = {
  name: "refresh_pivot_table",
  description: "Refresh a pivot table or all pivot tables to update with latest data.",
  input_schema: {
    type: "object",
    properties: {
      pivot_table_name: {
        type: "string",
        description: "Name of pivot table to refresh (optional, refreshes all if not provided)",
      },
    },
    required: [],
  },
};

export async function executeRefreshPivotTable(input: Types.RefreshPivotTableInput): Promise<Types.ToolResult<void>> {
  try {
    await Excel.run(async (context) => {
      if (input.pivot_table_name) {
        const pivotTable = context.workbook.pivotTables.getItem(input.pivot_table_name);
        pivotTable.refresh();
      } else {
        // Refresh all pivot tables
        const pivotTables = context.workbook.pivotTables;
        pivotTables.load("items");
        await context.sync();

        pivotTables.items.forEach((pt) => pt.refresh());
      }

      await context.sync();
    });

    return { success: true };
  } catch (error) {
    return {
      success: false,
      error: `Failed to refresh pivot table: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const listPivotTablesTool: ToolDefinition = {
  name: "list_pivot_tables",
  description: "List all pivot tables in the workbook or a specific sheet.",
  input_schema: {
    type: "object",
    properties: {
      sheet_name: {
        type: "string",
        description: "Sheet name (optional, lists all if not provided)",
      },
    },
    required: [],
  },
};

export async function executeListPivotTables(input: Types.ListPivotTablesInput): Promise<Types.ToolResult<any[]>> {
  try {
    let pivotTables: any[] = [];
    await Excel.run(async (context) => {
      const allPivotTables = context.workbook.pivotTables;
      allPivotTables.load("items/name, items/id");

      for (const pt of allPivotTables.items) {
        const worksheet = pt.worksheet;
        worksheet.load("name");
      }

      await context.sync();

      pivotTables = allPivotTables.items
        .filter((pt) => !input.sheet_name || pt.worksheet.name === input.sheet_name)
        .map((pt) => ({
          name: pt.name,
          id: pt.id,
          sheet: pt.worksheet.name,
        }));
    });

    return { success: true, data: pivotTables };
  } catch (error) {
    return {
      success: false,
      error: `Failed to list pivot tables: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

// ============================================================================
// CHART OPERATIONS
// ============================================================================

export const listChartsTool: ToolDefinition = {
  name: "list_charts",
  description: "List all charts in the workbook or a specific sheet.",
  input_schema: {
    type: "object",
    properties: {
      sheet_name: {
        type: "string",
        description: "Sheet name (optional, lists all charts if not provided)",
      },
    },
    required: [],
  },
};

export async function executeListCharts(input: Types.ListChartsInput): Promise<Types.ToolResult<any[]>> {
  try {
    let charts: any[] = [];
    await Excel.run(async (context) => {
      let chartCollection: Excel.ChartCollection;

      if (input.sheet_name) {
        const sheet = context.workbook.worksheets.getItem(input.sheet_name);
        chartCollection = sheet.charts;
      } else {
        // Get charts from all sheets
        const sheets = context.workbook.worksheets;
        sheets.load("items/name");
        await context.sync();

        for (const sheet of sheets.items) {
          const sheetCharts = sheet.charts;
          sheetCharts.load("items/name, items/id, items/chartType");
          await context.sync();

          charts.push(...sheetCharts.items.map((chart) => ({
            name: chart.name,
            id: chart.id,
            type: chart.chartType,
            sheet: sheet.name,
          })));
        }
        return;
      }

      chartCollection.load("items/name, items/id, items/chartType");
      await context.sync();

      charts = chartCollection.items.map((chart) => ({
        name: chart.name,
        id: chart.id,
        type: chart.chartType,
        sheet: input.sheet_name,
      }));
    });

    return { success: true, data: charts };
  } catch (error) {
    return {
      success: false,
      error: `Failed to list charts: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

// ============================================================================
// DATA MANIPULATION
// ============================================================================

export const sortRangeTool: ToolDefinition = {
  name: "sort_range",
  description: "Sort a range of data by one or more columns.",
  input_schema: {
    type: "object",
    properties: {
      range: {
        type: "string",
        description: "Range to sort (e.g., 'A1:C10')",
      },
      sort_fields: {
        type: "array",
        description: "Array of sort criteria. Each item: {column: number (0-based), ascending: boolean}",
        items: {
          type: "object",
        },
      },
      has_headers: {
        type: "boolean",
        description: "Whether the range has headers (default: true)",
      },
    },
    required: ["range", "sort_fields"],
  },
};

export async function executeSortRange(input: Types.SortRangeInput): Promise<Types.ToolResult<void>> {
  try {
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const range = sheet.getRange(input.range);

      const sortFields: Excel.SortField[] = input.sort_fields.map((sf) => ({
        key: sf.column,
        ascending: sf.ascending,
      }));

      range.sort.apply(sortFields, input.has_headers !== false);
      await context.sync();
    });

    return { success: true };
  } catch (error) {
    return {
      success: false,
      error: `Failed to sort range: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const removeDuplicatesTool: ToolDefinition = {
  name: "remove_duplicates",
  description: "Remove duplicate rows from a range based on specified columns.",
  input_schema: {
    type: "object",
    properties: {
      range: {
        type: "string",
        description: "Range to process (e.g., 'A1:C100')",
      },
      columns: {
        type: "array",
        description: "Column indices (0-based) to check for duplicates",
        items: {
          type: "number",
        },
      },
      has_headers: {
        type: "boolean",
        description: "Whether the range has headers (default: true)",
      },
    },
    required: ["range", "columns"],
  },
};

export async function executeRemoveDuplicates(input: Types.RemoveDuplicatesInput): Promise<Types.ToolResult<any>> {
  try {
    let result: any = {};
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const range = sheet.getRange(input.range);

      const removedDuplicates = range.removeDuplicates(input.columns, input.has_headers !== false);
      removedDuplicates.load("removed, uniqueRemaining");
      await context.sync();

      result = {
        removed: removedDuplicates.removed,
        remaining: removedDuplicates.uniqueRemaining,
      };
    });

    return { success: true, data: result };
  } catch (error) {
    return {
      success: false,
      error: `Failed to remove duplicates: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const findReplaceTool: ToolDefinition = {
  name: "find_replace",
  description: "Find and replace text in cells. Can search in values or formulas.",
  input_schema: {
    type: "object",
    properties: {
      find_what: {
        type: "string",
        description: "Text to find",
      },
      replace_with: {
        type: "string",
        description: "Replacement text",
      },
      range: {
        type: "string",
        description: "Range to search (optional, searches entire used range if not provided)",
      },
      match_case: {
        type: "boolean",
        description: "Case-sensitive search (default: false)",
      },
      match_entire_cell: {
        type: "boolean",
        description: "Match entire cell contents (default: false)",
      },
    },
    required: ["find_what", "replace_with"],
  },
};

export async function executeFindReplace(input: Types.FindReplaceInput): Promise<Types.ToolResult<any>> {
  try {
    let replacementCount = 0;
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const searchRange = input.range ? sheet.getRange(input.range) : sheet.getUsedRange();

      searchRange.load("values");
      await context.sync();

      // Manual find and replace
      const values = searchRange.values;
      const newValues: any[][] = [];

      for (let row = 0; row < values.length; row++) {
        const newRow: any[] = [];
        for (let col = 0; col < values[row].length; col++) {
          let cellValue = String(values[row][col]);
          const searchValue = input.match_case ? input.find_what : input.find_what.toLowerCase();
          const compareValue = input.match_case ? cellValue : cellValue.toLowerCase();

          if (input.match_entire_cell) {
            if (compareValue === searchValue) {
              newRow.push(input.replace_with);
              replacementCount++;
            } else {
              newRow.push(values[row][col]);
            }
          } else {
            if (compareValue.includes(searchValue)) {
              const regex = new RegExp(input.find_what.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), input.match_case ? 'g' : 'gi');
              newRow.push(cellValue.replace(regex, input.replace_with));
              replacementCount++;
            } else {
              newRow.push(values[row][col]);
            }
          }
        }
        newValues.push(newRow);
      }

      if (replacementCount > 0) {
        searchRange.values = newValues;
        await context.sync();
      }
    });

    return { success: true, data: { replacements: replacementCount } };
  } catch (error) {
    return {
      success: false,
      error: `Failed to find and replace: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

// ============================================================================
// FORMATTING
// ============================================================================

export const applyNumberFormatTool: ToolDefinition = {
  name: "apply_number_format",
  description: "Apply number formatting to a range (e.g., currency, percentage, date).",
  input_schema: {
    type: "object",
    properties: {
      range: {
        type: "string",
        description: "Range to format (e.g., 'A1:A10')",
      },
      format_string: {
        type: "string",
        description: "Format string (e.g., '$#,##0.00' for currency, '0.00%' for percentage, 'mm/dd/yyyy' for date)",
      },
    },
    required: ["range", "format_string"],
  },
};

export async function executeApplyNumberFormat(input: Types.ApplyNumberFormatInput): Promise<Types.ToolResult<void>> {
  try {
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const range = sheet.getRange(input.range);
      range.numberFormat = [[input.format_string]];
      await context.sync();
    });

    return { success: true };
  } catch (error) {
    return {
      success: false,
      error: `Failed to apply number format: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const autoFitTool: ToolDefinition = {
  name: "auto_fit",
  description: "Auto-fit columns or rows to fit their content.",
  input_schema: {
    type: "object",
    properties: {
      range: {
        type: "string",
        description: "Range to auto-fit (e.g., 'A:A' for column A, 'A1:C1' for columns A-C)",
      },
      dimension: {
        type: "string",
        description: "'columns' or 'rows'",
      },
    },
    required: ["range", "dimension"],
  },
};

export async function executeAutoFit(input: Types.AutoFitInput): Promise<Types.ToolResult<void>> {
  try {
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const range = sheet.getRange(input.range);

      if (input.dimension === "columns") {
        range.format.autofitColumns();
      } else {
        range.format.autofitRows();
      }

      await context.sync();
    });

    return { success: true };
  } catch (error) {
    return {
      success: false,
      error: `Failed to auto-fit: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const setCellColorTool: ToolDefinition = {
  name: "set_cell_color",
  description: "Set the background/fill color of cells in a range. Use this to highlight cells or mark changes.",
  input_schema: {
    type: "object",
    properties: {
      range: {
        type: "string",
        description: "Range to color (e.g., 'A1:A10', 'B5', 'Sheet1!A1:C10')",
      },
      color: {
        type: "string",
        description: "Color in hex format (e.g., '#FFFF00' for yellow, '#90EE90' for light green, '#FFB6C1' for light pink)",
      },
      sheet_name: {
        type: "string",
        description: "Optional sheet name. If not provided, uses the active sheet.",
      },
    },
    required: ["range", "color"],
  },
};

export async function executeSetCellColor(input: Types.SetCellColorInput): Promise<Types.ToolResult<void>> {
  try {
    await Excel.run(async (context) => {
      const sheet = input.sheet_name
        ? context.workbook.worksheets.getItem(input.sheet_name)
        : context.workbook.worksheets.getActiveWorksheet();
      const range = sheet.getRange(input.range);
      range.format.fill.color = input.color;
      await context.sync();
    });

    return { success: true };
  } catch (error) {
    return {
      success: false,
      error: `Failed to set cell color: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const setFontColorTool: ToolDefinition = {
  name: "set_font_color",
  description: "Set the text/font color of cells in a range.",
  input_schema: {
    type: "object",
    properties: {
      range: {
        type: "string",
        description: "Range to apply font color (e.g., 'A1:A10', 'B5')",
      },
      color: {
        type: "string",
        description: "Color in hex format (e.g., '#FF0000' for red, '#0000FF' for blue, '#008000' for green)",
      },
      sheet_name: {
        type: "string",
        description: "Optional sheet name. If not provided, uses the active sheet.",
      },
    },
    required: ["range", "color"],
  },
};

export async function executeSetFontColor(input: Types.SetFontColorInput): Promise<Types.ToolResult<void>> {
  try {
    await Excel.run(async (context) => {
      const sheet = input.sheet_name
        ? context.workbook.worksheets.getItem(input.sheet_name)
        : context.workbook.worksheets.getActiveWorksheet();
      const range = sheet.getRange(input.range);
      range.format.font.color = input.color;
      await context.sync();
    });

    return { success: true };
  } catch (error) {
    return {
      success: false,
      error: `Failed to set font color: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const setFontStyleTool: ToolDefinition = {
  name: "set_font_style",
  description: "Apply font styling to cells (bold, italic, underline). Can combine multiple styles.",
  input_schema: {
    type: "object",
    properties: {
      range: {
        type: "string",
        description: "Range to apply font style (e.g., 'A1:A10', 'B5')",
      },
      bold: {
        type: "boolean",
        description: "Make text bold (true/false)",
      },
      italic: {
        type: "boolean",
        description: "Make text italic (true/false)",
      },
      underline: {
        type: "string",
        description: "Underline style: 'None', 'Single', 'Double'",
      },
      sheet_name: {
        type: "string",
        description: "Optional sheet name. If not provided, uses the active sheet.",
      },
    },
    required: ["range"],
  },
};

export async function executeSetFontStyle(input: Types.SetFontStyleInput): Promise<Types.ToolResult<void>> {
  try {
    await Excel.run(async (context) => {
      const sheet = input.sheet_name
        ? context.workbook.worksheets.getItem(input.sheet_name)
        : context.workbook.worksheets.getActiveWorksheet();
      const range = sheet.getRange(input.range);

      if (input.bold !== undefined) {
        range.format.font.bold = input.bold;
      }
      if (input.italic !== undefined) {
        range.format.font.italic = input.italic;
      }
      if (input.underline !== undefined) {
        range.format.font.underline = input.underline as any;
      }

      await context.sync();
    });

    return { success: true };
  } catch (error) {
    return {
      success: false,
      error: `Failed to set font style: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const setFontSizeTool: ToolDefinition = {
  name: "set_font_size",
  description: "Set the font size of cells in a range.",
  input_schema: {
    type: "object",
    properties: {
      range: {
        type: "string",
        description: "Range to apply font size (e.g., 'A1:A10', 'B5')",
      },
      size: {
        type: "number",
        description: "Font size in points (e.g., 10, 12, 14, 16)",
      },
      sheet_name: {
        type: "string",
        description: "Optional sheet name. If not provided, uses the active sheet.",
      },
    },
    required: ["range", "size"],
  },
};

export async function executeSetFontSize(input: Types.SetFontSizeInput): Promise<Types.ToolResult<void>> {
  try {
    await Excel.run(async (context) => {
      const sheet = input.sheet_name
        ? context.workbook.worksheets.getItem(input.sheet_name)
        : context.workbook.worksheets.getActiveWorksheet();
      const range = sheet.getRange(input.range);
      range.format.font.size = input.size;
      await context.sync();
    });

    return { success: true };
  } catch (error) {
    return {
      success: false,
      error: `Failed to set font size: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const setTextAlignmentTool: ToolDefinition = {
  name: "set_text_alignment",
  description: "Set the horizontal and/or vertical alignment of text in cells.",
  input_schema: {
    type: "object",
    properties: {
      range: {
        type: "string",
        description: "Range to apply alignment (e.g., 'A1:A10', 'B5')",
      },
      horizontal: {
        type: "string",
        description: "Horizontal alignment: 'Left', 'Center', 'Right', 'Justify'",
      },
      vertical: {
        type: "string",
        description: "Vertical alignment: 'Top', 'Center', 'Bottom'",
      },
      sheet_name: {
        type: "string",
        description: "Optional sheet name. If not provided, uses the active sheet.",
      },
    },
    required: ["range"],
  },
};

export async function executeSetTextAlignment(input: Types.SetTextAlignmentInput): Promise<Types.ToolResult<void>> {
  try {
    await Excel.run(async (context) => {
      const sheet = input.sheet_name
        ? context.workbook.worksheets.getItem(input.sheet_name)
        : context.workbook.worksheets.getActiveWorksheet();
      const range = sheet.getRange(input.range);

      if (input.horizontal) {
        range.format.horizontalAlignment = input.horizontal as any;
      }
      if (input.vertical) {
        range.format.verticalAlignment = input.vertical as any;
      }

      await context.sync();
    });

    return { success: true };
  } catch (error) {
    return {
      success: false,
      error: `Failed to set text alignment: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

// ============================================================================
// SEARCH & ANALYSIS
// ============================================================================

export const searchWorkbookTool: ToolDefinition = {
  name: "search_workbook",
  description: "Search for text across all sheets in the workbook.",
  input_schema: {
    type: "object",
    properties: {
      search_term: {
        type: "string",
        description: "Text to search for",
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
    required: ["search_term"],
  },
};

export async function executeSearchWorkbook(input: Types.SearchWorkbookInput): Promise<Types.ToolResult<any[]>> {
  try {
    let results: any[] = [];
    await Excel.run(async (context) => {
      const sheets = context.workbook.worksheets;
      sheets.load("items/name");
      await context.sync();

      for (const sheet of sheets.items) {
        try {
          const usedRange = sheet.getUsedRange();
          usedRange.load("address, values");
          await context.sync();

          const values = usedRange.values;
          const searchTerm = input.match_case ? input.search_term : input.search_term.toLowerCase();

          for (let row = 0; row < values.length; row++) {
            for (let col = 0; col < values[row].length; col++) {
              const cellValue = String(values[row][col]);
              const compareValue = input.match_case ? cellValue : cellValue.toLowerCase();

              if (compareValue.includes(searchTerm)) {
                results.push({
                  sheet: sheet.name,
                  cell: `R${row + 1}C${col + 1}`,
                  value: cellValue,
                });
              }
            }
          }
        } catch (e) {
          // Skip empty sheets
          continue;
        }
      }
    });

    return { success: true, data: results };
  } catch (error) {
    return {
      success: false,
      error: `Failed to search workbook: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const getStatisticsTool: ToolDefinition = {
  name: "get_statistics",
  description: "Get summary statistics (count, sum, average, min, max) for a numeric range.",
  input_schema: {
    type: "object",
    properties: {
      range: {
        type: "string",
        description: "Range to analyze (e.g., 'A1:A100')",
      },
      sheet_name: {
        type: "string",
        description: "Sheet name (optional, uses active sheet if not provided)",
      },
    },
    required: ["range"],
  },
};

export async function executeGetStatistics(input: Types.GetStatisticsInput): Promise<Types.ToolResult<any>> {
  try {
    let stats: any = {};
    await Excel.run(async (context) => {
      const sheet = input.sheet_name
        ? context.workbook.worksheets.getItem(input.sheet_name)
        : context.workbook.worksheets.getActiveWorksheet();

      const range = sheet.getRange(input.range);
      range.load("values");
      await context.sync();

      // Calculate statistics from values
      const values = range.values.flat().filter((v) => typeof v === "number");

      if (values.length === 0) {
        stats = { error: "No numeric values found in range" };
      } else {
        stats = {
          count: values.length,
          sum: values.reduce((a, b) => a + b, 0),
          average: values.reduce((a, b) => a + b, 0) / values.length,
          min: Math.min(...values),
          max: Math.max(...values),
        };
      }
    });

    if (stats.error) {
      return { success: false, error: stats.error };
    }

    return { success: true, data: stats };
  } catch (error) {
    return {
      success: false,
      error: `Failed to get statistics: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

// ============================================================================
// WORKBOOK OPERATIONS
// ============================================================================

export const getWorkbookInfoTool: ToolDefinition = {
  name: "get_workbook_info",
  description: "Get workbook metadata including name and list of sheets.",
  input_schema: {
    type: "object",
    properties: {},
    required: [],
  },
};

export async function executeGetWorkbookInfo(): Promise<Types.ToolResult<any>> {
  try {
    let info: any = {};
    await Excel.run(async (context) => {
      const workbook = context.workbook;
      workbook.load("name");

      const sheets = workbook.worksheets;
      sheets.load("items/name, items/position, items/visibility");

      await context.sync();

      info = {
        name: workbook.name,
        sheets: sheets.items.map((s) => ({
          name: s.name,
          position: s.position,
          visibility: s.visibility,
        })),
      };
    });

    return { success: true, data: info };
  } catch (error) {
    return {
      success: false,
      error: `Failed to get workbook info: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const protectSheetTool: ToolDefinition = {
  name: "protect_sheet",
  description: "Protect or unprotect a worksheet to prevent/allow editing.",
  input_schema: {
    type: "object",
    properties: {
      sheet_name: {
        type: "string",
        description: "Name of the sheet to protect/unprotect",
      },
      protect: {
        type: "boolean",
        description: "true to protect, false to unprotect",
      },
      password: {
        type: "string",
        description: "Password for protection (optional)",
      },
    },
    required: ["sheet_name", "protect"],
  },
};

export async function executeProtectSheet(input: Types.ProtectSheetInput): Promise<Types.ToolResult<void>> {
  try {
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getItem(input.sheet_name);
      const protection = sheet.protection;

      if (input.protect) {
        protection.protect({});
      } else {
        protection.unprotect(input.password);
      }

      await context.sync();
    });

    return { success: true };
  } catch (error) {
    return {
      success: false,
      error: `Failed to ${input.protect ? "protect" : "unprotect"} sheet: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

// ============================================================================
// COMMENTS
// ============================================================================

export const addCommentTool: ToolDefinition = {
  name: "add_comment",
  description: "Add a comment to a specific cell.",
  input_schema: {
    type: "object",
    properties: {
      cell_address: {
        type: "string",
        description: "Cell address (e.g., 'A1')",
      },
      comment_text: {
        type: "string",
        description: "Comment text to add",
      },
    },
    required: ["cell_address", "comment_text"],
  },
};

export async function executeAddComment(input: Types.AddCommentInput): Promise<Types.ToolResult<void>> {
  try {
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const range = sheet.getRange(input.cell_address);

      // Use comment collection API
      const comments = sheet.comments;
      comments.add(range, input.comment_text);
      await context.sync();
    });

    return { success: true };
  } catch (error) {
    return {
      success: false,
      error: `Failed to add comment: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const getCommentsTool: ToolDefinition = {
  name: "get_comments",
  description: "List all comments in a sheet or specific range.",
  input_schema: {
    type: "object",
    properties: {
      range: {
        type: "string",
        description: "Range to get comments from (optional)",
      },
      sheet_name: {
        type: "string",
        description: "Sheet name (optional, uses active sheet if not provided)",
      },
    },
    required: [],
  },
};

export async function executeGetComments(input: Types.GetCommentsInput): Promise<Types.ToolResult<any[]>> {
  try {
    let comments: any[] = [];
    await Excel.run(async (context) => {
      const sheet = input.sheet_name
        ? context.workbook.worksheets.getItem(input.sheet_name)
        : context.workbook.worksheets.getActiveWorksheet();

      const commentCollection = sheet.comments;
      commentCollection.load("items/content, items/authorName");
      await context.sync();

      // Load location for each comment
      const promises = commentCollection.items.map(async (comment) => {
        const location = comment.getLocation();
        location.load("address");
        await context.sync();
        return {
          cell: location.address,
          author: comment.authorName,
          text: comment.content,
        };
      });

      comments = await Promise.all(promises);
    });

    return { success: true, data: comments };
  } catch (error) {
    return {
      success: false,
      error: `Failed to get comments: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

export const deleteCommentTool: ToolDefinition = {
  name: "delete_comment",
  description: "Delete a comment from a specific cell.",
  input_schema: {
    type: "object",
    properties: {
      cell_address: {
        type: "string",
        description: "Cell address (e.g., 'A1')",
      },
    },
    required: ["cell_address"],
  },
};

export async function executeDeleteComment(input: Types.DeleteCommentInput): Promise<Types.ToolResult<void>> {
  try {
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const comments = sheet.comments;
      comments.load("items");
      await context.sync();

      // Find comment at the specified address
      for (const comment of comments.items) {
        const location = comment.getLocation();
        location.load("address");
        await context.sync();

        if (location.address.includes(input.cell_address)) {
          comment.delete();
          await context.sync();
          break;
        }
      }
    });

    return { success: true };
  } catch (error) {
    return {
      success: false,
      error: `Failed to delete comment: ${error instanceof Error ? error.message : String(error)}`,
    };
  }
}

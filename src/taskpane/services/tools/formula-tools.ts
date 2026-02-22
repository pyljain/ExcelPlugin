// Excel tool implementations

import { ToolDefinition } from "../../types/anthropic";
import * as Types from "../../types/excel-tools";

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

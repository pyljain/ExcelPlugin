// Excel tool implementations

import { ToolDefinition } from "../../types/anthropic";
import * as Types from "../../types/excel-tools";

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

// Excel tool implementations

import { ToolDefinition } from "../../types/anthropic";
import * as Types from "../../types/excel-tools";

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

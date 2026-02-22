// Excel tool implementations

import { ToolDefinition } from "../../types/anthropic";
import * as Types from "../../types/excel-tools";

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

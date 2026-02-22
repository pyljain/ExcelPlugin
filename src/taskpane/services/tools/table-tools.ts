// Excel tool implementations

import { ToolDefinition } from "../../types/anthropic";
import * as Types from "../../types/excel-tools";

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

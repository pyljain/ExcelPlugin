// Tool registration and execution system

import { ToolDefinition } from "../types/anthropic";
import { ToolExecutor } from "../types/excel-tools";
// Import tools from organized files
import * as WorksheetTools from "./tools/worksheet-tools";
import * as RangeTools from "./tools/range-tools";
import * as FormulaTools from "./tools/formula-tools";
import * as TableTools from "./tools/table-tools";
import * as FormattingTools from "./tools/formatting-tools";
import * as DataAnalysisTools from "./tools/data-analysis-tools";

export class ToolRegistry {
  private tools: Map<string, ToolExecutor>;
  private definitions: ToolDefinition[];

  constructor() {
    this.tools = new Map();
    this.definitions = [];
    this.initializeTools();
  }

  private initializeTools() {
    // Worksheet Management (9 tools)
    this.register(WorksheetTools.listSheetsTool, WorksheetTools.executeListSheets);
    this.register(WorksheetTools.getActiveSheetTool, WorksheetTools.executeGetActiveSheet);
    this.register(WorksheetTools.setActiveSheetTool, WorksheetTools.executeSetActiveSheet);
    this.register(WorksheetTools.createSheetTool, WorksheetTools.executeCreateSheet);
    this.register(WorksheetTools.renameSheetTool, WorksheetTools.executeRenameSheet);
    this.register(WorksheetTools.deleteSheetTool, WorksheetTools.executeDeleteSheet);
    this.register(WorksheetTools.copySheetTool, WorksheetTools.executeCopySheet);
    this.register(WorksheetTools.hideUnhideSheetTool, WorksheetTools.executeHideUnhideSheet);
    this.register(WorksheetTools.getSheetInfoTool, WorksheetTools.executeGetSheetInfo);

    // Range Operations (6 tools)
    this.register(RangeTools.readRangeTool, RangeTools.executeReadRange);
    this.register(RangeTools.writeRangeTool, RangeTools.executeWriteRange);
    this.register(RangeTools.copyRangeTool, RangeTools.executeCopyRange);
    this.register(RangeTools.clearRangeTool, RangeTools.executeClearRange);
    this.register(RangeTools.getUsedRangeTool, RangeTools.executeGetUsedRange);
    this.register(RangeTools.findCellsTool, RangeTools.executeFindCells);

    // Formula & Named Ranges (4 tools)
    this.register(FormulaTools.insertFormulaTool, FormulaTools.executeInsertFormula);
    this.register(FormulaTools.createNamedRangeTool, FormulaTools.executeCreateNamedRange);
    this.register(FormulaTools.listNamedRangesTool, FormulaTools.executeListNamedRanges);
    this.register(FormulaTools.deleteNamedRangeTool, FormulaTools.executeDeleteNamedRange);

    // Table Operations (4 tools)
    this.register(TableTools.createTableTool, TableTools.executeCreateTable);
    this.register(TableTools.listTablesTool, TableTools.executeListTables);
    this.register(TableTools.getTableDataTool, TableTools.executeGetTableData);
    this.register(TableTools.deleteTableTool, TableTools.executeDeleteTable);

    // Pivot Tables (4 tools)
    this.register(TableTools.createPivotTableTool, TableTools.executeCreatePivotTable);
    this.register(TableTools.getPivotTableInfoTool, TableTools.executeGetPivotTableInfo);
    this.register(TableTools.refreshPivotTableTool, TableTools.executeRefreshPivotTable);
    this.register(TableTools.listPivotTablesTool, TableTools.executeListPivotTables);

    // Charts (1 tool)
    this.register(DataAnalysisTools.listChartsTool, DataAnalysisTools.executeListCharts);

    // Data Manipulation (3 tools)
    this.register(DataAnalysisTools.sortRangeTool, DataAnalysisTools.executeSortRange);
    this.register(DataAnalysisTools.removeDuplicatesTool, DataAnalysisTools.executeRemoveDuplicates);
    this.register(DataAnalysisTools.findReplaceTool, DataAnalysisTools.executeFindReplace);

    // Formatting (7 tools)
    this.register(FormattingTools.applyNumberFormatTool, FormattingTools.executeApplyNumberFormat);
    this.register(FormattingTools.autoFitTool, FormattingTools.executeAutoFit);
    this.register(FormattingTools.setCellColorTool, FormattingTools.executeSetCellColor);
    this.register(FormattingTools.setFontColorTool, FormattingTools.executeSetFontColor);
    this.register(FormattingTools.setFontStyleTool, FormattingTools.executeSetFontStyle);
    this.register(FormattingTools.setFontSizeTool, FormattingTools.executeSetFontSize);
    this.register(FormattingTools.setTextAlignmentTool, FormattingTools.executeSetTextAlignment);

    // Search & Analysis (2 tools)
    this.register(DataAnalysisTools.searchWorkbookTool, DataAnalysisTools.executeSearchWorkbook);
    this.register(DataAnalysisTools.getStatisticsTool, DataAnalysisTools.executeGetStatistics);

    // Workbook Operations (2 tools)
    this.register(WorksheetTools.getWorkbookInfoTool, WorksheetTools.executeGetWorkbookInfo);
    this.register(WorksheetTools.protectSheetTool, WorksheetTools.executeProtectSheet);

    // Comments (3 tools)
    this.register(DataAnalysisTools.addCommentTool, DataAnalysisTools.executeAddComment);
    this.register(DataAnalysisTools.getCommentsTool, DataAnalysisTools.executeGetComments);
    this.register(DataAnalysisTools.deleteCommentTool, DataAnalysisTools.executeDeleteComment);
  }

  register(definition: ToolDefinition, executor: ToolExecutor) {
    this.tools.set(definition.name, executor);
    this.definitions.push(definition);
  }

  async execute(name: string, input: any): Promise<any> {
    const executor = this.tools.get(name);
    if (!executor) {
      throw new Error(`Tool '${name}' not found in registry`);
    }
    return await executor(input);
  }

  getDefinitions(): ToolDefinition[] {
    return this.definitions;
  }

  has(name: string): boolean {
    return this.tools.has(name);
  }
}

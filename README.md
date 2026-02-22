# Excel AI Assistant - Office Add-in

An intelligent Excel Office Add-in powered by Claude (Anthropic's AI) that provides conversational assistance for complex spreadsheet tasks, data analysis, and automation.

## Features

### 🤖 AI-Powered Assistance
- **Natural Language Interface**: Chat with Claude to perform Excel tasks using plain English
- **Context-Aware**: Automatically detects your selected range and provides relevant suggestions
- **Multi-Turn Conversations**: Maintains full conversation history for contextual follow-ups

### 📎 Document Analysis
- **PDF Support**: Upload and analyze PDF files (bank statements, invoices, reports)
- **Data Extraction**: Extract tables and data from PDFs directly into Excel
- **Multiple Files**: Attach multiple PDFs per message (up to 10MB total)

### 🛠️ 43 Excel Tools

#### Worksheet Management (9 tools)
- List, create, rename, delete, copy, and manage worksheets
- Hide/unhide sheets, switch between sheets
- Get detailed worksheet information

#### Range Operations (6 tools)
- Read and write ranges with formulas or values
- Copy ranges between sheets
- Clear contents, formats, or both
- Find cells and get used ranges

#### Formulas & Named Ranges (4 tools)
- Insert formulas into cells
- Create, list, and delete named ranges
- Manage formula references

#### Tables & Pivot Tables (8 tools)
- Create and manage Excel tables
- Create pivot tables with rows, columns, values, and filters
- Refresh pivot tables and get configuration details
- List all tables and pivot tables

#### Formatting (7 tools)
- **Highlighting**: Set cell background colors for visual emphasis
- **Font Styling**: Change font color, size, bold, italic, underline
- **Alignment**: Set horizontal and vertical text alignment
- **Number Formats**: Apply currency, percentage, date formats
- **Auto-fit**: Automatically adjust column and row sizes

#### Data Manipulation (3 tools)
- Sort ranges by multiple columns
- Remove duplicate rows
- Find and replace text

#### Analysis & Search (2 tools)
- Search across all sheets
- Get statistics (count, sum, average, min, max)

#### Other (6 tools)
- Charts, comments, workbook info, sheet protection

### ✨ Automatic Change Highlighting
When Claude creates tables or modifies data, it automatically highlights changes:
- **Headers/Tables**: Light blue (#ADD8E6) or Yellow (#FFFF00)
- **New Data**: Light green (#90EE90)
- **Modified Cells**: Light yellow (#FFFFE0)
- **Important Data**: Light pink (#FFB6C1)

## Architecture

```
┌─────────────────────────────────────────────┐
│           Excel Office Add-in               │
│  ┌───────────────────────────────────────┐  │
│  │     React + TypeScript UI             │  │
│  │  (Fluent UI v9 Components)            │  │
│  └───────────────┬───────────────────────┘  │
│                  │                           │
│  ┌───────────────▼───────────────────────┐  │
│  │      Tool Registry (43 tools)         │  │
│  │  - worksheet-tools.ts                 │  │
│  │  - range-tools.ts                     │  │
│  │  - formula-tools.ts                   │  │
│  │  - table-tools.ts                     │  │
│  │  - formatting-tools.ts                │  │
│  │  - data-analysis-tools.ts             │  │
│  └───────────────┬───────────────────────┘  │
│                  │                           │
│  ┌───────────────▼───────────────────────┐  │
│  │      Anthropic API Client             │  │
│  │   (Claude Sonnet 4.5 / Opus 4.6)      │  │
│  └───────────────┬───────────────────────┘  │
└──────────────────┼───────────────────────────┘
                   │
                   ▼
         ┌─────────────────────┐
         │   Proxy Server      │
         │  (localhost:8090)   │
         │   - CORS handling   │
         │   - API key mgmt    │
         │   - PDF beta flag   │
         └─────────┬───────────┘
                   │
                   ▼
         ┌─────────────────────┐
         │  Anthropic API      │
         │  api.anthropic.com  │
         └─────────────────────┘
```

## Tech Stack

- **Frontend**: React 18, TypeScript
- **UI Framework**: Fluent UI v9 (Microsoft)
- **Office API**: Office.js
- **Build Tool**: Webpack 5
- **AI Model**: Claude Sonnet 4.5 / Opus 4.6
- **API**: Anthropic Messages API

## Prerequisites

- Node.js 16+ and npm
- Microsoft Excel (Office 365, Office 2019, or Office 2021)
- Anthropic API key
- Go 1.16+ (for proxy server)

## Setup

### 1. Install Dependencies

```bash
npm install
```

### 2. Configure Proxy Server

The proxy server handles CORS and API key authentication.

```bash
cd ../office_add_in_proxy

# Set your Anthropic API key
export ANTHROPIC_API_KEY="your-api-key-here"

# Run the proxy
go run main.go
```

The proxy runs on `http://localhost:8090` and includes:
- CORS headers for browser access
- Anthropic API version: `2024-10-22`
- PDF beta feature flag: `pdfs-2024-09-25`

### 3. Start Development Server

```bash
npm start
```

This will:
- Start webpack dev server on `https://localhost:3000`
- Watch for file changes and auto-rebuild
- Open Excel and load the add-in

### 4. Sideload the Add-in

#### On Windows:
1. Open Excel
2. Go to Insert > My Add-ins > Manage My Add-ins
3. Click "Upload My Add-in"
4. Select `manifest.xml` from the project root

#### On Mac:
1. Open Excel
2. Go to Insert > Add-ins > My Add-ins
3. Click "Add from File"
4. Select `manifest.xml` from the project root

## Usage

### Basic Chat

1. Open the add-in taskpane in Excel
2. Type your request in natural language:
   ```
   "Create a table with headers Name, Email, Phone in A1:C1"
   "Calculate the sum of column B and put it in B10"
   "Create a pivot table from Sheet1 data"
   ```

### Working with PDFs

1. Click the 📎 attachment button
2. Select a PDF file (max 10MB)
3. Ask Claude to analyze it:
   ```
   "Extract the transactions from this bank statement"
   "Create a table with expenses and earnings from this PDF"
   "Summarize the key points from this document"
   ```

### Multi-Turn Conversations

Claude maintains full conversation context:
```
You: "Create a sales table with columns: Product, Q1, Q2, Q3, Q4"
Claude: [Creates the table and highlights it]

You: "Add a Total column that sums the quarters"
Claude: [Adds formulas and highlights the new column]

You: "Format all currency values with $ and 2 decimals"
Claude: [Applies number formatting]
```

### Using Selected Ranges

1. Select a range in Excel (e.g., A1:D10)
2. Ask Claude to work with "selected cells":
   ```
   "Sort these cells by column A descending"
   "Remove duplicates from this range"
   "Create a pivot table from this data"
   ```

## Project Structure

```
My Office Add-in/
├── manifest.xml                 # Office Add-in manifest
├── webpack.config.js            # Build configuration
├── package.json                 # Dependencies
├── src/
│   └── taskpane/
│       ├── components/
│       │   └── chat/
│       │       ├── ChatContainer.tsx      # Main chat logic
│       │       ├── ChatHistory.tsx        # Message display
│       │       ├── ChatInput.tsx          # Input with attachments
│       │       ├── ChatMessage.tsx        # Individual messages
│       │       ├── AttachmentChip.tsx     # PDF file chips
│       │       └── FileAttachmentButton.tsx
│       ├── services/
│       │   ├── anthropic-client.ts        # API client
│       │   ├── tool-registry.ts           # Tool registration
│       │   └── tools/                     # Tool implementations
│       │       ├── worksheet-tools.ts
│       │       ├── range-tools.ts
│       │       ├── formula-tools.ts
│       │       ├── table-tools.ts
│       │       ├── formatting-tools.ts
│       │       └── data-analysis-tools.ts
│       ├── types/
│       │   ├── anthropic.ts              # API type definitions
│       │   └── excel-tools.ts            # Tool type definitions
│       ├── utils/
│       │   └── file-utils.ts             # File handling utilities
│       ├── taskpane.html
│       └── taskpane.tsx                  # Entry point
└── assets/                               # Icons and images
```

## Development

### Building for Production

```bash
npm run build
```

Output goes to `dist/` directory.

### Adding New Tools

1. **Define the tool** in appropriate file under `src/taskpane/services/tools/`:

```typescript
export const myNewTool: ToolDefinition = {
  name: "my_new_tool",
  description: "What this tool does",
  input_schema: {
    type: "object",
    properties: {
      param1: { type: "string", description: "Parameter description" }
    },
    required: ["param1"],
  },
};

export async function executeMyNewTool(input: MyNewToolInput): Promise<ToolResult<any>> {
  try {
    await Excel.run(async (context) => {
      // Tool implementation
    });
    return { success: true, data: result };
  } catch (error) {
    return { success: false, error: error.message };
  }
}
```

2. **Add type definition** in `src/taskpane/types/excel-tools.ts`:

```typescript
export interface MyNewToolInput {
  param1: string;
}
```

3. **Register the tool** in `src/taskpane/services/tool-registry.ts`:

```typescript
this.register(MyTools.myNewTool, MyTools.executeMyNewTool);
```

4. **Update system prompt** in `src/taskpane/services/anthropic-client.ts` to document the new tool.

### Debugging

1. **Browser DevTools**: Press F12 in Excel to open developer tools
2. **Console Logs**: Check console for debug messages and errors
3. **Network Tab**: Inspect API requests to the proxy and Anthropic
4. **Proxy Logs**: Check terminal running the proxy server

## Configuration

### Timeout Settings

Adjust request timeout in `src/taskpane/services/anthropic-client.ts`:

```typescript
constructor(baseUrl: string = "http://localhost:8090", timeout: number = 120000) {
  // timeout in milliseconds (default: 120 seconds)
}
```

### Model Selection

Change the AI model in `src/taskpane/services/anthropic-client.ts`:

```typescript
const request: AnthropicRequest = {
  model: "claude-sonnet-4-5-20250929", // or "claude-opus-4-6"
  // ...
};
```

### System Prompt

Customize Claude's behavior in `src/taskpane/services/anthropic-client.ts` by modifying `BASE_SYSTEM_PROMPT`.

## Troubleshooting

### PDF Not Being Read

1. **Check proxy logs** for PDF data:
   ```
   Block 1 type: document
   Document: media_type=application/pdf, data_length=184724
   ```

2. **Verify API version** in proxy:
   ```go
   r.Header.Set("anthropic-version", "2024-10-22")
   r.Header.Set("anthropic-beta", "pdfs-2024-09-25")
   ```

3. **Check system prompt** includes PDF capabilities section

### Tool Execution Errors

- **Check Excel permissions**: Some operations require user interaction
- **Verify range addresses**: Use proper Excel notation (e.g., "A1:B10")
- **Check sheet names**: Sheet names are case-sensitive

### CORS Errors

- Ensure proxy server is running on `localhost:8090`
- Check proxy is setting CORS headers correctly
- Verify `baseUrl` in AnthropicClient constructor

## Contributing

When adding features:
1. Follow existing code structure and patterns
2. Add TypeScript types for all new interfaces
3. Update the system prompt to document new capabilities
4. Test thoroughly with various Excel scenarios
5. Update this README with new features

## License

[Your License Here]

## Credits

- Built with [Office.js](https://docs.microsoft.com/en-us/office/dev/add-ins/)
- Powered by [Anthropic Claude](https://www.anthropic.com/)
- UI components from [Fluent UI](https://react.fluentui.dev/)

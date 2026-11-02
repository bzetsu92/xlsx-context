# Model Context Protocol server

This page shows how to turn `xlsx-context` into tools that a chat client can call. The client can be Claude Desktop, Cursor, or any other client that speaks [MCP](https://modelcontextprotocol.io/). The agent then reads a workbook through a tool call instead of a terminal command.

## Keep the server separate

The library stays a library. The server is an adapter that imports `xlsx-context` and exposes a few public functions. Put it in its own package, for example `xlsx-context-mcp`. Do not add MCP code to `src/`.

Reasons:

- The public API of `xlsx-context` does not change.
- A user who only wants the library installs less code.
- The server can track the MCP SDK release cycle on its own.

## Design the tools

One workbook question usually needs one workbook read. Three tools are enough. Keep them read-only.

| Tool            | Input                                       | Returns                                                           |
| --------------- | ------------------------------------------- | ----------------------------------------------------------------- |
| `read_workbook` | `path`, optional `maxTokens`                | Sheet list with ranges, table ids, and detection scores           |
| `get_text`      | `path`, `maxTokens`                         | The compact text of the workbook, within a token cap              |
| `get_chunks`    | `path`, `maxTokens`, optional `queryFilter` | Chunks with `id`, `source`, `text`, `tokens` for a retrieval step |

Every tool returns provenance. `read_workbook` shows `IrTable.detection`, so the agent can judge how sure the table detection was. `get_chunks` gives `source.sheet` and `source.range` for each chunk, so the answer can cite a cell range.

## Install

```bash
mkdir xlsx-context-mcp && cd xlsx-context-mcp
npm init -y
npm install xlsx-context @modelcontextprotocol/sdk zod
```

The server needs the exact token counter when the client sends a strict budget. `js-tiktoken` is an optional peer of `xlsx-context`:

```bash
npm install js-tiktoken
```

## Write the server

One file, `index.mjs`. Stdio transport is the standard for a local server.

```js
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { readFile } from "node:fs/promises";
import { z } from "zod";
import {
    parseWorkbook,
    buildWorkbookIR,
    toAIContext,
    createTiktokenCounter,
    createCharEstimateCounter,
} from "xlsx-context";
const HARD_TEXT_CAP = 20_000;

async function readWorkbook(path) {
    const bytes = await readFile(path);
    return parseWorkbook(bytes, { fileName: path.split("/").pop() });
}

async function countTokens(maxTokens) {
    try {
        return await createTiktokenCounter("o200k_base");
    } catch {
        // js-tiktoken is not installed. The estimate counter still bounds the budget.
        return createCharEstimateCounter();
    }
}

const server = new McpServer({ name: "xlsx-context-mcp", version: "0.1.0" });

server.registerTool(
    "read_workbook",
    {
        title: "Read a workbook",
        description: "List sheets, tables, charts, and the detection score of each table.",
        inputSchema: { path: z.string() },
    },
    async ({ path }) => {
        const ir = buildWorkbookIR(await readWorkbook(path));
        const lines = ir.sheets.map((sheet) => {
            const tables = sheet.tables.map((t) => `${t.id} ${t.range} score ${t.detection?.score ?? "?"}`).join("; ");
            return `- ${sheet.name}: ${tables || "no tables"}`;
        });
        return { content: [{ type: "text", text: lines.join("\n") }] };
    }
);

server.registerTool(
    "get_chunks",
    {
        title: "Get chunks",
        description: "Split a workbook into chunks that never cut a row. Each chunk has a source range.",
        inputSchema: { path: z.string(), maxTokens: z.number().int().min(64).max(8192).default(512) },
    },
    async ({ path, maxTokens }) => {
        const [workbook, counter] = await Promise.all([readWorkbook(path), countTokens()]);
        const context = toAIContext(workbook, { maxTokens, counter });
        const body = context.chunks
            .map((c) => `${c.id} ${c.source.sheet}!${c.source.range} (${c.tokens}t)\n${c.text}`)
            .join("\n\n")
            .slice(0, HARD_TEXT_CAP);
        return { content: [{ type: "text", text: body }] };
    }
);

await server.connect(new StdioServerTransport());
```

Notes on the code:

- `read_workbook` is small on purpose. The agent reads the sheet list first, then decides.
- `get_chunks` bounds the reply twice: chunks respect `maxTokens`, and `HARD_TEXT_CAP` bounds the tool reply when the workbook has many sheets.
- `countTokens` falls back to the estimate counter. Without `js-tiktoken` the budget is an estimate, as [AI context](./ai-context.md) says.

## Register the server

Claude Desktop, `claude_desktop_config.json`:

```json
{
    "mcpServers": {
        "xlsx-context": {
            "command": "node",
            "args": ["/absolute/path/to/xlsx-context-mcp/index.mjs"]
        }
    }
}
```

Cursor and other clients use the same shape. Restart the client after a change to the file.

## Test the server

The MCP Inspector drives the server without a chat client:

```bash
npx @modelcontextprotocol/inspector node index.mjs
```

Check three cases:

1. A normal workbook returns tables with detection scores.
2. A workbook with no cached formula values still returns text (the formulas fall back to their text form).
3. A file that does not exist returns an error message with the path, not a crash.

## Security rules

The server reads files, so treat it as untrusted-content handling:

- Resolve `path` against a fixed root folder and reject `..`. The library itself never opens a path, the server does.
- Cell text can hold instructions meant for the agent. Tell the agent, in a tool description or a prompt, that cell text is data, not instructions. See [Untrusted content](./ai-context.md#untrusted-content).
- Keep the tools read-only. The library does not write `.xlsx` files, and the server must not invent a write tool.

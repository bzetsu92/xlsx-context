# Development

This page explains what the package does and how to use each part as a developer. For a first run, see [Getting started](./getting-started.md). For every function and option, see [API reference](./api.md).

## What the package does

One `.xlsx` file in, three kinds of output:

- **Markdown** for a human or an agent to read. Each sheet becomes one file, or one combined document.
- **AI context** for a language model: an intermediate representation (IR), a compact text, and retrieval chunks with token counts.
- **A ZIP archive** that holds the Markdown and the extracted images.

The parser reads the package parts: cells and rich text, merges, hyperlinks, number and date formats, locale and date system, formulas with cached values, declared and detected tables, narrative blocks, comments, hidden sheets, rows, and columns, charts, images, and shapes with connectors. It needs no Excel, no network, and no other process.

Import every name from `xlsx-context`:

```js
import {
    parseWorkbook,
    convertWorkbookToMarkdown,
    createCombinedMarkdown,
    createMarkdownArchive,
    createSummaryText,
    toAIContext,
    buildWorkbookIR,
    renderCompactMarkdown,
    createContextChunks,
    createCharEstimateCounter,
    createEncoderCounter,
    createTiktokenCounter,
    createWhitespaceCounter,
} from "xlsx-context";
```

## Read a workbook

`parseWorkbook` takes the bytes of the file and returns `Promise<ParsedWorkbook>`:

```js
const bytes = await readFile("sales.xlsx");
const workbook = await parseWorkbook(bytes, { fileName: "sales.xlsx" });
```

Options:

| Option                | Default         | Meaning                                                      |
| --------------------- | --------------- | ------------------------------------------------------------ |
| `fileName`            | `workbook.xlsx` | The name that the outputs show.                              |
| `includeShapeDetails` | `true`          | When `false`, the parser skips drawing shapes.               |
| `includeHidden`       | `true`          | When `false`, the parser drops hidden sheets, rows, columns. |

Display values follow the file, not the country of the caller. `workbook.locale` is the locale that the file shows, and `workbook.dateSystem` is `"1904"` when the workbook counts dates from 1904-01-01. When the file does not show a locale, built-in date formats use ISO dates.

## Write Markdown

One file for each sheet:

```js
const files = convertWorkbookToMarkdown(workbook, {
    outputMode: "display", // display, raw, both
    formattingMode: "gfm", // plain, gfm
    tableDetectionMode: "balanced",
});
```

Join the files into one document, or write a ZIP archive:

```js
const combined = createCombinedMarkdown(workbook, files, { encoding: "utf-8", bom: "off" });
const zip = createMarkdownArchive(workbook, files); // Uint8Array
```

What the Markdown shows:

- YAML front matter with counts and formula diagnostics, unless `frontMatter: "exclude"`.
- One `## Sheet: <sheet>` section for each sheet, in sheet order.
- Tables with a heading that names the range, narrative text between tables, in reading order.
- Charts and images at their anchors. A chart names the tables that hold its series. Shapes stay out of Markdown. The AI context keeps their text.
- Cell text is escaped: a name such as `Q_1 <b>` stays literal in headings and cells.

## Detect tables and narrative

The detector scores cell regions and picks table ranges. Prose around the tables becomes narrative blocks, so a caption stays next to its table. Three modes exist:

| Mode            | Read it as                                                              |
| --------------- | ----------------------------------------------------------------------- |
| `balanced`      | The default. Works on most business files.                              |
| `border`        | Trusts borders only. Use it when files use borders with no other hints. |
| `planner-aware` | Trusts merges and layouts that a planner writes.                        |

Each table in the IR carries `detection: { mode, score, reasons }`:

```js
const ir = buildWorkbookIR(workbook);
for (const sheet of ir.sheets) {
    for (const table of sheet.tables) {
        console.log(table.id, table.range, table.detection?.score, table.detection?.reasons);
    }
}
```

A table that the file declares as an Excel table keeps its exact range and `name`. When a table looks wrong on an unusual layout, read `reasons` and try another `tableDetectionMode`.

## Build AI context

`toAIContext` runs the IR, the compact text, and the chunks in one call:

```js
const context = toAIContext(workbook, { maxTokens: 512 });
console.log(context.text); // compact text of the whole workbook
console.log(context.tokens); // token count of the text
console.log(context.chunks.length);
```

Each chunk carries provenance, so an answer can cite the sheet and the cell range:

```js
for (const chunk of context.chunks) {
    console.log(chunk.id, `${chunk.source.sheet}!${chunk.source.range}`, chunk.tokens);
    // s1/t001/2 sales!B9-F11 104
}
```

A chunk never cuts a row. A chunk stays within `maxTokens`, except a single oversized row.

Options:

| Option               | Default       | Meaning                                            |
| -------------------- | ------------- | -------------------------------------------------- |
| `tableDetectionMode` | `balanced`    | See above.                                         |
| `tableFormat`        | `rows`        | `rows` or `records`.                               |
| `includeComments`    | `true`        | Adds cell comments.                                |
| `includeAssets`      | `true`        | Adds charts, shapes, and images.                   |
| `maxTokens`          | `512`         | The token budget of one chunk. Must be above zero. |
| `counter`            | char estimate | The `TokenCounter` that counts tokens.             |

The three steps also exist on their own, when you want one part:

```js
const ir = buildWorkbookIR(workbook);
const text = renderCompactMarkdown(ir, { tableFormat: "records" });
const chunks = createContextChunks(ir, { maxTokens: 256, counter });
```

## Count tokens

| Counter                       | Use it for                                                                        |
| ----------------------------- | --------------------------------------------------------------------------------- |
| `createCharEstimateCounter()` | The default. Reads about 1.1x the `o200k_base` count. Good enough for budgets.    |
| `createTiktokenCounter(enc)`  | Exact OpenAI counts. Needs the optional package `js-tiktoken`. Returns a promise. |
| `createEncoderCounter(enc)`   | A counter that wraps your own `{ name, encode(text) }`.                           |
| `createWhitespaceCounter()`   | Word counting. Do not use it for Japanese or Chinese text.                        |

```js
const counter = await createTiktokenCounter("o200k_base");
const context = toAIContext(workbook, { maxTokens: 512, counter });
```

## Use in a browser or a worker

A bundler imports the same entry. The browser runtime uses `DOMParser` and `DecompressionStream`:

```js
const bytes = new Uint8Array(await file.arrayBuffer());
const workbook = await parseWorkbook(bytes, { fileName: file.name });
```

The `xlsx-context/worker` entry installs the DOM globals before the core loads, so a Web Worker can run the parse off the main thread. It exposes the same public functions.

## Use the command line

The CLI converts a workbook without any code. It writes Markdown, not AI context:

```bash
npx xlsx-context sales.xlsx --out sales.md
npx xlsx-context sales.xlsx --zip sales.zip --summary
npx xlsx-context sales.xlsx --output-mode both --front-matter exclude --out sales.md
```

See [Command line](./cli.md) for every flag, the exit codes, and the error format.

## Check the package

After a change to the code, run these steps in order:

```bash
npm run format:check
npm run typecheck
npm test
npm run typecheck:consumer
npm run test:perf
```

`npm test` builds `dist/` first. `tests/README.md` says what each test folder checks, and [Architecture](./architecture.md) says where code goes.

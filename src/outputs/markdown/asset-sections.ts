import type {
    MarkdownFile,
    ParsedCellComment,
    ParsedChartAsset,
    ParsedImageAsset,
    ParsedSheet,
} from "../../model/index.js";
import type { LayoutEntry } from "../../structure/layout/sheet-layout.js";
import type { SheetMarkdownDeps } from "./sheet-markdown.js";

/** Asset section dependencies. Only range, address, table, and raw-entry rendering is injected. */
type AssetSectionDeps = Pick<
    SheetMarkdownDeps,
    "formatRange" | "colToLetters" | "parseCellAddress" | "renderMarkdownTable"
>;

/** A rendered chart or image, placed at its anchor in the sheet reading order. */
export type AssetEntry = LayoutEntry & { kind: "asset"; markdown: string };

/** Where a chart takes its data from. Labels name the Markdown tables, for example `Table 001 (B3-E8)`. */
export type ChartSource = { tableLabels: string[]; complete: boolean };

/** Renders image, chart, shape, and comment sections. */
export function createAssetSections(deps: AssetSectionDeps) {
    function createImageSectionEntry(image: ParsedImageAsset, index: number): string {
        return [
            `### Image: ${String(index + 1).padStart(3, "0")} (${image.anchor})`,
            `- File: ${image.path}`,
            "",
            `![${image.filename}](${image.path})`,
        ].join("\n");
    }

    function createChartSeriesLines(chart: ParsedChartAsset): string[] {
        if (chart.series.length === 0) {
            return [];
        }
        const lines = ["- Series:"];
        for (const series of chart.series) {
            lines.push(`  - ${series.name}`);
            if (series.axis === "secondary") lines.push("    - Axis: secondary");
            if (series.categoriesRef) lines.push(`    - categories: ${series.categoriesRef}`);
            if (series.valuesRef) lines.push(`    - values: ${series.valuesRef}`);
        }
        return lines;
    }

    /** Builds the cached data grid: one category column, then one column per series. */
    function createChartDataTable(chart: ParsedChartAsset): string {
        const series = chart.series.filter((entry) => entry.cachedValues?.length > 0);
        if (series.length === 0) return "";
        const categories = series.find((entry) => entry.cachedCategories?.length > 0)?.cachedCategories || [];
        const rowCount = Math.max(categories.length, ...series.map((entry) => entry.cachedValues.length));
        const rows = [["Category", ...series.map((entry) => entry.name)]];
        for (let row = 0; row < rowCount; row += 1) {
            rows.push([
                categories[row] ?? String(row + 1),
                ...series.map((entry) => {
                    const value = entry.cachedValues[row];
                    return value === null || value === undefined ? "" : String(value);
                }),
            ]);
        }
        return deps.renderMarkdownTable(rows, true);
    }

    /**
     * Points to the source tables. Adds the cached data only when no table on this sheet holds every series.
     * Then the reader never has to resolve a range by hand.
     */
    function createChartSectionEntry(chart: ParsedChartAsset, index: number, source?: ChartSource): string {
        const lines = [
            `### Chart: ${String(index + 1).padStart(3, "0")} (${chart.anchor})`,
            `- Title: ${chart.title || "(none)"}`,
            `- Type: ${chart.chartType}`,
        ];
        if (source && source.tableLabels.length > 0) lines.push(`- Source: ${source.tableLabels.join(", ")}`);
        lines.push(...createChartSeriesLines(chart));
        const dataTable = source?.complete ? "" : createChartDataTable(chart);
        if (dataTable) lines.push("- Data (chart cache):", "", dataTable);
        return lines.join("\n");
    }

    /** Shows the SVG picture of a shape. Raw drawing XML stays out, because it is noise for readers and models. */
    function createAssetEntry(anchor: { row: number; col: number }, markdown: string): AssetEntry {
        return { sortRow: anchor.row, sortCol: anchor.col, kind: "asset", markdown: `${markdown}\n` };
    }

    /**
     * Renders charts and images as entries at their anchors.
     * The sheet layout then places each one next to the tables and text around it.
     * Shapes stay out: Markdown cannot draw them as the sheet shows them, and a description
     * would need this tool's notes to read. The AI context keeps shape text instead.
     * chartSources follows the chart order.
     */
    function createAssetEntries(
        sheet: ParsedSheet,
        charts: ParsedChartAsset[],
        options: { chartSources?: ChartSource[] } = {}
    ): AssetEntry[] {
        const entries: AssetEntry[] = [];
        charts.forEach((chart, index) => {
            const markdown = createChartSectionEntry(chart, index, options.chartSources?.[index]);
            entries.push(createAssetEntry(deps.parseCellAddress(chart.anchor), markdown));
        });
        (sheet.images || []).forEach((image, index) => {
            entries.push(createAssetEntry(deps.parseCellAddress(image.anchor), createImageSectionEntry(image, index)));
        });
        return entries;
    }

    function createCommentSectionEntry(comment: ParsedCellComment, index: number): string {
        const label = `comment-${index + 1}`;
        const metadata = [
            comment.address,
            comment.kind,
            comment.author ? `author=${comment.author}` : "",
            comment.dateTime ? `date=${comment.dateTime}` : "",
        ]
            .filter(Boolean)
            .join("; ");
        return `- [${label}] (${metadata}) ${comment.text}`;
    }

    function renderCommentSection(comments: ParsedCellComment[] = []): string {
        return comments.length > 0
            ? [
                  "",
                  "### Comments",
                  "",
                  ...comments.map((comment, index) => createCommentSectionEntry(comment, index)),
              ].join("\n\n")
            : "";
    }

    function createFormulaDiagnostics(sheet: ParsedSheet): MarkdownFile["summary"]["formulaDiagnostics"] {
        return sheet.cells
            .filter((cell) => !!cell.formulaText && cell.resolutionStatus !== null)
            .map((cell) => ({
                address: cell.address,
                formulaText: cell.formulaText,
                status: cell.resolutionStatus,
                source: cell.resolutionSource,
                outputValue: cell.outputValue,
            }));
    }

    return {
        createAssetEntries,
        renderCommentSection,
        createFormulaDiagnostics,
    };
}

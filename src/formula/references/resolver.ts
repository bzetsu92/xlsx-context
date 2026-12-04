import type { FormulaEvaluationOptions } from "../evaluation/evaluator.js";
import type {
    FormulaResolutionSource,
    ParsedCell,
    ParsedRangeRef,
    ParsedSheet,
    ParsedWorkbook,
    RangeEntries,
    ResolveCellValue,
    ResolveDefinedNameScalarValue,
} from "../../model/index.js";

type ParsedTable = {
    sheetName: string;
    name: string;
    displayName: string;
    start: string;
    end: string;
    columns: string[];
    headerRowCount: number;
    totalsRowCount: number;
};

type ResolveRangeValues = (sheetName: string, rangeText: string) => number[];
type ResolveRangeEntries = (sheetName: string, rangeText: string) => RangeEntries;
type ResolveDefinedNameRange = ((sheetName: string, name: string) => ParsedRangeRef | null) | null;
type ResolveStructuredRange = ((sheetName: string, text: string) => ParsedRangeRef | null) | null;
type ParsedCellPoint = { row: number; col: number };
type ParsedCellRect = {
    startRow: number;
    endRow: number;
    startCol: number;
    endCol: number;
};

type ResolverDeps = {
    normalizeStructuredTableKey: (value: string) => string;
    normalizeFormulaSheetName: (rawName: string) => string;
    normalizeDefinedNameKey: (name: string) => string;
    normalizeFormulaAddress: (address: string) => string;
    parseSimpleFormulaReference: (
        formulaText: string,
        currentSheetName: string
    ) => { sheetName: string; address: string } | null;
    resolveScalarFormulaValue: (
        expression: string,
        currentSheetName: string,
        resolveCellValue: ResolveCellValue,
        resolveRangeValues?: ResolveRangeValues,
        resolveRangeEntries?: ResolveRangeEntries,
        options?: FormulaEvaluationOptions
    ) => string | null;
    parseQualifiedRangeReference: (text: string, currentSheetName: string) => ParsedRangeRef | null;
    findTopLevelOperatorIndex: (expression: string, operator: string) => number;
    parseWholeFunctionCall: (formulaText: string, targetNames: string[]) => { name: string; argsText: string } | null;
    splitFormulaArguments: (argText: string) => string[];
    parseCellAddress: (address: string) => { row: number; col: number };
    colToLetters: (col: number) => string;
    parseRangeAddress: (rawRange: string) => { start: string; end: string } | null;
    tryResolveFormulaExpressionDetailed: (
        formulaText: string,
        currentSheetName: string,
        resolveCellValue: ResolveCellValue,
        resolveRangeValues?: ResolveRangeValues,
        resolveRangeEntries?: ResolveRangeEntries,
        currentAddress?: string,
        options?: FormulaEvaluationOptions
    ) => { value: string; source: FormulaResolutionSource } | null;
    applyResolvedFormulaValue: (
        cell: ParsedCell,
        resolvedValue: string,
        resolutionSource?: FormulaResolutionSource
    ) => void;
    setDefinedNameResolvers?: (
        scalar: ResolveDefinedNameScalarValue,
        range: ResolveDefinedNameRange,
        structured: ResolveStructuredRange
    ) => void;
};

function normalizeCellRect(start: ParsedCellPoint, end: ParsedCellPoint): ParsedCellRect | null {
    if (!start.row || !start.col || !end.row || !end.col) {
        return null;
    }
    return {
        startRow: Math.min(start.row, end.row),
        endRow: Math.max(start.row, end.row),
        startCol: Math.min(start.col, end.col),
        endCol: Math.max(start.col, end.col),
    };
}

function getResolvedFormulaCellValue(cell: ParsedCell): string {
    const rawValue = String(cell.rawValue || "");
    const outputValue = String(cell.outputValue || "");
    if (rawValue && rawValue !== cell.formulaText) {
        return rawValue;
    }
    return outputValue || rawValue;
}

// Thrown when a formula reads a cell that has no value. The formula then keeps its text.
const UNRESOLVED = "__FORMULA_UNRESOLVED__";

function isUnresolvedError(error: unknown): boolean {
    return error instanceof Error && error.message === UNRESOLVED;
}

function getUnresolvedFormulaCellValue(cell: ParsedCell): string {
    const rawValue = String(cell.rawValue || "");
    const outputValue = String(cell.outputValue || "");
    if (rawValue && rawValue !== cell.formulaText) {
        return rawValue;
    }
    if (outputValue && outputValue !== cell.formulaText) {
        return outputValue;
    }
    return "";
}

/** Builds cell and range resolvers with recursion guards for one workbook. */
function buildFormulaResolver(workbook: ParsedWorkbook, deps: ResolverDeps) {
    const options: FormulaEvaluationOptions = { date1904: workbook.dateSystem === "1904" };
    const sheetMap = new Map<string, ParsedSheet>();
    const cellMaps = new Map<string, Map<string, ParsedCell>>();
    const tableMap = new Map<string, ParsedTable>();
    for (const sheet of workbook.sheets) {
        sheetMap.set(sheet.name, sheet);
        const cellMap = new Map<string, ParsedCell>();
        for (const cell of sheet.cells) {
            cellMap.set(cell.address.toUpperCase(), cell);
        }
        cellMaps.set(sheet.name, cellMap);
        for (const table of sheet.tables) {
            if (table.name) {
                tableMap.set(deps.normalizeStructuredTableKey(table.name), table);
            }
            if (table.displayName) {
                tableMap.set(deps.normalizeStructuredTableKey(table.displayName), table);
            }
        }
    }

    const resolvingKeys = new Set<string>();
    // Cells that failed in this pass. A retry would repeat the same deep walk, so it fails at once.
    const failedKeys = new Set<string>();
    const definedNameMap = new Map<string, string>();
    for (const entry of workbook.definedNames) {
        const key = entry.localSheetName
            ? `${deps.normalizeFormulaSheetName(entry.localSheetName)}::${deps.normalizeDefinedNameKey(entry.name)}`
            : `::${deps.normalizeDefinedNameKey(entry.name)}`;
        definedNameMap.set(key, entry.formulaText);
    }

    function lookupDefinedNameFormula(sheetName: string, name: string): string | null {
        const normalizedName = deps.normalizeDefinedNameKey(name);
        return (
            definedNameMap.get(`${deps.normalizeFormulaSheetName(sheetName)}::${normalizedName}`) ||
            definedNameMap.get(`::${normalizedName}`) ||
            null
        );
    }

    function resolveCellValue(sheetName: string, address: string): string {
        const sheet = sheetMap.get(sheetName);
        if (!sheet) return "#REF!";
        const cell = cellMaps.get(sheetName)?.get(address.toUpperCase()) || null;
        if (!cell) return "";
        const key = `${sheetName}!${address.toUpperCase()}`;
        if (resolvingKeys.has(key) || failedKeys.has(key)) {
            throw new Error(UNRESOLVED);
        }
        if (cell.formulaText && (!cell.outputValue || cell.resolutionStatus !== "resolved")) {
            resolvingKeys.add(key);
            try {
                try {
                    const result = deps.tryResolveFormulaExpressionDetailed(
                        cell.formulaText,
                        sheetName,
                        resolveCellValue,
                        undefined,
                        undefined,
                        cell.address,
                        options
                    );
                    if (result?.value != null) {
                        deps.applyResolvedFormulaValue(cell, result.value, result.source || "reference_lookup");
                    }
                } catch (error) {
                    if (!isUnresolvedError(error)) throw error;
                }
            } finally {
                resolvingKeys.delete(key);
            }
        }
        if (cell.formulaText) {
            if (cell.resolutionStatus === "resolved") {
                return getResolvedFormulaCellValue(cell);
            }
            // Without a value, stop the dependent formula. An empty string would read as 0.
            const value = getUnresolvedFormulaCellValue(cell);
            if (value === "") {
                failedKeys.add(key);
                throw new Error(UNRESOLVED);
            }
            return value;
        }
        if (["s", "inlineStr", "str", "e", "b"].includes(cell.valueType)) {
            return String(cell.outputValue || cell.rawValue || "");
        }
        return String(cell.rawValue || cell.outputValue || "");
    }

    function resolveRangeEntries(sheetName: string, rangeText: string): RangeEntries {
        const range = deps.parseRangeAddress(rangeText);
        if (!range) {
            return { rawValues: [], numericValues: [] };
        }
        const cellRect = normalizeCellRect(deps.parseCellAddress(range.start), deps.parseCellAddress(range.end));
        if (!cellRect) {
            return { rawValues: [], numericValues: [] };
        }
        const rawValues: string[] = [];
        const numericValues: number[] = [];
        for (let row = cellRect.startRow; row <= cellRect.endRow; row += 1) {
            for (let col = cellRect.startCol; col <= cellRect.endCol; col += 1) {
                const rawValue = resolveCellValue(sheetName, `${deps.colToLetters(col)}${row}`);
                rawValues.push(rawValue);
                if (String(rawValue || "").trim() === "") continue;
                const numericValue = Number(rawValue);
                if (!Number.isNaN(numericValue)) {
                    numericValues.push(numericValue);
                }
            }
        }
        return { rawValues, numericValues };
    }

    function resolveDefinedNameValue(sheetName: string, name: string): string | null {
        const formulaText = lookupDefinedNameFormula(sheetName, name);
        if (!formulaText) return null;
        const directRef = deps.parseSimpleFormulaReference(formulaText, sheetName);
        if (directRef) {
            const value = resolveCellValue(directRef.sheetName, directRef.address);
            return value === "" ? null : value;
        }
        const scalar = deps.resolveScalarFormulaValue(
            formulaText.replace(/^=/, ""),
            sheetName,
            resolveCellValue,
            undefined,
            undefined,
            options
        );
        return scalar == null || scalar === "" ? null : scalar;
    }

    function resolveDefinedNameRange(sheetName: string, name: string): ParsedRangeRef | null {
        const formulaText = lookupDefinedNameFormula(sheetName, name);
        if (!formulaText) return null;
        const normalized = formulaText.replace(/^=/, "").trim();
        const directRange = deps.parseQualifiedRangeReference(normalized, sheetName);
        if (directRange) {
            return directRange;
        }
        const separatorIndex = deps.findTopLevelOperatorIndex(normalized, ":");
        if (separatorIndex <= 0) return null;
        const leftText = normalized.slice(0, separatorIndex).trim();
        const rightText = normalized.slice(separatorIndex + 1).trim();
        const startRef = deps.parseSimpleFormulaReference(`=${leftText}`, sheetName);
        const indexCall = deps.parseWholeFunctionCall(rightText, ["INDEX"]);
        if (!startRef || !indexCall) return null;
        const args = deps.splitFormulaArguments(indexCall.argsText.trim());
        if (args.length < 2 || args.length > 3) return null;
        const rangeRef = deps.parseQualifiedRangeReference(args[0], sheetName);
        const resolveRangeValues: ResolveRangeValues = (targetSheetName, rangeText) =>
            resolveRangeEntries(targetSheetName, rangeText).numericValues;
        const rowIndex = Number(
            deps.resolveScalarFormulaValue(
                args[1],
                sheetName,
                resolveCellValue,
                resolveRangeValues,
                resolveRangeEntries,
                options
            )
        );
        const colIndex =
            args.length === 3
                ? Number(
                      deps.resolveScalarFormulaValue(
                          args[2],
                          sheetName,
                          resolveCellValue,
                          resolveRangeValues,
                          resolveRangeEntries,
                          options
                      )
                  )
                : 1;
        if (!rangeRef || Number.isNaN(rowIndex) || Number.isNaN(colIndex) || rowIndex < 1 || colIndex < 1) return null;
        const cellRect = normalizeCellRect(deps.parseCellAddress(rangeRef.start), deps.parseCellAddress(rangeRef.end));
        if (!cellRect) return null;
        const targetRow = cellRect.startRow + Math.trunc(rowIndex) - 1;
        const targetCol = cellRect.startCol + Math.trunc(colIndex) - 1;
        if (targetRow > cellRect.endRow || targetCol > cellRect.endCol) return null;
        return {
            sheetName: startRef.sheetName,
            start: startRef.address,
            end: `${deps.colToLetters(targetCol)}${targetRow}`,
        };
    }

    function resolveStructuredRange(sheetName: string, text: string): ParsedRangeRef | null {
        const match = String(text || "")
            .trim()
            .match(/^(.+?)\[([^\]]+)\]$/);
        if (!match) return null;
        const tableKey = deps.normalizeStructuredTableKey(match[1].replace(/^'(.*)'$/, "$1"));
        const columnKey = deps.normalizeStructuredTableKey(match[2]);
        if (!tableKey || !columnKey || columnKey.startsWith("#") || columnKey.startsWith("@")) return null;
        const table = tableMap.get(tableKey);
        if (!table) return null;
        const columnIndex = table.columns.findIndex(
            (columnName) => deps.normalizeStructuredTableKey(columnName) === columnKey
        );
        if (columnIndex < 0) return null;
        const cellRect = normalizeCellRect(deps.parseCellAddress(table.start), deps.parseCellAddress(table.end));
        if (!cellRect) return null;
        const firstDataRow = cellRect.startRow + Math.max(0, table.headerRowCount);
        const lastDataRow = cellRect.endRow - Math.max(0, table.totalsRowCount);
        if (firstDataRow > lastDataRow) return null;
        const col = cellRect.startCol + columnIndex;
        const colLetters = deps.colToLetters(col);
        return {
            sheetName: table.sheetName || sheetName,
            start: `${colLetters}${firstDataRow}`,
            end: `${colLetters}${lastDataRow}`,
        };
    }

    return {
        resolveCellValue,
        resolveRangeValues: (sheetName: string, rangeText: string) =>
            resolveRangeEntries(sheetName, rangeText).numericValues,
        resolveRangeEntries,
        resolveDefinedNameValue,
        resolveDefinedNameRange,
        resolveStructuredRange,
        // A cell can fail only from stack depth. Cells resolved in this pass shorten its walk in the next.
        startPass: () => failedKeys.clear(),
    };
}

/** Resolves formulas in up to 8 passes until no more resolve. */
function resolveSimpleFormulaReferences(workbook: ParsedWorkbook, deps: ResolverDeps): void {
    const resolver = buildFormulaResolver(workbook, deps);
    deps.setDefinedNameResolvers?.(
        resolver.resolveDefinedNameValue,
        resolver.resolveDefinedNameRange,
        resolver.resolveStructuredRange
    );
    try {
        for (let pass = 0; pass < 8; pass += 1) {
            resolver.startPass();
            let resolvedInPass = 0;
            for (const sheet of workbook.sheets) {
                for (const cell of sheet.cells) {
                    if (!cell.formulaText) continue;
                    if (cell.resolutionStatus === "unsupported_external") continue;
                    if (cell.resolutionStatus === "resolved") continue;
                    const reference = deps.parseSimpleFormulaReference(cell.formulaText, sheet.name);
                    if (reference) {
                        let targetValue = "";
                        try {
                            targetValue = String(
                                resolver.resolveCellValue(reference.sheetName, reference.address) || ""
                            ).trim();
                        } catch (error) {
                            if (!isUnresolvedError(error)) throw error;
                            continue;
                        }
                        if (targetValue) {
                            deps.applyResolvedFormulaValue(cell, targetValue, "reference_lookup");
                            resolvedInPass += 1;
                            continue;
                        }
                    }
                    let evaluated: string | null = null;
                    let evaluatedSource: FormulaResolutionSource = null;
                    try {
                        const result = deps.tryResolveFormulaExpressionDetailed(
                            cell.formulaText,
                            sheet.name,
                            resolver.resolveCellValue,
                            resolver.resolveRangeValues,
                            resolver.resolveRangeEntries,
                            cell.address,
                            { date1904: workbook.dateSystem === "1904" }
                        );
                        evaluated = result?.value ?? null;
                        evaluatedSource = result?.source ?? null;
                    } catch (error) {
                        if (!isUnresolvedError(error)) throw error;
                    }
                    if (evaluated != null) {
                        deps.applyResolvedFormulaValue(cell, evaluated, evaluatedSource || "reference_lookup");
                        resolvedInPass += 1;
                    }
                }
            }
            if (resolvedInPass === 0) break;
        }
    } finally {
        deps.setDefinedNameResolvers?.(null, null, null);
    }
}

/** Resolves workbook formulas across sheets with defined names. */
export { buildFormulaResolver, resolveSimpleFormulaReferences };

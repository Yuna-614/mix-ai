import ExcelJS from "exceljs";

export interface ParsedSheet {
  name: string;
  rowCount: number;
  columnCount: number;
  mergedCellCount: number;
  /** First non-empty row, used as a best-effort header guess. */
  headerRow: string[];
  /** Cell values as strings, capped to keep payloads small. Empty cells are "". */
  rows: string[][];
  truncated: boolean;
}

export interface ParsedWorkbook {
  fileName: string;
  sheetNames: string[];
  sheets: ParsedSheet[];
  /** Flattened plain-text rendering of every sheet, for embeddings / AI context. */
  flattenedText: string;
}

const MAX_ROWS_PER_SHEET = 300;
const MAX_COLS_PER_SHEET = 60;
const MAX_FLATTENED_TEXT_CHARS = 40_000;

function cellToString(value: ExcelJS.CellValue): string {
  if (value === null || value === undefined) return "";
  if (typeof value === "object") {
    // Rich text, formula result, hyperlink, date, etc.
    const v = value as {
      text?: string;
      result?: unknown;
      richText?: { text: string }[];
    };
    if (Array.isArray(v.richText)) {
      return v.richText.map((r) => r.text).join("");
    }
    if (typeof v.text === "string") return v.text;
    if ("result" in v && v.result !== undefined && v.result !== null) {
      return String(v.result);
    }
    if (value instanceof Date) return value.toISOString().slice(0, 10);
    return "";
  }
  return String(value);
}

/**
 * Parses an uploaded Excel file (.xlsx) into a structured, size-capped
 * representation: sheet names, rows as strings, and a flattened text blob
 * suitable for AI context / embedding. Does not interpret brand/campaign
 * meaning - that's the job of lib/ai/extract-campaign.ts.
 */
export async function parseExcelBuffer(
  buffer: ArrayBuffer | Buffer,
  fileName: string
): Promise<ParsedWorkbook> {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer as ExcelJS.Buffer);

  const sheets: ParsedSheet[] = [];
  const textParts: string[] = [];

  workbook.eachSheet((worksheet) => {
    const totalRows = worksheet.rowCount;
    const totalCols = worksheet.columnCount;
    const rowLimit = Math.min(totalRows, MAX_ROWS_PER_SHEET);
    const colLimit = Math.min(Math.max(totalCols, 1), MAX_COLS_PER_SHEET);

    const rows: string[][] = [];
    let headerRow: string[] = [];

    for (let r = 1; r <= rowLimit; r++) {
      const row = worksheet.getRow(r);
      const values: string[] = [];
      for (let c = 1; c <= colLimit; c++) {
        values.push(cellToString(row.getCell(c).value));
      }
      const isEmpty = values.every((v) => v.trim() === "");
      if (!isEmpty) {
        rows.push(values);
        if (headerRow.length === 0) headerRow = values;
      } else if (rows.length > 0) {
        // keep blank rows for structural fidelity once content has started
        rows.push(values);
      }
    }

    const mergedCellCount = Object.keys(
      (worksheet as unknown as { _merges?: Record<string, unknown> })._merges ?? {}
    ).length;

    sheets.push({
      name: worksheet.name,
      rowCount: totalRows,
      columnCount: totalCols,
      mergedCellCount,
      headerRow,
      rows,
      truncated: totalRows > MAX_ROWS_PER_SHEET || totalCols > MAX_COLS_PER_SHEET,
    });

    textParts.push(`## Sheet: ${worksheet.name}`);
    for (const row of rows) {
      const line = row.map((v) => v.trim()).filter(Boolean).join(" | ");
      if (line) textParts.push(line);
    }
  });

  let flattenedText = textParts.join("\n");
  if (flattenedText.length > MAX_FLATTENED_TEXT_CHARS) {
    flattenedText = flattenedText.slice(0, MAX_FLATTENED_TEXT_CHARS) + "\n...[truncated]";
  }

  return {
    fileName,
    sheetNames: sheets.map((s) => s.name),
    sheets,
    flattenedText,
  };
}

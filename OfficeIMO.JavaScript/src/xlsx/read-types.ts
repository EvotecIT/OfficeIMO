/** Package and table ceilings for opening an XLSX without loading an editable workbook. */
export interface XlsxReadLimits {
  /** Compressed package size. Defaults to 64 MiB. */
  readonly maxInputBytes?: number;
  readonly maxEntries?: number;
  readonly maxDirectoryBytes?: number;
  readonly maxEntryBytes?: number;
  readonly maxInflatedBytes?: number;
  /** Workbook sheet records. Defaults to 1,024. */
  readonly maxSheets?: number;
  /** Actual worksheet row elements, including the first row. Defaults to 1,000,000. */
  readonly maxRows?: number;
  /** Largest accessible one-based column. Defaults to 16,384. */
  readonly maxColumns?: number;
  /** Actual worksheet cell elements, including blank cells. Defaults to 10,000,000. */
  readonly maxCells?: number;
  /** Decoded text per cell or shared string. Defaults to 32,767 UTF-16 code units. */
  readonly maxCellCharacters?: number;
  /** Decoded string characters across a worksheet or its shared string table. Defaults to 64 Mi units. */
  readonly maxTextCharacters?: number;
  /** Shared strings retained for lookup. Defaults to 1,000,000. */
  readonly maxSharedStrings?: number;
  /** Styles and custom format definitions. Defaults to 65,536. */
  readonly maxStyles?: number;
}

export interface XlsxReadOptions {
  readonly signal?: AbortSignal;
  readonly limits?: XlsxReadLimits;
}

export interface XlsxSheetInfo {
  readonly id: string;
  readonly name: string;
  readonly visibility: "visible" | "hidden" | "veryHidden";
}

/** A cell whose saved value is missing, unrepresentable or affected by a known conversion. */
export interface XlsxReadIssue {
  readonly code: "MISSING_FORMULA_CACHE" | "EXCEL_ERROR" | "INVALID_CELL_VALUE" | "FICTITIOUS_DATE";
  readonly message: string;
}

export interface XlsxReadCell {
  /** One-based Excel column of the explicit cell element. */
  readonly column: number;
  /** Dates use UTC to represent the workbook's civil date/time. Formulas supply only cached values. */
  readonly value: string | number | boolean | Date | null;
  readonly issue?: XlsxReadIssue;
}

/** Rows and cells retain their source coordinates. Missing grid positions are not materialized. */
export interface XlsxReadRow {
  readonly rowNumber: number;
  readonly cells: readonly XlsxReadCell[];
}

export interface XlsxReadWorkbook {
  readonly sheets: readonly XlsxSheetInfo[];
  /** Read the selected worksheet once per iterator. Consume it fully to verify the entry integrity. */
  rows(sheetId: string, options?: { readonly signal?: AbortSignal }): AsyncIterable<XlsxReadRow>;
}

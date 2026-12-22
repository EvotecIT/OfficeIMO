import type { CellPresentation, ColumnSettings, ExportLimits, ExportProgress, ExportValue } from "../../core/index.js";
import type { ExportLink } from "../../core/links.js";
import type { CsvOptions } from "../../csv/index.js";
import type { XlsxOptions } from "../../xlsx/index.js";
import type { PdfOptions, GroupedPdfOptions } from "../../pdf/index.js";

/** The result of the grid's formatting rules for one cell or row, painted where Excel has no rule of its own. */
export interface CanopyExportFormat {
  readonly tone?: string;
  readonly emphasis?: string;
  /** The icon as its character, already resolved from the rule or the tone. */
  readonly icon?: string;
  readonly badge?: string;
  readonly cue?: string;
  readonly bar?: { readonly fraction: number; readonly tone: string };
  /** The two tones a colour scale mixes for this cell, and how far the value is from the first to the second. */
  readonly scale?: { readonly from: string; readonly to: string; readonly fraction: number };
}
/** Structural portable capture. CanopyX owns queries, selection, presenters and revision validation. */
export interface CanopyExportCell {
  readonly value: string | number | boolean | null;
  readonly text: string;
  /** Frozen pivot display semantics; values are already computed by CanopyX. */
  readonly mode?: "value" | "percentGrandTotal" | "percentParent" | "percentColumn" | "percentRow" | "runningTotal" | "rank" | "difference" | "percentChange";
  /** Native format; optional for mode=value, whose unformatted integer values stay whole in PDF. */
  readonly numberFormat?: string;
  readonly tone?: string;
  /** Badge labels drawn beside the cell. Exports append them to the text, for example `Alice · Disabled · Stale`. */
  readonly badges?: readonly (string | { readonly text: string; readonly tone?: string; readonly title?: string })[];
  readonly link?: ExportLink;
  readonly format?: CanopyExportFormat;
  readonly diagnostics?: readonly string[];
}
/** CanopyX's declarative numeric intent; this is never parsed as native Excel syntax. */
export interface CanopyNumberFormat {
  readonly minimumFractionDigits?: number;
  readonly maximumFractionDigits?: number;
  readonly prefix?: string;
  readonly suffix?: string;
}
export interface CanopyExportColumn extends Partial<CanopyPivotAxisPresentation> {
  readonly id: string;
  readonly title: string;
  readonly kind: "text" | "number" | "datetime";
  readonly width?: { readonly unit: "css-px"; readonly preferred: number; readonly minimum: number; readonly maximum?: number };
  readonly pinned?: "left" | "right" | null;
  /** A number format, or the name of one of CanopyX's date formats, which describe screen text only. */
  readonly format?: CanopyNumberFormat | string;
  readonly wrap?: boolean;
  readonly alignment?: "left" | "right";
  /** A column exported as its display text; formatting rules read a raw value its cells do not hold. */
  readonly export?: string;
  readonly diagnostics?: readonly string[];
}
export interface CanopyExportRow extends Partial<CanopyPivotAxisPresentation> {
  readonly id: string;
  readonly cells: Readonly<Record<string, CanopyExportCell>>;
  readonly tone?: string;
  /** The result of rules that format the whole row. */
  readonly format?: CanopyExportFormat;
  readonly diagnostics?: readonly string[];
}
/** Opaque accepted-axis identity and frozen presentation; titles never determine identity. */
export interface CanopyPivotAxisPresentation {
  readonly axisKey: string;
  readonly outlineLevel: number;
  readonly summary: boolean;
  readonly grandTotal: boolean;
  readonly collapsed: boolean;
  readonly hidden: boolean;
}
export interface CanopyPivotAxis {
  readonly key: string;
  readonly parent?: string;
  readonly path: readonly (string | number | boolean | null)[];
  readonly other: boolean;
}
export interface CanopyPivotColumnGroup {
  readonly key: string;
  readonly parent?: string;
  readonly firstColumn: number;
  readonly columnCount: number;
  readonly depth: number;
  readonly collapsed: boolean;
  readonly hidden: boolean;
}
/** Full-query pivot metadata. Projected columns and repeatable rows remain in the capture. */
export interface CanopyPivotDescriptor {
  readonly definition: { readonly rows: readonly object[]; readonly columns: readonly object[]; readonly values: readonly string[] };
  readonly rowAxis: readonly CanopyPivotAxis[];
  readonly columnAxis: readonly CanopyPivotAxis[];
  readonly columnGroups: readonly CanopyPivotColumnGroup[];
  readonly distinctColumns: number;
  readonly retainedColumns: readonly (readonly (string | number | boolean | null)[])[];
  readonly columnsLimited: boolean;
}
/** Captured half-open detail ranges, never ranges from a different export scope. */
export interface CanopyExportGroup {
  readonly key: string;
  readonly value: string | number | boolean | null;
  readonly text?: string;
  readonly offset: number;
  readonly count: number;
  readonly aggregates: Readonly<Record<string, number | null>>;
  readonly groups?: readonly CanopyExportGroup[];
}
export interface CanopyExportGrouping {
  /** Bucket definitions belong to the capture producer; the exported group ranges already describe their membership. */
  readonly levels: readonly { readonly column: string; readonly direction: "asc" | "desc"; readonly title?: string; readonly bucket?: object }[];
  readonly aggregates: readonly { readonly id: string; readonly column: string; readonly operation: string; readonly label?: string }[];
  readonly totals: Readonly<Record<string, number | null>>;
  readonly groups: readonly CanopyExportGroup[];
}
export interface CanopyRuleFilter {
  readonly column: string;
  /** Comparisons, ranges, lists, text tests, null tests and relative dates become native formulas. Regular expressions, inner
   * wildcards, culture-specific text and text ordering have no faithful native form; those cells get fixed styles instead. */
  readonly operator: string;
  readonly values?: readonly (string | number | boolean)[];
  /** Compare with another exported column instead of `values`. */
  readonly valueColumn?: string;
  readonly type?: string;
  readonly caseSensitive?: boolean;
  readonly culture?: string;
}
export interface CanopyRulePredicate {
  /** `and`, `or` or `none`. */
  readonly operator: string;
  readonly filters?: readonly CanopyRuleFilter[];
  readonly groups?: readonly CanopyRulePredicate[];
}
export interface CanopyFormatRule {
  readonly id: string;
  readonly enabled?: boolean;
  readonly stopIfTrue?: boolean;
  readonly column?: string;
  /** Without a condition the rule matches every row. */
  readonly when?: CanopyRulePredicate;
  readonly target?: "row" | "cell" | "columns";
  /** The columns a `columns` rule paints. */
  readonly columns?: readonly string[];
  readonly style: {
    readonly tone?: string;
    readonly emphasis?: string;
    readonly icon?: string;
    readonly badge?: string;
    readonly cue?: string;
    readonly bar?: { readonly minimum?: number; readonly maximum?: number; readonly tone?: string; readonly showValue?: boolean };
    readonly scale?: { readonly stops: readonly { readonly type: string; readonly value?: number; readonly tone: string }[] };
    readonly bands?: readonly { readonly upperBound?: number; readonly tone: string; readonly label?: string; readonly icon?: string }[];
    /** Browser styling, which a workbook cannot carry. */
    readonly className?: string;
    readonly css?: Readonly<Record<string, string>>;
  };
}
/** What the grid knew when the export started and a rule needs to give the same result in the workbook. */
export interface CanopyFormatContext {
  /** The instant relative dates count from, in milliseconds since 1970. */
  readonly now?: number;
  /** The numeric range of each column a bar or scale reads; null when it holds no numbers. */
  readonly bounds?: Readonly<Record<string, { readonly minimum: number; readonly maximum: number } | null>>;
  /** Text columns whose exported cells hold a label, such as a value with its badges, rather than the raw value. */
  readonly labelled?: readonly string[];
  /** Columns with cells that carry a tone of their own. Excel would paint a row rule's tint over it, so those columns take the tint as fixed styles. */
  readonly toned?: readonly string[];
}
export interface CanopyCapture {
  readonly request: {
    readonly columns: readonly CanopyExportColumn[];
    readonly recordCount: number | null;
    readonly values: "raw" | "display";
    readonly presentation: "text" | "semantic";
    readonly timeZone: "utc" | "local";
    readonly revision: string;
    /** `visible` is the rows a tree shows, with collapsed branches left out. */
    readonly scope?: "filtered" | "visible" | "selected" | "all";
    readonly total?: number | null;
    readonly matched?: number | null;
    readonly selection?: readonly string[];
    /** The actual accepted export query. OfficeIMO never evaluates or substitutes a live-view query. */
    readonly query?: object;
    readonly generatedAt?: string;
    readonly grouping?: CanopyExportGrouping;
    /** Explicit pre-aggregated projection; never interpreted as ordinary grouped records. */
    readonly pivot?: CanopyPivotDescriptor;
    readonly formatRules?: readonly CanopyFormatRule[];
    readonly formatContext?: CanopyFormatContext;
  };
  /** Fresh serial enumeration. The signal must reach the source's in-flight page requests. */
  rows(options?: { readonly signal?: AbortSignal }): AsyncIterable<CanopyExportRow>;
}
export type CanopyFormat = "xlsx" | "csv" | "pdf";
export interface CanopyDiagnostic {
  readonly code: string;
  readonly rowId?: string;
  readonly columnId?: string;
}
export interface CanopySourceOptions {
  /** Override semantic tone presentation. info, success, warning, danger and muted default to the document palette;
   * neutral defaults to no override. An entry here replaces that tone's default. Cell tone overrides row tone. */
  readonly tones?: Readonly<Record<string, CellPresentation>>;
  /** One hex colour for each tone name the host's theme defines. The tint, a readable text colour and the bar and scale colours
   * are derived from it. The standard tones keep the document palette; `tones` takes precedence. */
  readonly toneColors?: Readonly<Record<string, string>>;
  /** Selected-column overrides. Unselected IDs are ignored. Native format overrides remain literal Excel syntax. */
  readonly columnOptions?: Readonly<Record<string, Omit<Partial<ColumnSettings>, "header" | "type">>>;
  /** Genuine unsupported effects reject by default in XLSX/PDF; text accepts them with diagnostics. */
  readonly unsupportedPresentation?: "reject" | "text";
  readonly datetime?: "preserve" | "typed" | "text";
  readonly xlsx?: Pick<XlsxOptions, "dateMode" | "oversizedText">;
  readonly signal?: AbortSignal;
  readonly onDiagnostic?: (diagnostic: CanopyDiagnostic) => void;
}
/** Flat, reusable typed rows. Full writers additionally map captured groups and native rules. */
export interface CanopyExport {
  readonly columns: readonly (ColumnSettings & { readonly key: string })[];
  readonly rowCount: number | null;
  rows(): AsyncIterable<readonly ExportValue[]>;
}
export interface CanopyWriteOptions extends CanopySourceOptions {
  readonly limits?: ExportLimits;
  readonly onProgress?: (progress: ExportProgress) => void;
  readonly xlsx?: Omit<XlsxOptions, "columns" | "signal" | "onProgress">;
  readonly csv?: Omit<CsvOptions, "columns" | "signal" | "onProgress" | "valueMode">;
  readonly pdf?: Omit<PdfOptions, "columns" | "signal" | "onProgress">;
  /** Existing grouped-writer callbacks. Omitted labels use the documented English defaults. */
  readonly grouped?: Partial<Pick<GroupedPdfOptions, "subtotalLabel" | "grandTotalLabel" | "includeGrandTotal" | "continuationLabel" | "groupHeadingLevel">> & {
    readonly labelColumn?: Pick<ColumnSettings, "header">;
  };
  /** Add a metadata worksheet containing only captured export metadata and its accepted query. */
  readonly about?: boolean;
}

using OfficeIMO.Excel;
using OfficeIMO.Legacy;

namespace OfficeIMO.Excel.Legacy;

/// <summary>The formats that <see cref="SpreadsheetImporter"/> reads: Lotus 1-2-3, Quattro Pro, Multiplan, Microsoft Works, SYLK and DIF. Excel 97-2003 <c>.xls</c> files open through <c>ExcelDocument.Load</c> instead.</summary>
public enum SpreadsheetFormat {
    /// <summary>Selected Lotus 1-2-3 WK/123 profiles.</summary>
    Lotus123,
    /// <summary>Selected Borland/Corel Quattro Pro WQ/WB/QPW profiles.</summary>
    QuattroPro,
    /// <summary>Selected Microsoft Multiplan DOS profiles.</summary>
    Multiplan,
    /// <summary>Selected Microsoft Works spreadsheet profiles.</summary>
    MicrosoftWorks,
    /// <summary>SYLK text interchange with bounded values and inert formulas.</summary>
    Sylk,
    /// <summary>DIF text interchange with bounded rows and values.</summary>
    Dif
}

/// <summary>The result of checking whether a file is a Lotus 1-2-3, Quattro Pro, Multiplan, Microsoft Works, SYLK or DIF spreadsheet. Excel 97-2003 <c>.xls</c> files open through <c>ExcelDocument.Load</c> instead.</summary>
internal sealed class SpreadsheetDetection {
    internal SpreadsheetDetection(SpreadsheetFormat format, string profileId, int confidence, string reason) {
        Format = format;
        ProfileId = profileId;
        Confidence = confidence;
        Reason = reason;
    }
    /// <summary>Gets the detected product family.</summary>
    public SpreadsheetFormat Format { get; }
    /// <summary>Gets the stable adapter/profile identifier.</summary>
    public string ProfileId { get; }
    /// <summary>Gets confidence from 0 through 100.</summary>
    public int Confidence { get; }
    /// <summary>Gets the bounded evidence used for detection.</summary>
    public string Reason { get; }
}

/// <summary>
/// Settings <c>ExcelDocument.Load</c> uses for Lotus 1-2-3, Quattro Pro, Multiplan, Microsoft Works, SYLK and DIF sources,
/// set through <c>ExcelLoadOptions.LegacyImport</c>. Their import findings, including salvage quality and inert content,
/// come back in the load report.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class SpreadsheetImportOptions {
    /// <summary>Gets or sets the maximum source size in bytes. The default is 64 MiB.</summary>
    public long MaxInputBytes { get; set; } = LegacyImportLimits.DefaultMaxInputBytes;
    /// <summary>Gets or sets hard resource limits for recovered text, records, cells, streams and images.</summary>
    public LegacyImportLimits Limits { get; set; } = new();
    /// <summary>Gets or sets an explicit family for a known weak or damaged source.</summary>
    public SpreadsheetFormat? FormatHint { get; set; }
    /// <summary>Gets or sets the source name used for extension-assisted detection.</summary>
    public string? SourceName { get; set; }
    /// <summary>Gets or sets whether salvage-quality output must be rejected.</summary>
    public bool RequireStructured { get; set; }
    /// <summary>Gets or sets the encoding of SYLK/DIF input without a BOM. Null selects Windows-1252. A Unicode BOM takes precedence; invalid byte sequences are rejected.</summary>
    public System.Text.Encoding? TextEncoding { get; set; }

    internal SpreadsheetImportOptions Clone() => new() {
        MaxInputBytes = MaxInputBytes,
        Limits = (Limits ?? new LegacyImportLimits()).Clone(),
        FormatHint = FormatHint,
        SourceName = SourceName,
        RequireStructured = RequireStructured,
        TextEncoding = TextEncoding == null ? null : (System.Text.Encoding)TextEncoding.Clone()
    };
}

/// <summary>Recovered legacy chart metadata that was not converted into a misleading live chart.</summary>
internal sealed class SpreadsheetChartMetadata {
    internal SpreadsheetChartMetadata(string sheetName, string sourceRecord, int payloadLength) {
        SheetName = sheetName;
        SourceRecord = sourceRecord;
        PayloadLength = payloadLength;
    }
    /// <summary>Gets the projected worksheet name.</summary>
    public string SheetName { get; }
    /// <summary>Gets the source record identifier.</summary>
    public string SourceRecord { get; }
    /// <summary>Gets the bounded source payload length.</summary>
    public int PayloadLength { get; }
}

/// <summary>Describes a recovered source cell, including its cached value and translated formula.</summary>
internal sealed class SpreadsheetCellContent {
    internal SpreadsheetCellContent(string sheetName, LegacySpreadsheetCell source) {
        SheetName = sheetName; Row = source.Row; Column = source.Column; CachedValue = source.Value; Formula = source.Formula;
        SourceFormat = source.SourceFormat; NumberFormat = source.NumberFormat; Comment = source.Comment;
        Alignment = source.Alignment;
    }
    /// <summary>Gets the projected sheet name.</summary>
    public string SheetName { get; }
    /// <summary>Gets the 1-based row.</summary>
    public int Row { get; }
    /// <summary>Gets the 1-based column.</summary>
    public int Column { get; }
    /// <summary>Gets the finite cached value retained from the source.</summary>
    public object? CachedValue { get; }
    /// <summary>Gets the safely translated formula, or null when cached-value fallback was required.</summary>
    public string? Formula { get; }
    /// <summary>Gets the original format byte.</summary>
    public byte SourceFormat { get; }
    /// <summary>Gets the mapped Excel number format.</summary>
    public string? NumberFormat { get; }
    /// <summary>Gets a recovered comment.</summary>
    public string? Comment { get; }
    /// <summary>Gets the recovered horizontal alignment.</summary>
    public ExcelHorizontalAlignment? Alignment { get; }
}

/// <summary>Describes a safely recovered source named range.</summary>
internal sealed class SpreadsheetNameContent {
    internal SpreadsheetNameContent(LegacySpreadsheetName source) {
        Name = source.Name; SheetName = source.SheetName; FirstRow = source.FirstRow; FirstColumn = source.FirstColumn; LastRow = source.LastRow; LastColumn = source.LastColumn;
        ProjectedName = source.ProjectedName;
    }
    /// <summary>Gets the source name.</summary>
    public string Name { get; }
    /// <summary>Gets the exact workbook name that was projected, or null when validation or collision handling retained the source name as metadata only.</summary>
    public string? ProjectedName { get; }
    /// <summary>Gets the projected sheet name.</summary>
    public string SheetName { get; }
    /// <summary>Gets the first 1-based row.</summary>
    public int FirstRow { get; }
    /// <summary>Gets the first 1-based column.</summary>
    public int FirstColumn { get; }
    /// <summary>Gets the last 1-based row.</summary>
    public int LastRow { get; }
    /// <summary>Gets the last 1-based column.</summary>
    public int LastColumn { get; }
}

/// <summary>An editable workbook imported from a Lotus 1-2-3, Quattro Pro, Multiplan, Microsoft Works, SYLK or DIF file, with its source-loss report. Excel 97-2003 <c>.xls</c> files open through <c>ExcelDocument.Load</c> instead.</summary>
internal sealed class SpreadsheetImportResult : IDisposable {
    internal SpreadsheetImportResult(ExcelDocument document, SpreadsheetDetection detection, LegacyImportReport report,
        IReadOnlyDictionary<string, string> metadata, IReadOnlyList<SpreadsheetChartMetadata> charts,
        IReadOnlyList<SpreadsheetCellContent> cells, IReadOnlyList<SpreadsheetNameContent> names) {
        Value = document;
        Detection = detection;
        Report = report;
        Metadata = metadata;
        Charts = charts;
        Cells = cells;
        Names = names;
    }
    /// <summary>Gets the normal OfficeIMO workbook used by XLSX and converter packages.</summary>
    public ExcelDocument Value { get; }
    /// <summary>Gets detected family and profile information.</summary>
    public SpreadsheetDetection Detection { get; }
    /// <summary>Gets structured/salvage quality, inert-content flags, and explicit losses.</summary>
    public LegacyImportReport Report { get; }
    /// <summary>Gets recovered workbook metadata and names that could not be safely projected.</summary>
    public IReadOnlyDictionary<string, string> Metadata { get; }
    /// <summary>Gets bounded chart metadata discovered in the source.</summary>
    public IReadOnlyList<SpreadsheetChartMetadata> Charts { get; }
    /// <summary>Gets recovered source cells, including cached values retained beside translated formulas.</summary>
    public IReadOnlyList<SpreadsheetCellContent> Cells { get; }
    /// <summary>Gets recovered source names and whether each was projected into the workbook.</summary>
    public IReadOnlyList<SpreadsheetNameContent> Names { get; }
    /// <summary>Gets whether the import used salvage recovery or omitted, blocked, or kept source content inert.</summary>
    public bool HasLoss => Report.HasLoss;
    /// <summary>Returns the imported workbook.</summary>
    public ExcelDocument RequireValue() => Value;
    /// <summary>Returns the imported workbook or throws when the import was lossy.</summary>
    public void ThrowIfLoss() {
        try {
            Report.ThrowIfLoss();
        } catch {
            Value.Dispose();
            throw;
        }
    }
    /// <inheritdoc />
    public void Dispose() => Value.Dispose();
}

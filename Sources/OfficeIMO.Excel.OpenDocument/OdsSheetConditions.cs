namespace OfficeIMO.Excel.OpenDocument;

/// <summary>The conditional formats that a sheet lists itself, read before its cells, and what became of the style maps that repeat them.</summary>
internal sealed class OdsSheetConditions {
    /// <summary>The rules for Excel, the one that counts first in front.</summary>
    internal List<ExcelConditionalFormat> Rules { get; } = new();
    internal int Converted { get; set; }
    internal int Unsupported { get; set; }
    /// <summary>The cells of the formats that gave Excel a rule.</summary>
    internal ExcelCellAreas Replaced { get; } = new();
    /// <summary>The cells of formats of which a condition is missing or incomplete in Excel.</summary>
    internal ExcelCellAreas Incomplete { get; } = new();
}

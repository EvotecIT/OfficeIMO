namespace PSWriteOffice.Models.Excel;

/// <summary>A manual print page-break snapshot that remains readable after its source workbook is closed.</summary>
public sealed class ExcelPageBreakInfo {
    internal ExcelPageBreakInfo(string type, int position, string sheet, string? path) {
        Type = type; Position = position; Sheet = sheet; Path = path;
    }
    /// <summary>Row or Column.</summary>
    public string Type { get; }
    /// <summary>One-based row or column after which printing starts a new page.</summary>
    public int Position { get; }
    /// <summary>Worksheet containing the break.</summary>
    public string Sheet { get; }
    /// <summary>Source file, or null for a caller-owned workbook.</summary>
    public string? Path { get; }
}

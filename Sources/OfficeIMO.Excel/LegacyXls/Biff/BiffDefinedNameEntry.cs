namespace OfficeIMO.Excel.LegacyXls.Biff {
    /// <summary>A defined name of the workbook, in the order formulas number them.</summary>
    /// <param name="Name">The name, or null when its record can't be read.</param>
    /// <param name="OneBasedSheetIndex">The sheet the name belongs to, or zero for a name of the whole workbook.</param>
    internal readonly record struct BiffDefinedNameEntry(string? Name, ushort OneBasedSheetIndex);
}

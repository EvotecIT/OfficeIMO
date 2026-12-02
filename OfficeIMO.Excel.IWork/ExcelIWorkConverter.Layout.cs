using OfficeIMO.IWork;

namespace OfficeIMO.Excel.IWork;

public static partial class ExcelIWorkConverter {
    /// <summary>Builds the in-memory workbook for a PDF renderer that carries the source cell padding.</summary>
    internal static NumbersToExcelResult ToExcelPdfSource(this IWorkSourceDocument source,
        IWorkConversionOptions options) => ProjectNumbers(source, options, renderSourcePadding: true);

    private static IEnumerable<IWorkDiagnostic> WorkbookLayoutDiagnostics(IWorkNumbersProjection projection,
        bool renderSourcePadding) {
        if (projection.Sheets.Any(sheet => sheet.TextBoxes.Count > 0 || sheet.Tables.Count > 1
            || sheet.Tables.Any(table => table.Geometry is { } geometry
                && (geometry.LeftPoints != 0 || geometry.TopPoints != 0 || geometry.RotationDegrees != 0)))) {
            yield return new IWorkDiagnostic(IWorkDiagnosticSeverity.Warning, "IWORK_NUMBERS_WORKSHEET_LAYOUT_APPROXIMATED",
                "Tables use a separate worksheet at its grid origin and sheet text uses rows. Native canvas positions, rotation and page layout are not retained.",
                lossKind: global::OfficeIMO.OfficeConversionLossKind.Approximation);
        }

        if (renderSourcePadding) yield break;
        bool approximated = false;
        bool omitted = false;
        foreach (IWorkCellPadding padding in projection.Sheets.SelectMany(sheet => sheet.Tables).SelectMany(table => table.CellPaddings)) {
            if (padding is { LeftPoints: 0, TopPoints: 0, RightPoints: 0, BottomPoints: 0 }
                or { LeftPoints: 4, TopPoints: 4, RightPoints: 4, BottomPoints: 4 }
                or { LeftPoints: 2, TopPoints: 0, RightPoints: 2, BottomPoints: 2 }) approximated = true;
            else omitted = true;
            if (approximated && omitted) break;
        }
        if (approximated) yield return new IWorkDiagnostic(IWorkDiagnosticSeverity.Warning,
            "IWORK_NUMBERS_CELL_PADDING_APPROXIMATED",
            "The standard Numbers table insets and explicit zero insets use Excel's native cell spacing. Source cell values and dimensions remain editable.",
            lossKind: global::OfficeIMO.OfficeConversionLossKind.Approximation);
        if (omitted) yield return new IWorkDiagnostic(IWorkDiagnosticSeverity.Warning,
            "IWORK_NUMBERS_CELL_PADDING_OMITTED",
            "Nonstandard Numbers cell padding remains on the source projection. XLSX cannot represent per-side cell insets.",
            lossKind: global::OfficeIMO.OfficeConversionLossKind.Omission);
    }
}

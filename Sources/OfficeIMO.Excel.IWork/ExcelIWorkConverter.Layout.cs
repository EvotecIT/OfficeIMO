using OfficeIMO.IWork;

namespace OfficeIMO.Excel.IWork;

public static partial class ExcelIWorkConverter {
    /// <summary>Builds the in-memory workbook for a PDF renderer that carries the source cell padding.</summary>
    internal static NumbersExcelConversion ToExcelPdfSource(this IWorkSourceDocument source,
        IWorkConversionOptions options) {
        NumbersExcelConversion result = ProjectNumbers(source, options, renderSourcePadding: true);
        return options.ApplyLossPolicy(result, result.Report);
    }

    private static IEnumerable<IWorkDiagnostic> WorkbookLayoutDiagnostics(IWorkNumbersProjection projection,
        bool renderSourcePadding) {
        if (renderSourcePadding) {
            if (projection.Sheets.Count != 0) {
                yield return new IWorkDiagnostic(OfficeDiagnosticSeverity.Warning, "IWORK_NUMBERS_PDF_NATIVE_PRINT_LAYOUT_APPROXIMATED",
                    "PDF uses destination page settings. The top and left of a positioned group's bounds are normalized to the destination margins. Sheet text boxes use rows.",
                    lossKind: global::OfficeIMO.OfficeConversionLossKind.Approximation);
            }
            if (projection.Sheets.Any(sheet => sheet.Tables.Count != 0)) {
                yield return new IWorkDiagnostic(OfficeDiagnosticSeverity.Warning, "IWORK_NUMBERS_PDF_TABLE_TITLES_UNASSESSED",
                    "Native table title visibility and styling are unassessed. The PDF renders table grids without visible titles.",
                    lossKind: global::OfficeIMO.OfficeConversionLossKind.Unassessed);
            }
            if (projection.Sheets.Any(sheet => sheet.Tables.Count == 1 && HasNonDefaultGeometry(sheet.Tables[0]))) {
                yield return new IWorkDiagnostic(OfficeDiagnosticSeverity.Warning, "IWORK_NUMBERS_WORKSHEET_LAYOUT_APPROXIMATED",
                    "Single-table sheets use the worksheet grid origin and render without rotation.",
                    lossKind: global::OfficeIMO.OfficeConversionLossKind.Approximation);
            }
            yield break;
        }
        if (projection.Sheets.Any(sheet => sheet.TextBoxes.Count > 0 || sheet.Tables.Count > 1
            || sheet.Tables.Any(HasNonDefaultGeometry))) {
            yield return new IWorkDiagnostic(OfficeDiagnosticSeverity.Warning, "IWORK_NUMBERS_WORKSHEET_LAYOUT_APPROXIMATED",
                "Tables use a separate worksheet at its grid origin and sheet text uses rows. Native canvas positions, rotation and page layout are not retained.",
                lossKind: global::OfficeIMO.OfficeConversionLossKind.Approximation);
        }

        bool approximated = false;
        bool omitted = false;
        foreach (IWorkCellPadding padding in projection.Sheets.SelectMany(sheet => sheet.Tables).SelectMany(table => table.CellPaddings)) {
            if (padding is { LeftPoints: 0, TopPoints: 0, RightPoints: 0, BottomPoints: 0 }
                or { LeftPoints: 4, TopPoints: 4, RightPoints: 4, BottomPoints: 4 }
                or { LeftPoints: 2, TopPoints: 0, RightPoints: 2, BottomPoints: 2 }) approximated = true;
            else omitted = true;
            if (approximated && omitted) break;
        }
        if (approximated) yield return new IWorkDiagnostic(OfficeDiagnosticSeverity.Warning,
            "IWORK_NUMBERS_CELL_PADDING_APPROXIMATED",
            "The standard Numbers table insets and explicit zero insets use Excel's native cell spacing. Source cell values and dimensions remain editable.",
            lossKind: global::OfficeIMO.OfficeConversionLossKind.Approximation);
        if (omitted) yield return new IWorkDiagnostic(OfficeDiagnosticSeverity.Warning,
            "IWORK_NUMBERS_CELL_PADDING_OMITTED",
            "Nonstandard Numbers cell padding remains on the source projection. XLSX cannot represent per-side cell insets.",
            lossKind: global::OfficeIMO.OfficeConversionLossKind.Omission);
    }

    private static bool HasNonDefaultGeometry(IWorkTable table) =>
        table.Geometry is { } geometry
        && (geometry.LeftPoints != 0 || geometry.TopPoints != 0 || geometry.RotationDegrees != 0);
}

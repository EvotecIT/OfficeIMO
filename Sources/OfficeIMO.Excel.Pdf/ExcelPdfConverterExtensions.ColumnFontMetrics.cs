using OfficeIMO.Excel.Utilities;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        private static void ApplyWorksheetColumnFontMetrics(
            ExcelDocument document,
            PdfCore.PdfCreateOptions pdfOptions,
            ExcelPdfExportOptions options,
            IReadOnlyList<WorksheetPdfExportPlan> plans) {
            if (options.WorksheetLayout != ExcelPdfWorksheetLayoutMode.WorksheetCanvas ||
                document.GetWorkbookDefaultFontInfo() is not OfficeFontInfo defaultFont) return;
            // Columns are as wide on a computer without the font, where another font draws the text.
            double? known = ExcelDefaultCellSizes.GetDigitOutlinePoints(defaultFont);
            (double Columns, double Rows) print = ExcelDefaultCellSizes.GetPrintScale(defaultFont);
            bool usesColumnWidths = options.Uses(ExcelPdfWorksheetFeatures.ColumnWidths);
            if (!usesColumnWidths) print.Columns = 1D;
            if (!options.Uses(ExcelPdfWorksheetFeatures.RowHeights)) print.Rows = 1D;
            foreach (WorksheetPdfExportPlan plan in plans) {
                if (usesColumnWidths) plan.Geometry.KnownDigitWidthPoints = known;
                // A layout that was read from another application states its own sizes.
                if (print != (1D, 1D) && document.SourceLayout == null) plan.Geometry.PrintScale = print;
            }
            if (!usesColumnWidths) return;
            if (!pdfOptions.TryResolveNamedFontFace(defaultFont.FamilyName, defaultFont.IsBold, defaultFont.IsItalic,
                    out PdfCore.PdfNamedFontFace face, allowSubstitution: false)) return;

            Func<string, double> measure;
            Func<int, bool> covers;
            if (pdfOptions.TryGetNamedFontProgram(face, out PdfCore.PdfTrueTypeFontProgram? trueType) && trueType != null) {
                measure = text => trueType.MeasureTextWidth(text, defaultFont.Size);
                covers = scalar => trueType.TryGetGlyphId(scalar, out int glyph) && glyph > 0;
            } else if (pdfOptions.TryGetNamedOpenTypeCffFontProgram(face, out PdfCore.PdfOpenTypeCffFontProgram? cff) && cff != null) {
                measure = text => cff.MeasureTextWidth(text, defaultFont.Size);
                covers = scalar => cff.TryGetGlyphId(scalar, out int glyph) && glyph > 0;
            } else {
                return;
            }

            double maximum = 0D;
            for (char digit = '0'; digit <= '9'; digit++) {
                if (!covers(digit)) return;
                double width = measure(digit.ToString());
                if (double.IsNaN(width) || double.IsInfinity(width) || width <= 0D) return;
                maximum = Math.Max(maximum, width);
            }

            foreach (WorksheetPdfExportPlan plan in plans) plan.Geometry.MaximumDigitWidthPoints ??= maximum;
        }
    }
}

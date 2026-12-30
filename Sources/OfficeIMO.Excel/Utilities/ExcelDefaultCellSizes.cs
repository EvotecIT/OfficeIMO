using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.Utilities {
    /// <summary>
    /// The sizes Excel gives rows and columns at 96 DPI for a workbook font, read from Excel. Excel takes them from the
    /// screen metrics of the font, which its outlines alone do not give.
    /// </summary>
    internal static class ExcelDefaultCellSizes {
        private const double FallbackRowPoints = 15D;

        private static readonly Dictionary<(string Family, double Size), (int RowPixels, int DigitPixels)> Measured = new() {
            [("calibri", 11D)] = (20, 7),
            [("calibri", 14D)] = (25, 10),
            [("aptos", 11D)] = (20, 8),
            [("aptos narrow", 11D)] = (20, 7),
            [("arial", 10D)] = (17, 7),
            [("times new roman", 12D)] = (21, 8),
            [("segoe ui", 9D)] = (16, 6)
        };

        private static bool TryGet(OfficeFontInfo? font, out (int RowPixels, int DigitPixels) sizes) {
            sizes = default;
            return font is { } known && (known.Style & (OfficeFontStyle.Bold | OfficeFontStyle.Italic)) == 0
                && Measured.TryGetValue((known.FamilyName.Trim().ToLowerInvariant(), known.Size), out sizes);
        }

        /// <summary>The height in points of a row with one line in the workbook font, or 15 points for a font that was not measured.</summary>
        internal static double GetRowHeightPoints(OfficeFontInfo? font) => TryGet(font, out var sizes) ? sizes.RowPixels * 0.75D : FallbackRowPoints;

        /// <summary>The width in pixels of the widest digit of the workbook font, or null for a font that was not measured.</summary>
        internal static double? GetDigitWidthPixels(OfficeFontInfo? font) => TryGet(font, out var sizes) ? sizes.DigitPixels : null;

        /// <summary>
        /// The height of one line in the workbook font on a sheet. The default height a sheet states is that height, unless
        /// it was chosen by hand.
        /// </summary>
        internal static double GetLineHeightPoints(OfficeXmlNode sheetFormat, OfficeFontInfo? font) =>
            sheetFormat.DoubleAttribute("defaultRowHeight") is double stated && stated > 0D && sheetFormat.BooleanAttribute("customHeight") != true
                ? stated : GetRowHeightPoints(font);
    }
}

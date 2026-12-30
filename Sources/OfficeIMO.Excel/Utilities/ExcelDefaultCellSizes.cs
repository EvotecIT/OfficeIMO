using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.Utilities {
    /// <summary>
    /// The sizes Excel gives rows and columns at 96 DPI for a workbook font, read from Excel. Excel takes them from the
    /// screen metrics of the font, which its outlines alone do not give.
    /// </summary>
    internal static class ExcelDefaultCellSizes {
        /// <summary>The height in points of an empty row on a sheet that states no default, whatever the workbook font.</summary>
        internal const double EmptyRowPoints = 15D;

        private static readonly Dictionary<(string Family, double Size), (int RowPixels, int DigitPixels)> Measured = new() {
            [("calibri", 11D)] = (20, 7),
            [("calibri", 14D)] = (25, 10),
            [("aptos", 11D)] = (20, 8),
            [("aptos narrow", 11D)] = (20, 7),
            [("arial", 10D)] = (17, 7),
            [("times new roman", 12D)] = (21, 8),
            [("segoe ui", 9D)] = (16, 6)
        };

        /// <summary>The width of a digit as a part of the font size, from the outlines of the font.</summary>
        private static readonly Dictionary<string, double> DigitOutlines = new() {
            ["calibri"] = 1038D / 2048D,
            ["aptos"] = 1094D / 2048D,
            ["aptos narrow"] = 1038D / 2048D,
            ["arial"] = 1139D / 2048D,
            ["times new roman"] = 1024D / 2048D
        };

        private static bool TryGet(OfficeFontInfo? font, out (int RowPixels, int DigitPixels) sizes) {
            sizes = default;
            return font is { } known && (known.Style & (OfficeFontStyle.Bold | OfficeFontStyle.Italic)) == 0
                && Measured.TryGetValue((known.FamilyName.Trim().ToLowerInvariant(), known.Size), out sizes);
        }

        /// <summary>
        /// The height in points of a row that holds one line in the workbook font. A font that was not measured gets the height
        /// of Calibri 11 in proportion to its size.
        /// </summary>
        internal static double GetRowHeightPoints(OfficeFontInfo? font) => TryGet(font, out var sizes) ? sizes.RowPixels * 0.75D
            : font is { Size: > 0D } known ? Math.Ceiling(known.Size * 20D / 11D) * 0.75D : EmptyRowPoints;

        /// <summary>The width in pixels of the widest digit of the workbook font, or null for a font that was not measured.</summary>
        internal static double? GetDigitWidthPixels(OfficeFontInfo? font) => TryGet(font, out var sizes) ? sizes.DigitPixels : null;

        /// <summary>The width in points of a digit of the workbook font in print, or null for a font whose outlines are not known.</summary>
        internal static double? GetDigitOutlinePoints(OfficeFontInfo font) => (font.Style & (OfficeFontStyle.Bold | OfficeFontStyle.Italic)) == 0
            && font.Size > 0D && DigitOutlines.TryGetValue(font.FamilyName.Trim().ToLowerInvariant(), out double width) ? width * font.Size : null;

        /// <summary>
        /// The height of one line in the workbook font on a sheet. The default height a sheet states is that height, unless
        /// it was chosen by hand.
        /// </summary>
        internal static double GetLineHeightPoints(OfficeXmlNode sheetFormat, OfficeFontInfo? font) =>
            sheetFormat.DoubleAttribute("defaultRowHeight") is double stated && stated > 0D && sheetFormat.BooleanAttribute("customHeight") != true
                ? stated : GetRowHeightPoints(font);
    }
}

using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.Utilities {
    /// <summary>
    /// The sizes Excel gives rows and columns at 96 DPI for a workbook font, read from Excel. Excel takes them from the
    /// screen metrics of the font, which its outlines alone do not give. In print it takes them from the printer metrics.
    /// </summary>
    internal static class ExcelDefaultCellSizes {
        /// <summary>The height in points of an empty row on a sheet that states no default, whatever the workbook font.</summary>
        internal const double EmptyRowPoints = 15D;

        /// <summary>The font sizes that the heights below belong to.</summary>
        private static readonly double[] Sizes = { 8D, 9D, 10D, 11D, 12D, 14D, 16D, 18D, 20D, 22D, 24D, 28D, 36D, 48D, 72D };

        /// <summary>The height in pixels of a row with one line of a font in each of those sizes, or zero for a size that was not read.</summary>
        private static readonly Dictionary<string, int[]> RowPixels = new(StringComparer.OrdinalIgnoreCase) {
            ["Aptos"] = new[] { 15, 16, 18, 20, 21, 25, 28, 32, 35, 38, 42, 48, 62, 85, 125 },
            ["Aptos Narrow"] = new[] { 15, 16, 18, 20, 21, 25, 28, 32, 35, 38, 42, 48, 62, 85, 125 },
            ["Arial"] = new[] { 15, 16, 17, 19, 20, 24, 27, 31, 34, 36, 40, 46, 59, 79, 120 },
            ["Arial Bold"] = new[] { 15, 16, 17, 20, 21, 24, 27, 31, 35, 37, 40, 47, 60, 80, 121 },
            ["Arial Narrow"] = new[] { 17, 18, 17, 22, 21, 24, 27, 31, 34, 0, 0, 0, 0, 0, 0 },
            ["Calibri"] = new[] { 15, 16, 17, 20, 21, 25, 28, 31, 35, 38, 42, 48, 62, 82, 123 },
            ["Calibri Light"] = new[] { 15, 16, 17, 20, 21, 25, 28, 31, 35, 0, 0, 0, 0, 0, 0 },
            ["Cambria"] = new[] { 14, 16, 17, 19, 21, 24, 27, 30, 34, 36, 40, 46, 60, 79, 118 },
            ["Century Gothic"] = new[] { 18, 19, 18, 22, 23, 24, 26, 32, 35, 0, 0, 0, 0, 0, 0 },
            ["Consolas"] = new[] { 15, 16, 17, 20, 21, 25, 27, 31, 35, 0, 0, 0, 0, 0, 0 },
            ["Courier New"] = new[] { 15, 16, 18, 20, 21, 25, 28, 32, 35, 38, 42, 48, 62, 83, 123 },
            ["Courier New Bold"] = new[] { 0, 17, 18, 21, 22, 26, 28, 32, 36, 39, 43, 49, 63, 84, 126 },
            ["Franklin Gothic Book"] = new[] { 17, 17, 18, 21, 22, 26, 28, 32, 36, 0, 0, 0, 0, 0, 0 },
            ["Garamond"] = new[] { 15, 16, 17, 20, 21, 25, 28, 31, 35, 0, 0, 0, 0, 0, 0 },
            ["Georgia"] = new[] { 15, 16, 17, 19, 20, 24, 27, 31, 34, 36, 40, 46, 60, 79, 118 },
            ["Open Sans"] = new[] { 17, 19, 20, 22, 24, 28, 30, 36, 40, 0, 0, 0, 0, 0, 0 },
            ["Roboto"] = new[] { 15, 16, 17, 20, 21, 25, 27, 31, 35, 0, 0, 0, 0, 0, 0 },
            ["Segoe UI"] = new[] { 14, 16, 19, 22, 23, 27, 34, 35, 41, 44, 50, 54, 70, 92, 136 },
            ["Tahoma"] = new[] { 14, 15, 17, 19, 20, 24, 26, 30, 34, 36, 40, 46, 59, 78, 117 },
            ["Times New Roman"] = new[] { 15, 16, 17, 20, 21, 25, 27, 31, 35, 37, 41, 47, 61, 82, 122 },
            ["Times New Roman Bold"] = new[] { 0, 16, 17, 20, 21, 25, 27, 30, 34, 36, 40, 46, 60, 81, 120 },
            ["Trebuchet MS"] = new[] { 18, 20, 20, 22, 24, 25, 28, 31, 37, 0, 0, 0, 0, 0, 0 },
            ["Verdana"] = new[] { 14, 15, 17, 19, 20, 24, 26, 30, 33, 36, 39, 47, 61, 80, 117 },
        };

        /// <summary>The width of a digit in 2048ths of the font size, from the outlines of the font.</summary>
        private static readonly Dictionary<string, int> DigitOutlines = new(StringComparer.OrdinalIgnoreCase) {
            ["Aptos"] = 1094,
            ["Aptos Narrow"] = 1038,
            ["Arial"] = 1139,
            ["Arial Narrow"] = 934,
            ["Calibri"] = 1038,
            ["Calibri Light"] = 1038,
            ["Cambria"] = 1134,
            ["Century Gothic"] = 1135,
            ["Consolas"] = 1126,
            ["Courier New"] = 1229,
            ["Franklin Gothic Book"] = 1201,
            ["Garamond"] = 960,
            ["Georgia"] = 1257,
            ["Open Sans"] = 1170,
            ["Roboto"] = 1150,
            ["Segoe UI"] = 1104,
            ["Tahoma"] = 1118,
            ["Times New Roman"] = 1024,
            ["Trebuchet MS"] = 1074,
            ["Verdana"] = 1302,
        };

        /// <summary>The parts of a printed line above and below its baseline in 2048ths of the font size, read from PDF files that Excel made.</summary>
        private static readonly Dictionary<string, (int Ascent, int Descent)> LineOutlines = new(StringComparer.OrdinalIgnoreCase) {
            ["Aptos"] = (2070, 584),
            ["Aptos Narrow"] = (2070, 584),
            ["Arial"] = (1915, 441),
            ["Arial Narrow"] = (1920, 488),
            ["Calibri"] = (1950, 550),
            ["Calibri Light"] = (1950, 550),
            ["Cambria"] = (1946, 455),
            ["Candara"] = (1950, 550),
            ["Century Gothic"] = (2064, 415),
            ["Consolas"] = (1884, 514),
            ["Corbel"] = (1950, 550),
            ["Courier New"] = (1633, 550),
            ["Franklin Gothic Book"] = (1952, 624),
            ["Garamond"] = (1765, 539),
            ["Georgia"] = (1878, 464),
            ["Segoe UI"] = (2210, 651),
            ["Tahoma"] = (2049, 423),
            ["Times New Roman"] = (1920, 488),
            ["Trebuchet MS"] = (2017, 564),
            ["Verdana"] = (2063, 420),
        };

        /// <summary>The parts of a line of a font above and below its baseline, as shares of the font size. An unknown font has those of Calibri.</summary>
        internal static (double Ascent, double Descent) GetLineOutline(string? family) {
            (int ascent, int descent) = LineOutlines.TryGetValue(family?.Trim() ?? string.Empty, out (int, int) known) ? known : LineOutlines["Calibri"];
            return (ascent / 2048D, descent / 2048D);
        }

        /// <summary>Digits whose width in pixels on the screen is not the rounded width of their outline.</summary>
        private static readonly Dictionary<(string Family, double Size), int> DigitPixels = new() {
            [("calibri", 8D)] = 6, [("calibri", 14D)] = 10, [("aptos narrow", 8D)] = 6, [("aptos narrow", 14D)] = 10,
            [("calibri light", 8D)] = 6, [("calibri light", 11D)] = 8, [("calibri light", 14D)] = 10,
            [("arial", 14D)] = 11, [("cambria", 14D)] = 11, [("century gothic", 14D)] = 11, [("roboto", 14D)] = 11, [("courier new", 8D)] = 7,
            [("times new roman", 8D)] = 6, [("times new roman", 10D)] = 6, [("times new roman", 20D)] = 14,
            [("georgia", 8D)] = 8, [("georgia", 9D)] = 8, [("georgia", 10D)] = 9, [("georgia", 14D)] = 12, [("georgia", 20D)] = 17,
            [("open sans", 10D)] = 7, [("open sans", 11D)] = 9, [("verdana", 11D)] = 10, [("verdana", 16D)] = 13,
            [("tahoma", 16D)] = 11, [("franklin gothic book", 16D)] = 12,
            [("segoe ui", 16D)] = 11, [("segoe ui", 20D)] = 15
        };

        private static bool IsUpright(OfficeFontInfo font) => (font.Style & (OfficeFontStyle.Bold | OfficeFontStyle.Italic)) == 0;

        /// <summary>The height in points of a row that holds one line in the workbook font.</summary>
        internal static double GetRowHeightPoints(OfficeFontInfo? font) => font is { Size: > 0D } known
            ? GetRowHeightPoints(known.FamilyName, known.Size, (known.Style & OfficeFontStyle.Bold) != 0) : EmptyRowPoints;

        /// <summary>
        /// The height in points of a row that holds one line of a font. Sizes between two that were read have a height between
        /// theirs, and a font that was not read has the height of Calibri.
        /// </summary>
        internal static double GetRowHeightPoints(string? family, double size, bool bold) {
            string name = family?.Trim() ?? string.Empty;
            if (!(bold && RowPixels.TryGetValue(name + " Bold", out int[]? heights)) && !RowPixels.TryGetValue(name, out heights)) heights = RowPixels["Calibri"];
            int below = -1, above = -1;
            for (int index = 0; index < Sizes.Length && above < 0; index++) {
                if (heights[index] == 0) continue;
                if (Sizes[index] <= size) below = index;
                if (Sizes[index] >= size) above = index;
            }
            double pixels = below < 0 ? heights[above] * size / Sizes[above]
                : above < 0 ? heights[below] * size / Sizes[below]
                : below == above ? heights[below]
                : heights[below] + (heights[above] - heights[below]) * (size - Sizes[below]) / (Sizes[above] - Sizes[below]);
            return Math.Ceiling(pixels - 0.0001D) * 0.75D;
        }

        /// <summary>The width in pixels of the widest digit of the workbook font, or null for a font that was not read.</summary>
        internal static double? GetDigitWidthPixels(OfficeFontInfo? font) {
            if (font is not { Size: > 0D } known || !IsUpright(known)) return null;
            if (DigitPixels.TryGetValue((known.FamilyName.Trim().ToLowerInvariant(), known.Size), out int pixels)) return pixels;
            return GetDigitOutlinePoints(known) is double points ? Math.Max(1D, Math.Round(points * 96D / 72D, MidpointRounding.AwayFromZero)) : null;
        }

        /// <summary>The width in points of a digit of the workbook font in print, or null for a font whose outlines are not known.</summary>
        internal static double? GetDigitOutlinePoints(OfficeFontInfo font) => IsUpright(font)
            && font.Size > 0D && DigitOutlines.TryGetValue(font.FamilyName.Trim(), out int width) ? width / 2048D * font.Size : null;

        /// <summary>
        /// The height of a line in print in 2048ths of the font size, for fonts whose rows are not the sum of the rounded parts above.
        /// Read from PDF files that Excel made; from 8 to 20 points most rows are exact or one dot off, and none more than four.
        /// </summary>
        private static readonly Dictionary<string, int> PrintedLines = new(StringComparer.OrdinalIgnoreCase) {
            ["Aptos"] = 2654,
            ["Aptos Narrow"] = 2654,
            ["Arial"] = 2356,
            ["Arial Narrow"] = 2408,
            ["Century Gothic"] = 2479,
            ["Courier New"] = 2183,
            ["Franklin Gothic Book"] = 2576,
            ["Georgia"] = 2342,
            ["Open Sans"] = 2924,
            ["Roboto"] = 2459,
            ["Segoe UI"] = 2861,
            ["Times New Roman"] = 2408,
            ["Trebuchet MS"] = 2581,
            ["Verdana"] = 2483,
        };

        /// <summary>The space Excel adds to a printed line, in points: eight dots at 600 DPI for every font and size.</summary>
        private const double PrintedLineGap = 0.96D;

        /// <summary>The room in points of a printed line above and below its baseline, or zero for a font that was not read.</summary>
        internal static (double Above, double Below) GetPrintedLine(string? family, double size) =>
            LineOutlines.TryGetValue(family?.Trim() ?? string.Empty, out (int Ascent, int Descent) parts)
                ? (parts.Ascent / 2048D * size + PrintedLineGap / 2D, parts.Descent / 2048D * size + PrintedLineGap / 2D) : default;

        /// <summary>The room in pixels below the baseline of a row with text of a font in 11, 16 and 24 points, read from PDF files that Excel made.</summary>
        private static readonly Dictionary<string, (int At11, int At16, int At24)> RowDescents = new(StringComparer.OrdinalIgnoreCase) {
            ["Arial"] = (4, 5, 7),
            ["Arial Narrow"] = (5, 5, 7),
            ["Calibri"] = (4, 6, 9),
            ["Cambria"] = (4, 5, 7),
            ["Century Gothic"] = (5, 4, 7),
            ["Consolas"] = (4, 5, 8),
            ["Franklin Gothic Book"] = (5, 6, 7),
            ["Garamond"] = (4, 6, 8),
            ["Georgia"] = (4, 5, 7),
            ["Segoe UI"] = (5, 9, 13),
            ["Tahoma"] = (4, 4, 7),
            ["Times New Roman"] = (4, 5, 8),
            ["Trebuchet MS"] = (5, 6, 8),
            ["Verdana"] = (4, 4, 6),
        };

        /// <summary>
        /// The room in pixels below the baseline of a row with text of a font. All single lines at the bottom of a row share the
        /// lowest baseline of its cells. A font that was not read has the room of Calibri.
        /// </summary>
        internal static double GetRowDescent(string? family, double size) {
            (int at11, int at16, int at24) = RowDescents.TryGetValue(family?.Trim() ?? string.Empty, out (int, int, int) known) ? known : RowDescents["Calibri"];
            return size <= 11D ? at11 * size / 11D
                : size <= 16D ? at11 + (at16 - at11) * (size - 11D) / 5D
                : size <= 24D ? at16 + (at24 - at16) * (size - 16D) / 8D
                : at24 * size / 24D;
        }

        /// <summary>The distance in points from the bottom of a printed row to the baseline of its text.</summary>
        internal static double GetPrintedBaseline(double rowDescent, double scale) => Math.Max(0D, (0.8D * rowDescent + 1.3D) * scale - 0.72D);

        /// <summary>
        /// How much wider and higher Excel prints a sheet than it shows it. Excel lays a sheet out again with the metrics the
        /// workbook font has on the printer, so all columns change by one factor and all rows by another, with everything on them.
        /// A printed row is one line and eight dots high at 600 DPI. The factors are 1 for a font that was not read from Excel.
        /// </summary>
        internal static (double Columns, double Rows) GetPrintScale(OfficeFontInfo? font) {
            if (font is not { Size: > 0D } known || GetDigitOutlinePoints(known) is not double outline || GetDigitWidthPixels(known) is not double shownDigit) return (1D, 1D);
            string family = known.FamilyName.Trim();
            double em = Math.Round(known.Size * 600D / 72D, MidpointRounding.AwayFromZero);
            double line;
            if (PrintedLines.TryGetValue(family, out int height)) line = Dots(height);
            else if (LineOutlines.TryGetValue(family, out (int Ascent, int Descent) parts)) line = Dots(parts.Ascent) + Dots(parts.Descent);
            else return (1D, 1D);
            double digit = Math.Round(outline / known.Size * em, MidpointRounding.AwayFromZero);
            return (digit * 0.12D / (shownDigit * 0.75D), (line + 8D) * 0.12D / GetRowHeightPoints(known));

            double Dots(int outlineUnits) => Math.Round(outlineUnits / 2048D * em, MidpointRounding.AwayFromZero);
        }

        /// <summary>
        /// The height of one line in the workbook font on a sheet. The default height a sheet states is that height, a little
        /// smaller or larger at another display scaling, unless it was chosen by hand or does not belong to the font.
        /// </summary>
        internal static double GetLineHeightPoints(OfficeXmlNode sheetFormat, OfficeFontInfo? font) {
            double own = GetRowHeightPoints(font);
            if (sheetFormat.DoubleAttribute("defaultRowHeight") is not double stated || stated <= 0D || sheetFormat.BooleanAttribute("customHeight") == true) return own;
            bool known = font is { } workbookFont && RowPixels.ContainsKey(workbookFont.FamilyName.Trim());
            return !known || Math.Abs(stated - own) <= own * 0.1D ? stated : own;
        }
    }
}

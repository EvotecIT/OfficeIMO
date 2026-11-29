using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.Utilities {
    internal static class ExcelWorksheetSparklineResolver {
        private const string SparklineExtension = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}";
        private const string SparklineNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
        private const string FormulaNamespace = "http://schemas.microsoft.com/office/excel/2006/main";

        internal static IReadOnlyList<ExcelWorksheetSparklineInfo> FindSparklines(OfficeXmlNode worksheet) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            var sparklines = new List<ExcelWorksheetSparklineInfo>();
            int groupIndex = 0;
            foreach (OfficeXmlNode extension in worksheet.Child(spreadsheet, "extLst").Children(spreadsheet, "ext")) {
                if (!string.Equals(extension.Attribute("uri"), SparklineExtension, StringComparison.OrdinalIgnoreCase)) continue;
                foreach (OfficeXmlNode group in extension.Child(SparklineNamespace, "sparklineGroups").Children()) {
                    if (!group.Is(SparklineNamespace, "sparklineGroup")) continue;
                    foreach (OfficeXmlNode sparkline in group.Child(SparklineNamespace, "sparklines").Children()) {
                        if (!sparkline.Is(SparklineNamespace, "sparkline")) continue;
                        string location = sparkline.Child(FormulaNamespace, "sqref").InnerText;
                        string formula = sparkline.Child(FormulaNamespace, "f").InnerText;
                        foreach (string reference in ExpandLocation(location)) {
                            sparklines.Add(new ExcelWorksheetSparklineInfo(
                                groupIndex, reference, formula, group.Attribute("type") ?? string.Empty,
                                group.BooleanAttribute("markers") == true,
                                group.BooleanAttribute("high") == true,
                                group.BooleanAttribute("low") == true,
                                group.BooleanAttribute("first") == true,
                                group.BooleanAttribute("last") == true,
                                group.BooleanAttribute("negative") == true,
                                group.BooleanAttribute("displayXAxis") == true,
                                Color(group, "colorSeries"),
                                Color(group, "colorAxis"),
                                Color(group, "colorNegative"),
                                Color(group, "colorMarkers"),
                                Color(group, "colorHigh"),
                                Color(group, "colorLow"),
                                Color(group, "colorFirst"),
                                Color(group, "colorLast")));
                        }
                    }
                    groupIndex++;
                }
            }
            return sparklines;
        }

        private static string? Color(OfficeXmlNode group, string name) =>
            NormalizeColor(group.Child(SparklineNamespace, name).Attribute("rgb"));

        private static IEnumerable<string> ExpandLocation(string location) {
            string normalized = NormalizeReference(location);
            if (ExcelA1.TryParseRange(normalized, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
                // A malformed reference must never expand into an entire worksheet.
                if (((long)lastRow - firstRow + 1L) * ((long)lastColumn - firstColumn + 1L) > 10_000L) yield break;
                for (int row = firstRow; row <= lastRow; row++) {
                    for (int column = firstColumn; column <= lastColumn; column++) {
                        yield return ExcelA1.CellReference(row, column);
                    }
                }

                yield break;
            }

            (int singleRow, int singleColumn) = ExcelA1.ParseCellRef(normalized);
            if (singleRow > 0 && singleColumn > 0) {
                yield return ExcelA1.CellReference(singleRow, singleColumn);
            }
        }

        private static string NormalizeReference(string reference) {
            string value = (reference ?? string.Empty).Trim();
            int separator = value.LastIndexOf('!');
            if (separator >= 0 && separator + 1 < value.Length) {
                value = value.Substring(separator + 1);
            }

            return value.Replace("$", string.Empty);
        }

        private static string? NormalizeColor(string? value) {
            if (string.IsNullOrWhiteSpace(value)) {
                return null;
            }

            string color = value!.Trim().TrimStart('#');
            if (color.Length == 6) {
                return "FF" + color.ToUpperInvariant();
            }

            return color.Length == 8 ? color.ToUpperInvariant() : null;
        }
    }

    internal sealed class ExcelWorksheetSparklineInfo {
        internal ExcelWorksheetSparklineInfo(
            int groupIndex,
            string cellReference,
            string formula,
            string kind,
            bool displayMarkers,
            bool displayHigh,
            bool displayLow,
            bool displayFirst,
            bool displayLast,
            bool displayNegative,
            bool displayAxis,
            string? seriesColorArgb,
            string? axisColorArgb,
            string? negativeColorArgb,
            string? markersColorArgb,
            string? highColorArgb,
            string? lowColorArgb,
            string? firstColorArgb,
            string? lastColorArgb) {
            GroupIndex = groupIndex;
            CellReference = cellReference ?? string.Empty;
            Formula = formula ?? string.Empty;
            Kind = kind ?? string.Empty;
            DisplayMarkers = displayMarkers;
            DisplayHigh = displayHigh;
            DisplayLow = displayLow;
            DisplayFirst = displayFirst;
            DisplayLast = displayLast;
            DisplayNegative = displayNegative;
            DisplayAxis = displayAxis;
            SeriesColorArgb = seriesColorArgb;
            AxisColorArgb = axisColorArgb;
            NegativeColorArgb = negativeColorArgb;
            MarkersColorArgb = markersColorArgb;
            HighColorArgb = highColorArgb;
            LowColorArgb = lowColorArgb;
            FirstColorArgb = firstColorArgb;
            LastColorArgb = lastColorArgb;
        }

        internal int GroupIndex { get; }

        internal string CellReference { get; }

        internal string Formula { get; }

        internal string Kind { get; }

        internal bool DisplayMarkers { get; }

        internal bool DisplayHigh { get; }

        internal bool DisplayLow { get; }

        internal bool DisplayFirst { get; }

        internal bool DisplayLast { get; }

        internal bool DisplayNegative { get; }

        internal bool DisplayAxis { get; }

        internal string? SeriesColorArgb { get; }

        internal string? AxisColorArgb { get; }

        internal string? NegativeColorArgb { get; }

        internal string? MarkersColorArgb { get; }

        internal string? HighColorArgb { get; }

        internal string? LowColorArgb { get; }

        internal string? FirstColorArgb { get; }

        internal string? LastColorArgb { get; }
    }
}

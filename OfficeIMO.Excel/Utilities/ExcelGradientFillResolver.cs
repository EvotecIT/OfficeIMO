using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.Utilities {
    internal readonly struct ExcelGradientFillStopInfo {
        internal ExcelGradientFillStopInfo(double offset, string colorArgb) {
            Offset = offset;
            ColorArgb = colorArgb;
        }

        internal double Offset { get; }

        internal string ColorArgb { get; }
    }

    internal readonly struct ExcelGradientFillInfo {
        internal ExcelGradientFillInfo(IReadOnlyList<ExcelGradientFillStopInfo> stops, double degree) {
            Stops = stops;
            Degree = degree;
        }

        internal IReadOnlyList<ExcelGradientFillStopInfo> Stops { get; }

        internal string StartColorArgb => Stops[0].ColorArgb;

        internal string EndColorArgb => Stops[Stops.Count - 1].ColorArgb;

        internal double Degree { get; }
    }

    internal static partial class ExcelGradientFillResolver {
        private const double EndpointTolerance = 0.000001D;

        internal static bool TryResolveSimpleLinearGradient(OfficeXmlNode fill, Func<OfficeXmlNode, string?> resolveColor, out ExcelGradientFillInfo gradient) {
            gradient = default;
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode gradientFill = ExcelStylesheet.StyleCollection(fill, "gradientFill");
            if (gradientFill.IsNone || string.Equals(gradientFill.Attribute("type"), "path", StringComparison.OrdinalIgnoreCase)) {
                return false;
            }

            OfficeXmlNode[] stops = ExcelStylesheet.StyleChildren(gradientFill, "stop")
                .OrderBy(Position)
                .ToArray();
            if (stops.Length < 2) {
                return false;
            }

            if (!IsEndpoint(stops[0], 0D) || !IsEndpoint(stops[stops.Length - 1], 1D)) {
                return false;
            }

            var resolvedStops = new List<ExcelGradientFillStopInfo>(stops.Length);
            double previousOffset = -1D;
            for (int i = 0; i < stops.Length; i++) {
                double offset = NormalizeEndpointOffset(Position(stops[i]), i, stops.Length);
                if (offset <= previousOffset) {
                    return false;
                }

                string? color = resolveColor(stops[i].Child(spreadsheet, "color"));
                if (color == null) {
                    return false;
                }

                resolvedStops.Add(new ExcelGradientFillStopInfo(offset, color));
                previousOffset = offset;
            }

            gradient = new ExcelGradientFillInfo(resolvedStops, gradientFill.DoubleAttribute("degree") ?? 0D);
            return true;
        }

        private static double Position(OfficeXmlNode stop) => stop.DoubleAttribute("position") ?? 0D;

        private static bool IsEndpoint(OfficeXmlNode stop, double expected) =>
            Math.Abs(Position(stop) - expected) <= EndpointTolerance;

        private static double NormalizeEndpointOffset(double offset, int index, int stopCount) {
            if (index == 0 && Math.Abs(offset) <= EndpointTolerance) {
                return 0D;
            }

            if (index == stopCount - 1 && Math.Abs(offset - 1D) <= EndpointTolerance) {
                return 1D;
            }

            return offset;
        }

    }
}

using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel;

public sealed partial class ExcelChart {
    private (double Scale, OfficeChartBubbleSizeMode Mode, bool ShowNegative, IReadOnlyList<OfficeDiagnostic> Diagnostics)
        ReadBubbleImageSettings(OfficeXmlNode plot) {
        var diagnostics = new List<OfficeDiagnostic>();
        OfficeXmlNode bubble = plot.Child(C, "bubbleChart");
        double scale = 100D;
        var mode = OfficeChartBubbleSizeMode.Area;
        bool showNegative = false;
        if (bubble.Exists) {
            string? rawScale = ReadImageExportBubbleVal(bubble.Child(C, "bubbleScale"));
            if (rawScale != null && (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(rawScale, NumberStyles.Integer, CultureInfo.InvariantCulture, out scale) || scale < 0D || scale > 300D)) {
                scale = 100D;
                Warn(ExcelImageExportDiagnosticCodes.ChartBubbleSettingsApproximated,
                    "Invalid bubbleScale is rendered at 100 percent; supported values are integers from 0 through 300.");
            }
            string? representation = ReadImageExportBubbleVal(bubble.Child(C, "sizeRepresents"));
            if (representation == "w") mode = OfficeChartBubbleSizeMode.Width;
            else if (representation != null && representation != "area")
                Warn(ExcelImageExportDiagnosticCodes.ChartBubbleSettingsApproximated, "Unsupported sizeRepresents value is rendered as bubble area.");
            OfficeXmlNode negative = bubble.Child(C, "showNegBubbles");
            showNegative = negative.Exists && negative.BoolVal() != false;
            if (bubble.Descendants(C, "bubble3D").Any(item => item.BoolVal() != false))
                Warn(ExcelImageExportDiagnosticCodes.ChartBubbleSettingsApproximated, "Three-dimensional bubbles are rendered as flat bubbles.");
        }
        return (scale, mode, showNegative, diagnostics);

        void Warn(string code, string message) => diagnostics.Add(ExcelImageExportDiagnosticClassifier.Create(
            OfficeDiagnosticSeverity.Warning, code, message, GetImageExportSource()));
    }

    /// <summary>The labels of a bubble chart, and the <c>c:idx</c> of each drawn series in the order of the chart data.</summary>
    private sealed record BubbleLabels(OfficeOpenXmlChartSeriesReader.LabelLayout Labels, IReadOnlyList<uint> Series);

    private BubbleLabels? ReadBubbleLabels(OfficeXmlNode plot, SourceFormatReader cells) {
        OfficeXmlNode bubble = plot.Child(C, "bubbleChart");
        if (bubble.IsNone) return null;
        // The chart data lists bubble series in their plotting order.
        (OfficeXmlNode Series, uint Key)[] series = bubble.Children(C, "ser").ToList()
            .Select((item, index) => (Series: item, Key: item.Child(C, "idx").UInt32Val() ?? (uint)index))
            .OrderBy(item => item.Series.Child(C, "order").UInt32Val() ?? uint.MaxValue).ToArray();
        bool[]? hidden = cells.HiddenSeries?.Length == series.Length ? cells.HiddenSeries : null;
        var visible = new Dictionary<OfficeXmlNode, int[]>();
        for (int index = 0; index < series.Length; index++)
            foreach (string name in new[] { "xVal", "yVal", "bubbleSize" }) {
                OfficeXmlNode source = series[index].Series.Child(C, name);
                if (source.Exists && (hidden?[index] == true ? Array.Empty<int>() : cells.FindVisible(source)) is { } offsets) visible[source] = offsets;
            }
        return new BubbleLabels(OfficeOpenXmlChartFidelityScope.ReadApproximately(() => OfficeOpenXmlChartSeriesReader.ReadLabels(
                ChartSpaceNode().Child(C, "chart"), ImageExportTextScheme(ExcelPartRef.Workbook(_document)), new OfficeOpenXmlChartSeriesReader.SourceVisibility(visible))),
            series.Where((_, index) => hidden?[index] != true).Select(item => item.Key).ToArray());
    }

    // The val attribute of a bubble setting; an element without one throws KeyNotFoundException rather than reading null.
    private static string? ReadImageExportBubbleVal(OfficeXmlNode element) {
        if (element.IsNone) return null;
        return element.Attribute("val") ?? throw new KeyNotFoundException("The element does not allow the specified attribute.");
    }
}

namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    // The free border of a chart around the web of a radar chart and its names.
    private const double OfficeRadarBorder = 5D;
    // A web leaves this many font sizes for the names above and below it.
    private const double OfficeRadarNameHeight = 1.61D;
    // The distance of the names from the web, and what they need beside their own width.
    private const double OfficeRadarNameDistance = 2.9D;
    private const double OfficeRadarNameRoom = 6.2D;
    // The web leaves room for the lines that the longest names need in a third of the area's width. They may take a quarter of its height
    // without these points; otherwise the web leaves room for one line.
    private const double OfficeRadarRoomWidth = 1D / 3D, OfficeRadarRoomHeight = 0.25D, OfficeRadarRoomRest = 3.7D;
    // The names may be this much as high as the place of the web, or as an inner plot area. The rest of a longer name becomes an ellipsis.
    private const double OfficeRadarNameLimit = 0.398D, OfficeRadarInnerNameLimit = 0.5D;
    // The height of a line of a name in font sizes.
    private const double OfficeRadarLineHeight = 1.2D;
    // The names wrap at a part of the width of the plot area.
    private const double OfficeRadarOuterNameWidth = 0.25D;
    private const double OfficeRadarInnerNameWidth = 0.2D;
    // The values of the axis end this far left of the middle.
    private const double OfficeRadarValueDistance = 10.8D;

    /// <summary>The web and the names of a radar chart as Office places them.</summary>
    private sealed record OfficeRadarFrame(double CenterX, double CenterY, double Radius, IReadOnlyList<IReadOnlyList<string>> Names);

    private static OfficeRadarFrame CreateOfficeRadarFrame(OfficeChartLayout layout, IReadOnlyList<string> categories, double width, double height,
        double contentTop, double topLegendHeight, double bottomLegendHeight, double legendWidth) {
        bool leftLegend = layout.LegendPosition == OfficeChartLegendPosition.Left, named = layout.ShowCategoryAxisLabels;
        double left = (leftLegend ? legendWidth : 0D) + OfficeRadarBorder, areaWidth = Math.Max(1D, width - legendWidth - 2D * OfficeRadarBorder);
        double top = contentTop + (contentTop > topLegendHeight ? OfficeTitleExtraHeight : 0D) + (topLegendHeight > 0D ? OfficeLegendExtraHeight : 0D) + OfficeRadarBorder;
        double areaHeight = Math.Max(1D, height - top - bottomLegendHeight - (bottomLegendHeight > 0D ? OfficeLegendExtraHeight : 0D) - OfficeRadarBorder);
        bool inner = false;
        if (layout.PlotAreaLayout is OfficeChartManualLayout placed) {
            inner = placed.Target != OfficeChartLayoutTarget.Outer;
            (left, areaWidth) = placed.Resolve(horizontal: true, width, left, areaWidth);
            (top, areaHeight) = placed.Resolve(horizontal: false, height, top, areaHeight);
        }

        double wrap = areaWidth * (inner ? OfficeRadarInnerNameWidth : OfficeRadarOuterNameWidth);
        string[] texts = named ? categories.Select((category, index) => FormatCategoryAxisLabel(category, layout, index)).ToArray() : Array.Empty<string>();
        double fontSize = layout.AxisLabelFontSize.ToPoints(), line = OfficeRadarLineHeight * fontSize, webHeight = areaHeight / 2D;
        if (!inner && named) {
            int needed = texts.Select(text => Wrap(text, areaWidth * OfficeRadarRoomWidth).Count).DefaultIfEmpty(1).Max();
            if (needed * line > areaHeight * OfficeRadarRoomHeight - OfficeRadarRoomRest) needed = 1;
            webHeight -= OfficeRadarNameHeight * fontSize + (needed - 1) * line;
        }
        int limit = (int)Math.Max(1D, Math.Floor(2D * webHeight * (inner ? OfficeRadarInnerNameLimit : OfficeRadarNameLimit) / line));
        IReadOnlyList<string>[] names = texts.Select(text => ShortenLines(text, Wrap(text, wrap), limit, wrap, layout)).ToArray();
        double radius = Math.Min(areaWidth, areaHeight) / 2D;
        if (!inner && named) {
            double longest = names.Length == 0 ? 0D : names.Max(lines => lines.Select(line => MeasureAxisLabelWidth(line, layout)).DefaultIfEmpty(0D).Max());
            radius = Math.Min(areaWidth / 2D - longest - OfficeRadarNameRoom, webHeight);
        }
        if (radius < 4D) {
            // The web keeps some size where the area has it.
            radius = Math.Max(radius, Math.Min(4D, Math.Min(areaWidth, areaHeight) / 2D));
            if (layout.PlotAreaLayout != null) ReportRenderApproximation("Axis", "The axis labels of the radar chart reach outside its plot area, which is too small for them.");
        }
        return new OfficeRadarFrame(left + areaWidth / 2D, top + areaHeight / 2D, Math.Max(0.5D, radius), names);

        IReadOnlyList<string> Wrap(string text, double width) => WrapLabel(text, width, width, part => MeasureAxisLabelWidth(part, layout));
    }

    /// <summary>Keeps the first lines of a name and ends the last of them with an ellipsis when there are more.</summary>
    private static IReadOnlyList<string> ShortenLines(string text, IReadOnlyList<string> lines, int limit, double width, OfficeChartLayout layout) {
        if (lines.Count <= limit) return lines;
        // The lines hold the characters of the text without the spaces between them.
        int place = 0;
        for (int skipped = lines.Take(limit - 1).Sum(line => line.Count(character => character != ' ')); place < text.Length && (skipped > 0 || text[place] == ' '); place++)
            if (text[place] != ' ') skipped--;
        return lines.Take(limit - 1).Concat(new[] { ShortenName(text.Substring(place), width, layout) }).ToArray();
    }

    /// <summary>Writes the names outside the web, each beginning or ending beside its spoke.</summary>
    private static void AddOfficeRadarNames(OfficeDrawing drawing, OfficeRadarFrame frame, OfficeChartStyle style, OfficeChartLayout layout) {
        double lineHeight = GetLabelLineHeight(layout), boxHeight = GetAxisLabelBoxHeight(layout);
        for (int index = 0; index < frame.Names.Count; index++) {
            IReadOnlyList<string> lines = frame.Names[index];
            if (lines.All(string.IsNullOrWhiteSpace)) continue;
            double angle = 2D * Math.PI * index / frame.Names.Count, across = Math.Sin(angle), up = Math.Cos(angle);
            double x = frame.CenterX + across * (frame.Radius + OfficeRadarNameDistance), y = frame.CenterY - up * (frame.Radius + OfficeRadarNameDistance);
            double[] widths = lines.Select(line => MeasureAxisLabelWidth(line, layout) + 2D).ToArray();
            double width = widths.Max(), textHeight = lineHeight * lines.Count;
            bool centered = Math.Abs(across) < 0.001D;
            double middle = centered ? x : x + Math.Sign(across) * (width / 2D - 1D);
            double top = centered ? up > 0D ? y - textHeight : y : y - textHeight / 2D;
            for (int line = 0; line < lines.Count; line++)
                AddChartText(drawing, lines[line], middle - widths[line] / 2D, top + line * lineHeight + (lineHeight - boxHeight) / 2D, widths[line], boxHeight,
                    layout.AxisLabelFontSize.ToPoints(), style.MutedTextColor, OfficeAlignment.Center, style, layout.AxisTextFontFamily, layout.AxisTextFontStyle);
        }
    }
}

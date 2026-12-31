using System.Globalization;

namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    // The names of Office 2016 charts follow the exports described in Documents/Charts/Office2016/PROVENANCE.md of the test assets.
    // Shares of the longest name that its slot has to hold for two rows and for each tilt, and distances in font sizes.
    private const double TwoRowShare = 0.71D, SlightTiltShare = 0.61D, SteepTiltShare = 0.4D;
    private const double LeastSteepDistance = 2.1D, LeastUprightDistance = 1.2D;
    private const double NameRoomMargin = 10D, FunnelNameShare = 0.32D;

    /// <summary>The names below the columns or boxes of an Office 2016 chart.</summary>
    private sealed class NameLayout {
        internal NameLayout(IReadOnlyList<(int Category, string Text, double Width)> names, int rows, int degrees, double height) {
            Names = names; Rows = rows; Degrees = degrees; Height = height;
        }
        internal IReadOnlyList<(int Category, string Text, double Width)> Names { get; }
        internal int Rows { get; }
        /// <summary>How far the names rise to the right.</summary>
        internal int Degrees { get; }
        internal double Height { get; }
    }

    /// <summary>
    /// Names that fit stand beside each other. Longer ones take turns in two rows, and those without room for that are tilted until they
    /// clear each other. What is longer than a slot and a third of the chart height ends after a word. Null for the other charts.
    /// </summary>
    private static NameLayout? CreateNameLayout(OfficeChartSnapshot snapshot, OfficeChartLayout layout, double plotWidth) {
        if (layout.PlotDetails is not { NameHeight: { } height, DateSlots: null } || GetCategoryLevels(snapshot, layout) != null ||
            !layout.ShowCategoryAxis || !layout.ShowCategoryAxisLabels) return null;
        IReadOnlyList<string> categories = snapshot.Data.Categories;
        double fontSize = layout.AxisLabelFontSize.ToPoints(), line = GetLabelLineHeight(layout);
        double slot = plotWidth / GetCategoryIntervals(snapshot, layout);
        int stride = GetCategoryLabelStride(categories.Count, horizontalBars: false, layout);
        List<(int Category, string Text, double Width)> names = Measure(stride);
        double widest = Widest();
        if (widest <= slot * stride) return new NameLayout(names, 1, 0, line);
        int thinned = EnsureLabelStride(stride, slot, LeastUprightDistance * fontSize);
        if (thinned > stride) {
            names = Measure(thinned);
            widest = Widest();
        }
        double distance = slot * thinned, room = Math.Max(2D * fontSize, (height - NameRoomMargin) / 3D);
        double length = Math.Min(widest, room);
        bool rows = distance >= TwoRowShare * length;
        int degrees = rows ? 0 : distance >= Math.Max(SlightTiltShare * length, 2D * line) ? 30
            : distance >= Math.Max(SteepTiltShare * length, LeastSteepDistance * fontSize) ? 60 : 90;
        double limit = rows ? Math.Max(distance, room) : room;
        for (int index = 0; index < names.Count; index++) {
            if (names[index].Width <= limit) continue;
            string text = ShortenName(names[index].Text, limit, layout);
            names[index] = (names[index].Category, text, MeasureAxisLabelWidth(text, layout));
        }
        (double cos, double sin) = GetTilt(degrees);
        return new NameLayout(names, rows ? 2 : 1, degrees, rows ? 2D * line : Widest() * sin + line * cos);

        double Widest() => names.Select(name => name.Width).DefaultIfEmpty(0D).Max();

        List<(int, string, double)> Measure(int step) {
            var result = new List<(int, string, double)>();
            for (int index = 0; index < categories.Count; index += step) {
                string text = FormatCategoryAxisLabel(categories[index] ?? string.Empty, layout, index);
                if (text.Length > MaximumMeasuredCategoryLabelCharacters) text = text.Substring(0, MaximumMeasuredCategoryLabelCharacters);
                result.Add((index, text, MeasureAxisLabelWidth(text, layout)));
            }
            return result;
        }
    }

    private static (double Cos, double Sin) GetTilt(int degrees) => degrees switch {
        0 => (1D, 0D), 90 => (0D, 1D), _ => (Math.Cos(degrees * Math.PI / 180D), Math.Sin(degrees * Math.PI / 180D))
    };

    // Leaves out words at the end, and characters of a first word that is too long by itself.
    private static string ShortenName(string text, double width, OfficeChartLayout layout) {
        const string ellipsis = "\u2026";
        if (text.Length > MaximumMeasuredCategoryLabelCharacters) text = text.Substring(0, MaximumMeasuredCategoryLabelCharacters);
        if (MeasureAxisLabelWidth(text, layout) <= width) return text;
        bool Fits(string start) => MeasureAxisLabelWidth(start + ellipsis, layout) <= width;
        for (int end = text.LastIndexOf(' '); end > 0; end = text.LastIndexOf(' ', end - 1)) {
            string words = text.Substring(0, end).TrimEnd();
            if (words.Length > 0 && Fits(words)) return words + ellipsis;
        }
        int[] characters = StringInfo.ParseCombiningCharacters(text);
        int length = 1;
        for (int upper = characters.Length - 1; length < upper;) {
            int middle = (length + upper + 1) / 2;
            if (Fits(text.Substring(0, characters[middle]))) length = middle; else upper = middle - 1;
        }
        return (length < characters.Length ? text.Substring(0, characters[length]) : text) + ellipsis;
    }

    /// <summary>How far tilted names reach over the left edge of the chart.</summary>
    private static double GetNameOverhang(OfficeChartSnapshot snapshot, OfficeChartLayout layout, double plotLeft, double plotWidth) {
        if (layout.PlotAreaLayout != null || CreateNameLayout(snapshot, layout, plotWidth) is not { Degrees: > 0 } names) return 0D;
        (double cos, double sin) = GetTilt(names.Degrees);
        int count = snapshot.Data.Categories.Count;
        return Math.Max(0D, names.Names.Where(name => name.Width > 0D).Select(name => name.Width * cos + GetLabelLineHeight(layout) * sin / 2D -
            GetCartesianCategoryPointX(snapshot, plotLeft, plotWidth, name.Category, count, layout)).DefaultIfEmpty(0D).Max());
    }

    private static void AddNames(OfficeDrawing drawing, OfficeChartSnapshot snapshot, NameLayout names, double plotLeft, double plotWidth, double top,
        double plotTop, bool above, OfficeChartStyle style, OfficeChartLayout layout) {
        double line = GetLabelLineHeight(layout);
        (double cos, double sin) = GetTilt(names.Degrees);
        double start = above ? plotTop - 13D + GetAxisLabelBoxHeight(layout) - names.Height : top;
        for (int index = 0; index < names.Names.Count; index++) {
            (int category, string text, double textWidth) = names.Names[index];
            if (string.IsNullOrWhiteSpace(text)) continue;
            double x = GetCartesianCategoryPointX(snapshot, plotLeft, plotWidth, category, snapshot.Data.Categories.Count, layout), width = textWidth + 4D;
            if (names.Degrees > 0) {
                // The end of a name stands below the middle of its column.
                AddTurnedLabel(drawing, text, x - textWidth / 2D * cos, start + (line * cos + textWidth * sin) / 2D, width, -names.Degrees,
                    style.MutedTextColor, style, layout);
                continue;
            }
            // The first name stands in the lower one of two rows.
            double left = Math.Max(0D, Math.Min(drawing.Width - width, x - width / 2D));
            AddLabelLines(drawing, new[] { text }, left, start + (names.Rows == 2 && index % 2 == 0 ? line : 0D), width, style.MutedTextColor, style, layout);
        }
    }
}

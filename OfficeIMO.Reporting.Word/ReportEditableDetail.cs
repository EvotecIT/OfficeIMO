using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Word;

internal static class ReportEditableDetail {
    internal static bool TryGetFields(ReportBand band, out PlacedReportText[] fields) {
        fields = Array.Empty<PlacedReportText>();
        if (band.Items.Count < 2 || band.Items.Any(item => item is not (PlacedReportRule
            or PlacedReportText { FlowLabel.Length: > 0, DependsOnPage: false }))) return false;
        fields = band.Items.OfType<PlacedReportText>().OrderBy(text => text.Rectangle.Left).ToArray();
        if (fields.Length < 2) return false;
        double top = fields[0].Rectangle.Top;
        double bottom = top + fields[0].Rectangle.Height;
        double shortest = fields[0].Rectangle.Height;
        double right = 0;
        foreach (var field in fields) {
            var rectangle = field.Rectangle;
            if (rectangle.Left < right - 0.05) return false;
            top = Math.Max(top, rectangle.Top);
            bottom = Math.Min(bottom, rectangle.Top + rectangle.Height);
            shortest = Math.Min(shortest, rectangle.Height);
            right = rectangle.Left + rectangle.Width;
        }
        return bottom - top >= shortest / 2;
    }

    internal static bool SameColumns(PlacedReportText[] first, PlacedReportText[] second) {
        if (first.Length != second.Length) return false;
        for (int index = 0; index < first.Length; index++) {
            var previous = first[index];
            var current = second[index];
            if (!StringComparer.Ordinal.Equals(previous.FlowLabel, current.FlowLabel)
                || previous.Rectangle.Left != current.Rectangle.Left || previous.Rectangle.Width != current.Rectangle.Width) return false;
        }
        return true;
    }
}

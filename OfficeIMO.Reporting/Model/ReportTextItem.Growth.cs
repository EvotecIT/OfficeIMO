using OfficeIMO.Drawing;

namespace OfficeIMO.Reporting.Model;

internal sealed partial class ReportTextItem {
    private (double Height, string? WrappedText) MeasureGrowingText(string value, ReportScope scope, CancellationToken token) {
        if (value.Length == 0) return (Rectangle.Height, null);
        var style = (_bold ? OfficeFontStyle.Bold : OfficeFontStyle.Regular)
            | (_appearance.Italic ? OfficeFontStyle.Italic : OfficeFontStyle.Regular);
        var font = new OfficeFontInfo("Helvetica", _fontSize, style);
        var face = _bold ? OfficeStandardFontFace.HelveticaBold : OfficeStandardFontFace.Helvetica;
        double width = Rectangle.Width;
        if (width <= 0) throw new ReportException("REPORT_WIDTH_OVERFLOW", "Textbox", "A growing textbox has no printable width.");
        var lines = OfficeTextLayoutEngine.WrapLines(value, _fontSize, width, Measure, null, out bool clipped);
        if (clipped || lines.Any(line => line.Width > width + .001)) {
            throw new ReportException("REPORT_TEXT_GROWTH_LIMIT", "Textbox", "A growing textbox cannot fit its text within the layout limits.");
        }
        if (lines.Count == 1 && Rectangle.Height >= _fontSize) return (Rectangle.Height, null);
        // The extra space accommodates the standard-font first baseline inset.
        double height = Math.Max(Rectangle.Height, _fontSize * (1.2 * lines.Count + .4));
        return (height, string.Join("\n", lines.Select(line => line.Text)));

        double Measure(string? candidate, double size) {
            token.ThrowIfCancellationRequested();
            if (candidate is null) return 0;
            scope.SpendWork(candidate.Length);
            double width1000 = 0;
            foreach (char character in candidate) {
                if (OfficeStandardFontMetrics.TryGetWidth1000(face, character, out int advance)) width1000 += advance;
                else width1000 += OfficeTextMeasurer.GetCharacterWidthFactor(character, font) * 1000;
            }
            return width1000 * size / 1000;
        }
    }
}

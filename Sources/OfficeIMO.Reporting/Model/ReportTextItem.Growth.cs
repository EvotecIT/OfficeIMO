using OfficeIMO.Drawing;

namespace OfficeIMO.Reporting.Model;

internal sealed partial class ReportTextItem {
    private double MeasureSingleLineRichText(string[] pieces, ReportScope scope, CancellationToken token) {
        var runs = pieces.Select((piece, index) => new OfficeRichTextRun(piece, _fontSize, OfficeColor.FromRgb(0, 0, 0),
            bold: FormatForRun(index).Bold ?? _bold, italic: _appearance.Italic)).ToArray();
        var layout = OfficeTextLayoutEngine.LayoutStyledRichTextBlock(runs, Rectangle.Width, _fontSize, 1,
            (text, size, _, style) => MeasurePortableText(text, size, style, scope, token),
            wrap: false, overflowBehavior: OfficeTextOverflowBehavior.Clip, cancellationToken: token,
            tabStops: UsesInlineTabs ? new OfficeTextTabStops(Array.Empty<OfficeTextTabStop>()) : null);
        if (layout.Clipped || layout.Lines.Count > 1 || layout.Width > Rectangle.Width + .001) {
            throw new ReportException("REPORT_TEXT_GROWTH_LIMIT", "Textbox", "The growing inline text requires more than one printable line.");
        }
        return Math.Max(Rectangle.Height, _fontSize);
    }

    private (double Height, string? WrappedText) MeasureGrowingText(string value, ReportScope scope, CancellationToken token) {
        if (value.Length == 0) return (Rectangle.Height, null);
        var style = (_bold ? OfficeFontStyle.Bold : OfficeFontStyle.Regular)
            | (_appearance.Italic ? OfficeFontStyle.Italic : OfficeFontStyle.Regular);
        double width = Rectangle.Width;
        if (width <= 0) throw new ReportException("REPORT_WIDTH_OVERFLOW", "Textbox", "A growing textbox has no printable width.");
        var lines = OfficeTextLayoutEngine.WrapLines(value, _fontSize, width,
            (text, size) => MeasurePortableText(text, size, style, scope, token), null, out bool clipped);
        if (clipped || lines.Any(line => line.Width > width + .001)) {
            throw new ReportException("REPORT_TEXT_GROWTH_LIMIT", "Textbox", "A growing textbox cannot fit its text within the layout limits.");
        }
        if (lines.Count == 1 && Rectangle.Height >= _fontSize) return (Rectangle.Height, null);
        // The extra space accommodates the standard-font first baseline inset.
        double height = Math.Max(Rectangle.Height, _fontSize * (1.2 * lines.Count + .4));
        return (height, string.Join("\n", lines.Select(line => line.Text)));
    }

    private double MeasurePortableText(string? text, double size, OfficeFontStyle style, ReportScope scope, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        if (text is null) return 0;
        scope.SpendWork(text.Length);
        var font = new OfficeFontInfo("Helvetica", _fontSize, style);
        var face = (style & OfficeFontStyle.Bold) != 0 ? OfficeStandardFontFace.HelveticaBold : OfficeStandardFontFace.Helvetica;
        double width1000 = 0;
        foreach (char character in text) {
            if (OfficeStandardFontMetrics.TryGetWidth1000(face, character, out int advance)) width1000 += advance;
            else width1000 += OfficeTextMeasurer.GetCharacterWidthFactor(character, font) * 1000;
        }
        return width1000 * size / 1000;
    }
}

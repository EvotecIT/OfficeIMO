using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private const double EstimatedCapHeightRatio = 0.7D;

    /// <summary>Tells whether a first letter takes several lines, which makes the following lines wrap around it.</summary>
    private static bool IsSunkenInitialLetter(HtmlComputedStyle letter) =>
        HtmlCssInitialLetterParser.TryParse(letter.GetValue("initial-letter"), out HtmlInitialLetter? initial) && initial?.Sink > 1;

    private static bool FloatsFirstLetter(HtmlComputedStyle letter) => IsFloatValue(letter.GetValue("float")) || IsSunkenInitialLetter(letter);

    /// <summary>
    /// Sizes an <c>initial-letter</c> so that its capitals span the requested lines and stand on the baseline of the last
    /// line it sinks into. A letter that sinks becomes a float beside its lines; a raised one stays in the first line.
    /// </summary>
    private void ApplyInitialLetter(IElement container, HtmlRenderBoxStyle letter, HtmlRenderBoxStyle text) {
        if (letter.InitialLetter is not { } initial || letter.FloatSide is "left" or "right" || letter.Font.Size <= 0D || text.Font.Size <= 0D) return;
        // Letters that follow the usual proportions are measured with "H", the letter fonts define their capital height with.
        const string capital = "H";
        double line = text.LineHeight, capitals = (initial.Size - 1D) * line + text.Font.Size * ResolveCapHeightRatio(text);
        double size = capitals / ResolveCapHeightRatio(letter);
        if (double.IsNaN(size) || double.IsInfinity(size) || size <= 0D) return;
        letter.Font = letter.Font.WithSize(size);
        letter.UsesNaturalLineHeight = false;
        letter.InlineAlignmentLineHeight = null;

        bool sinks = initial.Sink > 1;
        double baseline = ResolveInlineTextBaseline(capital, text, hasImage: false) + ((sinks ? initial.Sink : initial.Size) - 1D) * line;
        // Leading is shared evenly above and below the font's own box, so this line height puts the baseline where it belongs.
        HtmlTextFaceMetrics? face = ResolveTextFaceMetrics(capital, letter);
        double ascent = IsUsableTextFaceMetrics(face) ? face!.Value.BaselineOffset : size * 0.9D;
        double height = IsUsableTextFaceMetrics(face) ? face!.Value.Height : size * 1.15D;
        letter.LineHeight = Math.Max(size, 2D * (baseline - ascent) + height);
        if (!sinks) return;

        double above = letter.BorderTopWidth + letter.PaddingTop + ResolveInlineTextBaseline(capital, letter, hasImage: false);
        letter.MarginTop = baseline - above;
        // Ending within the last line keeps the line after it at full width.
        letter.MarginBottom = (initial.Sink - 0.5D) * line - letter.MarginTop - letter.VerticalInsets - letter.LineHeight;
        letter.FloatSide = text.Direction == "rtl" ? "right" : "left";
        if (initial.Size > initial.Sink)
            ReportUndrawnEffect("An initial letter that is both raised and sunken was drawn without moving the first line down.",
                DescribePseudoSource(container, HtmlPseudoElementKind.FirstLetter), "initial-letter");
    }

    /// <summary>Lines the drawn outline of a sunken initial letter up with the edge of the text, without the glyph's own side space.</summary>
    private HtmlRenderBoxStyle TrimInitialLetter(HtmlRenderBoxStyle letter, string text) {
        if (letter.InitialLetter is not { Sink: > 1 } || letter.HorizontalInsets > 0D
            || !TryMeasureLetterOutline(text, letter, out OfficePoint start, out OfficePoint end)) return letter;
        double size = letter.Font.Size, before = start.X * size, after = MeasureText(text, letter.Font, letter.FontDescriptor) - end.X * size;
        if (Math.Abs(before) > size / 4D || Math.Abs(after) > size / 4D) return letter;
        HtmlRenderBoxStyle trimmed = letter.Clone();
        trimmed.MarginLeft -= before;
        trimmed.MarginRight -= after;
        return trimmed;
    }

    private double ResolveCapHeightRatio(HtmlRenderBoxStyle style) =>
        TryMeasureLetterOutline("H", style, out OfficePoint start, out OfficePoint end) && end.Y - start.Y is > 0.2D and < 2D
            ? end.Y - start.Y
            : EstimatedCapHeightRatio;

    /// <summary>Measures the outline of short text at a font size of one.</summary>
    private bool TryMeasureLetterOutline(string text, HtmlRenderBoxStyle style, out OfficePoint start, out OfficePoint end) {
        const double size = 1000D;
        double left = double.PositiveInfinity, top = double.PositiveInfinity, right = double.NegativeInfinity, bottom = double.NegativeInfinity;
        if (ResolveTextFaceProgram(text, style) is { } program) {
            foreach (IReadOnlyList<OfficePoint> contour in program.GetTextContours(text, 0D, 0D, size)) {
                foreach (OfficePoint point in contour) {
                    left = Math.Min(left, point.X);
                    right = Math.Max(right, point.X);
                    top = Math.Min(top, point.Y);
                    bottom = Math.Max(bottom, point.Y);
                }
            }
        }
        bool measured = right > left && bottom > top;
        start = measured ? new OfficePoint(left / size, top / size) : default;
        end = measured ? new OfficePoint(right / size, bottom / size) : default;
        return measured;
    }
}

using System.Text;

namespace OfficeIMO.Drawing;

internal sealed partial class OfficeRasterCanvas {
    /// <summary>
    /// Draws top-to-bottom text without vertical glyph positions of a shaper, as browsers lay out mixed vertical text: letters lie on their
    /// side and keep their own widths, and East Asian characters stand upright and take one em each.
    /// </summary>
    private void DrawTurnedVerticalText(string text, double x, double y, double width, double height, OfficeColor color, double fontSize,
        OfficeFontStyle style, string? fontFamily, OfficeTextFeatureSettings? featureSettings, string? fontPalette,
        OfficeTextDecorationStyle underlineStyle, OfficeTextDecorationStyle strikethroughStyle, OfficeColor decorationColor) {
        const OfficeFontStyle lines = OfficeFontStyle.Underline | OfficeFontStyle.Strikethrough;
        double size = Math.Max(0.1D, fontSize), centerX = x + width / 2D, position = y;
        // All letters share the baseline of the first font. A quarter turn brings the middle between its ascent and descent onto the line
        // in the middle of the column.
        IOfficeFontProgram? first = ResolveTextFont(null, fontFamily, style, size);
        double lineHeight = first?.LineHeight(size) ?? 1.2D * size;
        double middle = first == null ? 0.35D * size : ResolveRasterBaseline(first, size) - lineHeight / 2D;
        bool substituted = false;
        foreach ((string part, bool upright) in SplitVerticalText(text)) {
            if (position >= y + height) break;
            _cancellationToken.ThrowIfCancellationRequested();
            if (part == "\n") {
                position += size;
                continue;
            }
            double advance = MeasurePositionedText(part, size, fontFamily, style, featureSettings, OfficeTextDirection.Auto);
            // Combining marks on their own have ink but no advance.
            double painted = advance > 0D ? advance : size;
            void Paint(double left, double baseline) => DrawPositionedText(part, left, baseline - size, painted, 2D * size,
                color, size, OfficeAlignment.Left, style & ~lines, fontFamily, painted, OfficeTextDecorationStyle.None, OfficeTextDecorationStyle.None,
                null, featureSettings, fontPalette, baselineFontSize: size);
            if (upright) {
                // The baseline of an East Asian em box is 0.12 em above its bottom.
                Paint(centerX - advance / 2D, position + 0.88D * size);
            } else {
                var turn = new OfficeTransform(0D, 1D, -1D, 0D, centerX - middle, position);
                using (PushPositionedGlyphTransform(_positionedGlyphTransform.HasValue ? turn.Then(_positionedGlyphTransform.Value) : turn)) Paint(0D, 0D);
            }
            substituted |= upright && NeedsVerticalForm(part);
            position += upright ? size : advance;
        }
        // Browsers underline the column on the left, below the letters that lie on their side.
        DrawVerticalTextDecorations(centerX, y, height, position, size, style, underlineStyle, strikethroughStyle, decorationColor,
            underlineOffset: 0.05D * size - lineHeight / 2D);
        if (!substituted) return;
        if (_capturesTextPaint) CapturedVerticalFallback = true;
        else ReportTextShapingFallback(incomplete: true);
    }

    private static IEnumerable<(string Text, bool Upright)> SplitVerticalText(string text) {
        var sideways = new StringBuilder();
        foreach (string element in OfficeTextElements.Split(text.Replace("\r\n", "\n").Replace('\r', '\n').Replace('\t', ' '))) {
            // Spaces between letters lie on their side with them.
            bool upright = element == "\u3000" || !char.IsWhiteSpace(element, 0) && OfficeTextElements.IsVerticalMixedOrientationUpright(element);
            if (!upright && element != "\n") {
                sideways.Append(element);
                continue;
            }
            if (sideways.Length > 0) yield return (sideways.ToString(), false);
            sideways.Clear();
            yield return (element, upright);
        }
        if (sideways.Length > 0) yield return (sideways.ToString(), false);
    }

    // East Asian punctuation, brackets and small kana have forms of their own for vertical text, which only a vertical shaper selects.
    private static bool NeedsVerticalForm(string element) {
        int character = element[0];
        return character is >= 0x3001 and <= 0x3002 or >= 0x3008 and <= 0x3011 or >= 0x3014 and <= 0x301F or 0x30FC or 0x301C or 0x30A0
            or >= 0xFF08 and <= 0xFF09 or 0xFF0C or 0xFF0E or >= 0xFF1A and <= 0xFF1E or 0xFF3B or 0xFF3D or 0xFF3F or >= 0xFF5B and <= 0xFF60 or 0xFFE3
            || "ぁぃぅぇぉっゃゅょゎゕゖァィゥェォッャュョヮヵヶ".IndexOf(element[0]) >= 0;
    }
}

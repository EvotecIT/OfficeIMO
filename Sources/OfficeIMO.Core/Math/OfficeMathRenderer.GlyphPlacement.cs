namespace OfficeIMO.Drawing;

public static partial class OfficeMathRenderer {
    private sealed partial class LayoutEngine {
        /// <summary>OpenType's two-height corner-pair algorithm, in drawing units above each baseline.</summary>
        private static double ScriptKern(LayoutBox basis, LayoutBox script, double shift, bool over, bool left) {
            int baseCorner = over ? (left ? 1 : 0) : (left ? 3 : 2);
            int scriptCorner = over ? (left ? 2 : 3) : (left ? 0 : 1);
            double scriptEdge = over ? -(script.Height - script.Baseline) : script.Baseline;
            double baseEdge = over ? basis.Baseline : -(basis.Height - basis.Baseline);
            double first = KernAt(basis, baseCorner, scriptEdge + shift) + KernAt(script, scriptCorner, scriptEdge);
            double second = KernAt(basis, baseCorner, baseEdge) + KernAt(script, scriptCorner, baseEdge - shift);
            return Math.Min(first, second);
        }

        private static double KernAt(LayoutBox box, int corner, double height) {
            if (box.GlyphData == null || box.GlyphUnit <= 0D || !box.GlyphData.Kerns.TryGetValue(box.GlyphId, out var kerns)) return 0D;
            return (kerns[corner]?.At(height / box.GlyphUnit) ?? 0) * box.GlyphUnit;
        }

        private LayoutBox FontAccent(OfficeMathExpression expression, double scale) {
            LayoutBox content = CrampedLayout(expression.Children[0], scale);
            string accentText = _options.TokenPaintText?.Invoke(expression) ?? expression.Character ?? "^";
            // Accents frequently sit entirely above their baseline. Use the actual ink
            // bottom rather than reserving the otherwise empty baseline descent.
            // Math fonts offer wide breves, but only an arc is written over several letters.
            LayoutBox accent = (expression.Stretchy == false || !WordLayout && accentText is "\u0306" or "˘" ? null
                : WordLayout && IsCombiningMark(accentText) ? WordAccent(accentText, scale, content.Width) : StretchGlyph(accentText, scale,
                content.Width, horizontal: true, tightInk: true)) ?? CombiningMark(accentText, scale) ?? Text(accentText, scale, expression.Character, tightInk: true);
            if (expression.LayoutHint == OfficeMathLayoutHint.AccentBelow) {
                double belowWidth = Math.Max(content.Width, accent.Width);
                double belowY = content.Height + FontSize(scale) * 0.05D;
                var below = new LayoutBox(belowWidth, belowY + accent.Height, content.Baseline);
                below.Add(content, (belowWidth - content.Width) / 2D, 0D);
                below.Add(accent, (belowWidth - accent.Width) / 2D, belowY);
                return below;
            }
            double accentX = (content.AccentAttachment ?? content.Width / 2D)
                - (accent.AccentAttachment ?? accent.Width / 2D);
            double left = Math.Min(0D, accentX);
            double width = Math.Max(content.Width, accentX + accent.Width) - left;
            double gap = Math.Max(0D, MathValue(OfficeMathConstant.AccentBaseHeight, scale) - content.Baseline);
            double contentY = accent.Height + gap;
            var box = new LayoutBox(width, contentY + content.Height, contentY + content.Baseline);
            box.Add(accent, accentX - left, 0D); box.Add(content, -left, contentY);
            box.AccentAttachment = (content.AccentAttachment ?? content.Width / 2D) - left;
            return box;
        }
    }
}

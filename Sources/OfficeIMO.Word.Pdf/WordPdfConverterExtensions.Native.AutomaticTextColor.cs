namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        // The paragraph whose content is currently being built inside a painted shading panel, and that fill.
        // Set by the renderer that paints the panel, so automatic text follows the route actually taken.
        [ThreadStatic] private static OfficeXmlNode _nativePaintedPanelParagraph;
        [ThreadStatic] private static global::OfficeIMO.OfficeColor? _nativePaintedPanelFill;

        /// <summary>Marks the paragraph fill painted behind content built until the scope is disposed.</summary>
        private static NativePaintedPanelScope EnterNativePaintedPanel(WordParagraph paragraph, global::OfficeIMO.OfficeColor? fill) {
            var scope = new NativePaintedPanelScope(_nativePaintedPanelParagraph, _nativePaintedPanelFill);
            _nativePaintedPanelParagraph = paragraph.Node();
            _nativePaintedPanelFill = fill;
            return scope;
        }

        /// <summary>Automatic text and numbers are white on dark shading of their own cell paragraph as they are in a dark cell.</summary>
        private static NativePaintedPanelScope EnterNativeCellParagraphPanel(WordParagraph paragraph) =>
            EnterNativePaintedPanel(paragraph, ParseNativeColor(GetNativeEffectiveParagraphShadingFill(paragraph)));

        private readonly struct NativePaintedPanelScope : IDisposable {
            private readonly OfficeXmlNode _paragraph;
            private readonly global::OfficeIMO.OfficeColor? _fill;

            internal NativePaintedPanelScope(OfficeXmlNode paragraph, global::OfficeIMO.OfficeColor? fill) {
                _paragraph = paragraph;
                _fill = fill;
            }

            public void Dispose() {
                _nativePaintedPanelParagraph = _paragraph;
                _nativePaintedPanelFill = _fill;
            }
        }

        /// <summary>
        /// Resolves Word's automatic text color against the fill painted behind the paragraph: its shading
        /// panel when the renderer paints one, otherwise the nearest of its table cell and its shape. Returns white
        /// on a dark fill and <see langword="null"/> (the ordinary black default) otherwise. Text that only leaves its
        /// color out, rather than asking for the automatic one, takes the text color of a configured table style.
        /// </summary>
        private static global::OfficeIMO.OfficeColor? ResolveNativeAutomaticTextColor(WordParagraph paragraph, bool declared = true) {
            OfficeXmlNode node = paragraph.Node();
            if (!node.IsNone && node.Equals(_nativePaintedPanelParagraph) && _nativePaintedPanelFill is { } panel) return ResolveNativeAutomaticTextColor(panel);
            bool inShape = TryGetNativeShapeTextColor(node, out global::OfficeIMO.OfficeColor? shapeColor);
            // A shape hides the shading of the cell it stands in.
            if (inShape && !node.Ancestor(WordXml.W, "tc").Ancestor(WordXml.W, "txbxContent").Equals(node.Ancestor(WordXml.W, "txbxContent"))) return shapeColor;
            OfficeXmlNode cellShading = paragraph._document == null ? default : paragraph.ContainingTableCellShadingNode();
            if (cellShading.IsNone && _nativeConfiguredCellFill is { } configured && node.Ancestor(WordXml.W, "tc").Exists && !IsInNativeFilledBoxOfCell(node, configured.Cell))
                return configured.ColorsText && !declared ? null : ResolveNativeAutomaticTextColor(configured.Fill) ?? shapeColor;
            return !cellShading.IsNone && ParseNativeColor(WordConverterNodes.ResolveShadingFillColorHex(cellShading, paragraph._document!)) is { } fill
                ? ResolveNativeAutomaticTextColor(fill) : shapeColor;
        }

        private static OfficeXmlNode GetNativeTextShape(OfficeXmlNode paragraph) =>
            paragraph.Ancestor(WordXml.W, "txbxContent").Ancestors().FirstOrDefault(ancestor => ancestor.Is(WordXml.Wps, "wsp"));

        /// <summary>
        /// The automatic text color inside a shape: the font color of the shape's style, or without one the color
        /// that reads on the shape's fill. False for text outside shapes and in a shape that states neither.
        /// </summary>
        private static bool TryGetNativeShapeTextColor(OfficeXmlNode paragraph, out global::OfficeIMO.OfficeColor? color) {
            color = null;
            OfficeXmlNode shape = GetNativeTextShape(paragraph);
            if (shape.IsNone) return false;
            IReadOnlyDictionary<string, global::OfficeIMO.OfficeColor> colors = GetNativeDrawingThemeColors(shape);
            if (TryGetNativeDrawingColor(shape.Child(WordXml.Wps, "style").Child(WordXml.A, "fontRef"), out global::OfficeIMO.OfficeColor font, colors)) {
                color = font;
                return true;
            }
            if (!TryGetNativeDrawingSolidFillColor(shape.Child(WordXml.Wps, "spPr"), out global::OfficeIMO.OfficeColor fill, colors)) return false;
            color = ResolveNativeAutomaticTextColor(fill);
            return true;
        }

        /// <summary>Returns white for automatic text on a dark backdrop and <see langword="null"/> (black) otherwise.</summary>
        private static global::OfficeIMO.OfficeColor? ResolveNativeAutomaticTextColor(global::OfficeIMO.OfficeColor fill) {
            // Word switches automatic text on encoded RGB brightness, not WCAG contrast; Word-produced
            // DOC and DOCX references cover both sides of this threshold.
            var rgb = fill.ToNormalizedRgb();
            double brightness = 0.299D * rgb.R + 0.587D * rgb.G + 0.114D * rgb.B;
            return brightness < 60D / 256D ? global::OfficeIMO.OfficeColor.White : null;
        }
    }
}

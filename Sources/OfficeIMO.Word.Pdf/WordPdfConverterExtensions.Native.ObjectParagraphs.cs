namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>Retains one paragraph frame around objects that actually enter flow.</summary>
    private sealed class NativeObjectParagraphSpacing {
        private readonly INativePdfFlow _flow;
        private readonly OfficeIMO.Pdf.PdfParagraphStyle _style;
        private readonly double _minimumHeight;
        private readonly double _leading;
        private readonly List<(Action<INativePdfFlow> Render, bool AlignToLineTop)> _objects = new();

        internal NativeObjectParagraphSpacing(INativePdfFlow flow, OfficeIMO.Pdf.PdfParagraphStyle style, double minimumHeight, double leading) {
            _flow = flow;
            _style = style;
            _leading = leading;
            _minimumHeight = minimumHeight;
        }

        internal void Add(Action<INativePdfFlow> render, bool alignToLineTop) =>
            _objects.Add((render, alignToLineTop));

        internal bool Complete() {
            if (_objects.Count == 0) return false;
            // The shared panel keeps the line minimum, canvas and objects on the
            // same page or column. It adds no decoration or extra paragraph mark.
            _flow.Panel(content => {
                var inner = new NativePdfColumnFlow(content, _flow.PageSize);
                foreach (var item in _objects) item.Render(inner);
                // VML and anchored shapes keep their established line box.
                if (_leading > 0D && _objects.Any(item => !item.AlignToLineTop)) inner.Spacer(_leading);
            }, new OfficeIMO.Pdf.PdfPanelStyle {
                Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D), global::OfficeIMO.OfficeLength.Points(0D)), BorderWidth = global::OfficeIMO.OfficeLength.Points(0D),
                SpacingBefore = _style.SpacingBefore ?? global::OfficeIMO.OfficeLength.Zero, SpacingAfter = global::OfficeIMO.OfficeLength.Points((_style.SpacingAfter?.ToPoints()) ?? 0D),
                KeepTogether = true, KeepTogetherOnlyWhenItFits = true, ClipSpacingAfterAtFrameEnd = true, KeepWithNext = _style.KeepWithNext,
                AnchoredCanvas = _style.AnchoredCanvas,
                MinimumContentHeight = _minimumHeight,
                // Inline objects align with the line's baseline. VML and anchored
                // shapes retain their line-top position when the minimum grows.
                ContentAlignment = _objects.All(item => item.AlignToLineTop) ? 0D : 1D
            });
            return true;
        }
    }

    /// <summary>
    /// The single line that an inline object stands in, and the leading its spacing multiple adds to that line. Spacing below
    /// single has a negative leading, which is cut from the line's top.
    /// </summary>
    private readonly record struct NativeInlineObjectLine(double Height, double Leading) {
        internal double LeadingBelow => Math.Max(0D, Leading);
        internal double RoomAbove(double objectHeight) => Math.Max(0D, Height - objectHeight) + Math.Min(0D, Leading);
    }

    /// <summary>
    /// Measures the line that the font of a run on an inline object's line takes. Word applies a line-spacing multiple to that
    /// line, not to the object, and leaves the added part below it. Empty under other line spacing, where the font takes no room.
    /// </summary>
    private static NativeInlineObjectLine MeasureNativeInlineObjectLine(WordParagraph run, WordParagraph paragraph, NativeDocumentDefaults defaults,
        NativeFontMap? fontMap, NativeTableStyleDefaults? table = null) {
        table ??= NativeTableStyleDefaults.Empty;
        NativeParagraphStyleDefaults styleDefaults = GetNativeParagraphStyleDefaults(paragraph);
        NativeLineSpacing spacing = ResolveNativeParagraphLineSpacing(paragraph, styleDefaults, defaults, table);
        if (spacing.GridPitch.HasValue || spacing.Rule is not (null or "auto")) return default;
        double size = ResolveNativeTextRunStyle(run, paragraph, table.RunStyle, defaults).FontSize ?? defaults.FontSize;
        double height = size * (UsesNativeWordPerfectLineHeight(paragraph._document)
            ? ResolveNativeParagraphSingleLineHeight(paragraph, defaults, styleDefaults, table.RunStyle, fontMap)
            : ResolveNativeRunSingleLineHeight(run, defaults, styleDefaults, table.RunStyle, fontMap));
        return double.IsNaN(height) || double.IsInfinity(height) ? default : new(height, ((spacing.Value ?? 240D) / 240D - 1D) * height);
    }

    /// <summary>
    /// The lines that the pictures, shape groups and inline text boxes of a paragraph stand on, by source node. The text of a line carries
    /// the line's leading. A line of pictures, plain spaces and tabs takes it from the largest font of its pictures since Word 2013, and
    /// from the break or paragraph mark that ends it before. Since Word 2013 a picture with a larger font than the text of its line
    /// counts as well.
    /// </summary>
    private static Dictionary<OfficeXmlNode, NativeInlineObjectLine> MeasureNativePictureLines(WordParagraph paragraph, IReadOnlyList<WordParagraph> runs,
        NativeDocumentDefaults defaults, NativeFontMap? fontMap, NativeTableStyleDefaults? table = null) {
        var lines = new Dictionary<OfficeXmlNode, NativeInlineObjectLine>();
        var pictures = new List<OfficeXmlNode>();
        NativeInlineObjectLine line = default;
        var texts = new List<WordParagraph>();
        bool modern = UsesModernNativeWordLayout(paragraph._document);
        foreach (WordParagraph run in runs) {
            if (IsNativeHiddenTextRun(run, paragraph)) continue;
            List<OfficeXmlNode> children = run.EffectiveRunContentNodes().Where(child => !child.IsW("rPr")).ToList();
            int start = 0;
            // What follows a positional tab to the left margin stands on the next line, what is before it in the run does not.
            for (int index = 0; index < children.Count; index++) {
                if (!children[index].IsW("ptab") || children[index].WAttr("alignment") != "left" || children[index].WAttr("relativeTo") != "margin") continue;
                if (index > start) AddContent(CreateNativeRunContentView(run, children.GetRange(start, index - start)));
                EndLine(run);
                start = index + 1;
            }
            if (start == 0) AddContent(run);
            else if (start < children.Count) AddContent(CreateNativeRunContentView(run, children.GetRange(start, children.Count - start)));
        }
        EndLine(paragraph.ParagraphMarkRunView());
        return lines;

        void AddContent(WordParagraph run) {
            int count = pictures.Count;
            pictures.AddRange(run.EnumerateImages().Select(image => image.OccurrenceNode()));
            pictures.AddRange(EnumerateNativeInlineGroups(run));
            List<WordTextBox> boxes = run.NativeTextBoxes().ToList();
            pictures.AddRange(boxes.Select(box => box.DrawingNode())
                .Where(drawing => drawing.Child(WordXml.Wp, "inline").Exists));
            if (pictures.Count > count) {
                NativeInlineObjectLine own = MeasureNativeInlineObjectLine(run, paragraph, defaults, fontMap, table);
                if (own.Height > line.Height) line = own;
            }
            // The text of a run includes that of its boxes, which is not on this line.
            string text = boxes.Count == 0 ? run.Text : string.Concat(run.EffectiveRunContentNodes().Where(child => !child.IsW("rPr"))
                .Select(child => CreateNativeRunContentView(run, new[] { child })).Where(view => !view.NativeTextBoxes().Any()).Select(view => view.Text));
            foreach (char character in text) {
                if (character is not (' ' or '\t') && (texts.Count == 0 || !ReferenceEquals(texts[texts.Count - 1], run))) texts.Add(run);
                if (character is '\n' or '\u2028') EndLine(run);
            }
        }

        void EndLine(WordParagraph end) {
            if (pictures.Count > 0 && (texts.Count == 0 || modern && texts.All(text => MeasureNativeInlineObjectLine(text, paragraph, defaults, fontMap, table).Height < line.Height - 0.01D))) {
                if (!modern) {
                    line = MeasureNativeInlineObjectLine(end, paragraph, defaults, fontMap, table);
                    // The strut of the ending character already gives the line its height; spacing below single has none.
                    if (line.Leading >= 0D) line = line with { Height = 0D };
                }
                foreach (OfficeXmlNode picture in pictures) lines[picture] = line;
            }
            pictures.Clear();
            line = default;
            texts.Clear();
        }
    }

    private static void RenderNativeFlowObject(INativePdfFlow flow, NativeObjectParagraphSpacing? paragraph,
        Action<INativePdfFlow> render, bool alignToLineTop = false) {
        if (paragraph == null) render(flow);
        else paragraph.Add(render, alignToLineTop);
    }
}

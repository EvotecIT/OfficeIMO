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
    /// The single line that an inline object stands in, the leading its spacing multiple adds below that line, and since Word 2013
    /// the leading below it when the line ends with the object because what follows does not fit.
    /// </summary>
    private readonly record struct NativeInlineObjectLine(double Height, double Leading, double? WrappedLeading = null);

    /// <summary>
    /// Measures the line that the font of an inline object's own run takes. Word applies a line-spacing multiple to that
    /// line, not to the object, and leaves the added part below it. Empty under other line spacing.
    /// </summary>
    private static NativeInlineObjectLine MeasureNativeInlineObjectLine(WordParagraph run, WordParagraph paragraph, NativeDocumentDefaults defaults,
        NativeFontMap? fontMap, NativeTableStyleDefaults? table = null) {
        table ??= NativeTableStyleDefaults.Empty;
        NativeParagraphStyleDefaults styleDefaults = GetNativeParagraphStyleDefaults(paragraph);
        NativeLineSpacing spacing = ResolveNativeParagraphLineSpacing(paragraph, styleDefaults, defaults, table);
        if (spacing.GridPitch.HasValue || spacing.Rule is not (null or "auto") || spacing.Value < 240D) return default;
        double size = ResolveNativeTextRunStyle(run, paragraph, table.RunStyle, defaults).FontSize ?? defaults.FontSize;
        double height = size * (UsesNativeWordPerfectLineHeight(paragraph._document)
            ? ResolveNativeParagraphSingleLineHeight(paragraph, defaults, styleDefaults, table.RunStyle, fontMap)
            : ResolveNativeRunSingleLineHeight(run, defaults, styleDefaults, table.RunStyle, fontMap));
        return double.IsNaN(height) || double.IsInfinity(height) ? default : new(height, ((spacing.Value ?? 240D) / 240D - 1D) * height);
    }

    /// <summary>
    /// The lines that the pictures, shape groups and inline text boxes of a paragraph stand on, by source node. The text of a line carries
    /// the line's leading, and so does the break that ends it. Only a line of pictures, plain spaces and tabs has nothing
    /// to carry it, and since Word 2013 a line whose picture has a larger font than its text. The leading is that of the
    /// picture's own run. Before Word 2013 it is that of the paragraph mark, which stands on that line as well, so its text line
    /// already makes room for a picture that is lower.
    /// </summary>
    private static Dictionary<OfficeXmlNode, NativeInlineObjectLine> MeasureNativePictureLines(WordParagraph paragraph, IReadOnlyList<WordParagraph> runs,
        NativeDocumentDefaults defaults, NativeFontMap? fontMap, NativeTableStyleDefaults? table = null, bool labelled = false) {
        var lines = new Dictionary<OfficeXmlNode, NativeInlineObjectLine>();
        var pictures = new List<(OfficeXmlNode Node, double Leading)>();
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
                EndLine();
                start = index + 1;
            }
            if (start == 0) AddContent(run);
            else if (start < children.Count) AddContent(CreateNativeRunContentView(run, children.GetRange(start, children.Count - start)));
        }
        EndLine();
        return lines;

        void AddContent(WordParagraph run) {
            List<OfficeXmlNode> own = run.EnumerateImages().Select(image => image.OccurrenceNode()).Concat(EnumerateNativeInlineGroups(run))
                .Concat(EnumerateNativeCharts(run).Select(chart => chart.DrawingNode())).Concat(run.NativeShapes().Select(GetNativeInlineShapeKey).Where(node => node.Exists)).ToList();
            List<WordTextBox> boxes = run.NativeTextBoxes().ToList();
            own.AddRange(boxes.Select(box => box.DrawingNode())
                .Where(drawing => drawing.Child(WordXml.Wp, "inline").Exists));
            if (own.Count > 0) {
                NativeInlineObjectLine ownLine = MeasureNativeInlineObjectLine(run, paragraph, defaults, fontMap, table);
                if (ownLine.Height > line.Height) line = ownLine;
                pictures.AddRange(own.Select(node => (node, ownLine.Leading)));
            }
            // The text of a run includes that of its boxes, which is not on this line.
            string text = boxes.Count == 0 ? run.Text : string.Concat(run.EffectiveRunContentNodes().Where(child => !child.IsW("rPr"))
                .Select(child => CreateNativeRunContentView(run, new[] { child })).Where(view => !view.NativeTextBoxes().Any()).Select(view => view.Text));
            foreach (char character in text) {
                if (character is not (' ' or '\t') && (texts.Count == 0 || !ReferenceEquals(texts[texts.Count - 1], run))) texts.Add(run);
                if (character is '\n' or '\u2028') EndLine();
            }
        }

        void EndLine() {
            bool alone = false;
            if (!labelled && (texts.Count == 0 || modern && pictures.Count > 0 && texts.All(text => MeasureNativeInlineObjectLine(text, paragraph, defaults, fontMap, table).Height < line.Height - 0.01D)))
                alone = true;
            double markLeading = modern || !alone || pictures.Count == 0 ? 0D
                : MeasureNativeInlineObjectLine(paragraph.ParagraphMarkRunView(), paragraph, defaults, fontMap, table).Leading;
            foreach ((OfficeXmlNode node, double leading) in pictures) lines[node] = modern
                ? new NativeInlineObjectLine(alone ? line.Height : 0D, alone ? leading : 0D, leading) : new NativeInlineObjectLine(0D, markLeading);
            // A list label or other content outside the runs stands on the first line.
            labelled = false;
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

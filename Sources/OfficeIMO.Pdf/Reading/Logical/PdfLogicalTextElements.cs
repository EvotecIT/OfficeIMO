namespace OfficeIMO.Pdf;

/// <summary>
/// Line-level text block extracted from a PDF page.
/// </summary>
/// <remarks>Native page coordinates use default user-space units: one unit is /UserUnit physical points (1/72 inch each), defaulting to 1. Local text/font and matrix values retain their native coordinate spaces. Explicit visual projections use their documented coordinates.</remarks>
public sealed class PdfLogicalTextBlock : IPdfLogicalElement {
    private IReadOnlyList<PdfLogicalTextRun>? _runs;

    internal PdfLogicalTextBlock(
        int pageNumber,
        PdfLogicalElementKind kind,
        string text,
        double xStart,
        double xEnd,
        double baselineY,
        double fontSize,
        IReadOnlyList<PdfTextSpan> spans,
        PdfLogicalContentSourceKind sourceKind = PdfLogicalContentSourceKind.Native,
        double confidence = 1D,
        PdfLogicalVisualBounds? visualBounds = null,
        bool isTableContent = false,
        bool adoptSpanSnapshot = false) {
        PageNumber = pageNumber;
        Kind = kind;
        Text = text;
        XStart = xStart;
        XEnd = xEnd;
        BaselineY = baselineY;
        FontSize = fontSize;
        // Only a caller that owns the backing array can transfer an existing read-only snapshot.
        Spans = adoptSpanSnapshot && spans is System.Collections.ObjectModel.ReadOnlyCollection<PdfTextSpan> snapshot
            ? snapshot
            : Array.AsReadOnly((spans ?? throw new ArgumentNullException(nameof(spans))).ToArray());
        SourceKind = sourceKind;
        Confidence = PdfInference.Clamp(confidence);
        VisualBounds = visualBounds;
        IsTableContent = isTableContent;
    }

    /// <inheritdoc />
    public int PageNumber { get; }

    /// <inheritdoc />
    public PdfLogicalElementKind Kind { get; }

    /// <summary>Extracted text for the line-level block.</summary>
    public string Text { get; }

    /// <summary>How the text goes on when the next line belongs to the same paragraph, heading or list item.</summary>
    internal PdfLineJoin NextLine { get; set; }

    /// <summary>Leftmost X coordinate in page user-space units.</summary>
    public double XStart { get; }

    /// <summary>Rightmost X coordinate in page user-space units.</summary>
    public double XEnd { get; }

    /// <summary>Baseline Y coordinate in page user-space units from the bottom of the page.</summary>
    public double BaselineY { get; }

    /// <summary>Largest font size represented by this line-level block.</summary>
    public double FontSize { get; }

    /// <summary>Positioned text spans merged into this block, preserving font, color, and geometry details.</summary>
    public IReadOnlyList<PdfTextSpan> Spans { get; }

    /// <summary>
    /// Line text segmented into reusable semantic runs aligned with the source span styles.
    /// Whitespace synthesized by layout analysis is retained in the adjacent run.
    /// </summary>
    public IReadOnlyList<PdfLogicalTextRun> Runs {
        get {
            IReadOnlyList<PdfLogicalTextRun>? runs = Volatile.Read(ref _runs);
            if (runs is not null) return runs;
            runs = BuildRuns(Text, Spans);
            return Interlocked.CompareExchange(ref _runs, runs, null) ?? runs;
        }
    }

    /// <summary>Whether the block came from native PDF text or an external OCR provider.</summary>
    public PdfLogicalContentSourceKind SourceKind { get; }

    /// <summary>Normalized extraction or provider confidence from 0 through 1.</summary>
    public double Confidence { get; }

    /// <summary>
    /// Direct top-left visual geometry when the source already supplied normalized page coordinates.
    /// Native text normally derives this geometry from PDF user-space spans on demand.
    /// </summary>
    public PdfLogicalVisualBounds? VisualBounds { get; }

    /// <summary>True when canonical table reconstruction owns these source spans. Use the table projection to avoid repeating its cells as ordinary text.</summary>
    public bool IsTableContent { get; }

    /// <summary>Number of text spans merged into this block.</summary>
    public int SpanCount => Spans.Count;

    /// <summary>The runs of the line, where text that <paramref name="includes"/> accepts never shares one with other text.</summary>
    internal IReadOnlyList<PdfLogicalTextRun> SplitRuns(Func<PdfTextSpan, bool> includes) => BuildRuns(Text, Spans, includes);

    private static IReadOnlyList<PdfLogicalTextRun> BuildRuns(
        string text,
        IReadOnlyList<PdfTextSpan> spans,
        Func<PdfTextSpan, bool>? includes = null) {
        if (string.IsNullOrEmpty(text)) {
            return Array.Empty<PdfLogicalTextRun>();
        }

        var runs = new List<PdfLogicalTextRun>();
        int cursor = 0;
        for (int i = 0; i < spans.Count && cursor < text.Length; i++) {
            PdfTextSpan span = spans[i];
            if (string.IsNullOrEmpty(span.Text)) {
                continue;
            }

            if (!TryFindNormalizedSpan(text, span.Text, cursor, out int index, out int end)) {
                continue;
            }

            string runText = text.Substring(cursor, end - cursor);
            if (runs.Count > 0 && StylesMatch(runs[runs.Count - 1].SourceSpan, span) &&
                (includes == null || includes(runs[runs.Count - 1].SourceSpan!) == includes(span))) {
                PdfLogicalTextRun previous = runs[runs.Count - 1];
                runs[runs.Count - 1] = new PdfLogicalTextRun(previous.Text + runText, previous.SourceSpan);
            } else {
                runs.Add(new PdfLogicalTextRun(runText, span));
            }
            cursor = end;
        }

        if (runs.Count == 0) {
            // A line can also be a part of its only span, which sets words apart with spaces.
            return new[] { new PdfLogicalTextRun(text, spans.Count == 1 && spans[0].Text.Contains(text) ? spans[0] : null) };
        }

        if (cursor < text.Length) {
            PdfLogicalTextRun last = runs[runs.Count - 1];
            var combined = new System.Text.StringBuilder(last.Text.Length + text.Length - cursor);
            combined.Append(last.Text);
            combined.Append(text, cursor, text.Length - cursor);
            runs[runs.Count - 1] = new PdfLogicalTextRun(
                combined.ToString(),
                last.SourceSpan);
        }

        return Array.AsReadOnly(runs.ToArray());
    }

    internal static bool TryFindNormalizedSpan(
        string text,
        string spanText,
        int start,
        out int index,
        out int end) {
        index = -1;
        end = -1;

        int sourceStart = 0;
        while (sourceStart < spanText.Length && char.IsWhiteSpace(spanText[sourceStart])) {
            sourceStart++;
        }

        if (sourceStart == spanText.Length) {
            return false;
        }

        for (int candidate = start; candidate < text.Length; candidate++) {
            if (text[candidate] != spanText[sourceStart]) {
                continue;
            }

            int source = sourceStart;
            int target = candidate;
            while (source < spanText.Length) {
                if (char.IsWhiteSpace(spanText[source])) {
                    while (source < spanText.Length && char.IsWhiteSpace(spanText[source])) {
                        source++;
                    }
                    while (target < text.Length && char.IsWhiteSpace(text[target])) {
                        target++;
                    }
                    continue;
                }

                if (target >= text.Length || text[target] != spanText[source]) {
                    break;
                }

                source++;
                target++;
            }

            if (source == spanText.Length) {
                index = candidate;
                end = target;
                return true;
            }
        }

        return false;
    }

    private static bool StylesMatch(PdfTextSpan? left, PdfTextSpan right) {
        if (left == null) {
            return false;
        }

        return string.Equals(left.BaseFont, right.BaseFont, StringComparison.Ordinal) &&
            left.FontWeight == right.FontWeight &&
            left.FontDescriptorFlags == right.FontDescriptorFlags &&
            Math.Abs(left.FontSize - right.FontSize) <= 0.001D &&
            left.Color == right.Color &&
            left.IsVisible == right.IsVisible;
    }
}

/// <summary>
/// Semantic text fragment aligned with one positioned PDF text span.
/// </summary>
/// <remarks>Native page coordinates use default user-space units: one unit is /UserUnit physical points (1/72 inch each), defaulting to 1. Local text/font and matrix values retain their native coordinate spaces. Explicit visual projections use their documented coordinates.</remarks>
public sealed class PdfLogicalTextRun {
    internal PdfLogicalTextRun(string text, PdfTextSpan? sourceSpan) {
        Text = text ?? string.Empty;
        SourceSpan = sourceSpan;
    }

    /// <summary>Text in this semantic fragment, including inferred adjacent whitespace.</summary>
    public string Text { get; }

    /// <summary>Positioned source span supplying style and geometry, when alignment succeeded.</summary>
    public PdfTextSpan? SourceSpan { get; }

    /// <summary>Source PDF base font name, when available.</summary>
    public string? BaseFont => SourceSpan?.BaseFont;

    /// <summary>Source PDF font descriptor weight, when declared.</summary>
    public int? FontWeight => SourceSpan?.FontWeight;

    /// <summary>Raw source PDF font descriptor flags, when declared.</summary>
    public int? FontDescriptorFlags => SourceSpan?.FontDescriptorFlags;

    /// <summary>Source font size in page user-space units, or zero when no source span was aligned.</summary>
    public double FontSize => SourceSpan?.FontSize ?? 0D;

    /// <summary>Source text color, when available.</summary>
    public OfficeIMO.OfficeColor? Color => SourceSpan?.Color;

    /// <summary>Bold classification from declared weight, with a legacy font-name fallback.</summary>
    public bool Bold => SourceSpan?.Bold == true;

    /// <summary>Italic classification from descriptor flags, with a legacy font-name fallback.</summary>
    public bool Italic => SourceSpan?.Italic == true;
}

/// <summary>
/// Heuristic heading line inferred from text size and geometry.
/// </summary>
/// <remarks>Native page coordinates use default user-space units: one unit is /UserUnit physical points (1/72 inch each), defaulting to 1. Local text/font and matrix values retain their native coordinate spaces. Explicit visual projections use their documented coordinates.</remarks>
public sealed class PdfLogicalHeading {
    internal PdfLogicalHeading(
        int pageNumber,
        int level,
        string text,
        double fontSize,
        PdfLogicalTextBlock line,
        double confidence = 0.82D,
        IEnumerable<PdfInferenceEvidence>? evidence = null) {
        PageNumber = pageNumber;
        Level = level;
        Text = text;
        FontSize = fontSize;
        Line = line;
        Confidence = PdfInference.Clamp(confidence);
        Evidence = evidence is null
            ? new[] { new PdfInferenceEvidence("heading-font-tier", "The line was assigned to a larger-font heading tier relative to nearby body text.", 0.8D) }
            : PdfInference.Snapshot(evidence);
    }

    /// <summary>One-based source page number.</summary>
    public int PageNumber { get; }

    /// <summary>Best-effort heading level, where 1 is the largest heading tier.</summary>
    public int Level { get; private set; }

    /// <summary>Heading text.</summary>
    public string Text { get; }

    /// <summary>Representative font size in page user-space units.</summary>
    public double FontSize { get; }

    /// <summary>Line-level text block that produced the heading.</summary>
    public PdfLogicalTextBlock Line { get; }
    /// <summary>Normalized heading-classification confidence.</summary>
    public double Confidence { get; }
    /// <summary>Evidence supporting the heading classification.</summary>
    public IReadOnlyList<PdfInferenceEvidence> Evidence { get; }

    /// <summary>Further source lines of a heading that wraps; <see cref="Line"/> is the first.</summary>
    internal IReadOnlyList<PdfLogicalTextBlock> ContinuationLines { get; private set; } = Array.Empty<PdfLogicalTextBlock>();

    /// <summary>
    /// Source lines of the heading in reading order: <see cref="Line"/> followed by the lines of a heading that
    /// wraps (a long title, or one set beside a logo).
    /// </summary>
    public IReadOnlyList<PdfLogicalTextBlock> Lines => ContinuationLines.Count == 0
        ? new[] { Line }
        : new[] { Line }.Concat(ContinuationLines).ToArray();

    internal PdfLogicalHeading WithContinuation(PdfLogicalHeading continuation) {
        var joined = new PdfLogicalHeading(PageNumber, Level,
            PdfLogicalInlineText.JoinLines(new[] { Lines[Lines.Count - 1], continuation.Line }, new[] { Text.TrimEnd(), continuation.Text.TrimStart() }),
            FontSize, Line, Confidence, Evidence);
        joined.ContinuationLines = ContinuationLines.Concat(continuation.Lines).ToArray();
        return joined;
    }

    internal bool CanApplyDocumentFontTier => !Evidence.Any(static item =>
        string.Equals(item.Code, "semantic-outline-heading", StringComparison.Ordinal) ||
        string.Equals(item.Code, "semantic-tagged-pdf-role", StringComparison.Ordinal));

    internal void ApplyDocumentFontTier(int level) {
        if (!CanApplyDocumentFontTier) return;
        Level = Math.Min(6, Math.Max(1, level));
    }
}

/// <summary>
/// Detected bullet or numbered list item.
/// </summary>
public sealed class PdfLogicalListItem {
    /// <summary>False when projecting the association as one list would conceal a heading/table or unrelated text on a shared line.</summary>
    internal bool CanProjectAsList { get; set; } = true;

    internal PdfLogicalListItem(
        int pageNumber,
        int level,
        string marker,
        string text,
        PdfLogicalTextBlock line,
        double? confidence = null,
        IEnumerable<PdfInferenceEvidence>? evidence = null) :
        this(pageNumber, level, marker, text, new[] { line }, new[] { text }, confidence, evidence) { }

    internal PdfLogicalListItem(
        int pageNumber,
        int level,
        string marker,
        string text,
        IReadOnlyList<PdfLogicalTextBlock> lines,
        IReadOnlyList<string> lineTexts,
        double? confidence = null,
        IEnumerable<PdfInferenceEvidence>? evidence = null,
        IReadOnlyList<PdfLogicalTextRun>? sourceRuns = null) {
        if (lines.Count == 0) throw new ArgumentException("A logical list item requires at least one source line.", nameof(lines));
        if (lineTexts.Count != lines.Count) throw new ArgumentException("Each logical list source line requires corresponding item text.", nameof(lineTexts));
        PageNumber = pageNumber;
        Level = level;
        Marker = marker;
        Text = text;
        Lines = Array.AsReadOnly(lines.ToArray());
        Line = Lines[0];
        Runs = sourceRuns is null ? BuildRuns(Lines, lineTexts) : Array.AsReadOnly(sourceRuns.ToArray());
        Confidence = PdfInference.Clamp(confidence ?? (string.IsNullOrWhiteSpace(marker) ? 0.55D : 0.9D));
        Evidence = evidence is null
            ? new[] { new PdfInferenceEvidence(string.IsNullOrWhiteSpace(marker) ? "list-indentation" : "list-marker", string.IsNullOrWhiteSpace(marker) ? "List membership was inferred from indentation and neighboring items." : "The line begins with a recognized list marker: " + marker + ".", string.IsNullOrWhiteSpace(marker) ? 0.3D : 0.9D) }
            : PdfInference.Snapshot(evidence);
    }

    /// <summary>One-based source page number.</summary>
    public int PageNumber { get; }

    /// <summary>Best-effort nesting level, where 1 is the outermost list level.</summary>
    public int Level { get; internal set; }

    /// <summary>List marker such as "1", "1.2", "-", "•", or "(a)".</summary>
    public string Marker { get; }

    /// <summary>Numbering style shown by <see cref="Marker"/>; <see cref="PdfLogicalListNumberFormat.Bullet"/> for symbols and unmarked items.</summary>
    public PdfLogicalListNumberFormat NumberFormat => MarkerInfo.Format;

    /// <summary>True when the marker numbers the item (digits, letters or Roman numerals).</summary>
    public bool IsOrdered => NumberFormat != PdfLogicalListNumberFormat.Bullet;

    /// <summary>Position the marker gives the item in its list ("3." and "c)" are 3); null for bullets.</summary>
    public int? Ordinal => MarkerInfo.Ordinal;

    private PdfLogicalListMarker? _markerInfo;

    /// <summary>The classified marker; contents entries are unordered. The page resolves single letters that its list context shows are Roman numerals, or the reverse.</summary>
    internal PdfLogicalListMarker MarkerInfo {
        get => _markerInfo ??= PdfLogicalListMarker.Parse(IsContentsEntry ? null : Marker);
        set => _markerInfo = value;
    }

    /// <summary>List item text without the marker.</summary>
    public string Text { get; }

    /// <summary>First line-level text block that produced the list item.</summary>
    public PdfLogicalTextBlock Line { get; }

    /// <summary>Line-level text blocks that produced the list item, in reading order.</summary>
    public IReadOnlyList<PdfLogicalTextBlock> Lines { get; }

    /// <summary>List item text segmented into semantic runs, excluding the detected marker.</summary>
    public IReadOnlyList<PdfLogicalTextRun> Runs { get; }

    /// <summary>Normalized list-classification confidence.</summary>
    public double Confidence { get; }
    /// <summary>Evidence supporting the list classification.</summary>
    public IReadOnlyList<PdfInferenceEvidence> Evidence { get; }

    /// <summary>
    /// True when the item is an entry of a table of contents, recognised from tagged TOC/TOCI structure or from
    /// contents lines (title, dot leader or gap, page number). <see cref="Text"/> then holds the entry title.
    /// </summary>
    public bool IsContentsEntry { get; internal set; }

    /// <summary>Printed page number of a contents entry, such as "12" or "iv", when the entry shows one.</summary>
    public string? TargetPageLabel { get; internal set; }

    /// <summary>Link annotation over a contents entry's title, when the entry links to its target.</summary>
    public PdfLogicalLinkAnnotation? Link { get; internal set; }

    private static System.Collections.ObjectModel.ReadOnlyCollection<PdfLogicalTextRun> BuildRuns(
        IReadOnlyList<PdfLogicalTextBlock> lines,
        IReadOnlyList<string> lineTexts) {
        var result = new List<PdfLogicalTextRun>();
        for (int lineIndex = 0; lineIndex < lines.Count; lineIndex++) {
            string lineText = lineTexts[lineIndex];
            IReadOnlyList<PdfLogicalTextRun> lineRuns = SliceRuns(lines[lineIndex], lineText);
            if (lineText.Length == 0) continue;
            if (result.Count > 0) PdfLogicalInlineText.JoinRuns(result, PdfLogicalInlineText.GetJoin(lines[lineIndex - 1], lineTexts[lineIndex - 1], lines[lineIndex], lineText));
            if (lineRuns.Count == 0) {
                result.Add(new PdfLogicalTextRun(lineText, sourceSpan: null));
            } else {
                result.AddRange(lineRuns);
            }
        }
        return result.AsReadOnly();
    }

    private static IReadOnlyList<PdfLogicalTextRun> SliceRuns(PdfLogicalTextBlock line, string text) {
        if (string.IsNullOrEmpty(text)) {
            return Array.Empty<PdfLogicalTextRun>();
        }

        int start = line.Text.IndexOf(text, StringComparison.Ordinal);
        if (start < 0 || line.Runs.Count == 0) {
            return new[] { new PdfLogicalTextRun(text, sourceSpan: null) };
        }

        int end = start + text.Length;
        int cursor = 0;
        var result = new List<PdfLogicalTextRun>();
        for (int i = 0; i < line.Runs.Count && cursor < end; i++) {
            PdfLogicalTextRun run = line.Runs[i];
            int runStart = cursor;
            int runEnd = cursor + run.Text.Length;
            cursor = runEnd;
            int sliceStart = Math.Max(start, runStart);
            int sliceEnd = Math.Min(end, runEnd);
            if (sliceStart >= sliceEnd) {
                continue;
            }

            result.Add(new PdfLogicalTextRun(
                run.Text.Substring(sliceStart - runStart, sliceEnd - sliceStart),
                run.SourceSpan));
        }

        return result.Count == 0
            ? new[] { new PdfLogicalTextRun(text, sourceSpan: null) }
            : Array.AsReadOnly(result.ToArray());
    }
}

/// <summary>
/// Heuristic paragraph group built from nearby line-level text blocks.
/// </summary>
/// <remarks>Native page coordinates use default user-space units: one unit is /UserUnit physical points (1/72 inch each), defaulting to 1. Local text/font and matrix values retain their native coordinate spaces. Explicit visual projections use their documented coordinates.</remarks>
public sealed class PdfLogicalParagraph {
    private PdfLogicalParagraph(
        int pageNumber,
        string text,
        IReadOnlyList<PdfLogicalTextBlock> lines,
        double xStart,
        double xEnd,
        double yTop,
        double yBottom) {
        PageNumber = pageNumber;
        Text = text;
        Lines = lines;
        XStart = xStart;
        XEnd = xEnd;
        YTop = yTop;
        YBottom = yBottom;
    }

    /// <summary>One-based source page number.</summary>
    public int PageNumber { get; }

    /// <summary>Paragraph text with grouped lines joined by spaces.</summary>
    public string Text { get; }

    /// <summary>Line-level blocks that make up this paragraph.</summary>
    public IReadOnlyList<PdfLogicalTextBlock> Lines { get; }

    /// <summary>Leftmost X coordinate in page user-space units.</summary>
    public double XStart { get; }

    /// <summary>Rightmost X coordinate in page user-space units.</summary>
    public double XEnd { get; }

    /// <summary>Top baseline Y coordinate in page user-space units.</summary>
    public double YTop { get; }

    /// <summary>Bottom baseline Y coordinate in page user-space units.</summary>
    public double YBottom { get; }

    /// <summary>The tagged paragraph of the PDF that the lines belong to, when the tags name one.</summary>
    internal int? TaggedParagraph { get; set; }

    /// <summary>The paragraph is a note at the foot of the page, outside the text that runs on over the page.</summary>
    internal bool IsFootnote => Lines.Count > 0 && Lines[0].Kind == PdfLogicalElementKind.Footnote;

    internal static PdfLogicalParagraph From(int pageNumber, PdfStructuredParagraph paragraph, IReadOnlyList<PdfLogicalTextBlock> lines) {
        return new PdfLogicalParagraph(
            pageNumber,
            paragraph.Text,
            lines.ToArray(),
            paragraph.XStart,
            paragraph.XEnd,
            paragraph.YTop,
            paragraph.YBottom);
    }

    /// <summary>Groups lines. The paragraph keeps <paramref name="regionText"/> when its own text is the same.</summary>
    internal static PdfLogicalParagraph From(int pageNumber, IReadOnlyList<PdfLogicalTextBlock> lines, string? regionText = null) {
        Guard.NotNull(lines, nameof(lines));
        if (lines.Count == 0) throw new ArgumentException("At least one logical line is required.", nameof(lines));
        string text = PdfLogicalInlineText.JoinLines(lines, lines.Select(static line => line.Text).ToArray());
        return new PdfLogicalParagraph(
            pageNumber,
            string.Equals(text, regionText, StringComparison.Ordinal) ? regionText! : text,
            lines.ToArray(),
            lines.Min(static line => line.XStart),
            lines.Max(static line => line.XEnd),
            lines.Max(static line => line.BaselineY),
            lines.Min(static line => line.BaselineY));
    }

}

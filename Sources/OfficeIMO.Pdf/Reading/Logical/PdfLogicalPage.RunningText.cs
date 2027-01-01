namespace OfficeIMO.Pdf;

public sealed partial class PdfLogicalPage {
    private const double RunningTextPageShare = 0.25D;

    /// <summary>
    /// Returns the lines printed above and below the page body as running text: lines the read classified as a header
    /// or footer, and artifact-marked text the read left out. Artifact text between body lines, such as a watermark,
    /// is not returned.
    /// </summary>
    internal PdfLogicalRunningText GetRunningText() {
        var header = new List<PdfLogicalTextBlock>();
        var footer = new List<PdfLogicalTextBlock>();
        if (RotationDegrees != 0) return new PdfLogicalRunningText(header, footer, 0);
        double bodyTop = double.NegativeInfinity, bodyBottom = double.PositiveInfinity;
        foreach (PdfLogicalTextBlock block in TextBlocks) {
            if (block.Kind == PdfLogicalElementKind.Header) header.Add(block);
            else if (block.Kind == PdfLogicalElementKind.Footer) footer.Add(block);
            else {
                bodyTop = Math.Max(bodyTop, block.BaselineY);
                bodyBottom = Math.Min(bodyBottom, block.BaselineY);
            }
        }

        PdfPageBox? box = Geometry.EffectiveBox;
        double bottom = box?.Bottom ?? 0D;
        double height = box?.Height ?? Height;
        int artifactSpans = 0;
        foreach (TextLayoutEngine.TextLine line in GetLevelArtifactLines()) {
            string text = line.Text.Trim();
            if (text.Length == 0) continue;
            // Some producers mark only a part of the first or last line as an artifact; a lone bullet there belongs to the body.
            double sameLine = text.Count(char.IsLetter) >= 3 ? 1D : 0D;
            bool isHeader = line.Y > bodyTop - sameLine && line.Y >= bottom + height * (1D - RunningTextPageShare);
            if (!isHeader && !(line.Y < bodyBottom + sameLine && line.Y <= bottom + height * RunningTextPageShare)) continue;
            (isHeader ? header : footer).Add(new PdfLogicalTextBlock(PageNumber,
                isHeader ? PdfLogicalElementKind.Header : PdfLogicalElementKind.Footer,
                text, line.XStart, line.XEnd, line.Y, line.Spans.Max(static span => span.FontSize), line.Spans));
            artifactSpans += line.Spans.Count;
        }
        return new PdfLogicalRunningText(header, footer, artifactSpans);
    }

    /// <summary>
    /// Returns every level line of the artifact-marked text the read left out, such as the footer, the date and the
    /// number of a slide, for a converter that places text where the page shows it.
    /// </summary>
    internal IReadOnlyList<PdfLogicalTextBlock> GetOmittedArtifactLines() {
        if (RotationDegrees != 0) return Array.Empty<PdfLogicalTextBlock>();
        PdfPageBox? box = Geometry.EffectiveBox;
        double middle = (box?.Bottom ?? 0D) + (box?.Height ?? Height) / 2D;
        return GetLevelArtifactLines().Where(static line => !string.IsNullOrWhiteSpace(line.Text))
            .Select(line => CreateBlock(line, line.Y > middle ? PdfLogicalElementKind.Header : PdfLogicalElementKind.Footer))
            .Concat(GetTurnedArtifactText()).ToArray();
    }

    private HashSet<double>? _undecodedText;
    private readonly PdfReadCache<HashSet<double>> _unmappedText = new();
    private Func<CancellationToken, HashSet<double>>? _unmappedTextSource;

    /// <summary>The painting orders of visible text that the page leaves out because its font tells none of the characters.</summary>
    /// <remarks>Only editable converters need it, so it reparses the page on first use.</remarks>
    internal IReadOnlyCollection<double> UnmappedTextPaintOrders => _unmappedText.GetOrCreate(this, static (page, token) => {
        HashSet<double> orders = page._unmappedTextSource?.Invoke(token) ?? new HashSet<double>();
        page._unmappedTextSource = null;
        return orders;
    });

    /// <summary>
    /// Whether <paramref name="span"/> belongs to text that was painted in one go and for which the font doesn't tell more than
    /// a fifth of the characters. A picture says more than the marks in their place.
    /// </summary>
    internal bool IsUndecodedText(PdfTextSpan span) => (_undecodedText ??= new HashSet<double>(TextBlocks.SelectMany(static block => block.Spans).Distinct()
        .GroupBy(static source => source.PaintOrder)
        .Where(static painted => painted.Sum(static source => source.Text.Count(static character => character == '\uFFFD')) * 5 > painted.Sum(static source => source.Text.Length))
        .Select(static painted => painted.Key))).Contains(span.PaintOrder);

    // Notes that run up or down the margin.
    private IEnumerable<PdfLogicalTextBlock> GetTurnedArtifactText() {
        foreach (PdfTextSpan source in OmittedArtifactTextSpans) {
            if (Math.Abs(source.RotationDegrees) <= 0.5D || string.IsNullOrWhiteSpace(source.Text) || !source.IsCompletelyWithinPageBoundary(this)) continue;
            PdfTextSpan span = source.WithPageFontSize();
            PdfTextSpanBounds bounds = PdfTextSpanGeometry.GetAxisAlignedBounds(span);
            PdfVisualBounds visual = TransformBoundsToVisual(bounds.Left, bounds.Bottom, bounds.Right, bounds.Top);
            yield return new PdfLogicalTextBlock(PageNumber, PdfLogicalElementKind.Footer, span.Text.Trim(), bounds.Left, bounds.Right, span.Y, span.FontSize, new[] { span },
                visualBounds: new PdfLogicalVisualBounds(visual.Left, visual.Top, visual.Right, visual.Bottom));
        }
    }

    // Printer's notes outside the crop box are not part of the page.
    private IEnumerable<TextLayoutEngine.TextLine> GetLevelArtifactLines() {
        PdfPageBox? box = Geometry.EffectiveBox;
        double left = box?.Left ?? 0D, bottom = box?.Bottom ?? 0D, width = box?.Width ?? Width, height = box?.Height ?? Height;
        PdfTextSpan[] level = OmittedArtifactTextSpans.Select(static span => span.WithPageFontSize()).Where(span => Math.Abs(span.RotationDegrees) <= 0.5D &&
            span.Y >= bottom && span.Y <= bottom + height && span.X + Math.Max(span.FontSize, span.Advance) >= left && span.X <= left + width).ToArray();
        return TextLayoutEngine.BuildLines(level).SelectMany(static line => SplitAtWideGaps(line, 4D));
    }

    private PdfLogicalTextBlock CreateBlock(TextLayoutEngine.TextLine line, PdfLogicalElementKind kind) =>
        new PdfLogicalTextBlock(PageNumber, kind, line.Text.Trim(), line.XStart, line.XEnd, line.Y, line.Spans.Max(static span => span.FontSize), line.Spans);

    /// <summary>
    /// Splits a level line where its text leaves a gap of at least <paramref name="gapInEms"/>, for a converter that places
    /// each piece on its own. Returns the block itself when it has no such gap.
    /// </summary>
    internal IReadOnlyList<PdfLogicalTextBlock> SplitAtWideGaps(PdfLogicalTextBlock block, double gapInEms) =>
        SplitAtGaps(block, (end, span) => span.X - end > span.FontSize * gapInEms);

    /// <summary>
    /// Splits a level line where <paramref name="isGap"/> says so for the end of the text before and the next span.
    /// Returns the block itself when it has no such gap.
    /// </summary>
    internal IReadOnlyList<PdfLogicalTextBlock> SplitAtGaps(PdfLogicalTextBlock block, Func<double, PdfTextSpan, bool> isGap) {
        if (block.Spans.Count < 2 || block.Spans.Any(static span => Math.Abs(span.RotationDegrees) > 0.5D)) return new[] { block };
        var line = new TextLayoutEngine.TextLine(block.BaselineY, block.XStart, block.XEnd, block.Text, block.Spans.ToList());
        TextLayoutEngine.TextLine[] pieces = SplitAtGaps(line, isGap).ToArray();
        return pieces.Length < 2 ? new[] { block } : pieces.Select(piece => CreateBlock(piece, block.Kind)).ToArray();
    }

    /// <summary>Returns a level line with only the text that <paramref name="includes"/> accepts, or the block itself when that leaves no single line.</summary>
    internal PdfLogicalTextBlock SelectSpans(PdfLogicalTextBlock block, Func<PdfTextSpan, bool> includes) {
        PdfTextSpan[] spans = block.Spans.Where(span => !string.IsNullOrWhiteSpace(span.Text) && includes(span)).ToArray();
        return TextLayoutEngine.BuildLines(spans).ToArray() is { Length: 1 } lines ? CreateBlock(lines[0], block.Kind) : block;
    }

    /// <summary>The text at the left, in the middle and at the right of a header row are pieces of their own.</summary>
    private static IEnumerable<TextLayoutEngine.TextLine> SplitAtWideGaps(TextLayoutEngine.TextLine line, double gapInEms) =>
        SplitAtGaps(line, (end, span) => span.X - end > span.FontSize * gapInEms);

    private static IEnumerable<TextLayoutEngine.TextLine> SplitAtGaps(TextLayoutEngine.TextLine line, Func<double, PdfTextSpan, bool> isGap) {
        PdfTextSpan[] spans = line.Spans.Where(static span => !string.IsNullOrWhiteSpace(span.Text)).OrderBy(static span => span.X).ToArray();
        var pieces = new List<List<PdfTextSpan>>();
        double end = double.NegativeInfinity;
        foreach (PdfTextSpan span in spans) {
            if (pieces.Count == 0 || isGap(end, span)) pieces.Add(new List<PdfTextSpan>());
            pieces[pieces.Count - 1].Add(span);
            end = Math.Max(end, span.X + Math.Max(0D, span.Advance));
        }
        return pieces.Count < 2 ? new[] { line } : pieces.SelectMany(static piece => TextLayoutEngine.BuildLines(piece));
    }
}

/// <summary>Running header and footer lines of one page, in no particular order.</summary>
internal sealed class PdfLogicalRunningText {
    internal PdfLogicalRunningText(List<PdfLogicalTextBlock> header, List<PdfLogicalTextBlock> footer, int artifactSpanCount) {
        Header = header;
        Footer = footer;
        ArtifactSpanCount = artifactSpanCount;
    }

    internal List<PdfLogicalTextBlock> Header { get; }
    internal List<PdfLogicalTextBlock> Footer { get; }
    /// <summary>Number of artifact-marked spans among the lines.</summary>
    internal int ArtifactSpanCount { get; }
    internal bool IsEmpty => Header.Count == 0 && Footer.Count == 0;
}

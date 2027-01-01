namespace OfficeIMO.Pdf;

/// <summary>Semantic content categories ordered for editable and review-surface reconstruction.</summary>
public enum PdfLogicalReadingOrderKind {
    /// <summary>Line-level text not otherwise consumed by a semantic projection.</summary>
    TextBlock,
    /// <summary>Heading inferred from a logical text block.</summary>
    Heading,
    /// <summary>Paragraph inferred from one or more logical text blocks.</summary>
    Paragraph,
    /// <summary>List item inferred from a logical text block.</summary>
    ListItem,
    /// <summary>Detected logical table.</summary>
    Table,
    /// <summary>Placed image resource.</summary>
    Image,
    /// <summary>Link annotation.</summary>
    Link,
    /// <summary>AcroForm widget annotation.</summary>
    FormWidget
}

/// <summary>Controls which logical page content participates in shared reading-order analysis.</summary>
internal enum PdfLogicalReadingOrderScope {
    /// <summary>Orders the semantic body while excluding classified running headers and footers.</summary>
    SemanticBody,
    /// <summary>Orders all page content, including classified running headers and footers.</summary>
    PageContent
}

/// <summary>
/// One logical page item in crop-, rotation-, and column-aware reading order.
/// </summary>
/// <remarks>Native page coordinates use default user-space units: one unit is /UserUnit physical points (1/72 inch each), defaulting to 1. Local text/font and matrix values retain their native coordinate spaces. Explicit visual projections use their documented coordinates.</remarks>
public sealed class PdfLogicalReadingOrderItem {
    internal PdfLogicalReadingOrderItem(
        PdfLogicalReadingOrderKind kind,
        int sourceIndex,
        int placementIndex,
        int orderIndex,
        int columnIndex,
        bool spansColumns,
        bool hasGeometry,
        bool isClipped,
        double left,
        double top,
        double right,
        double bottom,
        double confidence,
        IReadOnlyList<PdfInferenceEvidence> evidence) {
        Kind = kind;
        SourceIndex = sourceIndex;
        PlacementIndex = placementIndex;
        OrderIndex = orderIndex;
        ColumnIndex = columnIndex;
        SpansColumns = spansColumns;
        HasGeometry = hasGeometry;
        IsClipped = isClipped;
        Left = left;
        Top = top;
        Right = right;
        Bottom = bottom;
        Confidence = PdfInference.Clamp(confidence);
        Evidence = evidence;
    }

    /// <summary>Semantic source collection containing the item.</summary>
    public PdfLogicalReadingOrderKind Kind { get; }

    /// <summary>Zero-based index in the matching logical page collection.</summary>
    public int SourceIndex { get; }

    /// <summary>Zero-based image placement index, or -1 when the item is not a placed image.</summary>
    public int PlacementIndex { get; }

    /// <summary>Zero-based position in inferred reading order.</summary>
    public int OrderIndex { get; }

    /// <summary>Zero-based inferred column within the current page band.</summary>
    public int ColumnIndex { get; }

    /// <summary>True when the item is wide enough to divide column bands.</summary>
    public bool SpansColumns { get; }

    /// <summary>True when usable source geometry was available.</summary>
    public bool HasGeometry { get; }

    /// <summary>True when source geometry extended beyond the visible crop boundary.</summary>
    public bool IsClipped { get; }

    /// <summary>Left edge in top-left visual page coordinates.</summary>
    public double Left { get; }

    /// <summary>Top edge in top-left visual page coordinates.</summary>
    public double Top { get; }

    /// <summary>Right edge in top-left visual page coordinates.</summary>
    public double Right { get; }

    /// <summary>Bottom edge in top-left visual page coordinates.</summary>
    public double Bottom { get; }

    /// <summary>Normalized inference confidence from 0 to 1.</summary>
    public double Confidence { get; }

    /// <summary>Stable evidence supporting the inferred position.</summary>
    public IReadOnlyList<PdfInferenceEvidence> Evidence { get; }
}

/// <summary>Shared logical reading-order analysis for reverse-conversion adapters.</summary>
internal static partial class PdfLogicalReadingOrderAnalysis {
    // Every item of a page rests on a few of the same reasons, which nothing compares by identity.
    private static readonly PdfInferenceEvidence s_visibleGeometry = new("reading-order-visible-geometry",
        "The item was ordered from visible page geometry.", 0.8D);
    private static readonly PdfInferenceEvidence s_sourceSequence = new("reading-order-source-sequence-fallback",
        "The item has no placement geometry and retains source sequence after positioned content.", -0.2D);
    private static readonly PdfInferenceEvidence s_spanningBand = new("reading-order-spanning-band",
        "The item spans the page column band.", 0.7D);
    private static readonly PdfInferenceEvidence[] s_canonicalOrder = {
        new PdfInferenceEvidence("reading-order-canonical-understanding",
            "The item's position is owned by the canonical PDF understanding pipeline.", 0.9D)
    };

    private const double SpanningWidthRatio = 0.62D;

    /// <summary>
    /// Orders semantic page items using visible crop geometry, page rotation, spanning bands, and columns.
    /// </summary>
    public static IReadOnlyList<PdfLogicalReadingOrderItem> Analyze(PdfLogicalPage page) =>
        Analyze(page, PdfLogicalReadingOrderScope.SemanticBody);

    /// <summary>
    /// Orders logical page items using visible crop geometry, page rotation, spanning bands, and columns.
    /// </summary>
    /// <param name="page">Logical page to analyze.</param>
    /// <param name="scope">Whether to return semantic body content or all page content.</param>
    public static IReadOnlyList<PdfLogicalReadingOrderItem> Analyze(
        PdfLogicalPage page,
        PdfLogicalReadingOrderScope scope) {
        Guard.NotNull(page, nameof(page));
        if (scope is not (PdfLogicalReadingOrderScope.SemanticBody or PdfLogicalReadingOrderScope.PageContent)) {
            throw new ArgumentOutOfRangeException(nameof(scope), scope, "Unsupported logical reading-order scope.");
        }
        // The read operation detaches its token and work counter before returning
        // the lazy page model. Give every explicit projection its own bounded work.
        var projectionBudget = new PdfUnderstandingWorkBudget(page.Analysis.MaxWorkUnitsPerPage, System.Threading.CancellationToken.None);
        Action<long> consumeWork = units => {
            page.Analysis.CancellationCheck?.Invoke();
            projectionBudget.Consume(units);
        };
        Action? cancellationCheck = page.Analysis.CancellationCheck;
        cancellationCheck?.Invoke();
        var candidates = BuildCandidates(page, scope, consumeWork, cancellationCheck);
        if (candidates.Count == 0) return Array.Empty<PdfLogicalReadingOrderItem>();

        (double pageWidth, double pageHeight) = page.GetVisualPageSize();
        var positioned = candidates.Where(static item => item.HasGeometry).ToArray();
        var unpositioned = candidates.Where(static item => !item.HasGeometry).OrderBy(static item => item.Sequence).ToArray();
        double[] pageColumnAnchors = FindRepeatedColumnAnchors(
            positioned.Where(item => item.Right - item.Left < Math.Max(1D, pageWidth) * SpanningWidthRatio),
            pageWidth,
            consumeWork,
            cancellationCheck);
        Candidate[] spanning = positioned
            .Where(item => CanDivideBands(item, pageWidth, pageHeight) &&
                (item.Right - item.Left >= Math.Max(1D, pageWidth) * SpanningWidthRatio ||
                item.Kind != PdfLogicalReadingOrderKind.Image && IsCenteredBandDivider(item, pageColumnAnchors, pageWidth)))
            .OrderBy(static item => item.Top)
            .ThenBy(static item => item.Left)
            .ToArray();
        Candidate[] positionedByTop = positioned.OrderBy(static item => item.Top).ToArray();
        int nextPositionedIndex = 0;
        var ordered = new List<Candidate>(candidates.Count);
        var consumed = new HashSet<Candidate>();
        double bandTop = 0D;
        for (int index = 0; index < spanning.Length; index++) {
            cancellationCheck?.Invoke();
            Candidate divider = spanning[index];
            var band = new List<Candidate>();
            while (nextPositionedIndex < positionedByTop.Length &&
                   positionedByTop[nextPositionedIndex].Top < divider.Top) {
                Candidate item = positionedByTop[nextPositionedIndex++];
                consumeWork(1);
                if (item.Top >= bandTop && !consumed.Contains(item)) band.Add(item);
            }
            AddBand(band, ordered, consumed);
            divider.SpansColumns = true;
            divider.ColumnIndex = 0;
            if (consumed.Add(divider)) ordered.Add(divider);
            bandTop = Math.Max(bandTop, divider.Bottom);
        }
        var finalBand = new List<Candidate>();
        while (nextPositionedIndex < positionedByTop.Length) {
            Candidate item = positionedByTop[nextPositionedIndex++];
            consumeWork(1);
            if (item.Top >= bandTop && !consumed.Contains(item)) finalBand.Add(item);
        }
        AddBand(finalBand, ordered, consumed);
        // Overlapping content can fall inside a wide table or visual band without being
        // represented by that semantic projection. Merge those candidates back at their
        // visual position instead of appending them after lower-page content.
        foreach (Candidate item in positioned
            .Where(item => !consumed.Contains(item))
            .OrderBy(static item => item.Top)
            .ThenBy(static item => item.Left)
            .ThenBy(static item => item.Sequence)) {
            item.ColumnIndex = 0;
            // FindIndex and List.Insert each traverse or shift the current result.
            consumeWork(Math.Max(1, ordered.Count));
            int insertionIndex = ordered.FindIndex(existing =>
                existing.Top > item.Top ||
                existing.Top == item.Top && existing.Left > item.Left ||
                existing.Top == item.Top && existing.Left == item.Left && existing.Sequence > item.Sequence);
            if (insertionIndex < 0) ordered.Add(item);
            else ordered.Insert(insertionIndex, item);
            consumed.Add(item);
        }
        ordered.AddRange(unpositioned);

        var result = new PdfLogicalReadingOrderItem[ordered.Count];
        PdfInferenceEvidence? columnEvidence = null;
        int columnEvidenceIndex = 0;
        for (int index = 0; index < ordered.Count; index++) {
            Candidate item = ordered[index];
            if (!item.SpansColumns && (columnEvidence is null || columnEvidenceIndex != item.ColumnIndex)) {
                columnEvidenceIndex = item.ColumnIndex;
                columnEvidence = new PdfInferenceEvidence("reading-order-column-band",
                    "The item was assigned to column " + item.ColumnIndex.ToString(System.Globalization.CultureInfo.InvariantCulture) + ".", 0.6D);
            }
            double confidence = item.HasGeometry ? 0.9D : 0.45D;
            if (item.IsClipped) confidence -= 0.2D;
            if (page.RotationDegrees != 0) confidence -= 0.03D;
            var evidence = new List<PdfInferenceEvidence>(2) {
                item.HasGeometry ? s_visibleGeometry : s_sourceSequence,
                item.SpansColumns ? s_spanningBand : columnEvidence!
            };
            if (page.RotationDegrees != 0) {
                evidence.Add(new PdfInferenceEvidence("reading-order-page-rotation", "Geometry was normalized through the page's " + page.RotationDegrees.ToString(System.Globalization.CultureInfo.InvariantCulture) + " degree rotation.", 0.7D));
            }
            if (item.IsClipped) {
                evidence.Add(new PdfInferenceEvidence("reading-order-crop-clipped", "Source geometry was clipped to the visible crop boundary.", -0.4D));
            }
            result[index] = new PdfLogicalReadingOrderItem(
                item.Kind, item.SourceIndex, item.PlacementIndex, index, item.ColumnIndex, item.SpansColumns,
                item.HasGeometry, item.IsClipped, item.Left, item.Top, item.Right, item.Bottom,
                confidence, evidence.AsReadOnly());
        }
        return ApplyCanonicalOrder(page, result, consumeWork, cancellationCheck);

        void AddBand(IEnumerable<Candidate> source, List<Candidate> destination, HashSet<Candidate> seen) {
            Candidate[] band = source.OrderBy(static item => item.Left).ThenBy(static item => item.Top).ToArray();
            if (band.Length == 0) return;
            double[] anchors = FindRepeatedColumnAnchors(
                band,
                pageWidth,
                consumeWork,
                cancellationCheck);
            if (anchors.Length < 2) {
                foreach (Candidate item in band.OrderBy(static item => item.Top).ThenBy(static item => item.Left).ThenBy(static item => item.Sequence)) {
                    item.ColumnIndex = 0;
                    if (seen.Add(item)) destination.Add(item);
                }
                return;
            }
            var columns = anchors.Select(static _ => new List<Candidate>()).ToArray();
            for (int itemIndex = 0; itemIndex < band.Length; itemIndex++) {
                Candidate item = band[itemIndex];
                int nearestIndex = 0;
                double nearestDistance = double.MaxValue;
                for (int anchorIndex = 0; anchorIndex < anchors.Length; anchorIndex++) {
                    double distance = Math.Abs(anchors[anchorIndex] - item.Left);
                    if (distance < nearestDistance) {
                        nearestDistance = distance;
                        nearestIndex = anchorIndex;
                    }
                }
                columns[nearestIndex].Add(item);
            }
            for (int columnIndex = 0; columnIndex < columns.Length; columnIndex++) {
                foreach (Candidate item in columns[columnIndex].OrderBy(static item => item.Top).ThenBy(static item => item.Left).ThenBy(static item => item.Sequence)) {
                    item.ColumnIndex = columnIndex;
                    if (seen.Add(item)) destination.Add(item);
                }
            }
        }
    }

    private static IReadOnlyList<PdfLogicalReadingOrderItem> ApplyCanonicalOrder(
        PdfLogicalPage page,
        PdfLogicalReadingOrderItem[] items,
        Action<long> consumeWork,
        Action? cancellationCheck) {
        if (page.Analysis.ReadingOrder.Count == 0 ||
            items.Length < 2) return items;

        CanonicalLineIndex canonicalLines = IndexCanonicalLines(page.Analysis.ReadingOrder, consumeWork, cancellationCheck);
        var ranked = new CanonicalRank[items.Length];
        var matchedIndexes = new List<int>();
        for (int index = 0; index < items.Length; index++) {
            cancellationCheck?.Invoke();
            consumeWork(1);
            bool matched = TryGetCanonicalPosition(page, items[index], canonicalLines, consumeWork, out long position);
            ranked[index] = new CanonicalRank(items[index], index, matched, matched ? position : 0D);
            if (matched) matchedIndexes.Add(index);
        }
        if (matchedIndexes.Count == 0) return items;

        var nextMatchedIndexes = new int[ranked.Length];
        int nextMatchedIndex = -1;
        for (int index = ranked.Length - 1; index >= 0; index--) {
            nextMatchedIndexes[index] = nextMatchedIndex;
            if (ranked[index].Matched) nextMatchedIndex = index;
        }
        int previousMatchedIndex = -1;
        for (int index = 0; index < ranked.Length; index++) {
            if (ranked[index].Matched) { previousMatchedIndex = index; continue; }
            int previous = previousMatchedIndex;
            int next = nextMatchedIndexes[index];

            double position;
            if (previous >= 0 && next >= 0 && ranked[previous].Position < ranked[next].Position) {
                double fraction = (double)(index - previous) / (next - previous);
                position = ranked[previous].Position + ((ranked[next].Position - ranked[previous].Position) * fraction);
            } else if (previous >= 0) {
                position = ranked[previous].Position + 50_000D + (index - previous);
            } else if (next >= 0) {
                position = ranked[next].Position - 50_000D - (next - index);
            } else {
                position = items[index].OrderIndex;
            }
            ranked[index] = ranked[index].WithPosition(position);
        }

        var imageBands = new int[items.Length];
        int imageBand = 0;
        for (int index = 0; index < items.Length; index++) {
            bool divider = items[index].SpansColumns && items[index].Kind == PdfLogicalReadingOrderKind.Image;
            if (divider) imageBand++;
            imageBands[index] = imageBand;
            if (divider) imageBand++;
        }
        CanonicalRank[] ordered = ranked
            .OrderBy(value => imageBands[value.OriginalIndex])
            .ThenBy(static value => value.Position)
            .ThenBy(static value => value.OriginalIndex)
            .ToArray();
        var result = new PdfLogicalReadingOrderItem[ordered.Length];
        for (int index = 0; index < ordered.Length; index++) {
            PdfLogicalReadingOrderItem item = ordered[index].Item;
            IReadOnlyList<PdfInferenceEvidence> evidence = item.Evidence;
            if (ordered[index].Matched) {
                evidence = item.Evidence.Concat(s_canonicalOrder).ToArray();
            }
            result[index] = new PdfLogicalReadingOrderItem(
                item.Kind,
                item.SourceIndex,
                item.PlacementIndex,
                index,
                item.ColumnIndex,
                item.SpansColumns,
                item.HasGeometry,
                item.IsClipped,
                item.Left,
                item.Top,
                item.Right,
                item.Bottom,
                item.Confidence,
                evidence);
        }
        return Array.AsReadOnly(result);
    }

    private static bool TryGetCanonicalPosition(
        PdfLogicalPage page,
        PdfLogicalReadingOrderItem item,
        CanonicalLineIndex canonicalLines,
        Action<long> consumeWork,
        out long position) {
        position = 0L;
        IReadOnlyList<PdfLogicalTextBlock>? lines = item.Kind switch {
            PdfLogicalReadingOrderKind.TextBlock => new[] { page.TextBlocks[item.SourceIndex] },
            PdfLogicalReadingOrderKind.Heading => page.Headings[item.SourceIndex].Lines,
            PdfLogicalReadingOrderKind.Paragraph => page.Paragraphs[item.SourceIndex].Lines,
            PdfLogicalReadingOrderKind.ListItem => page.ListItems[item.SourceIndex].Lines,
            _ => null
        };
        IEnumerable<(string Text, double BaselineY, double XStart)> positions = item.Kind == PdfLogicalReadingOrderKind.Table
            ? page.Tables[item.SourceIndex].SourceLines.Select(static line => (line.Text, line.BaselineY, line.XStart))
            : (lines ?? Array.Empty<PdfLogicalTextBlock>()).Select(static line => (line.Text, line.BaselineY, line.XStart));

        long best = long.MaxValue;
        foreach (var block in positions) {
            if (!canonicalLines.TryGetTextId(block.Text, out int text)) continue;
            long baselineBucket = GetCanonicalBucket(block.BaselineY, 0.25D);
            long xBucket = GetCanonicalBucket(block.XStart, 0.5D);
            for (long baselineOffset = -1; baselineOffset <= 1; baselineOffset++) {
                for (long xOffset = -1; xOffset <= 1; xOffset++) {
                    if (!canonicalLines.Positions.TryGetValue(
                            (baselineBucket + baselineOffset, xBucket + xOffset, text),
                            out List<CanonicalLinePosition>? candidates)) continue;
                    for (int candidateIndex = 0; candidateIndex < candidates.Count; candidateIndex++) {
                        consumeWork(1);
                        CanonicalLinePosition candidate = candidates[candidateIndex];
                        if (Math.Abs(candidate.BaselineY - block.BaselineY) > 0.25D ||
                            Math.Abs(candidate.XStart - block.XStart) > 0.5D) continue;
                        best = Math.Min(best, candidate.Position);
                        break;
                    }
                }
            }
        }
        if (best == long.MaxValue) return false;
        position = best;
        return true;
    }

    private static CanonicalLineIndex IndexCanonicalLines(IReadOnlyList<PdfUnderstandingRegion> regions, Action<long> consumeWork,
            Action? cancellationCheck) {
        var index = new CanonicalLineIndex();
        for (int regionIndex = 0; regionIndex < regions.Count; regionIndex++) {
            IReadOnlyList<PdfUnderstandingLine> lines = regions[regionIndex].Lines;
            for (int lineIndex = 0; lineIndex < lines.Count; lineIndex++) {
                consumeWork(1);
                if ((lineIndex & 255) == 0) cancellationCheck?.Invoke();
                PdfUnderstandingLine line = lines[lineIndex];
                var key = (
                    GetCanonicalBucket(line.BaselineY, 0.25D),
                    GetCanonicalBucket(line.XStart, 0.5D),
                    index.AddText(line.Text));
                if (!index.Positions.TryGetValue(key, out List<CanonicalLinePosition>? positions)) {
                    positions = new List<CanonicalLinePosition>();
                    index.Positions.Add(key, positions);
                }
                positions.Add(new CanonicalLinePosition(
                    line.BaselineY,
                    line.XStart,
                    checked((long)regionIndex * 100_000L + lineIndex)));
            }
        }
        return index;
    }

    /// <summary>
    /// Lines by place and text. Texts with the same signature share a number, so a lookup compares numbers, and the text
    /// of a line that was indexed as written needs no signature of its own.
    /// </summary>
    private sealed class CanonicalLineIndex {
        private readonly Dictionary<string, int> _textIds = new(StringComparer.Ordinal);
        private readonly Dictionary<string, int> _signatureIds = new(StringComparer.Ordinal);

        internal Dictionary<(long BaselineBucket, long XBucket, int Text), List<CanonicalLinePosition>> Positions { get; } = new();

        internal int AddText(string text) {
            if (_textIds.TryGetValue(text, out int id)) return id;
            string signature = PdfTextSimilarity.NormalizeSignature(text);
            if (!_signatureIds.TryGetValue(signature, out id)) _signatureIds.Add(signature, id = _signatureIds.Count);
            _textIds.Add(text, id);
            return id;
        }

        internal bool TryGetTextId(string text, out int id) =>
            _textIds.TryGetValue(text, out id) || _signatureIds.TryGetValue(PdfTextSimilarity.NormalizeSignature(text), out id);
    }

    private static long GetCanonicalBucket(double value, double width) {
        if (double.IsNaN(value)) return 0L;
        double bucket = Math.Floor(value / width);
        if (bucket <= long.MinValue) return long.MinValue + 1;
        if (bucket >= long.MaxValue) return long.MaxValue - 1;
        return (long)bucket;
    }

    private readonly struct CanonicalLinePosition {
        internal CanonicalLinePosition(double baselineY, double xStart, long position) {
            BaselineY = baselineY;
            XStart = xStart;
            Position = position;
        }

        internal double BaselineY { get; }
        internal double XStart { get; }
        internal long Position { get; }
    }

    private readonly struct CanonicalRank {
        internal CanonicalRank(PdfLogicalReadingOrderItem item, int originalIndex, bool matched, double position) {
            Item = item;
            OriginalIndex = originalIndex;
            Matched = matched;
            Position = position;
        }

        internal PdfLogicalReadingOrderItem Item { get; }
        internal int OriginalIndex { get; }
        internal bool Matched { get; }
        internal double Position { get; }
        internal CanonicalRank WithPosition(double position) => new CanonicalRank(Item, OriginalIndex, Matched, position);
    }

    private static List<Candidate> BuildCandidates(
        PdfLogicalPage page,
        PdfLogicalReadingOrderScope scope,
        Action<long>? consumeWork,
        Action? cancellationCheck) {
        var result = new List<Candidate>();
        var representedTextBlocks = new HashSet<PdfLogicalTextBlock>();
        var listOwnedTextBlocks = new HashSet<PdfLogicalTextBlock>();
        for (int index = 0; index < page.ListItems.Count; index++) {
            if (!page.ListItems[index].CanProjectAsList) continue;
            foreach (PdfLogicalTextBlock line in page.ListItems[index].Lines) listOwnedTextBlocks.Add(line);
        }
        var tableBounds = new PdfVisualBounds?[page.Tables.Count];
        var tableTexts = new string[page.Tables.Count];
        for (int tableIndex = 0; tableIndex < page.Tables.Count; tableIndex++) {
            cancellationCheck?.Invoke();
            PdfLogicalTable table = page.Tables[tableIndex];
            consumeWork?.Invoke(Math.Max(1, table.Columns.Count));
            if (TryGetVisualBounds(page, table, out PdfVisualBounds bounds)) tableBounds[tableIndex] = bounds;
            tableTexts[tableIndex] = NormalizeTableProjectionText(string.Join(" ", table.Rows.SelectMany(static row => row)), consumeWork);
        }
        for (int index = 0; index < page.Headings.Count; index++) {
            foreach (PdfLogicalTextBlock line in page.Headings[index].Lines) representedTextBlocks.Add(line);
        }
        for (int index = 0; index < page.Paragraphs.Count; index++) {
            foreach (PdfLogicalTextBlock line in page.Paragraphs[index].Lines) representedTextBlocks.Add(line);
        }
        for (int index = 0; index < page.ListItems.Count; index++) {
            if (!page.ListItems[index].CanProjectAsList) continue;
            foreach (PdfLogicalTextBlock line in page.ListItems[index].Lines) representedTextBlocks.Add(line);
        }
        for (int blockIndex = 0; blockIndex < page.TextBlocks.Count; blockIndex++) {
            PdfLogicalTextBlock block = page.TextBlocks[blockIndex];
            cancellationCheck?.Invoke();
            if (block.IsTableContent) representedTextBlocks.Add(block);
        }
        int sequence = 0;
        for (int index = 0; index < page.TextBlocks.Count; index++) {
            PdfLogicalTextBlock block = page.TextBlocks[index];
            if (scope == PdfLogicalReadingOrderScope.SemanticBody &&
                block.Kind is (PdfLogicalElementKind.Header or PdfLogicalElementKind.Footer)) continue;
            if (!representedTextBlocks.Contains(block)) AddText(PdfLogicalReadingOrderKind.TextBlock, index, new[] { block });
        }
        for (int index = 0; index < page.Headings.Count; index++) AddText(PdfLogicalReadingOrderKind.Heading, index, page.Headings[index].Lines);
        for (int index = 0; index < page.Paragraphs.Count; index++) {
            IReadOnlyList<PdfLogicalTextBlock> lines = page.Paragraphs[index].Lines;
            if (!lines.All(listOwnedTextBlocks.Contains) &&
                !IsParagraphRepresentedByTable(page, lines, tableBounds, tableTexts, consumeWork)) {
                AddText(PdfLogicalReadingOrderKind.Paragraph, index, lines);
            }
        }
        for (int index = 0; index < page.ListItems.Count; index++) {
            if (page.ListItems[index].CanProjectAsList) AddText(PdfLogicalReadingOrderKind.ListItem, index, page.ListItems[index].Lines);
        }
        for (int index = 0; index < page.Tables.Count; index++) {
            cancellationCheck?.Invoke();
            if (tableBounds[index] is PdfVisualBounds bounds) {
                AddVisual(PdfLogicalReadingOrderKind.Table, index, -1, bounds.Left, bounds.Top, bounds.Right, bounds.Bottom);
            } else {
                AddMissing(PdfLogicalReadingOrderKind.Table, index, -1);
            }
        }
        for (int index = 0; index < page.Images.Count; index++) {
            PdfLogicalImage image = page.Images[index];
            if (image.Placements.Count == 0) AddMissing(PdfLogicalReadingOrderKind.Image, index, -1);
            for (int placementIndex = 0; placementIndex < image.Placements.Count; placementIndex++) {
                PdfImagePlacement placement = image.Placements[placementIndex];
                // A clip that cuts into the image leaves only part of it visible; order the figure by that part. The
                // geometry comes from the matrix and clip only, so text extraction never touches image payloads.
                (double x, double y, double width, double height) = PdfImagePlacementImportPolicy.GetVisibleGeometry(page, image, placement);
                Add(PdfLogicalReadingOrderKind.Image, index, placementIndex, x, y, x + width, y + height);
            }
        }
        for (int index = 0; index < page.Links.Count; index++) {
            PdfLogicalLinkAnnotation link = page.Links[index];
            Add(PdfLogicalReadingOrderKind.Link, index, -1, link.X1, link.Y1, link.X2, link.Y2);
        }
        for (int index = 0; index < page.FormWidgets.Count; index++) {
            PdfLogicalFormWidget widget = page.FormWidgets[index];
            Add(PdfLogicalReadingOrderKind.FormWidget, index, -1, widget.X1, widget.Y1, widget.X2, widget.Y2);
        }
        return result;

        void AddText(PdfLogicalReadingOrderKind kind, int sourceIndex, IReadOnlyList<PdfLogicalTextBlock> lines) {
            // Semantic text projections can retain source lines already consumed by a table.
            if (lines.Count > 0 && lines.All(static line => line.IsTableContent)) return;
            if (lines.Count == 0) { AddMissing(kind, sourceIndex, -1); return; }
            PdfLogicalVisualBounds[] directBounds = lines.Select(static line => line.VisualBounds).Where(static bounds => bounds is not null).Cast<PdfLogicalVisualBounds>().ToArray();
            if (directBounds.Length == lines.Count) {
                AddVisual(
                    kind,
                    sourceIndex,
                    -1,
                    directBounds.Min(static bounds => bounds.Left),
                    directBounds.Min(static bounds => bounds.Top),
                    directBounds.Max(static bounds => bounds.Right),
                    directBounds.Max(static bounds => bounds.Bottom));
                return;
            }
            double left = double.MaxValue;
            double right = double.MinValue;
            double bottom = double.MaxValue;
            double top = double.MinValue;
            for (int lineIndex = 0; lineIndex < lines.Count; lineIndex++) {
                PdfLogicalTextBlock line = lines[lineIndex];
                left = Math.Min(left, line.XStart);
                right = Math.Max(right, line.XEnd);
                bottom = Math.Min(bottom, line.BaselineY - Math.Max(1D, line.FontSize * 0.25D));
                top = Math.Max(top, line.BaselineY + Math.Max(1D, line.FontSize));
            }
            Add(kind, sourceIndex, -1, left, bottom, right, top);
        }

        void AddVisual(PdfLogicalReadingOrderKind kind, int sourceIndex, int placementIndex, double left, double top, double right, double bottom) {
            (double width, double height) = page.GetVisualPageSize();
            double clippedLeft = Math.Max(0D, Math.Min(width, left));
            double clippedTop = Math.Max(0D, Math.Min(height, top));
            double clippedRight = Math.Max(0D, Math.Min(width, right));
            double clippedBottom = Math.Max(0D, Math.Min(height, bottom));
            if (clippedRight <= clippedLeft || clippedBottom <= clippedTop) {
                AddMissing(kind, sourceIndex, placementIndex);
                return;
            }
            bool clipped = Math.Abs(clippedLeft - left) > 0.001D || Math.Abs(clippedTop - top) > 0.001D || Math.Abs(clippedRight - right) > 0.001D || Math.Abs(clippedBottom - bottom) > 0.001D;
            result.Add(new Candidate(kind, sourceIndex, placementIndex, sequence++, clippedLeft, clippedTop, clippedRight, clippedBottom, hasGeometry: true, clipped));
        }

        void Add(PdfLogicalReadingOrderKind kind, int sourceIndex, int placementIndex, double left, double bottom, double right, double top) {
            if (!IsFinite(left) || !IsFinite(bottom) || !IsFinite(right) || !IsFinite(top) || right <= left || top <= bottom) {
                AddMissing(kind, sourceIndex, placementIndex);
                return;
            }
            PdfVisualBounds visual = page.TransformBoundsToVisual(left, bottom, right, top);
            (double width, double height) = page.GetVisualPageSize();
            double clippedLeft = Math.Max(0D, Math.Min(width, visual.Left));
            double clippedTop = Math.Max(0D, Math.Min(height, visual.Top));
            double clippedRight = Math.Max(0D, Math.Min(width, visual.Right));
            double clippedBottom = Math.Max(0D, Math.Min(height, visual.Bottom));
            bool clipped = Math.Abs(clippedLeft - visual.Left) > 0.001D || Math.Abs(clippedTop - visual.Top) > 0.001D || Math.Abs(clippedRight - visual.Right) > 0.001D || Math.Abs(clippedBottom - visual.Bottom) > 0.001D;
            if (clippedRight <= clippedLeft || clippedBottom <= clippedTop) {
                AddMissing(kind, sourceIndex, placementIndex);
                return;
            }
            result.Add(new Candidate(kind, sourceIndex, placementIndex, sequence++, clippedLeft, clippedTop, clippedRight, clippedBottom, hasGeometry: true, clipped));
        }

        void AddMissing(PdfLogicalReadingOrderKind kind, int sourceIndex, int placementIndex) =>
            result.Add(new Candidate(kind, sourceIndex, placementIndex, sequence++, 0D, 0D, 0D, 0D, hasGeometry: false, isClipped: false));
    }

    private static bool TryGetVisualBounds(PdfLogicalPage page, PdfLogicalTextBlock block, out PdfVisualBounds bounds) {
        if (block.VisualBounds is PdfLogicalVisualBounds visual) {
            bounds = new PdfVisualBounds(visual.Left, visual.Top, visual.Right, visual.Bottom);
            return visual.Right > visual.Left && visual.Bottom > visual.Top;
        }
        if (block.XEnd <= block.XStart) { bounds = default; return false; }
        double bottom = block.BaselineY - Math.Max(1D, block.FontSize * 0.25D);
        double top = block.BaselineY + Math.Max(1D, block.FontSize);
        bounds = page.TransformBoundsToVisual(block.XStart, bottom, block.XEnd, top);
        return bounds.Right > bounds.Left && bounds.Bottom > bounds.Top;
    }

    private static bool TryGetVisualBounds(PdfLogicalPage page, PdfLogicalTable table, out PdfVisualBounds bounds) {
        if (table.VisualBounds is PdfLogicalVisualBounds visual) {
            bounds = new PdfVisualBounds(visual.Left, visual.Top, visual.Right, visual.Bottom);
            return visual.Right > visual.Left && visual.Bottom > visual.Top;
        }
        if (table.Columns.Count == 0) { bounds = default; return false; }
        double left = table.Columns.Min(static column => Math.Min(column.From, column.To));
        double right = table.Columns.Max(static column => Math.Max(column.From, column.To));
        double bottom = Math.Min(table.YBottom, table.YTop);
        double top = Math.Max(table.YBottom, table.YTop);
        if (right <= left || top <= bottom) { bounds = default; return false; }
        bounds = page.TransformBoundsToVisual(left, bottom, right, top);
        return bounds.Right > bounds.Left && bounds.Bottom > bounds.Top;
    }

    private static double[] FindRepeatedColumnAnchors(
        IEnumerable<Candidate> source,
        double pageWidth,
        Action<long>? consumeWork,
        Action? cancellationCheck) {
        cancellationCheck?.Invoke();
        Candidate[] candidates = source.OrderBy(static item => item.Left).ToArray();
        if (candidates.Length > 0) consumeWork?.Invoke(candidates.Length);
        if (candidates.Length < 4) return Array.Empty<double>();
        double[] widths = candidates.Select(static item => Math.Max(1D, item.Right - item.Left)).OrderBy(static width => width).ToArray();
        double tolerance = Math.Max(18D, Math.Min(pageWidth * 0.12D, widths[widths.Length / 2] * 0.25D));
        var clusters = new List<ColumnAnchorCluster>();
        for (int index = 0; index < candidates.Length; index++) {
            cancellationCheck?.Invoke();
            Candidate item = candidates[index];
            ColumnAnchorCluster? cluster = clusters.Count == 0 ? null : clusters[clusters.Count - 1];
            if (cluster is null || Math.Abs(cluster.Centroid - item.Left) > tolerance) {
                cluster = new ColumnAnchorCluster();
                clusters.Add(cluster);
            }
            cluster.Add(item.Left);
        }
        double[] repeated = clusters.Where(static cluster => cluster.Count >= 2)
            .Select(static cluster => cluster.Centroid)
            .OrderBy(static left => left)
            .ToArray();
        double minimumSeparation = Math.Max(72D, pageWidth * 0.2D);
        var columnRegions = new List<List<double>>();
        for (int index = 0; index < repeated.Length; index++) {
            double anchor = repeated[index];
            if (columnRegions.Count == 0 || anchor - columnRegions[columnRegions.Count - 1][columnRegions[columnRegions.Count - 1].Count - 1] >= minimumSeparation) {
                columnRegions.Add(new List<double> { anchor });
            } else {
                columnRegions[columnRegions.Count - 1].Add(anchor);
            }
        }
        if (columnRegions.Count < 2) return Array.Empty<double>();
        return columnRegions.Select(static region => region.Min()).ToArray();
    }

    private static bool IsCenteredBandDivider(Candidate item, double[] anchors, double pageWidth) {
        if (anchors.Length < 2 || item.Kind is not (PdfLogicalReadingOrderKind.Heading or PdfLogicalReadingOrderKind.Paragraph or PdfLogicalReadingOrderKind.TextBlock)) return false;
        double center = (item.Left + item.Right) / 2D;
        bool pageCentered = Math.Abs(center - (pageWidth / 2D)) <= pageWidth * 0.12D;
        // A heading that starts at a column anchor belongs to that column, even when the column sits near the page
        // centre; a centred heading that starts away from every column edge divides the bands.
        bool startsAtColumnEdge = anchors.Skip(1).Any(anchor => Math.Abs(item.Left - anchor) <= Math.Max(6D, pageWidth * 0.015D));
        if (item.Kind == PdfLogicalReadingOrderKind.Heading) return pageCentered && !startsAtColumnEdge;
        double nearestAnchor = anchors.Min(anchor => Math.Abs(anchor - item.Left));
        return pageCentered && nearestAnchor > Math.Max(24D, pageWidth * 0.1D);
    }

    private static bool CanDivideBands(Candidate item, double pageWidth, double pageHeight) {
        if (item.Kind == PdfLogicalReadingOrderKind.Image) {
            double width = item.Right - item.Left;
            double height = item.Bottom - item.Top;
            bool coversPageBackground = width >= Math.Max(1D, pageWidth) * 0.9D &&
                height >= Math.Max(1D, pageHeight) * 0.8D;
            return !coversPageBackground;
        }
        return item.Kind is PdfLogicalReadingOrderKind.TextBlock or
            PdfLogicalReadingOrderKind.Heading or
            PdfLogicalReadingOrderKind.Paragraph or
            PdfLogicalReadingOrderKind.ListItem or
            PdfLogicalReadingOrderKind.Table;
    }

    private static bool IsFinite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);

    private sealed class ColumnAnchorCluster {
        private double _leftSum;

        internal int Count { get; private set; }
        internal double Centroid => Count == 0 ? 0D : _leftSum / Count;

        internal void Add(double left) {
            _leftSum += left;
            Count++;
        }
    }

    private sealed class Candidate {
        internal Candidate(PdfLogicalReadingOrderKind kind, int sourceIndex, int placementIndex, int sequence, double left, double top, double right, double bottom, bool hasGeometry, bool isClipped) {
            Kind = kind; SourceIndex = sourceIndex; PlacementIndex = placementIndex; Sequence = sequence; Left = left; Top = top; Right = right; Bottom = bottom; HasGeometry = hasGeometry; IsClipped = isClipped;
        }
        internal PdfLogicalReadingOrderKind Kind { get; }
        internal int SourceIndex { get; }
        internal int PlacementIndex { get; }
        internal int Sequence { get; }
        internal double Left { get; }
        internal double Top { get; }
        internal double Right { get; }
        internal double Bottom { get; }
        internal bool HasGeometry { get; }
        internal bool IsClipped { get; }
        internal int ColumnIndex { get; set; }
        internal bool SpansColumns { get; set; }
    }
}

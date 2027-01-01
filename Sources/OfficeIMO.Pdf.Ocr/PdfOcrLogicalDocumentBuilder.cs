using System.Collections.ObjectModel;

using OfficeIMO.Drawing;
using OfficeIMO.Pdf;

namespace OfficeIMO.Pdf.Ocr;

/// <summary>How a page that was too dense for the full layout analysis is read.</summary>
/// <param name="LimitName">The limit that was reached.</param>
/// <param name="HasProviderLayout">Whether the page follows the lines of the provider; otherwise only its words and text have the recognized content.</param>
/// <param name="LacksDocumentStructure">Whether the page has its full layout, but no structure from the document as a whole.</param>
internal sealed record PdfOcrReducedLayout(string LimitName, bool HasProviderLayout, bool LacksDocumentStructure = false);

/// <summary>
/// Projects accepted OCR geometry into the canonical PDF understanding pipeline. This type owns
/// only OCR evidence normalization; table, region, reading-order, and semantic decisions remain
/// owned by the shared understanding stages.
/// </summary>
internal static partial class PdfOcrLogicalDocumentBuilder {
    private const double MinimumVisualRunGapPoints = 18D;

    internal static IReadOnlyList<IReadOnlyList<PdfRecognizedWord>> BuildWordLines(
        IReadOnlyList<PdfRecognizedWord> words, PdfReadingDirection direction, CancellationToken token) {
        var result = new List<IReadOnlyList<PdfRecognizedWord>>();
        foreach (OcrLine line in BuildLines(words, direction, token)) {
            token.ThrowIfCancellationRequested();
            if (line.LineId != null || line.IsColumn) result.Add(line.OrderedWords.ToArray());
            else foreach (OcrVisualRun run in SplitVisualRuns(line.Words))
                result.Add(OrderWords(run.Words, direction, line.SurroundingDirection, preserveOrder: false));
        }
        return result;
    }

    internal static IReadOnlyList<PdfRecognizedWord> OrderWordsForLogicalReading(
        IReadOnlyList<PdfRecognizedWord> words,
        PdfLogicalPage canonicalPage,
        PdfReadingDirection readingDirection,
        CancellationToken cancellationToken) =>
        OrderWordsForLogicalReadingCore(words, canonicalPage, readingDirection, cancellationToken);

    private static ReadOnlyCollection<PdfRecognizedWord> OrderWordsForLogicalReadingCore(
        IReadOnlyList<PdfRecognizedWord> words,
        PdfLogicalPage canonicalPage,
        PdfReadingDirection readingDirection,
        CancellationToken cancellationToken) {
        var bySequence = words.ToDictionary(static word => word.ProviderSequence);
        var emitted = new HashSet<int>();
        var result = new List<PdfRecognizedWord>(words.Count);
        for (int lineIndex = 0; lineIndex < canonicalPage.Analysis.LogicalProjectionLines.Count; lineIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfUnderstandingLine line = canonicalPage.Analysis.LogicalProjectionLines[lineIndex];
            if (line.SourceKind != PdfLogicalContentSourceKind.Ocr) continue;
            for (int wordIndex = 0; wordIndex < line.Words.Count; wordIndex++) {
                int? sequence = line.Words[wordIndex].SourceSequence;
                if (!sequence.HasValue || !emitted.Add(sequence.Value) ||
                    !bySequence.TryGetValue(sequence.Value, out PdfRecognizedWord? word)) continue;
                result.Add(word);
            }
        }

        // Custom structural stages may intentionally omit OCR lines from the logical projection.
        // The searchable layer must still contain every accepted word, so append only the unmatched
        // words using the local provider/geometry ordering contract.
        foreach (PdfRecognizedWord word in BuildLines(words, readingDirection, cancellationToken).SelectMany(static line => line.OrderedWords)) {
            if (emitted.Add(word.ProviderSequence)) result.Add(word);
        }
        return result.AsReadOnly();
    }

    internal static IReadOnlyList<PdfOcrLogicalTextLine> BuildTextLines(
        IReadOnlyList<PdfRecognizedWord> words,
        CancellationToken cancellationToken) =>
        BuildTextLines(words, PdfReadingDirection.Auto, cancellationToken);

    internal static IReadOnlyList<PdfOcrLogicalTextLine> BuildTextLines(
        IReadOnlyList<PdfRecognizedWord> words,
        PdfReadingDirection readingDirection,
        CancellationToken cancellationToken) =>
        BuildLines(words, readingDirection, cancellationToken)
            .Select(static line => new PdfOcrLogicalTextLine(line.Top, line.Left, line.Text))
            .ToArray();

    internal static PdfDocumentReadResult Build(
        PdfReadDocument sourceDocument,
        PdfDocumentReadResult nativeDocument,
        IReadOnlyList<PdfUnderstandingPageResult> nativePageAnalyses,
        IReadOnlyList<PdfOcrPageMergeResult> mergePages,
        PdfTextLayoutOptions layoutOptions,
        PdfUnderstandingPipelineOptions pipelineOptions,
        CancellationToken cancellationToken, bool reconstructLayout = false,
        IDictionary<PdfOcrPageMergeResult, PdfOcrReducedLayout>? reducedLayouts = null) {
        if (mergePages.All(static page => page.Words.Count == 0)) return nativeDocument;
        if (nativePageAnalyses.Count != nativeDocument.Pages.Count) {
            throw new ArgumentException(
                "Native page-analysis count must match the logical page count.",
                nameof(nativePageAnalyses));
        }

        var mergesByPage = new Dictionary<int, Queue<PdfOcrPageMergeResult>>();
        for (int mergeIndex = 0; mergeIndex < mergePages.Count; mergeIndex++) {
            PdfOcrPageMergeResult mergePage = mergePages[mergeIndex];
            if (!mergesByPage.TryGetValue(mergePage.PageNumber, out Queue<PdfOcrPageMergeResult>? pageMerges)) {
                pageMerges = new Queue<PdfOcrPageMergeResult>();
                mergesByPage.Add(mergePage.PageNumber, pageMerges);
            }
            pageMerges.Enqueue(mergePage);
        }

        var pipeline = new PdfUnderstandingPipeline(layoutOptions, pipelineOptions);
        var analyses = nativePageAnalyses.ToArray();
        for (int pageIndex = 0; pageIndex < nativeDocument.Pages.Count; pageIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfLogicalPage nativePage = nativeDocument.Pages[pageIndex];
            if (!mergesByPage.TryGetValue(nativePage.PageNumber, out Queue<PdfOcrPageMergeResult>? pageMerges) ||
                pageMerges.Count == 0) continue;

            PdfOcrPageMergeResult mergePage = pageMerges.Dequeue();
            if (mergePage.Words.Count == 0) continue;
            PdfReadPage sourcePage = sourceDocument.Pages[nativePage.PageNumber - 1];
            PdfUnderstandingPageResult nativeAnalysis = nativePageAnalyses[pageIndex];
            if (reducedLayouts == null) {
                analyses[pageIndex] = Analyze(reconstructLayout);
                continue;
            }
            // The words are already recognized. A page too dense for the full analysis keeps them in a simpler layout.
            string? limit = null;
            try {
                analyses[pageIndex] = Analyze(reconstructLayout);
                continue;
            } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Pdf) {
                limit = exception.LimitName;
            }
            bool analyzed = false;
            if (reconstructLayout) {
                try {
                    analyses[pageIndex] = Analyze(reconstruct: false);
                    analyzed = true;
                } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Pdf) {
                    limit = exception.LimitName;
                }
            }
            reducedLayouts[mergePage] = new PdfOcrReducedLayout(limit, analyzed);

            PdfUnderstandingPageResult Analyze(bool reconstruct) {
                OcrArtifacts ocr = BuildArtifacts(nativePage, mergePage.Words, layoutOptions.ReadingDirection, cancellationToken);
                long orderingWork = reconstruct ? 0 : ApplyRecognitionFrameOrder(pipeline, sourcePage, nativePage, mergePage, ocr, cancellationToken);
                PdfUnderstandingWord[] combinedWords = nativeAnalysis.Words.Concat(ocr.Words).ToArray();
                PdfUnderstandingLine[] combinedLines = nativeAnalysis.Lines.Concat(ocr.Lines).ToArray();
                return pipeline.RunPositionedPage(
                    sourcePage,
                    nativePage.PageNumber,
                    nativeAnalysis.DecodedRuns,
                    combinedWords,
                    combinedLines,
                    typeof(PdfOcrLogicalDocumentBuilder),
                    cancellationToken,
                    orderingWork,
                    reconstruct,
                    textDecodingDiagnostics: nativeAnalysis.TextDecodingDiagnostics,
                    skippedBodyLetters: nativeAnalysis.Trace.Sum(static stage => stage.SkippedBodyLetters));
            }
        }

        int[] pageNumbers = nativeDocument.Pages.Select(static page => page.PageNumber).ToArray();
        IReadOnlyList<PdfUnderstandingPageResult> enrichedAnalyses = analyses;
        if (nativeDocument.Profile == PdfReadProfile.Structured) {
            try {
                enrichedAnalyses = PdfDocumentSemanticEnricher.Enrich(
                    sourceDocument,
                    pageNumbers,
                    analyses,
                    layoutOptions,
                    pipelineOptions.MaxRegionsPerPage,
                    pipelineOptions.MaxDocumentWorkUnits,
                    pipelineOptions.InferTableHeaderFromColumnTypes,
                    cancellationToken);
            } catch (OfficeLimitExceededException exception) when (reducedLayouts != null && exception.Owner == OfficeLimitOwners.Pdf) {
                // The pages are complete on their own. Only what compares them with each other is left out.
                foreach (PdfOcrPageMergeResult page in mergePages) {
                    if (!reducedLayouts.ContainsKey(page))
                        reducedLayouts.Add(page, new PdfOcrReducedLayout(exception.LimitName, HasProviderLayout: true, LacksDocumentStructure: true));
                }
            }
        }
        PdfDocumentReadResult result = PdfDocumentReadResult.FromPageNumbers(
            sourceDocument,
            layoutOptions,
            pageNumbers,
            enrichedAnalyses,
            nativeDocument.Profile,
            cancellationToken);
        for (int pageIndex = 0; pageIndex < enrichedAnalyses.Count; pageIndex++) {
            enrichedAnalyses[pageIndex].CompleteOperation();
        }
        return result;
    }

    private static OcrArtifacts BuildArtifacts(
        PdfLogicalPage page,
        IReadOnlyList<PdfRecognizedWord> words,
        PdfReadingDirection readingDirection,
        CancellationToken cancellationToken) {
        List<OcrLine> sourceLines = BuildLines(words, readingDirection, cancellationToken);
        var understandingWords = new List<PdfUnderstandingWord>(words.Count);
        var projectedBySource = new Dictionary<PdfRecognizedWord, PdfUnderstandingWord>(words.Count);
        for (int wordIndex = 0; wordIndex < words.Count; wordIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfRecognizedWord sourceWord = words[wordIndex];
            PdfUnderstandingWord projected = ProjectWord(page, sourceWord);
            understandingWords.Add(projected);
            projectedBySource.Add(sourceWord, projected);
        }
        var understandingLines = new List<PdfUnderstandingLine>(sourceLines.Count);
        for (int lineIndex = 0; lineIndex < sourceLines.Count; lineIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            OcrLine source = sourceLines[lineIndex];
            if (source.LineId is not null) {
                foreach (PdfRecognizedWord word in source.Words) projectedBySource[word].ProviderLine = lineIndex;
                understandingLines.Add(CreateUnderstandingLine(source, source.Words, projectedBySource, readingDirection));
                continue;
            }

            IReadOnlyList<OcrVisualRun> visualRuns = source.IsColumn ? Array.Empty<OcrVisualRun>() : SplitVisualRuns(source.Words);
            if (visualRuns.Count <= 1) {
                understandingLines.Add(CreateUnderstandingLine(source, source.Words, projectedBySource, readingDirection));
                continue;
            }
            for (int runIndex = 0; runIndex < visualRuns.Count; runIndex++) {
                understandingLines.Add(CreateUnderstandingLine(source, visualRuns[runIndex].Words, projectedBySource, readingDirection));
            }
        }
        return new OcrArtifacts(
            understandingWords.AsReadOnly(),
            understandingLines.AsReadOnly());
    }

    private static PdfUnderstandingLine CreateUnderstandingLine(
        OcrLine source,
        IReadOnlyList<PdfRecognizedWord> words,
        Dictionary<PdfRecognizedWord, PdfUnderstandingWord> projectedBySource,
        PdfReadingDirection readingDirection) {
        PdfRecognizedWord[] orderedWords = OrderWords(words, readingDirection, source.SurroundingDirection, source.LineId != null || source.IsColumn);
        PdfUnderstandingWord[] projectedWords = orderedWords.Select(word => projectedBySource[word]).ToArray();
        double left = orderedWords.Min(static word => word.X);
        double top = orderedWords.Min(static word => word.Y);
        double right = orderedWords.Max(static word => word.X + word.Width);
        double bottom = orderedWords.Max(static word => word.Y + word.Height);
        double confidence = orderedWords.Average(static word => word.Confidence);
        return new PdfUnderstandingLine(
            Array.AsReadOnly(projectedWords),
            JoinWords(orderedWords),
            confidence,
            new[] { new PdfInferenceEvidence(
                source.LineId is null ? global::OfficeIMO.OfficeDiagnosticCodes.LineOcrGeometry : global::OfficeIMO.OfficeDiagnosticCodes.LineOcrProviderHierarchy,
                source.LineId is null
                    ? "OCR words form a continuous visual run on a shared baseline."
                    : "OCR words share a provider-supplied block, paragraph, and line hierarchy.",
                source.LineId is null ? 0.65D : 0.95D) },
            PdfLogicalContentSourceKind.Ocr,
            source.LineId is null ? null : orderedWords.Min(static word => word.ProviderSequence),
            source.BlockId,
            source.ParagraphId,
            source.LineId,
            new PdfLogicalVisualBounds(left, top, right, bottom));
    }

    private static PdfUnderstandingWord ProjectWord(PdfLogicalPage page, PdfRecognizedWord word) {
        PdfSelectionQuad geometry = word.Geometry;
        PdfPagePoint start = page.MapVisualPointToUserSpace(geometry.BottomLeft.X, geometry.BottomLeft.Y);
        PdfPagePoint end = page.MapVisualPointToUserSpace(geometry.BottomRight.X, geometry.BottomRight.Y);
        PdfPagePoint top = page.MapVisualPointToUserSpace(geometry.TopLeft.X, geometry.TopLeft.Y);
        double advance = Distance(start, end);
        double fontSize = Math.Max(1D, Distance(start, top));
        double rotation = Math.Atan2(end.Y - start.Y, end.X - start.X) * 180D / Math.PI;
        return new PdfUnderstandingWord(
            word.Text,
            Math.Min(start.X, end.X),
            Math.Max(start.X, end.X),
            start.Y,
            fontSize,
            rotation,
            Array.Empty<PdfTextSpan>(),
            word.Confidence,
            new[] { new PdfInferenceEvidence(
                global::OfficeIMO.OfficeDiagnosticCodes.WordOcrBounds,
                "The word geometry was normalized from rendered-page OCR bounds into PDF user space.",
                word.Confidence - 0.5D) },
            advance,
            new PdfLogicalVisualBounds(word.X, word.Y, word.X + word.Width, word.Y + word.Height),
            word.ProviderSequence) { IsSelectionBox = true };
    }

    private static double Distance(PdfPagePoint left, PdfPagePoint right) {
        double x = right.X - left.X;
        double y = right.Y - left.Y;
        return Math.Sqrt((x * x) + (y * y));
    }

    private static List<OcrLine> BuildLines(
        IReadOnlyList<PdfRecognizedWord> words,
        PdfReadingDirection readingDirection,
        CancellationToken cancellationToken) {
        const double centerBucketSize = 4D;
        var lines = new List<OcrLine>();
        foreach (var group in words
            .Where(static word => word.LineId is not null)
            .GroupBy(static word => new { word.BlockId, word.ParagraphId, word.LineId })
            .OrderBy(static group => group.Min(static word => word.ProviderSequence))) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfRecognizedWord[] lineWords = group.OrderBy(static word => word.ProviderSequence).ToArray();
            var line = new OcrLine(
                lineWords[0].ProviderSequence,
                readingDirection,
                lineWords[0].BlockId,
                lineWords[0].ParagraphId,
                lineWords[0].LineId);
            for (int wordIndex = 0; wordIndex < lineWords.Length; wordIndex++) line.Add(lineWords[wordIndex]);
            lines.Add(line);
        }
        int nextLineSequence = lines.Count == 0
            ? 0
            : lines.Max(static item => item.Sequence) + 1;
        var buckets = new Dictionary<long, List<OcrLine>>();
        Dictionary<string, PdfReadingDirection> surrounding = words.GroupBy(static word => word.BlockId ?? string.Empty, StringComparer.Ordinal).ToDictionary(static block => block.Key,
            block => PdfTextDirectionAnalysis.ResolveDominant(readingDirection, block.Select(static word => word.Text)), StringComparer.Ordinal);
        foreach (PdfOcrTextTurns.Column members in PdfOcrTextTurns.BuildColumns(words.Where(static word => word.LineId is null && word.Turn != 0), cancellationToken)) {
            var column = new OcrLine(nextLineSequence++, readingDirection, members.BlockId, members.ParagraphId) { IsColumn = true };
            foreach (PdfRecognizedWord word in members.Words) column.Add(word);
            lines.Add(column);
        }
        PdfRecognizedWord[] orderedWords = words
            .Where(static word => word.LineId is null && word.Turn == 0)
            .OrderBy(static word => word.ReadingBounds.Top)
            .ThenBy(static word => word.ReadingBounds.Left)
            .ToArray();
        double slope = PdfSelectionBoxSkew.Estimate(Array.ConvertAll(orderedWords, static word => (word.ReadingBounds.Left, word.ReadingBounds.Right,
            word.ReadingBounds.Top + word.ReadingBounds.Height / 2D, word.ReadingBounds.Height)));
        if (slope != 0D) orderedWords = orderedWords.OrderBy(word => LevelCenter(word) - word.ReadingBounds.Height / 2D).ThenBy(static word => word.ReadingBounds.Left).ToArray();
        // Words of a leaning line have one center only once the lean is taken out.
        double LevelCenter(PdfRecognizedWord word) => word.ReadingBounds.Top + word.ReadingBounds.Height / 2D -
            slope * (word.ReadingBounds.Left + word.ReadingBounds.Width / 2D);
        for (int wordIndex = 0; wordIndex < orderedWords.Length; wordIndex++) {
            if ((wordIndex & 255) == 0) cancellationToken.ThrowIfCancellationRequested();
            PdfRecognizedWord word = orderedWords[wordIndex];
            double center = LevelCenter(word);
            double maximumCenterDistance = Math.Max(2D, word.ReadingBounds.Height * 0.6D);
            long firstBucket = GetCenterBucket(center - maximumCenterDistance, centerBucketSize);
            long lastBucket = GetCenterBucket(center + maximumCenterDistance, centerBucketSize);
            OcrLine? line = null;
            for (long bucket = firstBucket; bucket <= lastBucket; bucket++) {
                if (!buckets.TryGetValue(bucket, out List<OcrLine>? candidates)) continue;
                for (int candidateIndex = 0; candidateIndex < candidates.Count; candidateIndex++) {
                    OcrLine candidate = candidates[candidateIndex];
                    if (!string.Equals(candidate.BlockId, word.BlockId, StringComparison.Ordinal) ||
                        !string.Equals(candidate.ParagraphId, word.ParagraphId, StringComparison.Ordinal)) continue;
                    if (Math.Abs(candidate.CenterY - center) <= Math.Max(2D, Math.Min(candidate.Height, word.ReadingBounds.Height) * 0.6D) &&
                        (line is null || candidate.Sequence > line.Sequence)) {
                        line = candidate;
                    }
                }
            }
            if (line is null) {
                line = new OcrLine(nextLineSequence++, readingDirection, word.BlockId, word.ParagraphId) { SurroundingDirection = surrounding[word.BlockId ?? string.Empty] };
                line.Add(word, slope);
                lines.Add(line);
                AddToBucket(line, buckets, centerBucketSize);
                continue;
            }
            long previousBucket = GetCenterBucket(line.CenterY, centerBucketSize);
            line.Add(word, slope);
            long currentBucket = GetCenterBucket(line.CenterY, centerBucketSize);
            if (previousBucket != currentBucket) {
                buckets[previousBucket].Remove(line);
                AddToBucket(line, buckets, centerBucketSize);
            }
        }
        List<OcrLine> ordered = lines
            .OrderBy(static line => line.Top)
            .ThenBy(static line => line.Left)
            .ToList();
        KeepSequence(ordered, static line => line.LineId is not null);
        KeepSequence(ordered, static line => line.LineId is null && line.IsColumn);
        return ordered;
    }

    // The places of these lines are right, but their order among themselves is known already.
    private static void KeepSequence(List<OcrLine> ordered, Predicate<OcrLine> isKnown) {
        var slots = new List<int>();
        var lines = new List<OcrLine>();
        for (int index = 0; index < ordered.Count; index++) {
            if (!isKnown(ordered[index])) continue;
            slots.Add(index);
            lines.Add(ordered[index]);
        }
        lines.Sort(static (left, right) => left.Sequence.CompareTo(right.Sequence));
        for (int index = 0; index < slots.Count; index++) ordered[slots[index]] = lines[index];
    }

    private static long GetCenterBucket(double center, double bucketSize) =>
        checked((long)Math.Floor(center / bucketSize));

    private static void AddToBucket(
        OcrLine line,
        Dictionary<long, List<OcrLine>> buckets,
        double bucketSize) {
        long bucket = GetCenterBucket(line.CenterY, bucketSize);
        if (!buckets.TryGetValue(bucket, out List<OcrLine>? bucketLines)) {
            bucketLines = new List<OcrLine>();
            buckets.Add(bucket, bucketLines);
        }
        bucketLines.Add(line);
    }

    private static IReadOnlyList<OcrVisualRun> SplitVisualRuns(List<PdfRecognizedWord> words) {
        if (words.Count == 0) return Array.Empty<OcrVisualRun>();
        PdfRecognizedWord[] positioned = words.OrderBy(static word => word.ReadingBounds.Left).ToArray();
        var runs = new List<OcrVisualRun>();
        var current = new List<PdfRecognizedWord> { positioned[0] };
        for (int index = 1; index < positioned.Length; index++) {
            PdfRecognizedWord previous = positioned[index - 1];
            PdfRecognizedWord word = positioned[index];
            double minimumGap = Math.Max(
                MinimumVisualRunGapPoints,
                Math.Min(previous.ReadingBounds.Height, word.ReadingBounds.Height) * 1.25D);
            if (word.ReadingBounds.Left - previous.ReadingBounds.Right >= minimumGap) {
                runs.Add(OcrVisualRun.From(current));
                current.Clear();
            }
            current.Add(word);
        }
        runs.Add(OcrVisualRun.From(current));
        return runs;
    }

    private sealed class OcrLine {
        private double _confidenceTotal;
        // The extent across the line once the lean of the page is taken out.
        private double _levelTop, _levelBottom;
        private readonly PdfReadingDirection _readingDirection;

        internal OcrLine(
            int sequence,
            PdfReadingDirection readingDirection,
            string? blockId = null,
            string? paragraphId = null,
            string? lineId = null) {
            Sequence = sequence;
            _readingDirection = readingDirection;
            BlockId = blockId;
            ParagraphId = paragraphId;
            LineId = lineId;
        }

        internal int Sequence { get; private set; }
        internal string? BlockId { get; }
        internal string? ParagraphId { get; }
        internal string? LineId { get; }
        /// <summary>Whether the words stand below each other in vertical writing, in that order.</summary>
        internal bool IsColumn { get; init; }
        /// <summary>The direction of the text around the line, which decides for a line with words of both directions.</summary>
        internal PdfReadingDirection SurroundingDirection { get; init; }
        internal List<PdfRecognizedWord> Words { get; } = new();
        internal double Left { get; private set; }
        internal double Top { get; private set; }
        internal double Right { get; private set; }
        internal double Bottom { get; private set; }
        internal double CenterY => (_levelTop + _levelBottom) / 2D;
        internal double Height => _levelBottom - _levelTop;
        internal double Confidence => Words.Count == 0 ? 0D : _confidenceTotal / Words.Count;
        internal IEnumerable<PdfRecognizedWord> OrderedWords {
            get {
                return OrderWords(Words, _readingDirection, SurroundingDirection, LineId != null || IsColumn);
            }
        }
        internal string Text => JoinWords(OrderedWords);

        internal void Add(PdfRecognizedWord word, double slope = 0D) {
            Sequence = Math.Min(Sequence, word.ProviderSequence);
            double lean = slope * (word.ReadingBounds.Left + word.ReadingBounds.Width / 2D);
            _levelTop = Words.Count == 0 ? word.ReadingBounds.Top - lean : Math.Min(_levelTop, word.ReadingBounds.Top - lean);
            _levelBottom = Words.Count == 0 ? word.ReadingBounds.Bottom - lean : Math.Max(_levelBottom, word.ReadingBounds.Bottom - lean);
            if (Words.Count == 0) {
                Left = word.ReadingBounds.Left;
                Top = word.ReadingBounds.Top;
                Right = word.ReadingBounds.Right;
                Bottom = word.ReadingBounds.Bottom;
            } else {
                Left = Math.Min(Left, word.ReadingBounds.Left);
                Top = Math.Min(Top, word.ReadingBounds.Top);
                Right = Math.Max(Right, word.ReadingBounds.Right);
                Bottom = Math.Max(Bottom, word.ReadingBounds.Bottom);
            }
            Words.Add(word);
            _confidenceTotal += word.Confidence;
        }
    }

    private sealed class OcrVisualRun {
        private OcrVisualRun(IReadOnlyList<PdfRecognizedWord> words) {
            Words = words;
        }

        internal IReadOnlyList<PdfRecognizedWord> Words { get; }

        internal static OcrVisualRun From(IReadOnlyList<PdfRecognizedWord> words) => new(words.ToArray());
    }

    private sealed class OcrArtifacts {
        internal OcrArtifacts(
            IReadOnlyList<PdfUnderstandingWord> words,
            IReadOnlyList<PdfUnderstandingLine> lines) {
            Words = words;
            Lines = lines;
        }

        internal IReadOnlyList<PdfUnderstandingWord> Words { get; }
        internal IReadOnlyList<PdfUnderstandingLine> Lines { get; set; }
    }

    private static PdfRecognizedWord[] OrderWords(IReadOnlyList<PdfRecognizedWord> words,
        PdfReadingDirection direction, PdfReadingDirection surroundingDirection, bool preserveOrder) {
        if (preserveOrder && words.Count > 0 && words[0].LineId is null) return words.ToArray();
        PdfRecognizedWord[] providerOrder = words.OrderBy(static word => word.ProviderSequence).ToArray();
        if (preserveOrder) return providerOrder;
        PdfRecognizedWord[] visualOrder = words.OrderBy(static word => word.ReadingBounds.Left).ThenBy(static word => word.ProviderSequence).ToArray();
        if (!words.Any(static word => OfficeTextElements.ContainsRightToLeft(word.Text))) {
            // Without such letters only the caller can say that the words read from the right.
            if (direction == PdfReadingDirection.RightToLeft) Array.Reverse(visualOrder);
            return visualOrder;
        }
        direction = PdfTextDirectionAnalysis.ResolveDominant(direction, providerOrder.Select(static word => word.Text));
        if (surroundingDirection == PdfReadingDirection.RightToLeft) direction = surroundingDirection;
        return PdfTextDirectionAnalysis.RestoreLogicalFragmentOrder(visualOrder, static word => word.Text, direction,
            areParted: static (left, right) => !AreVisuallyAdjacent(left, right)).ToArray();
    }

    private static string JoinWords(IEnumerable<PdfRecognizedWord> source) {
        PdfRecognizedWord[] words = source as PdfRecognizedWord[] ?? source.ToArray();
        var builder = new System.Text.StringBuilder();
        for (int index = 0; index < words.Length; index++) {
            string text = words[index].Text;
            bool visuallyAdjacent = index > 0 && AreVisuallyAdjacent(words[index - 1], words[index]);
            if (builder.Length > 0 && !visuallyAdjacent) builder.Append(' ');
            builder.Append(text);
        }
        return builder.ToString();
    }

    private static bool AreVisuallyAdjacent(PdfRecognizedWord left, PdfRecognizedWord right) {
        // Measure along the actual baseline: a quarter-turn makes unrelated word bounds overlap on X.
        PdfSelectionQuad a = left.Geometry, b = right.Geometry;
        double dx = a.BottomRight.X - a.BottomLeft.X, dy = a.BottomRight.Y - a.BottomLeft.Y;
        double length = Math.Sqrt(dx * dx + dy * dy);
        if (length <= 0D) return false;
        dx /= length; dy /= length;
        double Project(PdfSelectionPoint point) => point.X * dx + point.Y * dy;
        double a1 = Project(a.BottomLeft), a2 = Project(a.BottomRight);
        double b1 = Project(b.BottomLeft), b2 = Project(b.BottomRight);
        double leftEdge = Math.Min(a1, a2), leftEnd = Math.Max(a1, a2);
        double rightEdge = Math.Min(b1, b2), rightEnd = Math.Max(b1, b2);
        double gap = rightEdge >= leftEnd
            ? rightEdge - leftEnd
            : leftEdge >= rightEnd
                ? leftEdge - rightEnd
                : 0D;
        static double Height(PdfSelectionQuad quad) {
            double x = quad.BottomLeft.X - quad.TopLeft.X, y = quad.BottomLeft.Y - quad.TopLeft.Y;
            return Math.Sqrt(x * x + y * y);
        }
        return gap <= Math.Max(0.5D, Math.Min(Height(a), Height(b)) * 0.12D);
    }

}

internal readonly struct PdfOcrLogicalTextLine {
    internal PdfOcrLogicalTextLine(double top, double left, string text) {
        Top = top;
        Left = left;
        Text = text;
    }

    internal double Top { get; }
    internal double Left { get; }
    internal string Text { get; }
}

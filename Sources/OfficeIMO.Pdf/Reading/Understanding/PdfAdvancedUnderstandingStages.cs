using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// Built-in dependency-free understanding stages for rotated baselines, spatial regions, multi-column reading order, and richer business-document semantics.
/// </summary>
internal static partial class PdfAdvancedUnderstandingStages {
    /// <summary>Parser-backed positioned text decoding.</summary>
    public static IPdfGlyphDecodingStage GlyphDecoding { get; } = new AdvancedGlyphDecodingStage();
    /// <summary>Rotation-aware word grouping.</summary>
    public static IPdfWordGroupingStage WordGrouping { get; } = new AdvancedWordGroupingStage();
    /// <summary>Arbitrary-baseline line grouping.</summary>
    public static IPdfLineGroupingStage LineGrouping { get; } = new AdvancedLineGroupingStage();
    /// <summary>Language-neutral table candidate detection.</summary>
    public static IPdfTableDetectionStage TableDetection { get; } = new PdfAdvancedTableDetectionStage();
    /// <summary>Spatial connected-region segmentation.</summary>
    public static IPdfPageSegmentationStage PageSegmentation { get; } = new AdvancedPageSegmentationStage();
    /// <summary>Spanning-band and multi-column reading order.</summary>
    public static IPdfReadingOrderStage ReadingOrder { get; } = new PdfRecursiveXyCutReadingOrderStage();
    /// <summary>Business-document semantic classification.</summary>
    public static IPdfSemanticClassificationStage SemanticClassification { get; } = new AdvancedSemanticClassificationStage();
    /// <summary>Image-region detection and evidence-based caption association.</summary>
    public static IPdfImageRegionDetectionStage ImageRegionDetection { get; } = new PdfImageRegionDetectionStage();

    internal static T[] CopyAndSort<T>(
        PdfUnderstandingPageContext context,
        IReadOnlyList<T> values,
        Comparison<T> comparison) => CopyAndSort(context, values, comparison, out _);

    // Stable merge sort that charges one work unit per copied value and per comparison.
    // The total is reported so a caller that reuses the result can charge the same work again.
    internal static T[] CopyAndSort<T>(
        PdfUnderstandingPageContext context,
        IReadOnlyList<T> values,
        Comparison<T> comparison,
        out long work) {
        var source = new T[values.Count];
        work = source.Length;
        for (int index = 0; index < values.Count; index++) {
            context.ConsumeWork();
            source[index] = values[index];
        }
        if (source.Length < 2) return source;

        // The passes alternate between the result array and a pooled scratch array of the same length.
        T[] result = source;
        int length = source.Length;
        T[] scratch = System.Buffers.ArrayPool<T>.Shared.Rent(length);
        T[] target = scratch;
        try {
            for (int width = 1; width < length;) {
                for (int left = 0; left < length; left += width * 2) {
                    int middle = Math.Min(left + width, length);
                    int right = Math.Min(left + (width * 2), length);
                    int first = left;
                    int second = middle;
                    int output = left;
                    while (first < middle && second < right) {
                        context.ConsumeWork();
                        work++;
                        target[output++] = comparison(source[first], source[second]) <= 0
                            ? source[first++]
                            : source[second++];
                    }
                    while (first < middle) target[output++] = source[first++];
                    while (second < right) target[output++] = source[second++];
                }
                T[] swap = source;
                source = target;
                target = swap;
                if (width > length / 2) break;
                width *= 2;
            }
            if (!ReferenceEquals(source, result)) Array.Copy(source, result, length);
            return result;
        } finally {
            System.Buffers.ArrayPool<T>.Shared.Return(scratch, clearArray: true);
        }
    }

    /// <summary>
    /// Sorts a range of <paramref name="values"/> in place in the order <see cref="CopyAndSort{T}(PdfUnderstandingPageContext, IReadOnlyList{T}, Comparison{T})"/>
    /// gives, charging one work unit per comparison, and returns the comparisons made. The caller charges the copy
    /// CopyAndSort would make.
    /// </summary>
    internal static long SortInPlace<T>(PdfUnderstandingPageContext context, T[] values, int start, int length, Comparison<T> comparison) {
        if (length < 2) return 0;
        long comparisons = 0;
        T[] source = System.Buffers.ArrayPool<T>.Shared.Rent(length);
        T[] target = System.Buffers.ArrayPool<T>.Shared.Rent(length);
        T[] first = source, second = target;
        try {
            Array.Copy(values, start, source, 0, length);
            for (int width = 1; width < length;) {
                for (int left = 0; left < length; left += width * 2) {
                    int middle = Math.Min(left + width, length);
                    int right = Math.Min(left + (width * 2), length);
                    int a = left, b = middle, output = left;
                    while (a < middle && b < right) {
                        context.ConsumeWork();
                        comparisons++;
                        target[output++] = comparison(source[a], source[b]) <= 0 ? source[a++] : source[b++];
                    }
                    while (a < middle) target[output++] = source[a++];
                    while (b < right) target[output++] = source[b++];
                }
                T[] swap = source;
                source = target;
                target = swap;
                if (width > length / 2) break;
                width *= 2;
            }
            Array.Copy(source, 0, values, start, length);
            return comparisons;
        } finally {
            System.Buffers.ArrayPool<T>.Shared.Return(first, clearArray: true);
            System.Buffers.ArrayPool<T>.Shared.Return(second, clearArray: true);
        }
    }

    /// <summary>
    /// Sorts a range of an array the caller owns in the order CopyAndSort gives, charging what CopyAndSort charges:
    /// one unit per value it would copy, then one per comparison. Returns that work, as CopyAndSort reports it.
    /// </summary>
    internal static long SortOwnedRange<T>(PdfUnderstandingPageContext context, T[] values, int start, int length, Comparison<T> comparison) {
        for (int index = 0; index < length; index++) context.ConsumeWork();
        return length + SortInPlace(context, values, start, length, comparison);
    }

    internal static PdfUnderstandingLine CreateLineSubset(
        PdfUnderstandingPageContext context,
        PdfUnderstandingLine source,
        IReadOnlyList<PdfUnderstandingWord> words) =>
        CreateLineSubset(source, words, context.LayoutOptions.ReadingDirection, context.ConsumeWorkCallback, context.CancellationCheck);

    // Logical projection also needs subsets after document-level tagged-table enrichment.
    // Reuse the original page budget and spacing rules without creating a second pipeline context.
    internal static PdfUnderstandingLine CreateLineSubset(
        PdfUnderstandingLine source,
        IReadOnlyList<PdfUnderstandingWord> words,
        PdfReadingDirection readingDirection,
        Action<long>? consumeWork,
        Action? cancellationCheck) {
        cancellationCheck?.Invoke();
        if (words.Count == 0) throw new ArgumentException("A line subset requires at least one word.", nameof(words));
        bool unchanged = words.Count == source.Words.Count;
        for (int index = 0; unchanged && index < words.Count; index++) {
            consumeWork?.Invoke(1);
            unchanged = ReferenceEquals(words[index], source.Words[index]);
        }
        if (unchanged) return source;

        PdfUnderstandingWord[] snapshot = words.ToArray();
        PdfReadingDirection direction = PdfTextDirectionAnalysis.Resolve(
            readingDirection,
            snapshot.OrderBy(static word => word.SourceSequence).Select(static word => word.Text));
        int? sourceSequence = snapshot.Any(static word => word.SourceSequence.HasValue)
            ? snapshot.Where(static word => word.SourceSequence.HasValue).Min(static word => word.SourceSequence!.Value)
            : source.SourceSequence;
        return new PdfUnderstandingLine(
            Array.AsReadOnly(snapshot),
            ComposeLineText(snapshot, source.RotationDegrees, direction, cancellationCheck),
            source.Confidence,
            source.Evidence,
            source.SourceKind,
            sourceSequence,
            source.BlockId,
            source.ParagraphId,
            source.LineId);
    }

    private static string ComposeLineText(
        PdfUnderstandingPageContext context,
        PdfUnderstandingWord[] words,
        double angle,
        PdfReadingDirection direction) =>
        ComposeLineText(words, angle, direction, context.CancellationCheck);

    private static string ComposeLineText(
        PdfUnderstandingWord[] words,
        double angle,
        PdfReadingDirection direction,
        Action? cancellationCheck) {
        cancellationCheck?.Invoke();
        if (words.Length == 0) return string.Empty;
        int length = words.Length;
        bool hasRightToLeft = false;
        foreach (PdfUnderstandingWord word in words) {
            length += word.Text.Length;
            hasRightToLeft = hasRightToLeft || OfficeTextElements.ContainsRightToLeft(word.Text);
        }
        // Only right-to-left text has numbers or brackets to restore, and a replaced bracket can belong to such text.
        bool restores = hasRightToLeft || words.Any(static word => word.Text.Length == 1 && word.Text[0] is ')' or ']' or '}' && word.SourceRuns.Any(static run => run.HasActualText));
        if (words.Length == 1 && !restores) return words[0].Text;
        var text = new System.Text.StringBuilder(length);
        bool readsNumbersFromRight = direction == PdfReadingDirection.RightToLeft && hasRightToLeft;
        bool afterLeftToRight = false, arabic = readsNumbersFromRight && words.Any(static word => OfficeBidiTextResolver.ContainsArabicLetter(word.Text));
        List<(int Start, int End)>? replaced = null;
        AppendWord(0);
        double minimumSpace = GetMinimumSpaceEm(words, angle);
        (int[] Visual, int[] Reading)? painted = null;
        if (hasRightToLeft) {
            double radians = angle * Math.PI / 180D;
            // Middles, since the alef of a lam-alef can lie within the width of its lam, away from the letter beside it.
            painted = PdfTextDirectionAnalysis.MapPaintedOrder(words, words.OrderBy(word => GetProjectedAlongStart(word, radians) + GetProjectedAlongEnd(word, radians)).ToArray());
        }
        for (int wordIndex = 1; wordIndex < words.Length; wordIndex++) {
            PdfUnderstandingWord previous = words[wordIndex - 1];
            PdfUnderstandingWord current = words[wordIndex];
            bool space = HasMarkedSeparator(previous, current);
            if (!space && painted is { } order) {
                (int beside, int next) = PdfTextDirectionAnalysis.GetPaintedNeighbors(order.Visual, order.Reading, wordIndex);
                space = NeedsSyntheticSpace(words[beside], words[next], angle, direction, minimumSpace);
            } else space = space || NeedsSyntheticSpace(previous, current, angle, direction, minimumSpace);
            if (space) text.Append(' ');
            AppendWord(wordIndex);
        }
        return restores ? PdfTextDirectionAnalysis.RestoreBrackets(text.ToString(), replaced) : text.ToString();

        string GetLineWordText(int index) {
            PdfUnderstandingWord word = words[index];
            if (!readsNumbersFromRight || !word.SourceRuns.All(static run => !run.HasActualText && run.VisualGlyphLengths is null && !run.Text.Any(char.IsLetter))) return word.Text;
            return PdfTextDirectionAnalysis.RestorePunctuation(PdfTextDirectionAnalysis.RestoreNumberPunctuation(word.Text, arabic && !afterLeftToRight),
                index > 0 ? words[index - 1].Text : null, index + 1 < words.Length ? words[index + 1].Text : null);
        }

        void AppendWord(int index) {
            PdfUnderstandingWord word = words[index];
            if (restores) PdfTextDirectionAnalysis.AppendLineText(text, GetLineWordText(index), word.SourceRuns.Any(static run => run.HasActualText), ref replaced);
            else text.Append(word.Text);
            if (arabic) afterLeftToRight = PdfTextDirectionAnalysis.EndsLeftToRight(word.Text, afterLeftToRight);
        }
    }

    private const double MaximumSpaceEm = 0.18D;

    // Tight typesetting narrows a space to about an eighth of an em. Only letter-spaced text, whose pieces are single
    // characters with a gap between nearly all of them, needs more than that before a gap separates two words.
    private static double GetMinimumSpaceEm(PdfUnderstandingWord[] words, double angle) {
        if (words.Length < 2) return MaximumSpaceEm;
        int longer = 0;
        foreach (PdfUnderstandingWord word in words) {
            if (!TextLayoutEngine.IsPieceOfSpacedWord(word.Text) && ++longer * 2 >= words.Length) return 0.12D;
        }
        double radians = angle * Math.PI / 180D;
        var gaps = new double[words.Length - 1];
        for (int index = 0; index < gaps.Length; index++) {
            (double leftStart, double leftEnd) = GetProjectedAlongBounds(words[index], radians);
            (double rightStart, double rightEnd) = GetProjectedAlongBounds(words[index + 1], radians);
            gaps[index] = Math.Max(leftStart - rightEnd, rightStart - leftEnd) / Math.Max(1D, Math.Min(words[index].FontSize, words[index + 1].FontSize));
        }
        Array.Sort(gaps);
        return Math.Min(MaximumSpaceEm, 0.12D + Math.Max(0D, gaps[gaps.Length / 4]));
    }

    private static bool NeedsSyntheticSpace(
        PdfUnderstandingWord previous,
        PdfUnderstandingWord current,
        double angle,
        PdfReadingDirection direction,
        double minimumSpaceEm = MaximumSpaceEm) {
        if (HasMarkedSeparator(previous, current)) return true;
        if (SharesSourceRun(previous.SourceRuns, current.SourceRuns)) return true;
        double radians = angle * Math.PI / 180D;
        (double previousStart, double previousEnd) = GetProjectedAlongBounds(previous, radians);
        (double currentStart, double currentEnd) = GetProjectedAlongBounds(current, radians);
        bool readsFromRight = PdfTextDirectionAnalysis.ReadsFromRight(previous.Text, previousStart + previousEnd,
            current.Text, currentStart + currentEnd, direction);
        if (HasExplicitBoundarySpace(previous.SourceRuns, current.SourceRuns, readsFromRight)) return true;
        double gap = Math.Max(previousStart - currentEnd, currentStart - previousEnd);
        if (TextLayoutEngine.TouchesEastAsianText(previous.Text, current.Text)) minimumSpaceEm = MaximumSpaceEm;
        double threshold = Math.Max(minimumSpaceEm < MaximumSpaceEm ? 0.6D : 1D, Math.Min(previous.FontSize, current.FontSize) * minimumSpaceEm);
        return gap > threshold;
    }

    // An ActualText replacement can start with a raised mark and have zero
    // advance. Preserve the intervening space even if the projected words
    // overlap, and only for the pair it separated in the stream.
    private static bool HasMarkedSeparator(PdfUnderstandingWord previous, PdfUnderstandingWord current) =>
        current.HasMarkedWordSeparatorBefore && current.SourceSequence == previous.SourceSequence + 1 ||
        previous.HasMarkedWordSeparatorBefore && previous.SourceSequence == current.SourceSequence + 1;

    private static bool SharesSourceRun(
        IReadOnlyList<PdfTextSpan> left,
        IReadOnlyList<PdfTextSpan> right) {
        for (int leftIndex = 0; leftIndex < left.Count; leftIndex++) {
            for (int rightIndex = 0; rightIndex < right.Count; rightIndex++) {
                if (ReferenceEquals(left[leftIndex], right[rightIndex])) return true;
            }
        }
        return false;
    }

    private static bool HasExplicitBoundarySpace(
        IReadOnlyList<PdfTextSpan> left,
        IReadOnlyList<PdfTextSpan> right,
        bool readsFromRight) {
        if (left.Count == 0 || right.Count == 0) return false;
        // Joined runs are kept in the order they are painted, from left to right.
        PdfTextSpan previous = left[readsFromRight ? 0 : left.Count - 1];
        PdfTextSpan current = right[readsFromRight ? right.Count - 1 : 0];
        return previous.HasSpaceOnSide(right: !readsFromRight) || current.HasSpaceOnSide(right: readsFromRight);
    }

    private static double ProjectAlong(PdfUnderstandingWord word, double radians) =>
        (Math.Cos(radians) * WordAnchorX(word, radians)) + (Math.Sin(radians) * word.BaselineY);

    private static double GetProjectedAlongStart(PdfUnderstandingWord word, double radians) {
        if (TryGetProjectedAdvance(word, out _)) return GetMeasuredAlongStart(word, radians);
        double projectedHalfExtent = GetFallbackProjectedHalfExtent(word, radians);
        return ProjectAlong(word, radians) - projectedHalfExtent;
    }

    private static double GetProjectedAlongEnd(PdfUnderstandingWord word, double radians) {
        if (TryGetProjectedAdvance(word, out double advance)) return GetMeasuredAlongStart(word, radians) + advance;
        double projectedHalfExtent = GetFallbackProjectedHalfExtent(word, radians);
        return ProjectAlong(word, radians) + projectedHalfExtent;
    }

    private static double GetMeasuredAlongStart(PdfUnderstandingWord word, double radians) {
        double cosine = Math.Cos(radians);
        double startX = cosine >= 0D ? word.XStart : word.XEnd;
        return (cosine * startX) + (Math.Sin(radians) * word.BaselineY);
    }

    private static (double Start, double End) GetProjectedAlongBounds(PdfUnderstandingWord word, double radians) {
        if (TryGetProjectedAdvance(word, out double advance)) {
            double start = GetMeasuredAlongStart(word, radians);
            return (start, start + advance);
        }
        double halfExtent = GetFallbackProjectedHalfExtent(word, radians);
        double center = ProjectAlong(word, radians);
        return (center - halfExtent, center + halfExtent);
    }

    private static bool TryGetProjectedAdvance(PdfUnderstandingWord word, out double advance) {
        advance = 0D;
        if (word.Advance is double explicitAdvance && explicitAdvance > 0.001D) {
            advance = explicitAdvance;
            return true;
        }
        if (word.SourceRuns.Count != 1 || word.Text.Length == 0) return false;
        PdfTextSpan source = word.SourceRuns[0];
        string sourceText = source.Text ?? string.Empty;
        if (sourceText.Length == 0) return false;
        int sourceScalars = PdfUnicodeScalarAnalysis.CountScalars(sourceText);
        int wordScalars = PdfUnicodeScalarAnalysis.CountScalars(word.Text);
        double perScalar = source.Advance > 0D ? source.Advance / sourceScalars : word.FontSize * 0.55D;
        advance = perScalar * wordScalars;
        return advance > 0.001D;
    }

    private static double GetFallbackProjectedHalfExtent(PdfUnderstandingWord word, double radians) {
        double horizontalProjection = Math.Abs(Math.Cos(radians)) * Math.Max(0D, word.XEnd - word.XStart) / 2D;
        if (horizontalProjection > 0.001D) return horizontalProjection;
        return Math.Max(
            word.FontSize * 0.25D,
            word.FontSize * PdfUnicodeScalarAnalysis.CountScalars(word.Text) * 0.2D);
    }

    private sealed class AdvancedGlyphDecodingStage : IPdfGlyphDecodingStage {
        public IReadOnlyList<PdfTextSpan> Decode(PdfUnderstandingPageContext context) {
            context.ThrowIfCancellationRequested();
            Action<PdfUnsupportedTextMappingException, int?>? onUnmappableText =
                context.InspectionTextRecovery is { } recovery ? recovery.RecordUnmappableText : null;
            List<(double Y, int Letters)>? artifacts = null;
            // Each call decodes fresh spans that nothing else holds, so they take the page font size in place.
            IReadOnlyList<PdfTextSpan> source = context.Page.GetTextSpans(context.CancellationToken, onUnmappableText, RecordArtifactText);
            var runs = new PdfTextSpan[source.Count];
            for (int index = 0; index < runs.Length; index++) {
                context.ConsumeWork();
                PdfTextSpan run = source[index];
                run.ApplyPageFontSize();
                runs[index] = run;
            }
            MarkScannedPageText(context, runs);
            if (artifacts is not null) context.SkippedBodyLetters = CountBodyLetters(context, artifacts, runs);
            return PdfVerticalText.Turn(PdfSeparateMarks.Attach(Array.AsReadOnly(runs), context.ConsumeWorkCallback), context.ConsumeWorkCallback);

            void RecordArtifactText(double y, string text) {
                int letters = text.Count(char.IsLetter);
                if (letters > 0) (artifacts ??= new List<(double, int)>()).Add((y, letters));
            }
        }

        /// <summary>The letters marked as artifacts that stand between lines of the page's text, where no running header or footer is.</summary>
        private static int CountBodyLetters(PdfUnderstandingPageContext context, List<(double Y, int Letters)> artifacts, PdfTextSpan[] runs) {
            context.ConsumeWork(artifacts.Count + runs.Length);
            double top = double.MinValue, bottom = double.MaxValue;
            foreach (PdfTextSpan run in runs) {
                if (string.IsNullOrWhiteSpace(run.Text) || Math.Abs(run.RotationDegrees) > 0.5D) continue;
                top = Math.Max(top, run.Y);
                bottom = Math.Min(bottom, run.Y);
            }
            return artifacts.Where(item => item.Y < top - 1D && item.Y > bottom + 1D).Sum(static item => item.Letters);
        }

        // Scanning software writes the words it recognized as hidden text over or under a picture of the page.
        private static void MarkScannedPageText(PdfUnderstandingPageContext context, PdfTextSpan[] runs) {
            const int HiddenTextMode = 3;
            if (!Array.Exists(runs, static run => run.TextRenderingMode == HiddenTextMode)) return;
            // A read that leaves the images out still recognizes the same tables.
            IReadOnlyList<PdfImagePlacement> images = context.ImagePlacements.Count > 0
                ? context.ImagePlacements
                : context.Page.GetImagePlacements(context.PageNumber, int.MaxValue, nameof(context.ImagePlacements),
                    context.ConsumeWorkCallback, context.CancellationCheck, context.CancellationToken, prepareOutputIntent: false);
            (double width, double height) = context.Page.GetPageSizeInPoints();
            foreach (PdfImagePlacement image in images) {
                context.ConsumeWork();
                if (!(image.Width * image.Height >= width * height / 2D)) continue;
                context.ConsumeWork(runs.Length);
                foreach (PdfTextSpan run in runs) {
                    if (run.TextRenderingMode == HiddenTextMode && run.X >= image.X && run.X <= image.X + image.Width &&
                        run.Y >= image.Y && run.Y <= image.Y + image.Height) run.MarkScannedPageText();
                }
            }
        }
    }

    private sealed class AdvancedWordGroupingStage : IPdfWordGroupingStage {
        public IReadOnlyList<PdfUnderstandingWord> GroupWords(PdfUnderstandingPageContext context, IReadOnlyList<PdfTextSpan> runs) {
            var result = new List<PdfUnderstandingWord>();
            // Projection evidence depends only on the advance source and baseline angle, so words on the
            // same kind of run can share the immutable collection as well as the evidence it holds.
            // One of each, since a page can change between both sources from run to run.
            (IReadOnlyList<PdfInferenceEvidence>? Evidence, double Rotation) resolvedEvidence = default, uniformEvidence = default;
            PdfUnderstandingWord.WordStyle? style = null;
            bool hasRightToLeft = PdfTextDirectionAnalysis.MayHoldRightToLeftLetters(runs);
            for (int runIndex = 0; runIndex < runs.Count; runIndex++) {
                context.ConsumeWork();
                PdfTextSpan run = runs[runIndex];
                string text = run.Text ?? string.Empty;
                if (text.Length > 0) context.ConsumeWork(text.Length);
                double radians = run.RotationDegrees * Math.PI / 180D;
                double alongX = Math.Cos(radians);
                double alongY = Math.Sin(radians);
                double[]? characterBoundaries = null;
                double singleCharacterBoundary = 0D;
                bool hasResolvedCharacterAdvances;
                if (run.LeadingTrimmedCharacterBoundaries is { } trimmed && trimmed.Length == text.Length + 1) {
                    // Text that is indented with spaces starts at its first letter.
                    characterBoundaries = trimmed;
                    hasResolvedCharacterAdvances = true;
                } else if (text.Length == 1) {
                    hasResolvedCharacterAdvances = PdfTextAdvanceProjection.TryGetSingleCharacterBoundary(run, out singleCharacterBoundary);
                    if (!hasResolvedCharacterAdvances)
                        singleCharacterBoundary = 0D + GetUniformScalarAdvance(1, run.LogicalLayoutAdvance, run.FontSize);
                } else {
                    hasResolvedCharacterAdvances = PdfTextAdvanceProjection.TryGetResolvedBoundaries(run, out characterBoundaries);
                    if (!hasResolvedCharacterAdvances)
                        characterBoundaries = BuildUniformScalarBoundaries(text, run.LogicalLayoutAdvance, run.FontSize);
                }
                PdfTextDirectionAnalysis.VisualRunReader? visualRun = run.VisualGlyphLengths is null ? null
                    : new PdfTextDirectionAnalysis.VisualRunReader(run);
                PdfTextSpan[]? sourceRuns = null;
                int cursor = 0;
                while (cursor < text.Length) {
                    while (cursor < text.Length && char.IsWhiteSpace(text[cursor])) {
                        if ((cursor & 1023) == 0) context.ThrowIfCancellationRequested();
                        cursor++;
                    }
                    int start = cursor;
                    while (cursor < text.Length && !char.IsWhiteSpace(text[cursor])) {
                        if ((cursor & 1023) == 0) context.ThrowIfCancellationRequested();
                        cursor++;
                    }
                    if (cursor == start) continue;
                    context.ConsumeWork();
                    if (result.Count >= context.MaxWordsPerPage) {
                        throw PdfReadLimit.Exceeded(nameof(context.MaxWordsPerPage), context.MaxWordsPerPage, result.Count + 1L);
                    }
                    double startDistance = characterBoundaries is null ? 0D : characterBoundaries[start];
                    double endDistance = characterBoundaries is null ? singleCharacterBoundary : characterBoundaries[cursor];
                    // A leading combining mark can sit above or below the word.
                    // Group on the proven baseline, preserving the painted source run.
                    double startX = run.LogicalLayoutX + alongX * startDistance;
                    double startY = run.LogicalLayoutY + alongY * startDistance;
                    double endX = run.LogicalLayoutX + alongX * endDistance;
                    double confidence = Math.Abs(run.RotationDegrees) <= 0.5D ? 0.96D : 0.9D;
                    int sourceSequence = result.Count;
                    string wordText = visualRun is null ? PdfTextDirectionAnalysis.NormalizeArabicForms(cursor - start == text.Length ? text : text.Substring(start, cursor - start)) : visualRun.Read(start, cursor - start);
                    if (start == 0 && !(hasRightToLeft && IsBracketBesideWord(runs, runIndex)) && TryJoinKernedFragment(context, result, runs, runIndex, run, wordText, startX, startY, endX, endDistance - startDistance)) continue;
                    bool selectionBox = run.HasActualText && run.TextRenderingMode == 3;
                    double rotation = NormalizeAngle(run.RotationDegrees);
                    IReadOnlyList<PdfInferenceEvidence> evidence = GetProjectionEvidence(hasResolvedCharacterAdvances, run.RotationDegrees);
                    if (selectionBox) {
                        style = new PdfUnderstandingWord.WordStyle(run.FontSize, rotation, confidence, evidence,
                            GetSelectionBounds(context, startX, startY, endDistance - startDistance, run.FontSize, run.RotationDegrees));
                    } else if (style is null || !style.Matches(run.FontSize, rotation, confidence, evidence)) {
                        style = new PdfUnderstandingWord.WordStyle(run.FontSize, rotation, confidence, evidence, null);
                    }
                    result.Add(new PdfUnderstandingWord(
                        wordText,
                        Math.Min(startX, endX),
                        Math.Max(startX, endX),
                        startY,
                        sourceRuns ??= new[] { run },
                        style,
                        Math.Max(0D, endDistance - startDistance),
                        sourceSequence) {
                            IsSelectionBox = selectionBox,
                            HasMarkedWordSeparatorBefore = start == 0 && run.HasActualText && runIndex >= 2 &&
                                runs[runIndex - 1].Text == " " && runs[runIndex - 2].HasActualText &&
                                result.Count > 0 && result[result.Count - 1].SourceRuns.Contains(runs[runIndex - 2])
                        });
                }
            }
            return result.Count == 0 ? Array.Empty<PdfUnderstandingWord>() : result.AsReadOnly();

            IReadOnlyList<PdfInferenceEvidence> GetProjectionEvidence(bool resolved, double rotationDegrees) {
                ref (IReadOnlyList<PdfInferenceEvidence>? Evidence, double Rotation) known = ref resolved ? ref resolvedEvidence : ref uniformEvidence;
                if (known.Evidence is not null &&
                    BitConverter.DoubleToInt64Bits(known.Rotation) == BitConverter.DoubleToInt64Bits(rotationDegrees)) {
                    return known.Evidence;
                }
                known.Rotation = rotationDegrees;
                return known.Evidence = PdfInference.SingleEvidence(new PdfInferenceEvidence(
                    resolved ? "word-character-advance-projection" : "word-baseline-projection",
                    resolved
                        ? "Word geometry was projected from decoded per-character advances along a " + rotationDegrees.ToString("0.###", CultureInfo.InvariantCulture) + " degree baseline."
                        : "Word geometry was projected uniformly along a " + rotationDegrees.ToString("0.###", CultureInfo.InvariantCulture) + " degree baseline because per-character advances were unavailable.",
                    resolved ? 0.95D : (Math.Abs(rotationDegrees) <= 0.5D ? 0.8D : 0.6D)));
            }
        }

        private static readonly PdfInferenceEvidence[] s_kernedFragmentJoin = {
            new PdfInferenceEvidence("word-kerned-fragment-join",
                "Adjacent same-baseline glyph runs without whitespace were joined into one word.", 0.9D)
        };

        // In a right-to-left line a bracket before or after a left-to-right word does not belong to that word.
        private static bool IsBracketBesideWord(IReadOnlyList<PdfTextSpan> runs, int index) =>
            index > 0 && (IsBracket(runs[index].Text) || IsBracket(runs[index - 1].Text));

        private static bool IsBracket(string text) => text.IndexOfAny(s_brackets) >= 0 && !text.Any(char.IsLetterOrDigit);

        private static readonly char[] s_brackets = { '(', ')', '[', ']', '{', '}' };

        // Kerning and glyph positioning split one TJ array into several spans. A fragment that
        // continues the previous span's last word on the same baseline, with no whitespace and a
        // gap well below a word space, belongs to that word.
        private static bool TryJoinKernedFragment(PdfUnderstandingPageContext context, List<PdfUnderstandingWord> result, IReadOnlyList<PdfTextSpan> runs, int runIndex,
            PdfTextSpan run, string wordText, double startX, double startY, double endX, double advance) {
            if (result.Count == 0 || runIndex == 0) return false;
            PdfTextSpan previousRun = runs[runIndex - 1];
            PdfUnderstandingWord previous = result[result.Count - 1];
            string previousText = previousRun.Text ?? string.Empty;
            if (previous.SourceRuns.Count == 0 || !ReferenceEquals(previous.SourceRuns[previous.SourceRuns.Count - 1], previousRun) ||
                previousText.Length == 0 || char.IsWhiteSpace(previousText[previousText.Length - 1]) ||
                !ContinuesLeftToRight(previousRun, run) ||
                Math.Abs(run.RotationDegrees) > 0.5D || Math.Abs(previousRun.RotationDegrees) > 0.5D ||
                previous.IsSelectionBox || (run.HasActualText && run.TextRenderingMode == 3) ||
                Math.Abs(previous.BaselineY - startY) > Math.Max(0.01D, run.FontSize * 0.02D) ||
                Math.Abs(previous.FontSize - run.FontSize) > Math.Max(0.01D, run.FontSize * 0.02D)) return false;
            double gap = Math.Min(startX, endX) - previous.XEnd;
            double em = Math.Max(run.FontSize, 0.01D);
            if (gap < -0.3D * em || gap > 0.1D * em) return false;
            // Joining copies the growing text and source list, then copies evidence twice.
            // Charge that work before allocating so one word cannot hide quadratic cost.
            context.ConsumeWork((long)previous.Text.Length + wordText.Length + previous.SourceRuns.Count +
                (long)previous.Evidence.Count * 2L + 3L);
            var sources = new PdfTextSpan[previous.SourceRuns.Count + 1];
            for (int index = 0; index < sources.Length - 1; index++) sources[index] = previous.SourceRuns[index];
            sources[sources.Length - 1] = run;
            // The fragment painted to the right of a right-to-left word starts it, and so does one beside punctuation in
            // such text. Two parts of a left-to-right word or number inside it read in the order they are painted.
            string text = previous.Text + wordText;
            if (ReadsLeftToRight(previous.Text) && ReadsLeftToRight(wordText)) {
                if (!char.IsLetterOrDigit(previous.Text[previous.Text.Length - 1]) && char.IsLetterOrDigit(previousText[previousText.Length - 1])) {
                    // Punctuation painted before the word already moved behind its first part.
                    int end = previous.Text.Length;
                    while (!char.IsLetterOrDigit(previous.Text[end - 1])) end--;
                    text = previous.Text.Insert(end, wordText);
                }
            } else if (run.VisualGlyphLengths is not null || previousRun.VisualGlyphLengths is not null) text = wordText + previous.Text;
            result[result.Count - 1] = new PdfUnderstandingWord(
                text,
                Math.Min(previous.XStart, Math.Min(startX, endX)),
                Math.Max(previous.XEnd, Math.Max(startX, endX)),
                previous.BaselineY,
                sources,
                previous.Style.Join(s_kernedFragmentJoin),
                (previous.Advance ?? 0D) + gap + advance,
                previous.SourceSequence);
            return true;
        }

        // The parser proves the glyph order only for runs of several one-letter glyphs. A run with a ligature in it or
        // a space trimmed off its end reads the same way, and a ligature on its own, or the single letter beside it,
        // has no order to prove. A space trimmed between the two runs keeps them apart.
        private static bool ContinuesLeftToRight(PdfTextSpan previous, PdfTextSpan run) =>
            previous.GlyphSequenceProgressesLeftToRight && run.GlyphSequenceProgressesLeftToRight ||
            !previous.LogicalTrailingSpace && !run.LogicalLeadingSpace &&
            (ReadsLeftToRight(previous) && ReadsLeftToRight(run) ||
             IsLigature(run) && (ReadsLeftToRight(previous) || IsSingleGlyph(previous)) ||
             IsLigature(previous) && (ReadsLeftToRight(run) || IsSingleGlyph(run)));

        private static bool ReadsLeftToRight(string text) {
            foreach (char character in text) {
                if (char.IsLetterOrDigit(character)) return !OfficeTextElements.ContainsRightToLeft(text);
            }
            return false;
        }

        private static bool ReadsLeftToRight(PdfTextSpan run) => run.GlyphSequenceProgressesLeftToRight ||
            !run.HasActualText && run.GlyphCharacterLengths is { Count: > 1 } && AdvancesLeftToRight(run);

        private static bool IsLigature(PdfTextSpan run) => run.Text.Length is 2 or 3 && IsSingleGlyph(run) && run.Text.All(char.IsLetter);

        private static bool IsSingleGlyph(PdfTextSpan run) => run.GlyphCharacterLengths is { Count: 1 } && AdvancesLeftToRight(run);

        private static bool AdvancesLeftToRight(PdfTextSpan run) =>
            run.Advance > 0D && !OfficeIMO.Drawing.OfficeTextElements.ContainsRightToLeft(run.Text);

        private static double GetUniformScalarAdvance(int scalarCount, double advance, double fontSize) =>
            advance > 0D ? advance / scalarCount : fontSize * 0.55D;

        private static double[] BuildUniformScalarBoundaries(string text, double advance, double fontSize) {
            var boundaries = new double[text.Length + 1];
            int scalarCount = PdfUnicodeScalarAnalysis.CountScalars(text);
            if (scalarCount == 0) return boundaries;
            double scalarAdvance = GetUniformScalarAdvance(scalarCount, advance, fontSize);
            double distance = 0D;
            for (int index = 0; index < text.Length;) {
                boundaries[index] = distance;
                int scalarLength = char.IsSurrogatePair(text, index) ? 2 : 1;
                if (scalarLength == 2) boundaries[index + 1] = distance;
                distance += scalarAdvance;
                index += scalarLength;
                boundaries[index] = distance;
            }
            return boundaries;
        }
    }

    private static bool IsBold(PdfUnderstandingLine line) {
        foreach (PdfUnderstandingWord word in line.Words) {
            foreach (PdfTextSpan run in word.SourceRuns) {
                if (!run.Bold && !string.IsNullOrWhiteSpace(run.Text)) return false;
            }
        }
        return true;
    }

    private sealed partial class AdvancedPageSegmentationStage : IPdfPageSegmentationStage {
        public IReadOnlyList<PdfUnderstandingRegion> Segment(PdfUnderstandingPageContext context, IReadOnlyList<PdfUnderstandingLine> lines) {
            lines = BuildSegmentationLines(context, lines);
            var remaining = new HashSet<int>(Enumerable.Range(0, lines.Count));
            var regions = new List<PdfUnderstandingRegion>();
            AddCanonicalTableRegions(context, lines, remaining, regions);
            AddTurnedBlocks(context, lines, remaining, regions);
            AddTextRegions(context, lines, remaining, regions);
            return regions.Count == 0 ? Array.Empty<PdfUnderstandingRegion>() : regions.AsReadOnly();
        }

        private static void AddTextRegions(PdfUnderstandingPageContext context, IReadOnlyList<PdfUnderstandingLine> lines,
            HashSet<int> remaining, List<PdfUnderstandingRegion> regions) {
            List<ColumnGutter> gutters = FindColumnGutters(context, lines);
            string[] columnKeys = lines.Select(line => GetColumnKey(context, line, gutters)).ToArray();
            AddAlignedRowRegions(context, lines, remaining, columnKeys, regions);
            double pageMedianFontSize = GetLowerMedianFontSize(remaining.Select(index => lines[index]));
            int[] parent = Enumerable.Range(0, lines.Count).ToArray();
            int[] candidates = CopyAndSort(
                context,
                remaining.ToArray(),
                (left, right) => {
                    int baseline = lines[right].BaselineY.CompareTo(lines[left].BaselineY);
                    if (baseline != 0) return baseline;
                    int x = lines[left].XStart.CompareTo(lines[right].XStart);
                    return x != 0 ? x : left.CompareTo(right);
                });
            double linePitch = GetWrappedLinePitch(context, candidates.Select(index => lines[index]).ToArray(), pageMedianFontSize);
            double neighborReach = Math.Max(2.2D, linePitch * 1.1D);
            double maximumVerticalGap = lines.Count == 0 ? 0D : lines.Max(static line => line.FontSize) * neighborReach;
            for (int leftPosition = 0; leftPosition < candidates.Length; leftPosition++) {
                int leftIndex = candidates[leftPosition];
                for (int rightPosition = leftPosition + 1; rightPosition < candidates.Length; rightPosition++) {
                    int rightIndex = candidates[rightPosition];
                    double verticalGap = lines[leftIndex].BaselineY - lines[rightIndex].BaselineY;
                    if (verticalGap > maximumVerticalGap) break;
                    context.ConsumeWork();
                    if (columnKeys[leftIndex] == columnKeys[rightIndex] &&
                        AreSpatialNeighbors(lines[leftIndex], lines[rightIndex], neighborReach)) Union(parent, leftIndex, rightIndex);
                }
            }
            foreach (IGrouping<int, int> component in candidates.GroupBy(index => Find(parent, index))) {
                PdfUnderstandingLine[] ordered = CopyAndSort(
                    context,
                    component.Select(index => lines[index]).ToArray(),
                    static (left, right) => {
                        if (left.SourceKind == PdfLogicalContentSourceKind.Ocr &&
                            right.SourceKind == PdfLogicalContentSourceKind.Ocr &&
                            left.SourceSequence.HasValue && right.SourceSequence.HasValue) {
                            int source = left.SourceSequence.Value.CompareTo(right.SourceSequence.Value);
                            if (source != 0) return source;
                        }
                        int baseline = right.BaselineY.CompareTo(left.BaselineY);
                        return baseline != 0 ? baseline : left.XStart.CompareTo(right.XStart);
                    });
                foreach (PdfUnderstandingLine[] column in SplitSideBySideColumns(context, ordered, depth: 0)) {
                    AddStructuralSubregions(context, column, lines, pageMedianFontSize, linePitch, regions);
                }
            }
        }

        /// <summary>
        /// Splits a connected component at a vertical gutter when it holds side-by-side text columns. Lines from
        /// neighbouring columns share baselines and can connect through a spanning title, so ordering the component by
        /// baseline alone would interleave the columns. Lines that cross the gutter stay as their own bands.
        /// </summary>
        private static IEnumerable<PdfUnderstandingLine[]> SplitSideBySideColumns(
            PdfUnderstandingPageContext context,
            PdfUnderstandingLine[] component,
            int depth) {
            const int MinimumColumnLines = 3;
            const double GutterTolerance = 1.5D;
            if (depth >= 8 || component.Length < MinimumColumnLines * 2 ||
                component.Any(static line => line.SourceKind == PdfLogicalContentSourceKind.Ocr && line.SourceSequence.HasValue)) {
                yield return component;
                yield break;
            }
            double left = component.Min(static line => line.XStart);
            double right = component.Max(static line => line.XEnd);
            double width = right - left;
            double[] fontSizes = component.Select(static line => Math.Max(1D, line.FontSize)).OrderBy(static size => size).ToArray();
            double medianFont = fontSizes[fontSizes.Length / 2];
            double minimumGutter = Math.Max(6D, medianFont * 0.8D);
            if (width <= minimumGutter * 4D) {
                yield return component;
                yield break;
            }
            // Find the widest vertical strip crossed by only a few lines. Titles, bylines and the odd merged line may
            // cross a real gutter; they become spanning bands below.
            int bins = (int)Math.Ceiling(width) + 1;
            if (bins > 20_000) {
                yield return component;
                yield break;
            }
            context.ConsumeWork(component.Length + bins);
            var coverage = new int[bins];
            for (int index = 0; index < component.Length; index++) {
                int start = Math.Max(0, (int)Math.Floor(component[index].XStart - left));
                int end = Math.Min(bins - 1, (int)Math.Ceiling(component[index].XEnd - left));
                for (int bin = start; bin <= end; bin++) coverage[bin]++;
            }
            int allowance = Math.Max(1, component.Length / 10);
            int bestStart = -1, bestLength = 0;
            // Prefer genuinely empty gutters. A strip that cuts through a few
            // ragged line ends would turn those lines into spurious spanning bands.
            for (int pass = 0; pass < 2; pass++) {
                if (pass > 0) context.ConsumeWork(bins);
                int permittedCrossings = pass == 0 ? 0 : allowance;
                int runStart = -1;
                bestStart = -1;
                bestLength = 0;
                for (int bin = 0; bin <= bins; bin++) {
                    bool open = bin < bins && coverage[bin] <= permittedCrossings;
                    if (open) {
                        if (runStart < 0) runStart = bin;
                        continue;
                    }
                    if (runStart >= 0 && runStart > 0 && bin < bins && bin - runStart > bestLength) {
                        bestStart = runStart;
                        bestLength = bin - runStart;
                    }
                    runStart = -1;
                }
                if (bestLength >= minimumGutter) break;
            }
            if (bestStart < 0 || bestLength < minimumGutter) {
                yield return component;
                yield break;
            }
            double gutterStart = left + bestStart;
            double gutterEnd = left + bestStart + bestLength;
            var leftLines = new List<PdfUnderstandingLine>();
            var rightLines = new List<PdfUnderstandingLine>();
            for (int index = 0; index < component.Length; index++) {
                PdfUnderstandingLine line = component[index];
                if (line.XEnd <= gutterStart + GutterTolerance) leftLines.Add(line);
                else if (line.XStart >= gutterEnd - GutterTolerance) rightLines.Add(line);
            }
            if (!IsTextColumn(leftLines, width, medianFont) || !IsTextColumn(rightLines, width, medianFont) ||
                !ShareVerticalExtent(leftLines, rightLines, medianFont)) {
                yield return component;
                yield break;
            }
            // Emit bands top to bottom: a spanning line closes the current column band.
            var currentLeft = new List<PdfUnderstandingLine>();
            var currentRight = new List<PdfUnderstandingLine>();
            for (int index = 0; index < component.Length; index++) {
                PdfUnderstandingLine line = component[index];
                if (line.XEnd <= gutterStart + GutterTolerance) { currentLeft.Add(line); continue; }
                if (line.XStart >= gutterEnd - GutterTolerance) { currentRight.Add(line); continue; }
                // A baseline shared by both columns can join their words into one line; split it at the gutter.
                PdfUnderstandingWord[] leftWords = line.Words.Where(word => word.XEnd <= gutterStart + GutterTolerance).ToArray();
                PdfUnderstandingWord[] rightWords = line.Words.Where(word => word.XStart >= gutterEnd - GutterTolerance).ToArray();
                if (leftWords.Length > 0 && rightWords.Length > 0 && leftWords.Length + rightWords.Length == line.Words.Count) {
                    currentLeft.Add(CreateLineSubset(context, line, leftWords));
                    currentRight.Add(CreateLineSubset(context, line, rightWords));
                    continue;
                }
                foreach (PdfUnderstandingLine[] band in FlushColumns()) yield return band;
                yield return new[] { line };
            }
            foreach (PdfUnderstandingLine[] band in FlushColumns()) yield return band;

            IEnumerable<PdfUnderstandingLine[]> FlushColumns() {
                var bands = new List<PdfUnderstandingLine[]>();
                if (currentLeft.Count > 0) bands.AddRange(SplitSideBySideColumns(context, currentLeft.ToArray(), depth + 1));
                if (currentRight.Count > 0) bands.AddRange(SplitSideBySideColumns(context, currentRight.ToArray(), depth + 1));
                currentLeft = new List<PdfUnderstandingLine>();
                currentRight = new List<PdfUnderstandingLine>();
                return bands;
            }
        }

        private static bool IsTextColumn(List<PdfUnderstandingLine> lines, double componentWidth, double medianFont) {
            if (lines.Count < 3) return false;
            double[] widths = lines.Select(static line => line.XEnd - line.XStart).OrderBy(static value => value).ToArray();
            double medianWidth = widths[widths.Length / 2];
            // Short label/value pairs are not prose columns; require lines several words wide.
            // A long column may be narrower, such as one of the four on an index page.
            return medianWidth >= Math.Max(medianFont * 8D, lines.Count >= 10 ? 0D : componentWidth * 0.2D);
        }

        private static bool ShareVerticalExtent(
            List<PdfUnderstandingLine> left,
            List<PdfUnderstandingLine> right,
            double medianFont) {
            double leftTop = left.Max(static line => line.BaselineY);
            double leftBottom = left.Min(static line => line.BaselineY);
            double rightTop = right.Max(static line => line.BaselineY);
            double rightBottom = right.Min(static line => line.BaselineY);
            double overlap = Math.Min(leftTop, rightTop) - Math.Max(leftBottom, rightBottom);
            return overlap >= medianFont * 2D;
        }

        private static double GetLowerMedianFontSize(IEnumerable<PdfUnderstandingLine> lines) {
            double[] sizes = lines.Select(static line => line.FontSize).OrderBy(static size => size).ToArray();
            return sizes.Length == 0 ? 0D : sizes[(sizes.Length - 1) / 2];
        }

        private static void AddStructuralSubregions(
            PdfUnderstandingPageContext context,
            PdfUnderstandingLine[] component,
            IReadOnlyList<PdfUnderstandingLine> pageLines,
            double pageMedianFontSize,
            double linePitch,
            List<PdfUnderstandingRegion> regions) {
            double columnWidth = GetBodyColumnWidth(context, component, pageLines, pageMedianFontSize);
            // Lines this short do not show where the text wraps.
            double columnRight = columnWidth < pageMedianFontSize * 15D ? 0D : columnWidth +
                component.Where(line => !IsTypographicallyProminent(line, pageMedianFontSize)).Min(static line => line.XStart);
            var current = new List<PdfUnderstandingLine>();
            for (int lineIndex = 0; lineIndex < component.Length; lineIndex++) {
                context.ConsumeWork();
                PdfUnderstandingLine line = component[lineIndex];
                bool startsHeading = IsTypographicallyProminent(line, pageMedianFontSize);
                bool startsListItem = ContentStructureExtractor.IsListItemText(line.Text.Trim());
                if (current.Count > 0) {
                    PdfUnderstandingLine first = current[0];
                    PdfUnderstandingLine previous = current[current.Count - 1];
                    bool currentIsHeading = IsTypographicallyProminent(first, pageMedianFontSize);
                    bool currentIsListItem = ContentStructureExtractor.IsListItemText(first.Text.Trim());
                    bool continuesListItem = currentIsListItem && IsWrappedListContinuation(first, previous, line, columnRight, linePitch);
                    bool continuesHeading = currentIsHeading && startsHeading && !startsListItem &&
                        IsWrappedHeadingContinuation(current, line);
                    if (continuesHeading) {
                        current.Add(line);
                        continue;
                    }
                    if (startsHeading || startsListItem || currentIsHeading ||
                        HasMaterialFontTransition(previous, line) ||
                        (!currentIsListItem && StartsParagraphBoundary(current, line, columnWidth, columnRight, linePitch)) ||
                        (currentIsListItem && !continuesListItem)) {
                        AddRegion(current, regions);
                        current = new List<PdfUnderstandingLine>();
                    }
                }
                current.Add(line);
            }
            AddRegion(current, regions);
        }

        /// <summary>
        /// A display title that wraps (beside a logo, or in a narrow column) continues on the next line in the same
        /// size and margin at single line spacing; the line before does not end a sentence and is not shorter.
        /// </summary>
        private static bool IsWrappedHeadingContinuation(List<PdfUnderstandingLine> current, PdfUnderstandingLine line) {
            if (current.Count >= 3) return false;
            PdfUnderstandingLine previous = current[current.Count - 1];
            if (Math.Abs(previous.FontSize - line.FontSize) > 0.5D) return false;
            if (Math.Abs(previous.XStart - line.XStart) > Math.Max(2D, line.FontSize * 0.25D)) return false;
            double gap = previous.BaselineY - line.BaselineY;
            if (gap <= 0D || gap > line.FontSize * 1.45D) return false;
            // Wrapping fills the first line; a short line over a longer one is a separate heading above it.
            if (previous.XEnd - previous.XStart < (line.XEnd - line.XStart) * 0.8D) return false;
            string text = previous.Text.Trim();
            return text.Length > 0 && !ContentStructureExtractor.EndsWithSentenceTerminal(text);
        }

        private static bool IsTypographicallyProminent(PdfUnderstandingLine line, double pageMedianFontSize) =>
            pageMedianFontSize > 0D && line.FontSize >= pageMedianFontSize * 1.2D;

        private static bool HasMaterialFontTransition(PdfUnderstandingLine previous, PdfUnderstandingLine current) {
            if (previous.FontSize <= 0D || current.FontSize <= 0D) return false;
            return Math.Max(previous.FontSize, current.FontSize) / Math.Min(previous.FontSize, current.FontSize) >= 1.2D;
        }

        private static bool StartsParagraphBoundary(
            List<PdfUnderstandingLine> current,
            PdfUnderstandingLine candidate,
            double columnWidth,
            double columnRight,
            double linePitch) {
            if (HasExplicitParagraphBreak(candidate)) return true;
            if (current.Count == 0) return false;

            PdfUnderstandingLine first = current[0];
            PdfUnderstandingLine previous = current[current.Count - 1];
            if (HasProviderHierarchyBoundary(previous, candidate)) return true;
            if (EndsBeforeColumnWraps(previous, candidate, columnWidth) || EndsWithLeaders(previous.Text)) return true;
            double verticalGap = previous.BaselineY - candidate.BaselineY;
            if (verticalGap <= 0D) return false;
            double em = Math.Max(1D, Math.Max(previous.FontSize, candidate.FontSize));
            double indentation = em * 0.75D;
            bool wraps = columnRight > 0D && WrapsInto(previous, candidate, columnRight);
            // A bold line that ends before the side of the text is a heading above it, not the start of the paragraph.
            if (columnRight > 0D && !wraps && AdvancedSemanticClassificationStage.HasLetter(previous.Text) && AdvancedSemanticClassificationStage.HasLetter(candidate.Text) &&
                IsBold(previous) != IsBold(candidate)) return true;
            if (linePitch > 0D && verticalGap >= em * linePitch * 1.3D && verticalGap >= em * (linePitch + 0.2D)) return true;
            if (current.Count == 1) {
                if (verticalGap >= em * Math.Max(1.75D, linePitch * 1.12D)) return true;
                double shift = candidate.XStart - previous.XStart;
                if (verticalGap < em * 1.15D || Math.Abs(shift) < indentation) return false;
                // The first line of a paragraph is often indented, and that of an entry in a list of sources hangs out.
                // Either way it fills its line, and only an entry can end there with a sentence.
                return !wraps || Math.Abs(shift) > em * 6D ||
                    shift > 0D && ContentStructureExtractor.EndsWithSentenceTerminal(previous.Text);
            }

            double previousGap = current[current.Count - 2].BaselineY - previous.BaselineY;
            if (previousGap > 0D &&
                verticalGap >= Math.Max(em * Math.Max(1.5D, linePitch * 1.12D), previousGap * 1.45D)) return true;

            if (verticalGap < em * 1.15D) return false;
            bool startsIndentedLine = candidate.XStart - previous.XStart >= indentation &&
                Math.Abs(previous.XStart - first.XStart) <= indentation * 0.5D;
            bool returnsToParagraphMargin = Math.Abs(candidate.XStart - first.XStart) <= indentation * 0.5D &&
                Math.Abs(previous.XStart - first.XStart) >= indentation;
            return startsIndentedLine || returnsToParagraphMargin;
        }

        /// <summary>
        /// Measures the width a block's lines could have used. A block of short lines is often its own component,
        /// so its measure comes from body text on the same left margin unless something sits beside the block.
        /// Prominent lines are left out, since a wide title must not make body text beneath it look short.
        /// A neighbouring column can be staggered, so content beside counts within three lines of the block,
        /// up to the wider margin lines above and below it. A tall block does not widen that reach.
        /// </summary>
        private static double GetBodyColumnWidth(
            PdfUnderstandingPageContext context,
            PdfUnderstandingLine[] component,
            IReadOnlyList<PdfUnderstandingLine> pageLines,
            double pageMedianFontSize) {
            PdfUnderstandingLine[] body = component.Where(line => !IsTypographicallyProminent(line, pageMedianFontSize)).ToArray();
            if (body.Length < 2) return 0D;
            double left = body.Min(static line => line.XStart);
            double right = body.Max(static line => line.XEnd);
            double marginTolerance = pageMedianFontSize * 0.5D;
            context.ConsumeWork(pageLines.Count);
            PdfUnderstandingLine[] wider = pageLines
                .Where(line => !IsTypographicallyProminent(line, pageMedianFontSize) && Math.Abs(line.XStart - left) <= marginTolerance && line.XEnd > right)
                .ToArray();
            if (wider.Length == 0) return right - left;
            double measureRight = wider.Max(static line => line.XEnd);
            double componentTop = body.Max(static line => line.BaselineY);
            double componentBottom = body.Min(static line => line.BaselineY);
            double reach = pageMedianFontSize * 3D;
            double top = wider.Where(line => line.BaselineY > componentTop).Select(static line => line.BaselineY)
                .DefaultIfEmpty(double.MaxValue).Min();
            double bottom = wider.Where(line => line.BaselineY < componentBottom).Select(static line => line.BaselineY)
                .DefaultIfEmpty(double.MinValue).Max();
            top = Math.Min(top, componentTop + reach);
            bottom = Math.Max(bottom, componentBottom - reach);
            context.ConsumeWork(pageLines.Count);
            bool hasContentBeside = pageLines.Any(line => line.XStart >= right && line.XStart < measureRight &&
                line.BaselineY < top && line.BaselineY > bottom);
            return (hasContentBeside ? right : measureRight) - left;
        }

        /// <summary>
        /// Wrapping fills a line, so a line ending in the first quarter of its column with room for the next word
        /// was broken on purpose. Narrower text can wrap within a wider component, which sets the quarter limit.
        /// </summary>
        private static bool EndsBeforeColumnWraps(PdfUnderstandingLine previous, PdfUnderstandingLine candidate, double columnWidth) {
            double previousWidth = previous.XEnd - previous.XStart;
            if (previousWidth > columnWidth * 0.25D) return false;
            PdfUnderstandingWord nextWord = candidate.Words[0];
            double wordSpace = candidate.FontSize * 0.25D;
            return previousWidth + wordSpace + (nextWord.XEnd - nextWord.XStart) <= columnWidth;
        }

        /// <summary>Whether dots lead from the text to the edge of its column, as in a form. The next line is another entry.</summary>
        private static bool EndsWithLeaders(string text) {
            int dots = 0, index = text.Length - 1;
            for (; index >= 0 && (text[index] == '.' || char.IsWhiteSpace(text[index])); index--) if (text[index] == '.') dots++;
            return dots > 4 && index >= 0;
        }

        /// <summary>Whether the line is full: the first word of the next line had no room left in it.</summary>
        private static bool WrapsInto(PdfUnderstandingLine line, PdfUnderstandingLine next, double columnRight) {
            PdfUnderstandingWord word = next.Words[0];
            return line.XEnd + line.FontSize * 0.25D + word.XEnd - word.XStart > columnRight - line.FontSize * 0.5D;
        }

        /// <summary>
        /// The distance between the lines of wrapped body text, in font sizes, or zero when the page does not show one.
        /// Only full lines count, so a list of short lines set apart does not pass for widely spaced text.
        /// </summary>
        private static double GetWrappedLinePitch(PdfUnderstandingPageContext context, PdfUnderstandingLine[] lines, double bodyFontSize) {
            const int MinimumPairs = 4;
            const double MaximumPitch = 3.2D;
            var pitches = new List<double>();
            for (int index = 0; index < lines.Length; index++) {
                PdfUnderstandingLine line = lines[index];
                if (line.FontSize <= 0D || Math.Abs(line.FontSize - bodyFontSize) > bodyFontSize * 0.1D || Math.Abs(line.RotationDegrees) > 2D) continue;
                PdfUnderstandingLine? next = null;
                double right = line.XEnd;
                // Three lines on either side show how far the lines of this column reach.
                int seen = 0;
                for (int below = index + 1; below < lines.Length && seen < 3 && line.BaselineY - lines[below].BaselineY <= line.FontSize * MaximumPitch * 3D; below++) {
                    context.ConsumeWork();
                    if (!Shares(line, lines[below])) continue;
                    next ??= lines[below];
                    right = Math.Max(right, lines[below].XEnd);
                    seen++;
                }
                if (next is null) continue;
                seen = 0;
                for (int above = index - 1; above >= 0 && seen < 3 && lines[above].BaselineY - line.BaselineY <= line.FontSize * MaximumPitch * 3D; above--) {
                    context.ConsumeWork();
                    if (!Shares(line, lines[above])) continue;
                    right = Math.Max(right, lines[above].XEnd);
                    seen++;
                }
                double pitch = (line.BaselineY - next.BaselineY) / line.FontSize;
                if (pitch is > 0.8D and <= MaximumPitch && right - line.XStart >= line.FontSize * 12D && WrapsInto(line, next, right)) pitches.Add(pitch);
            }
            if (pitches.Count < MinimumPairs) return 0D;
            // The most common distance, allowing for rounding.
            pitches.Sort();
            context.ConsumeWork(pitches.Count);
            int best = 0, bestStart = 0;
            for (int start = 0, end = 0; start < pitches.Count; start++) {
                while (end < pitches.Count && pitches[end] <= pitches[start] + 0.08D) end++;
                if (end - start <= best) continue;
                best = end - start;
                bestStart = start;
            }
            return best >= MinimumPairs && best * 2 >= pitches.Count ? pitches[bestStart + best / 2] : 0D;

            bool Shares(PdfUnderstandingLine first, PdfUnderstandingLine second) =>
                Math.Abs(first.FontSize - second.FontSize) <= bodyFontSize * 0.05D && first.BaselineY - second.BaselineY is not (> -1D and < 1D) &&
                Math.Min(first.XEnd, second.XEnd) - Math.Max(first.XStart, second.XStart) >= Math.Min(first.XEnd - first.XStart, second.XEnd - second.XStart) * 0.5D;
        }

        private static bool HasProviderHierarchyBoundary(
            PdfUnderstandingLine previous,
            PdfUnderstandingLine candidate) {
            if (previous.SourceKind != PdfLogicalContentSourceKind.Ocr ||
                candidate.SourceKind != PdfLogicalContentSourceKind.Ocr) return false;
            bool blockBoundary = (previous.BlockId is not null || candidate.BlockId is not null) &&
                !string.Equals(previous.BlockId, candidate.BlockId, StringComparison.Ordinal);
            bool paragraphBoundary = (previous.ParagraphId is not null || candidate.ParagraphId is not null) &&
                !string.Equals(previous.ParagraphId, candidate.ParagraphId, StringComparison.Ordinal);
            return blockBoundary || paragraphBoundary;
        }

        private static bool HasExplicitParagraphBreak(PdfUnderstandingLine line) {
            for (int wordIndex = 0; wordIndex < line.Words.Count; wordIndex++) {
                IReadOnlyList<PdfTextSpan> sourceRuns = line.Words[wordIndex].SourceRuns;
                for (int runIndex = 0; runIndex < sourceRuns.Count; runIndex++) {
                    if (sourceRuns[runIndex].LogicalLineBreaksBefore >= 2) return true;
                }
            }
            return false;
        }

        private static bool IsWrappedListContinuation(
            PdfUnderstandingLine first,
            PdfUnderstandingLine previous,
            PdfUnderstandingLine candidate,
            double columnRight,
            double linePitch) {
            if (ContentStructureExtractor.IsListItemText(candidate.Text.Trim())) return false;
            double indentation = candidate.XStart - first.XStart;
            double minimumIndentation = Math.Max(1.5D, Math.Min(first.FontSize, candidate.FontSize) * 0.25D);
            double verticalGap = previous.BaselineY - candidate.BaselineY;
            double maximumVerticalGap = Math.Max(first.FontSize, candidate.FontSize) * Math.Max(1.8D, linePitch * 1.12D);
            double fontRatio = first.FontSize <= 0D || candidate.FontSize <= 0D
                ? 1D
                : Math.Max(first.FontSize, candidate.FontSize) / Math.Min(first.FontSize, candidate.FontSize);
            // An item set without a hanging indent goes on at the margin after a full line in the middle of a sentence.
            bool continuesAtMargin = columnRight > 0D && WrapsInto(previous, candidate, columnRight) &&
                !ContentStructureExtractor.EndsWithSentenceTerminal(previous.Text);
            return (indentation >= minimumIndentation || continuesAtMargin) &&
                   verticalGap >= 0D &&
                   verticalGap <= maximumVerticalGap &&
                   fontRatio <= 1.2D;
        }

        private static void AddRegion(
            List<PdfUnderstandingLine> lines,
            List<PdfUnderstandingRegion> regions) {
            if (lines.Count == 0) return;
            double confidence = PdfInference.Clamp(lines.Average(static line => line.Confidence) - Math.Min(0.2D, Math.Max(0, lines.Count - 12) * 0.01D));
            regions.Add(new PdfUnderstandingRegion(lines.AsReadOnly(), confidence, new[] {
                new PdfInferenceEvidence(
                    "region-structural-connectivity",
                    "The region is a spatially connected run bounded by typographic transitions and language-neutral list syntax.",
                    lines.Count > 1 ? 0.8D : 0.6D)
            }));
        }

        private static IReadOnlyList<PdfUnderstandingLine> BuildSegmentationLines(
            PdfUnderstandingPageContext context,
            IReadOnlyList<PdfUnderstandingLine> lines) {
            PdfUnderstandingTableCandidate[] tables = context.TableCandidates
                .Where(static table => !string.Equals(table.DetectionKind, "leaders", StringComparison.OrdinalIgnoreCase))
                .ToArray();
            if (tables.Length == 0) return lines;

            var ownedRuns = new PdfRunSet();
            var tableLines = new HashSet<PdfUnderstandingLine>();
            for (int tableIndex = 0; tableIndex < tables.Length; tableIndex++) {
                IReadOnlyList<PdfUnderstandingLine> sourceLines = tables[tableIndex].SourceLines;
                for (int lineIndex = 0; lineIndex < sourceLines.Count; lineIndex++) {
                    context.ConsumeWork();
                    PdfUnderstandingLine sourceLine = sourceLines[lineIndex];
                    tableLines.Add(sourceLine);
                    for (int wordIndex = 0; wordIndex < sourceLine.Words.Count; wordIndex++) {
                        IReadOnlyList<PdfTextSpan> sourceRuns = sourceLine.Words[wordIndex].SourceRuns;
                        for (int runIndex = 0; runIndex < sourceRuns.Count; runIndex++) {
                            context.ConsumeWork();
                            ownedRuns.Add(sourceRuns[runIndex]);
                        }
                    }
                }
            }

            var result = new List<PdfUnderstandingLine>(lines.Count + tableLines.Count);
            result.AddRange(tableLines);
            for (int lineIndex = 0; lineIndex < lines.Count; lineIndex++) {
                context.ConsumeWork();
                PdfUnderstandingLine line = lines[lineIndex];
                if (tableLines.Contains(line)) continue;
                var unownedWords = new List<PdfUnderstandingWord>(line.Words.Count);
                for (int wordIndex = 0; wordIndex < line.Words.Count; wordIndex++) {
                    PdfUnderstandingWord word = line.Words[wordIndex];
                    bool owned = false;
                    for (int runIndex = 0; runIndex < word.SourceRuns.Count; runIndex++) {
                        context.ConsumeWork();
                        if (!ownedRuns.Contains(word.SourceRuns[runIndex])) continue;
                        owned = true;
                        break;
                    }
                    if (!owned) unownedWords.Add(word);
                }
                if (unownedWords.Count == line.Words.Count) {
                    result.Add(line);
                } else if (unownedWords.Count > 0) {
                    result.Add(CreateLineSubset(context, line, unownedWords));
                }
            }
            PdfUnderstandingLine[] ordered = CopyAndSort(
                context,
                result.Distinct().ToArray(),
                static (left, right) => {
                    int baseline = right.BaselineY.CompareTo(left.BaselineY);
                    return baseline != 0 ? baseline : left.XStart.CompareTo(right.XStart);
                });
            return ordered.Length == 0 ? Array.Empty<PdfUnderstandingLine>() : Array.AsReadOnly(ordered);
        }

        private static void AddCanonicalTableRegions(
            PdfUnderstandingPageContext context,
            IReadOnlyList<PdfUnderstandingLine> lines,
            HashSet<int> remaining,
            List<PdfUnderstandingRegion> regions) {
            if (context.TableCandidates.Count == 0 || lines.Count == 0) return;

            foreach (PdfUnderstandingTableCandidate table in context.TableCandidates) {
                context.ConsumeWork();
                if (string.Equals(table.DetectionKind, "leaders", StringComparison.OrdinalIgnoreCase)) continue;
                var sourceLines = new HashSet<PdfUnderstandingLine>(table.SourceLines);
                var matchedIndexes = new List<int>();
                foreach (int index in remaining) {
                    context.ConsumeWork();
                    if (sourceLines.Contains(lines[index])) matchedIndexes.Add(index);
                }
                int[] tableLineIndexes = CopyAndSort(
                    context,
                    matchedIndexes,
                    (first, second) => {
                        PdfUnderstandingLine firstLine = lines[first];
                        PdfUnderstandingLine secondLine = lines[second];
                        if (firstLine.SourceKind == PdfLogicalContentSourceKind.Ocr &&
                            secondLine.SourceKind == PdfLogicalContentSourceKind.Ocr &&
                            firstLine.SourceSequence.HasValue && secondLine.SourceSequence.HasValue) {
                            int source = firstLine.SourceSequence.Value.CompareTo(secondLine.SourceSequence.Value);
                            if (source != 0) return source;
                        }
                        int baseline = lines[second].BaselineY.CompareTo(lines[first].BaselineY);
                        return baseline != 0 ? baseline : lines[first].XStart.CompareTo(lines[second].XStart);
                    });
                if (tableLineIndexes.Length < 2) continue;

                PdfUnderstandingLine[] tableLines = tableLineIndexes.Select(index => lines[index]).ToArray();
                foreach (int index in tableLineIndexes) remaining.Remove(index);
                double confidence = PdfInference.Clamp(tableLines.Average(static line => line.Confidence));
                regions.Add(new PdfUnderstandingRegion(tableLines, confidence, new[] {
                    new PdfInferenceEvidence(
                        "region-canonical-table",
                        "The page table-detection stage owns these aligned source lines.",
                        0.9D)
                }));
            }
        }

        private static int Find(int[] parent, int value) {
            while (parent[value] != value) {
                parent[value] = parent[parent[value]];
                value = parent[value];
            }
            return value;
        }

        private static void Union(int[] parent, int left, int right) {
            int leftRoot = Find(parent, left);
            int rightRoot = Find(parent, right);
            if (leftRoot != rightRoot) parent[rightRoot] = leftRoot;
        }

        private static bool AreSpatialNeighbors(PdfUnderstandingLine left, PdfUnderstandingLine right, double reach) {
            if (AngularDistance(left.RotationDegrees, right.RotationDegrees) > 4D) return false;
            double verticalGap = Math.Abs(left.BaselineY - right.BaselineY);
            double allowedVertical = Math.Max(left.FontSize, right.FontSize) * reach;
            double horizontalGap = left.XEnd < right.XStart ? right.XStart - left.XEnd : right.XEnd < left.XStart ? left.XStart - right.XEnd : 0D;
            double allowedHorizontal = Math.Max(18D, Math.Max(left.FontSize, right.FontSize) * 2D);
            bool overlapsHorizontally = left.XStart <= right.XEnd + allowedHorizontal && right.XStart <= left.XEnd + allowedHorizontal;
            return verticalGap <= allowedVertical && overlapsHorizontally && horizontalGap <= allowedHorizontal;
        }
    }

    private sealed class AdvancedSemanticClassificationStage : IPdfSemanticClassificationStage {
        public IReadOnlyList<PdfUnderstandingSemanticElement> Classify(PdfUnderstandingPageContext context, IReadOnlyList<PdfUnderstandingRegion> orderedRegions) {
            double median = GetBodyFontSize(orderedRegions);
            var result = new List<PdfUnderstandingSemanticElement>(orderedRegions.Count);
            var pageRegions = new ClassificationRegions(context, orderedRegions);
            for (int index = 0; index < orderedRegions.Count; index++) {
                context.ConsumeWork();
                PdfUnderstandingRegion region = orderedRegions[index];
                (PdfUnderstandingSemanticKind kind, double confidence, string code, string message) = Classify(context, region, index, pageRegions, median);
                result.Add(new PdfUnderstandingSemanticElement(region, kind, confidence, new[] { new PdfInferenceEvidence(code, message, confidence - 0.5D) }));
            }
            return result.AsReadOnly();
        }

        private static (PdfUnderstandingSemanticKind Kind, double Confidence, string Code, string Message) Classify(
            PdfUnderstandingPageContext context,
            PdfUnderstandingRegion region,
            int regionIndex,
            ClassificationRegions pageRegions,
            double median) {
            string text = region.Text.Trim();
            double largest = region.Lines.Max(static line => line.FontSize);
            if (pageRegions.IsTable[regionIndex]) return (PdfUnderstandingSemanticKind.Table, 0.93D, "semantic.canonical-table", "The canonical layout engine recovered the region as a validated table.");
            if (IsAdjacentTableCaption(context, region, regionIndex, pageRegions)) return (PdfUnderstandingSemanticKind.Caption, 0.78D, "semantic.table-caption-geometry", "A compact line is immediately adjacent to and aligned with a validated table.");
            if (PdfImageRegionDetectionStage.IsAdjacentImageCaption(context, region)) return (PdfUnderstandingSemanticKind.Caption, 0.8D, "semantic.figure-caption-geometry", "A compact region is immediately adjacent to and aligned with a positioned image.");
            if (IsNumberedHeading(region, text, largest, median)) return (PdfUnderstandingSemanticKind.Heading, 0.84D, "semantic.numbered-heading", "A single short numbered line is set materially larger than the body text.");
            bool isBoldLead = IsBoldLead(context, region, regionIndex, pageRegions, text);
            if (isBoldLead && char.IsDigit(text[0])) return (PdfUnderstandingSemanticKind.Heading, 0.75D, "semantic.bold-lead", "A short bold line introduces the text below it.");
            if (ContentStructureExtractor.IsListItemText(text)) return (PdfUnderstandingSemanticKind.ListItem, 0.9D, "semantic-list-marker", "The region begins with a bullet or numbered marker.");
            // Figures such as KPI values, totals and page numbers are often set large, but text without any letters
            // cannot introduce a section.
            if (!HasLetter(text)) return (PdfUnderstandingSemanticKind.Paragraph, 0.7D, "semantic.non-textual-prominent-value", "Large or prominent text without letters is a value, not a heading.");
            if (IsLocalTypographicLead(context, region, regionIndex, pageRegions)) return (PdfUnderstandingSemanticKind.Heading, 0.8D, "semantic.local-font-transition", "A compact line is materially larger than the nearby aligned content it introduces.");
            if (median > 0D && largest >= median * 1.2D) return (PdfUnderstandingSemanticKind.Heading, 0.82D, "semantic.large-font", "The region font is materially larger than the page median.");
            if (isBoldLead) return (PdfUnderstandingSemanticKind.Heading, 0.75D, "semantic.bold-lead", "A short bold line introduces the text below it.");
            if (IsCenteredSpanningBand(context, region, regionIndex, pageRegions)) return (PdfUnderstandingSemanticKind.Heading, 0.76D, "semantic.centered-spanning-band", "A compact centered line forms a band above or below two separated content columns.");
            return (PdfUnderstandingSemanticKind.Paragraph, 0.72D, "semantic.body-region", "No stronger business-document semantic signal was found.");
        }

        /// <summary>
        /// The page's reference (body) font size, taken from running text. Lines of validated tables are left out,
        /// and every line is weighted by its length, so a dashboard whose 9 pt chart axes, legends and table cells
        /// outnumber its 11 pt prose still measures the prose. Lines without words (axis values, KPI figures) only
        /// count when nothing else is on the page.
        /// </summary>
        internal static double GetBodyFontSize(IReadOnlyList<PdfUnderstandingRegion> regions) {
            var running = new List<PdfUnderstandingLine>();
            var all = new List<PdfUnderstandingLine>();
            foreach (PdfUnderstandingRegion region in regions) {
                bool table = region.Evidence.Any(static evidence => string.Equals(evidence.Code, "region-canonical-table", StringComparison.Ordinal));
                foreach (PdfUnderstandingLine line in region.Lines) {
                    all.Add(line);
                    if (!table && HasLetter(line.Text)) running.Add(line);
                }
            }
            return GetBodyFontSize(running.Count > 0 ? running : all);
        }

        /// <summary>
        /// The larger of the median line size and the length-weighted median size (the size that carries half of
        /// the text). Many short labels cannot pull the body below the prose, and one long footnote cannot pull it
        /// below the ordinary lines. Pages with fewer than five lines use the length-weighted size alone.
        /// </summary>
        internal static double GetBodyFontSize(IEnumerable<PdfUnderstandingLine> lines) {
            (double Size, int Weight)[] weighted = lines
                .Select(static line => (line.FontSize, Math.Max(1, line.Text.Trim().Length)))
                .OrderBy(static item => item.Item1)
                .ToArray();
            if (weighted.Length == 0) return 0D;
            // On a short page a few large headings outvote the body line by line (two headings, one paragraph).
            if (weighted.Length < 5) return GetLengthWeightedMedian(weighted);
            double lineMedian = weighted[(weighted.Length - 1) / 2].Size;
            return Math.Max(lineMedian, GetLengthWeightedMedian(weighted));
        }

        private static double GetLengthWeightedMedian((double Size, int Weight)[] weighted) {
            long total = weighted.Sum(static item => (long)item.Weight);
            long cumulative = 0;
            foreach ((double size, int weight) in weighted) {
                cumulative += weight;
                if (cumulative * 2 >= total) return size;
            }
            return weighted[weighted.Length - 1].Size;
        }

        /// <summary>
        /// True when the text reads as words rather than a value: "1.8 h", "94.2%" or "Q3" are figures with a unit.
        /// </summary>
        /// <summary>
        /// True for a section number such as "2. Revenue by region" set in a heading size. A list item shares the
        /// marker, but it is set in the body size or reads as a sentence.
        /// </summary>
        internal static bool IsNumberedHeading(PdfUnderstandingRegion region, string text, double largest, double median) {
            if (median <= 0D || region.Lines.Count != 1 || largest < median * 1.2D) return false;
            if (!ContentStructureExtractor.TryParseListItemText(text, out string marker, out string body, out _)) return false;
            if (marker.Length == 0 || !char.IsDigit(marker[0]) || body.Length == 0) return false;
            if (PdfUnicodeScalarAnalysis.CountScalars(body) > 90 || ContentStructureExtractor.EndsWithSentenceTerminal(body)) return false;
            return HasLetter(body);
        }

        internal static bool HasLetter(string text) {
            int letters = 0, digits = 0;
            for (int index = 0; index < text.Length; index++) {
                if (char.IsLetter(text[index])) letters++;
                else if (char.IsDigit(text[index])) digits++;
            }
            return letters >= 3 || letters > 0 && letters > digits * 2;
        }

        private static bool IsAdjacentTableCaption(
            PdfUnderstandingPageContext context,
            PdfUnderstandingRegion candidate,
            int candidateIndex,
            ClassificationRegions pageRegions) {
            string text = candidate.Text.Trim();
            if (candidate.Lines.Count != 1 || text.Length == 0 || PdfUnicodeScalarAnalysis.CountScalars(text) > 320) return false;

            PdfVisualBounds candidateBounds = pageRegions.GetBounds(candidateIndex);
            double candidateWidth = candidateBounds.Right - candidateBounds.Left;
            double maximumGap = Math.Max(6D, candidate.Lines[0].FontSize * 1.75D);
            foreach (int regionIndex in pageRegions.TableIndices) {
                context.ConsumeWork();
                PdfUnderstandingRegion table = pageRegions.Regions[regionIndex];
                if (ReferenceEquals(candidate, table)) continue;

                PdfVisualBounds tableBounds = pageRegions.GetBounds(regionIndex);
                double tableWidth = tableBounds.Right - tableBounds.Left;
                if (candidateWidth <= 0D || tableWidth <= 0D || candidateWidth > tableWidth * 1.1D) continue;
                double tableMedianFontSize = pageRegions.GetMedianFontSize(regionIndex);
                if (candidate.Lines[0].FontSize > tableMedianFontSize * 0.95D) continue;
                double overlap = Math.Min(candidateBounds.Right, tableBounds.Right) - Math.Max(candidateBounds.Left, tableBounds.Left);
                if (overlap <= 0D || overlap / candidateWidth < 0.8D) continue;

                double aboveGap = tableBounds.Top - candidateBounds.Bottom;
                double belowGap = candidateBounds.Top - tableBounds.Bottom;
                if ((aboveGap >= -1D && aboveGap <= maximumGap) ||
                    (belowGap >= -1D && belowGap <= maximumGap)) return true;
            }
            return false;
        }

        private static bool IsLocalTypographicLead(
            PdfUnderstandingPageContext context,
            PdfUnderstandingRegion candidate,
            int candidateIndex,
            ClassificationRegions pageRegions) {
            if (candidate.Lines.Count != 1 || candidate.Text.Trim().Length == 0) return false;
            PdfVisualBounds candidateBounds = pageRegions.GetBounds(candidateIndex);
            double candidateFontSize = candidate.Lines[0].FontSize;
            double maximumGap = Math.Max(18D, candidateFontSize * 4D);
            double bestGap = double.MaxValue;
            int bestIndex = -1;
            double introducedFontSize = 0D;
            int[]? byTop = double.IsNaN(candidateBounds.Bottom) ? null : pageRegions.GetNonTableIndicesByTop();
            if (byTop is null) {
                for (int regionIndex = 0; regionIndex < pageRegions.Count; regionIndex++) {
                    context.ConsumeWork();
                    if (pageRegions.IsTable[regionIndex]) continue;
                    Consider(regionIndex);
                }
            } else {
                // Only regions whose top lies within the gap window can be introduced by the candidate.
                int low = 0;
                int high = byTop.Length;
                while (low < high) {
                    int middle = low + (high - low) / 2;
                    if (pageRegions.GetBounds(byTop[middle]).Top - candidateBounds.Bottom >= -1D) high = middle;
                    else low = middle + 1;
                }
                context.ConsumeWork();
                for (int position = low; position < byTop.Length; position++) {
                    context.ConsumeWork();
                    double gap = pageRegions.GetBounds(byTop[position]).Top - candidateBounds.Bottom;
                    if (gap > maximumGap || gap > bestGap) break;
                    Consider(byTop[position]);
                }
            }
            return introducedFontSize > 0D && candidateFontSize >= introducedFontSize * 1.2D;

            void Consider(int regionIndex) {
                PdfUnderstandingRegion region = pageRegions.Regions[regionIndex];
                if (ReferenceEquals(candidate, region)) return;
                PdfVisualBounds bounds = pageRegions.GetBounds(regionIndex);
                double gap = bounds.Top - candidateBounds.Bottom;
                if (gap < -1D || gap > maximumGap) return;
                double horizontalOverlap = Math.Min(candidateBounds.Right, bounds.Right) - Math.Max(candidateBounds.Left, bounds.Left);
                bool aligned = horizontalOverlap > 0D || Math.Abs(candidateBounds.Left - bounds.Left) <= candidateFontSize * 2D;
                // The first region in page order wins among equal gaps.
                if (!aligned || gap > bestGap || gap == bestGap && regionIndex > bestIndex) return;
                bestGap = gap;
                bestIndex = regionIndex;
                introducedFontSize = region.Lines.Max(static line => line.FontSize);
            }
        }

        /// <summary>
        /// Whether a short region is all bold and stands above text that is not, on a page whose text is mostly not bold:
        /// a heading in the size of the body. Bold table cells, totals and labels have no such text right below them.
        /// </summary>
        private static bool IsBoldLead(PdfUnderstandingPageContext context, PdfUnderstandingRegion candidate, int candidateIndex,
            ClassificationRegions pageRegions, string text) {
            const int MaximumLength = 160;
            if (candidate.Lines.Count > 2 || PdfUnicodeScalarAnalysis.CountScalars(text) > MaximumLength || !HasLetter(text) ||
                ContentStructureExtractor.EndsWithSentenceTerminal(text) && !EndsWithQuestion(text) || EndsWithSeparator(text) ||
                !candidate.Lines.All(IsBold) || pageRegions.BoldShare > 0.4D) return false;
            PdfVisualBounds bounds = pageRegions.GetBounds(candidateIndex);
            double size = candidate.Lines[0].FontSize;
            int nearest = -1;
            double nearestGap = size * 5D;
            for (int index = 0; index < pageRegions.Count; index++) {
                context.ConsumeWork();
                if (index == candidateIndex) continue;
                PdfVisualBounds other = pageRegions.GetBounds(index);
                // A cell or a label has something beside it.
                if (Math.Min(other.Bottom, bounds.Bottom) - Math.Max(other.Top, bounds.Top) > size * 0.3D) return false;
                double gap = other.Top - bounds.Bottom;
                if (gap < -1D || gap >= nearestGap || other.Left > bounds.Left + size * 4D || other.Right <= bounds.Left) continue;
                nearest = index;
                nearestGap = gap;
            }
            if (nearest < 0) return false;
            if (pageRegions.IsTable[nearest]) return true;
            PdfUnderstandingLine first = pageRegions.Regions[nearest].Lines[0];
            // One heading can follow another.
            return !IsBold(first) && HasLetter(pageRegions.Regions[nearest].Text) || first.FontSize < size * 0.95D;
        }

        private static bool EndsWithQuestion(string text) => text.TrimEnd() is { Length: > 0 } trimmed && trimmed[trimmed.Length - 1] is '?' or '\u061F' or '\uFF1F';

        private static bool EndsWithSeparator(string text) => text.TrimEnd() is { Length: > 0 } trimmed &&
            trimmed[trimmed.Length - 1] is ',' or ';' or '\u060C' or '\u061B' or '\uFF0C' or '\uFF1B';

        private static bool IsCenteredSpanningBand(
            PdfUnderstandingPageContext context,
            PdfUnderstandingRegion candidate,
            int candidateIndex,
            ClassificationRegions pageRegions) {
            if (candidate.Lines.Count != 1 || candidate.Text.Trim().Length == 0) return false;
            PdfVisualBounds candidateBounds = pageRegions.GetBounds(candidateIndex);
            (double pageWidth, _) = context.GetVisualSize();
            double candidateWidth = candidateBounds.Right - candidateBounds.Left;
            double pageCenter = pageWidth / 2D;
            double candidateCenter = (candidateBounds.Left + candidateBounds.Right) / 2D;
            if (candidateWidth <= 0D || candidateWidth > pageWidth * 0.65D ||
                candidateBounds.Left > pageCenter || candidateBounds.Right < pageCenter ||
                Math.Abs(candidateCenter - pageCenter) > Math.Max(12D, pageWidth * 0.12D)) return false;
            // The last line of a paragraph can end near the middle of the page. A centred line starts inside the text and ends as far
            // from its right side as it starts from its left one.
            string text = candidate.Text.Trim();
            if (EndsWithSeparator(text) || text[text.Length - 1] is '.' or '\u3002' || char.IsLower(text[0])) return false;
            (double textLeft, double textRight) = pageRegions.GetTextSides();
            double fontSize = candidate.Lines[0].FontSize;
            double leftSpace = candidateBounds.Left - textLeft, rightSpace = textRight - candidateBounds.Right;
            if (textRight > textLeft && (leftSpace < fontSize * 1.5D || Math.Abs(leftSpace - rightSpace) > Math.Max(fontSize * 3D, (textRight - textLeft) * 0.08D))) return false;

            bool hasLeftColumn = false;
            bool hasRightColumn = false;
            for (int regionIndex = 0; regionIndex < pageRegions.Count; regionIndex++) {
                context.ConsumeWork();
                PdfUnderstandingRegion region = pageRegions.Regions[regionIndex];
                if (ReferenceEquals(candidate, region)) continue;
                PdfVisualBounds bounds = pageRegions.GetBounds(regionIndex);
                bool separatedVertically = bounds.Top >= candidateBounds.Bottom || bounds.Bottom <= candidateBounds.Top;
                if (!separatedVertically) continue;
                double center = (bounds.Left + bounds.Right) / 2D;
                if (center < pageCenter - pageWidth * 0.08D) hasLeftColumn = true;
                if (center > pageCenter + pageWidth * 0.08D) hasRightColumn = true;
                if (hasLeftColumn && hasRightColumn) return true;
            }
            return false;
        }

        /// <summary>Per-page region facts shared by the pairwise classification rules.</summary>
        private sealed class ClassificationRegions {
            private readonly PdfUnderstandingPageContext _context;
            private readonly PdfVisualBounds[] _bounds;
            private readonly bool[] _hasBounds;
            private int[]? _nonTableIndicesByTop;
            private bool _nonTableIndicesByTopUnavailable;
            private double?[]? _medianFontSizes;

            internal ClassificationRegions(PdfUnderstandingPageContext context, IReadOnlyList<PdfUnderstandingRegion> regions) {
                _context = context;
                Regions = regions;
                _bounds = new PdfVisualBounds[regions.Count];
                _hasBounds = new bool[regions.Count];
                IsTable = new bool[regions.Count];
                var tables = new List<int>();
                for (int index = 0; index < regions.Count; index++) {
                    IsTable[index] = regions[index].Evidence.Any(static evidence => string.Equals(evidence.Code, "region-canonical-table", StringComparison.Ordinal));
                    if (IsTable[index]) tables.Add(index);
                }
                TableIndices = tables.ToArray();
            }

            internal IReadOnlyList<PdfUnderstandingRegion> Regions { get; }
            internal int Count => Regions.Count;
            internal bool[] IsTable { get; }
            internal int[] TableIndices { get; }

            private (double Left, double Right)? _textSides;
            private double? _boldShare;

            /// <summary>The left and right side of the page's text, from its regions of several lines; equal when it has none.</summary>
            internal (double Left, double Right) GetTextSides() {
                if (_textSides is { } known) return known;
                double left = double.MaxValue, right = double.MinValue;
                for (int index = 0; index < Count; index++) {
                    if (Regions[index].Lines.Count < 2) continue;
                    PdfVisualBounds bounds = GetBounds(index);
                    left = Math.Min(left, bounds.Left);
                    right = Math.Max(right, bounds.Right);
                }
                _textSides = right > left ? (left, right) : (0D, 0D);
                return _textSides.Value;
            }

            /// <summary>The part of the page's text outside its tables that is bold.</summary>
            internal double BoldShare {
                get {
                    if (_boldShare is double known) return known;
                    long bold = 0, all = 0;
                    for (int index = 0; index < Count; index++) {
                        if (IsTable[index]) continue;
                        foreach (PdfUnderstandingLine line in Regions[index].Lines) {
                            all += line.Text.Length;
                            if (IsBold(line)) bold += line.Text.Length;
                        }
                    }
                    _boldShare = all == 0 ? 0D : (double)bold / all;
                    return _boldShare.Value;
                }
            }

            internal PdfVisualBounds GetBounds(int index) {
                if (!_hasBounds[index]) {
                    _bounds[index] = GetVisualBounds(_context, Regions[index]);
                    _hasBounds[index] = true;
                }
                return _bounds[index];
            }

            /// <summary>The region's median line font size (the lower middle one for an even count), worked out once.</summary>
            internal double GetMedianFontSize(int index) {
                _medianFontSizes ??= new double?[Count];
                if (_medianFontSizes[index] is double cached) return cached;
                double[] fontSizes = Regions[index].Lines
                    .Select(static line => line.FontSize)
                    .OrderBy(static size => size)
                    .ToArray();
                double median = fontSizes[(fontSizes.Length - 1) / 2];
                _medianFontSizes[index] = median;
                return median;
            }

            /// <summary>Non-table region indices ordered by visual top, then page order; null when a top is NaN.</summary>
            internal int[]? GetNonTableIndicesByTop() {
                if (_nonTableIndicesByTop is not null || _nonTableIndicesByTopUnavailable) return _nonTableIndicesByTop;
                var indices = new List<int>(Count - TableIndices.Length);
                for (int index = 0; index < Count; index++) {
                    if (IsTable[index]) continue;
                    if (double.IsNaN(GetBounds(index).Top)) {
                        _nonTableIndicesByTopUnavailable = true;
                        return null;
                    }
                    indices.Add(index);
                }
                _context.ConsumeWork(indices.Count + 1L);
                int[] sorted = indices.ToArray();
                Array.Sort(sorted, (left, right) => {
                    int byTop = _bounds[left].Top.CompareTo(_bounds[right].Top);
                    return byTop != 0 ? byTop : left.CompareTo(right);
                });
                return _nonTableIndicesByTop = sorted;
            }
        }

        private static PdfVisualBounds GetVisualBounds(PdfUnderstandingPageContext context, PdfUnderstandingRegion region) {
            PdfLogicalVisualBounds[] directBounds = region.Lines
                .Select(static line => line.VisualBounds)
                .Where(static bounds => bounds is not null)
                .Cast<PdfLogicalVisualBounds>()
                .ToArray();
            if (directBounds.Length == region.Lines.Count) {
                return new PdfVisualBounds(
                    directBounds.Min(static bounds => bounds.Left),
                    directBounds.Min(static bounds => bounds.Top),
                    directBounds.Max(static bounds => bounds.Right),
                    directBounds.Max(static bounds => bounds.Bottom));
            }
            double bottom = region.Lines.Min(static line => line.BaselineY - Math.Max(1D, line.FontSize * 0.25D));
            double top = region.Lines.Max(static line => line.BaselineY + Math.Max(1D, line.FontSize));
            return context.ToVisualBounds(region.XStart, bottom, region.XEnd, top);
        }

    }

    private sealed class BaselineGroup {
        internal BaselineGroup(double angle, double normal) { Angle = angle; Normal = normal; }
        internal double Angle { get; }
        internal double Normal { get; set; }
        internal bool IsProviderLine { get; init; }
        internal List<PdfUnderstandingWord> Words { get; } = new();
        // Words ordered along the baseline, computed once after grouping, and the work that ordering cost.
        internal PdfUnderstandingWord[]? AlongOrdered { get; set; }
        internal long AlongOrderWork { get; set; }
    }

    // The baseline of a word on a slant is known where the word starts, so its place there has to be taken as well.
    private static double WordAnchorX(PdfUnderstandingWord word, double radians) =>
        Math.Abs(Math.Sin(radians)) <= 0.0349D ? (word.XStart + word.XEnd) / 2D : Math.Cos(radians) >= 0D ? word.XStart : word.XEnd;
    internal static double NormalizeAngle(double value) { value %= 360D; if (value > 180D) value -= 360D; if (value <= -180D) value += 360D; return value; }
    private static double AngularDistance(double left, double right) { double distance = Math.Abs(NormalizeAngle(left) - NormalizeAngle(right)); return Math.Min(distance, 360D - distance); }
}

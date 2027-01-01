using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfAdvancedUnderstandingStages {
    private sealed partial class AdvancedLineGroupingStage : IPdfLineGroupingStage {
        public IReadOnlyList<PdfUnderstandingLine> GroupLines(PdfUnderstandingPageContext context, IReadOnlyList<PdfUnderstandingWord> words) {
            var sortedWords = new (double Angle, PdfUnderstandingWord Word)[words.Count];
            for (int index = 0; index < sortedWords.Length; index++) sortedWords[index] = (NormalizeAngle(words[index].RotationDegrees), words[index]);
            SortOwnedRange(
                context,
                sortedWords,
                0,
                sortedWords.Length,
                static (left, right) => {
                    int angle = left.Angle.CompareTo(right.Angle);
                    if (angle != 0) return angle;
                    int baseline = right.Word.BaselineY.CompareTo(left.Word.BaselineY);
                    return baseline != 0 ? baseline : left.Word.XStart.CompareTo(right.Word.XStart);
                });
            List<BaselineGroup> providerLines = TakeProviderLines(context, ref sortedWords);
            List<BaselineGroup> groups = TryGroupIsolatedHorizontalBaselines(context, sortedWords)
                ?? GroupIndexedBaselines(context, sortedWords);
            // Stricter merge limits keep every baseline on its own.
            if (context.LayoutOptions.LineMergeToleranceEm >= 0.6D && context.LayoutOptions.LineMergeMax.ToPoints() >= 2.5D) AttachRaisedAndLoweredWords(context, groups);
            groups.AddRange(providerLines);

            double providerGutterWidth = GetProviderGutterWidth(context, providerLines);
            var gutterAnchors = CollectGutterAnchors(context, groups, providerGutterWidth);
            var lines = new List<PdfUnderstandingLine>(groups.Count);
            PdfReadingDirection? equalDirection = IsMostlyRightToLeft(words) ? PdfReadingDirection.RightToLeft : null;
            foreach (BaselineGroup group in groups) {
                double radians = group.Angle * Math.PI / 180D;
                double normalX = -Math.Sin(radians);
                double normalY = Math.Cos(radians);
                PdfReadingDirection direction = ResolveGroupDirection(context, group.Words, equalDirection);
                PdfUnderstandingWord[] ordered = GetAlongOrdered(context, group);
                // Most baselines hold one line, which then reads the ordered words without a copy.
                List<int>? splits = null;
                double previousAlongEnd = double.NegativeInfinity;
                for (int i = 0; i < ordered.Length; i++) {
                    (double alongStart, double alongEnd) = GetProjectedAlongBounds(ordered[i], radians);
                    double splitGap = Math.Max(context.LayoutOptions.MinGutterWidth.ToPoints(), ordered[i].FontSize * (Math.Abs(group.Angle) > 2D ? 6D : 5D));
                    double gap = alongStart - previousAlongEnd;
                    bool repeatedGutter = gap >= GetOrdinaryGutterWidth(context, ordered[i]) &&
                        HasRepeatedGutter(gutterAnchors.Standard, group, alongStart) ||
                        gap >= GetRepeatedGutterWidth(context, ordered[i]) && HasRepeatedGutter(gutterAnchors.Prose, group, alongStart) &&
                        HasProseOnBothSides(context, ordered, i, radians) &&
                        HasClearGutter(context, groups, group, alongStart, ordered[i].FontSize, radians);
                    bool hangingMarker = splits is null && i == 1 && ContentStructureExtractor.IsHangingListMarker(ordered[0].Text, gap);
                    bool clear = !group.IsProviderLine || gap >= providerGutterWidth;
                    if (i > 0 && (gap > splitGap || repeatedGutter && clear) && !hangingMarker) (splits ??= new List<int>()).Add(i);
                    previousAlongEnd = Math.Max(previousAlongEnd, alongEnd);
                }
                int runCount = (splits?.Count ?? 0) + 1;
                for (int runIndex = 0, runStart = 0; runIndex < runCount; runIndex++) {
                    int runEnd = splits is not null && runIndex < splits.Count ? splits[runIndex] : ordered.Length;
                    PdfUnderstandingWord[] run = ordered;
                    if (runCount > 1) Array.Copy(ordered, runStart, run = new PdfUnderstandingWord[runEnd - runStart], 0, runEnd - runStart);
                    runStart = runEnd;
                    PdfUnderstandingWord[] runWords = OrderLogicalWords(context, run, direction);
                    string lineText = ComposeLineText(context, runWords, group.Angle, direction);
                    PdfDoubleAggregate normal = default, confidence = default;
                    int? lineSourceSequence = null;
                    foreach (PdfUnderstandingWord word in runWords) {
                        normal.Add((normalX * WordAnchorX(word, radians)) + (normalY * word.BaselineY));
                        confidence.Add(word.Confidence);
                        if (word.SourceSequence is int sequence &&
                            (lineSourceSequence is null || sequence < lineSourceSequence.Value)) {
                            lineSourceSequence = sequence;
                        }
                    }
                    double normalSpread = normal.Maximum - normal.Minimum;
                    lines.Add(new PdfUnderstandingLine(runWords, lineText, PdfInference.Clamp(confidence.Average - Math.Min(0.25D, normalSpread / 20D)), new[] {
                        new PdfInferenceEvidence("line-arbitrary-baseline", "Words share a projected baseline at " + FormatMeasure(group.Angle) + " degrees with " + FormatMeasure(normalSpread) + " point spread.", normalSpread <= 2D ? 0.9D : 0.3D)
                    },
                    sourceSequence: lineSourceSequence,
                    visualBounds: runWords.All(static word => word.VisualBounds is not null)
                        ? new PdfLogicalVisualBounds(runWords.Min(static word => word.VisualBounds!.Left),
                            runWords.Min(static word => word.VisualBounds!.Top), runWords.Max(static word => word.VisualBounds!.Right),
                            runWords.Max(static word => word.VisualBounds!.Bottom)) : null));
                }
            }
            SplitLinesAtGutters(context, lines);
            PdfReadingDirection pageDirection = ResolveInSourceSequenceOrder(context.LayoutOptions.ReadingDirection, words);
            PdfUnderstandingLine[] sortedLines = CopyAndSort(
                context,
                lines,
                (left, right) => {
                    int top = right.BaselineY.CompareTo(left.BaselineY);
                    return top != 0
                        ? top
                        : pageDirection == PdfReadingDirection.RightToLeft
                            ? right.XStart.CompareTo(left.XStart)
                            : left.XStart.CompareTo(right.XStart);
                });
            return sortedLines.Length == 0 ? Array.Empty<PdfUnderstandingLine>() : Array.AsReadOnly(sortedLines);
        }

        // Most lines are horizontal and lie exactly on one baseline. A negative zero is written with its sign.
        private static string FormatMeasure(double value) =>
            BitConverter.DoubleToInt64Bits(value) == 0L ? "0" : value.ToString("0.###", CultureInfo.InvariantCulture);

        // The lines of a recognition provider follow the pixels of a leaning or curved scan, which the upright boxes of its
        // words do not show. They are only split at column gaps.
        private static List<BaselineGroup> TakeProviderLines(PdfUnderstandingPageContext context, ref (double Angle, PdfUnderstandingWord Word)[] sortedWords) {
            var lines = new List<BaselineGroup>();
            Dictionary<int, BaselineGroup>? groups = null;
            foreach ((double angle, PdfUnderstandingWord word) in sortedWords) {
                if (word.ProviderLine is not int number) continue;
                context.ConsumeWork();
                double normal = GetGroupingNormal(word, angle * Math.PI / 180D, selectionAnchor: true);
                if (!(groups ??= new Dictionary<int, BaselineGroup>()).TryGetValue(number, out BaselineGroup? group)) {
                    group = new BaselineGroup(angle, normal) { IsProviderLine = true };
                    groups.Add(number, group);
                    lines.Add(group);
                }
                group.Words.Add(word);
                group.Normal = ((group.Normal * (group.Words.Count - 1)) + normal) / group.Words.Count;
            }
            if (lines.Count > 0) sortedWords = sortedWords.Where(static item => item.Word.ProviderLine is null).ToArray();
            return lines;
        }

        // Spaces after sentences, in justified lines and beside punctuation are often wider than others and can recur at the
        // same place by chance. A column gap is several times wider than the ordinary space of the page.
        private static double GetProviderGutterWidth(PdfUnderstandingPageContext context, List<BaselineGroup> providerLines) {
            var gaps = new List<double>();
            foreach (BaselineGroup group in providerLines) {
                double radians = group.Angle * Math.PI / 180D, previousEnd = double.NaN;
                foreach (PdfUnderstandingWord word in OrderAlong(context, group)) {
                    context.ConsumeWork();
                    (double start, double end) = GetProjectedAlongBounds(word, radians);
                    if (start > previousEnd) gaps.Add(start - previousEnd);
                    previousEnd = double.IsNaN(previousEnd) ? end : Math.Max(previousEnd, end);
                }
            }
            if (gaps.Count == 0) return 0D;
            gaps.Sort();
            return gaps[gaps.Count / 2] * 3D;
        }

        /// <summary>Measures the lean of the lines of recognized words, whose boxes are upright, along their common direction.</summary>
        private static double GetSelectionBoxSlope(PdfUnderstandingPageContext context, (double Angle, PdfUnderstandingWord Word)[] sortedWords) {
            var boxes = new List<(double, double, double, double)>();
            double? common = null;
            foreach ((double angle, PdfUnderstandingWord word) in sortedWords) {
                if (!word.IsSelectionBox) continue;
                common ??= angle;
                if (Math.Abs(angle - common.Value) > 0.5D) return 0D;
                double radians = angle * Math.PI / 180D;
                (double start, double end) = GetProjectedAlongBounds(word, radians);
                boxes.Add((start, end, GetGroupingNormal(word, radians, selectionAnchor: true), word.FontSize));
            }
            return PdfSelectionBoxSkew.Estimate(boxes, context.ConsumeWork);
        }

        private static List<BaselineGroup> GroupIndexedBaselines(
            PdfUnderstandingPageContext context,
            (double Angle, PdfUnderstandingWord Word)[] sortedWords) {
            double slope = GetSelectionBoxSlope(context, sortedWords);
            var groups = new List<BaselineGroup>();
            var spatialIndex = new BaselineIndex();
            foreach ((double angle, PdfUnderstandingWord word) in sortedWords) {
                context.ConsumeWork();
                double radians = angle * Math.PI / 180D;
                bool selectionAnchor = IsSelectionAnchor(word);
                double normal = GetGroupingNormal(word, radians, selectionAnchor);
                if (slope != 0D && word.IsSelectionBox) normal -= slope * ProjectAlong(word, radians);
                double tolerance = Math.Max(0.75D, Math.Min(context.LayoutOptions.LineMergeMax.ToPoints(), word.FontSize * context.LayoutOptions.LineMergeToleranceEm));
                if (selectionAnchor) tolerance = Math.Max(tolerance,
                    Math.Min(context.LayoutOptions.LineMergeMax.ToPoints() * 2D, word.FontSize * 0.2D));
                BaselineGroup? group = FindIndexedGroup(context, spatialIndex, angle, normal, tolerance, selectionAnchor);
                (int Angle, int Normal) previousKey = default;
                if (group is null) {
                    group = new BaselineGroup(angle, normal);
                    groups.Add(group);
                    AddToIndex(spatialIndex, group);
                } else {
                    previousKey = IndexKey(group.Angle, group.Normal);
                }
                group.Words.Add(word);
                group.Normal = ((group.Normal * (group.Words.Count - 1)) + normal) / group.Words.Count;
                if (group.Words.Count > 1) MoveInIndex(spatialIndex, group, previousKey);
            }
            return groups;
        }

        private static PdfUnderstandingWord[] OrderLogicalWords(PdfUnderstandingPageContext context,
            PdfUnderstandingWord[] visualWords, PdfReadingDirection direction) {
            if (context.LayoutOptions.ReadingDirection == PdfReadingDirection.LeftToRight) return visualWords.ToArray();
            context.ConsumeWork(visualWords.Length);
            PdfUnderstandingWord[] ordered = PdfTextDirectionAnalysis.RestoreLogicalFragmentOrder(
                visualWords, static word => word.Text, direction, ArePartedOnLine, context.CancellationToken);
            // A decoded run may already carry a logical multiword replacement. Preserve that
            // run's internal sequence while reordering independent positioned fragments around it.
            for (int start = 0; start < ordered.Length;) {
                int end = start + 1;
                while (end < ordered.Length && SharesSourceRun(ordered[start].SourceRuns, ordered[end].SourceRuns)) end++;
                // Glyphs painted from left to right have no logical sequence to preserve.
                if (end - start > 1 && ordered[start].SourceRuns.All(static run => run.VisualGlyphLengths is null &&
                        (run.HasActualText || run.Text.Any(char.IsLetterOrDigit))) &&
                    AllHaveSourceSequence(ordered, start, end)) {
                    SortOwnedRange(context, ordered, start, end - start,
                        static (left, right) => Nullable.Compare(left.SourceSequence, right.SourceSequence));
                }
                start = end;
            }
            return ordered;
        }

        private static bool ArePartedOnLine(PdfUnderstandingWord left, PdfUnderstandingWord right) =>
            right.XStart - left.XEnd > Math.Max(left.FontSize, right.FontSize) * 0.1D && Math.Abs(left.RotationDegrees) <= 2D;

        private static bool AllHaveSourceSequence(PdfUnderstandingWord[] words, int start, int end) {
            for (int index = start; index < end; index++) {
                if (!words[index].SourceSequence.HasValue) return false;
            }
            return true;
        }

        // The direction of a group's first strongly directional word in source order. The words are sorted in a
        // pooled copy, charged as the sorted copy this replaces, so the page budget sees the same work.
        private static PdfReadingDirection ResolveGroupDirection(PdfUnderstandingPageContext context, List<PdfUnderstandingWord> words, PdfReadingDirection? equalDirection) {
            int count = words.Count;
            PdfUnderstandingWord[] sorted = System.Buffers.ArrayPool<PdfUnderstandingWord>.Shared.Rent(Math.Max(1, count));
            try {
                words.CopyTo(sorted, 0);
                SortOwnedRange(context, sorted, 0, count,
                    static (left, right) => Nullable.Compare(left.SourceSequence, right.SourceSequence));
                PdfReadingDirection requested = context.LayoutOptions.ReadingDirection;
                if (requested != PdfReadingDirection.Auto) return requested;
                PdfReadingDirection first = PdfReadingDirection.LeftToRight;
                for (int index = 0; index < count; index++) {
                    OfficeTextDirection direction = OfficeTextElements.ResolveBaseDirection(sorted[index].Text);
                    if (direction == OfficeTextDirection.Auto) continue;
                    if (direction == OfficeTextDirection.RightToLeft) first = PdfReadingDirection.RightToLeft;
                    break;
                }
                return ResolvePaintedDirection(sorted, count, first, equalDirection);
            } finally {
                System.Buffers.ArrayPool<PdfUnderstandingWord>.Shared.Return(sorted, clearArray: true);
            }
        }

        // Same result as resolving over the words stably ordered by source sequence (missing sequences first):
        // the first strongly directional word under that order decides.
        private static PdfReadingDirection ResolveInSourceSequenceOrder(PdfReadingDirection requested, IReadOnlyList<PdfUnderstandingWord> words) {
            if (requested != PdfReadingDirection.Auto) return requested;
            PdfUnderstandingWord? first = null;
            OfficeTextDirection firstDirection = OfficeTextDirection.Auto;
            for (int index = 0; index < words.Count; index++) {
                PdfUnderstandingWord word = words[index];
                if (first is not null && Nullable.Compare(word.SourceSequence, first.SourceSequence) >= 0) continue;
                OfficeTextDirection direction = OfficeTextElements.ResolveBaseDirection(word.Text);
                if (direction is not (OfficeTextDirection.RightToLeft or OfficeTextDirection.LeftToRight)) continue;
                first = word;
                firstDirection = direction;
            }
            return ResolvePaintedDirection(words, words.Count,
                firstDirection == OfficeTextDirection.RightToLeft ? PdfReadingDirection.RightToLeft : PdfReadingDirection.LeftToRight);
        }

        // On a page of right-to-left text, a line of one such word and one left-to-right word is one of its lines too.
        private static bool IsMostlyRightToLeft(IReadOnlyList<PdfUnderstandingWord> words) {
            int leftToRight = 0, rightToLeft = 0;
            foreach (PdfUnderstandingWord word in words) {
                OfficeTextDirection direction = OfficeTextElements.ResolveBaseDirection(word.Text);
                if (direction == OfficeTextDirection.RightToLeft) rightToLeft++;
                else if (direction == OfficeTextDirection.LeftToRight) leftToRight++;
            }
            return rightToLeft >= 10 && rightToLeft > leftToRight * 4;
        }

        private static PdfReadingDirection ResolvePaintedDirection(IReadOnlyList<PdfUnderstandingWord> words, int count,
            PdfReadingDirection sourceDirection, PdfReadingDirection? equalDirection = null) {
            bool mayHoldRightToLeft = false;
            IReadOnlyList<PdfTextSpan>? checkedRuns = null;
            for (int index = 0; index < count && !mayHoldRightToLeft; index++) {
                IReadOnlyList<PdfTextSpan> runs = words[index].SourceRuns;
                if (ReferenceEquals(runs, checkedRuns)) continue;
                mayHoldRightToLeft = PdfTextDirectionAnalysis.MayHoldRightToLeftLetters(runs);
                checkedRuns = runs;
            }
            if (!mayHoldRightToLeft) return sourceDirection;

            var painted = new PdfTextDirectionAnalysis.PaintedDirection();
            PdfTextSpan? previous = null;
            for (int index = 0; index < count; index++) {
                IReadOnlyList<PdfTextSpan> runs = words[index].SourceRuns;
                for (int runIndex = 0; runIndex < runs.Count; runIndex++) {
                    PdfTextSpan run = runs[runIndex];
                    if (ReferenceEquals(run, previous)) continue;
                    painted.Add(run);
                    previous = run;
                }
            }
            return painted.Resolve(sourceDirection, equalDirection);
        }

        private static double GetGroupingNormal(PdfUnderstandingWord word, double radians, bool selectionAnchor) {
            double normal = (-Math.Sin(radians) * WordAnchorX(word, radians)) + (Math.Cos(radians) * word.BaselineY);
            // Invisible ActualText anchors describe selection boxes, whose lower edges depend on
            // the recognized glyphs. Their centers are a better line-alignment signal. Keep the
            // original baseline and bounds on the word so extraction never changes selection geometry.
            if (selectionAnchor)
                normal += word.FontSize * 0.5D;
            return normal;
        }

        private static bool IsSelectionAnchor(PdfUnderstandingWord word) {
            if (word.IsSelectionBox) return true;
            IReadOnlyList<PdfTextSpan> runs = word.SourceRuns;
            for (int index = 0; index < runs.Count; index++) {
                if (!runs[index].HasActualText || runs[index].TextRenderingMode != 3) return false;
            }
            return runs.Count > 0;
        }

        private sealed class GutterAnchors {
            internal readonly Dictionary<(int Angle, long Along), (BaselineGroup First, bool Repeated)> Standard = new();
            internal readonly Dictionary<(int Angle, long Along), (BaselineGroup First, bool Repeated)> Prose = new();
        }

        private static GutterAnchors CollectGutterAnchors(
            PdfUnderstandingPageContext context, List<BaselineGroup> groups, double providerGutterWidth) {
            var anchors = new GutterAnchors();
            foreach (BaselineGroup group in groups) {
                double radians = group.Angle * Math.PI / 180D;
                PdfUnderstandingWord[] ordered = OrderAlong(context, group);
                double previousEnd = double.NegativeInfinity;
                for (int index = 0; index < ordered.Length; index++) {
                    context.ConsumeWork();
                    (double start, double end) = GetProjectedAlongBounds(ordered[index], radians);
                    double gap = start - previousEnd;
                    if (index > 0 && (!group.IsProviderLine || gap >= providerGutterWidth) && TryGutterKey(group, start, out var key)) {
                        if (gap >= GetOrdinaryGutterWidth(context, ordered[index])) Observe(anchors.Standard, group, key);
                        if (gap >= GetRepeatedGutterWidth(context, ordered[index]) &&
                            HasProseOnBothSides(context, ordered, index, radians) &&
                            HasClearGutter(context, groups, group, start, ordered[index].FontSize, radians)) {
                            Observe(anchors.Prose, group, key);
                        }
                    }
                    previousEnd = Math.Max(previousEnd, end);
                }
            }
            return anchors;

            static void Observe(Dictionary<(int Angle, long Along), (BaselineGroup First, bool Repeated)> map,
                BaselineGroup group, (int Angle, long Along) key) {
                if (map.TryGetValue(key, out var existing)) {
                    if (!ReferenceEquals(existing.First, group)) map[key] = (existing.First, true);
                } else map.Add(key, (group, false));
            }
        }

        // Repeated spaces inside justified prose are not columns. A narrow
        // gutter must remain free of words on nearby baselines as well.
        private static bool HasClearGutter(PdfUnderstandingPageContext context,
            List<BaselineGroup> groups, BaselineGroup candidate, double end, double fontSize, double radians) {
            double start = end - Math.Min(context.LayoutOptions.MinGutterWidth.ToPoints(), Math.Max(6D, fontSize * 0.8D));
            foreach (BaselineGroup group in groups) {
                context.ConsumeWork();
                if (Math.Abs(group.Angle - candidate.Angle) > 2D ||
                    Math.Abs(group.Normal - candidate.Normal) > fontSize * 6D) continue;
                foreach (PdfUnderstandingWord word in group.Words) {
                    context.ConsumeWork();
                    if (GetProjectedAlongEnd(word, radians) > start + 0.5D &&
                        GetProjectedAlongStart(word, radians) < end - 0.5D) return false;
                }
            }
            return true;
        }

        private static double GetOrdinaryGutterWidth(PdfUnderstandingPageContext context, PdfUnderstandingWord word) =>
            Math.Min(context.LayoutOptions.MinGutterWidth.ToPoints(), Math.Max(9D, word.FontSize * 1.5D));

        // A narrow repeated gap needs prose on either side. Aligned short table
        // cells also repeat their gaps, but splitting those changes row text.
        private static bool HasProseOnBothSides(PdfUnderstandingPageContext context,
            PdfUnderstandingWord[] words, int split, double radians) {
            if (split <= 0 || split >= words.Length) return false;
            double angle = radians * 180D / Math.PI;
            return Count(-1, split - 1) >= 3 && Count(1, split) >= 3;

            int Count(int step, int start) {
                // Positioned word artifacts can be individual glyphs. Use the
                // line composer's boundaries, counting alphabetic words only.
                int count = 0;
                bool hasLetters = PdfUnicodeScalarAnalysis.ContainsLetter(words[start].Text);
                for (int index = start + step; index >= 0 && index < words.Length && count < 3; index += step) {
                    context.ConsumeWork();
                    int left = Math.Min(index, index - step), right = left + 1;
                    double gap = GetProjectedAlongStart(words[right], radians) - GetProjectedAlongEnd(words[left], radians);
                    if (gap >= GetRepeatedGutterWidth(context, words[right])) break;
                    if (NeedsSyntheticSpace(words[left], words[right], angle, PdfReadingDirection.LeftToRight)) {
                        if (hasLetters) count++;
                        if (count >= 3) return count;
                        hasLetters = false;
                    }
                    hasLetters |= PdfUnicodeScalarAnalysis.ContainsLetter(words[index].Text);
                }
                return count + (hasLetters ? 1 : 0);
            }
        }

        /// <summary>
        /// A gap that recurs at the same position on several baselines is a column gutter even when it is narrower than
        /// the page-level gutter option. Narrower gaps additionally require prose on both sides.
        /// </summary>
        private static double GetRepeatedGutterWidth(PdfUnderstandingPageContext context, PdfUnderstandingWord word) =>
            Math.Min(context.LayoutOptions.MinGutterWidth.ToPoints(), Math.Max(6D, Math.Max(1D, word.FontSize) * 0.8D));

        private static bool HasRepeatedGutter(Dictionary<(int Angle, long Along), (BaselineGroup First, bool Repeated)> anchors,
            BaselineGroup group, double start) {
            if (!TryGutterKey(group, start, out var key)) return false;
            for (int offset = -1; offset <= 1; offset++) {
                if (anchors.TryGetValue((key.Angle, key.Along + offset), out var candidate) &&
                    (candidate.Repeated || !ReferenceEquals(candidate.First, group))) return true;
            }
            return false;
        }

        private static bool TryGutterKey(BaselineGroup group, double start, out (int Angle, long Along) key) {
            key = default;
            if (double.IsNaN(start) || double.IsInfinity(start) || Math.Abs(start) >= long.MaxValue - 2048D) return false;
            key = ((int)Math.Round(group.Angle), (long)Math.Round(start));
            return true;
        }

        // Orders a group's words along its baseline once. Line splitting needs the same order
        // after gutter collection; it reuses the array and charges the same work again.
        private static PdfUnderstandingWord[] OrderAlong(PdfUnderstandingPageContext context, BaselineGroup group) {
            double radians = group.Angle * Math.PI / 180D;
            List<PdfUnderstandingWord> words = group.Words;
            var along = new double[words.Count];
            var positions = new int[words.Count];
            for (int index = 0; index < along.Length; index++) {
                along[index] = ProjectAlong(words[index], radians);
                positions[index] = index;
            }
            long work = SortOwnedRange(context, positions, 0, positions.Length, (left, right) => along[left].CompareTo(along[right]));
            var ordered = new PdfUnderstandingWord[positions.Length];
            for (int index = 0; index < positions.Length; index++) ordered[index] = words[positions[index]];
            group.AlongOrdered = ordered;
            group.AlongOrderWork = work;
            return ordered;
        }

        private static PdfUnderstandingWord[] GetAlongOrdered(PdfUnderstandingPageContext context, BaselineGroup group) {
            if (group.AlongOrdered is not PdfUnderstandingWord[] ordered) return OrderAlong(context, group);
            if (group.AlongOrderWork > 0) context.ConsumeWork(group.AlongOrderWork);
            return ordered;
        }

        private const double BaselineNormalBucketHeight = 0.75D;
        private const int BaselineSearchAngleRadius = 2;

        private static int GetNormalBucketRadius(double tolerance) =>
            (int)Math.Ceiling(tolerance / BaselineNormalBucketHeight) + 1;

        private static double GetNormalBucket(double normal) => Math.Floor(normal / BaselineNormalBucketHeight);

        // Baseline groups bucketed by angle (two-degree buckets) and normal (0.75 pt buckets).
        // Each angle bucket remembers the range of normal buckets it has ever held, so lookups
        // skip angles with no groups and normals outside that range.
        private sealed class BaselineIndex {
            internal readonly Dictionary<(int Angle, int Normal), List<BaselineGroup>> Buckets = new();
            internal readonly bool[] Occupied = new bool[180];
            internal readonly int[] MinNormal = new int[180];
            internal readonly int[] MaxNormal = new int[180];
        }

        private static BaselineGroup? FindIndexedGroup(
            PdfUnderstandingPageContext context,
            BaselineIndex index,
            double angle,
            double normal,
            double tolerance, bool selectionAnchor) {
            (int angleBucket, int normalBucket) = IndexKey(angle, normal);
            int normalRadius = GetNormalBucketRadius(tolerance);
            int first = normalBucket - normalRadius, last = normalBucket + normalRadius;
            for (int angleOffset = -BaselineSearchAngleRadius; angleOffset <= BaselineSearchAngleRadius; angleOffset++) {
                int candidateAngle = (angleBucket + angleOffset + 180) % 180;
                // Every probed bucket costs one work unit, including the ones skipped here as empty.
                int low = index.Occupied[candidateAngle] ? Math.Max(first, index.MinNormal[candidateAngle]) : last + 1;
                int high = index.Occupied[candidateAngle] ? Math.Min(last, index.MaxNormal[candidateAngle]) : last;
                if (low > high) {
                    context.ConsumeWork(last - first + 1);
                    continue;
                }
                if (low > first) context.ConsumeWork(low - first);
                for (int normalKey = low; normalKey <= high; normalKey++) {
                    context.ConsumeWork();
                    if (!index.Buckets.TryGetValue((candidateAngle, normalKey), out List<BaselineGroup>? candidates)) continue;
                    for (int candidateIndex = 0; candidateIndex < candidates.Count; candidateIndex++) {
                        context.ConsumeWork();
                        BaselineGroup candidate = candidates[candidateIndex];
                        if (candidate.Words.Count > 0 && IsSelectionAnchor(candidate.Words[0]) != selectionAnchor) continue;
                        if (AngularDistance(candidate.Angle, angle) <= 2D && Math.Abs(candidate.Normal - normal) <= tolerance) return candidate;
                    }
                }
                if (high < last) context.ConsumeWork(last - high);
            }
            return null;
        }

        private static void AddToIndex(BaselineIndex index, BaselineGroup group) {
            (int Angle, int Normal) key = IndexKey(group.Angle, group.Normal);
            if (!index.Buckets.TryGetValue(key, out List<BaselineGroup>? values)) {
                values = new List<BaselineGroup>();
                index.Buckets.Add(key, values);
            }
            values.Add(group);
            if (!index.Occupied[key.Angle]) {
                index.Occupied[key.Angle] = true;
                index.MinNormal[key.Angle] = key.Normal;
                index.MaxNormal[key.Angle] = key.Normal;
            } else {
                index.MinNormal[key.Angle] = Math.Min(index.MinNormal[key.Angle], key.Normal);
                index.MaxNormal[key.Angle] = Math.Max(index.MaxNormal[key.Angle], key.Normal);
            }
        }

        private static void MoveInIndex(
            BaselineIndex index,
            BaselineGroup group,
            (int Angle, int Normal) previousKey) {
            (int Angle, int Normal) nextKey = IndexKey(group.Angle, group.Normal);
            if (nextKey == previousKey) return;
            if (index.Buckets.TryGetValue(previousKey, out List<BaselineGroup>? previous)) {
                previous.Remove(group);
                if (previous.Count == 0) index.Buckets.Remove(previousKey);
            }
            AddToIndex(index, group);
        }

        private static (int Angle, int Normal) IndexKey(double angle, double normal) {
            int angleBucket = ((int)Math.Floor((NormalizeAngle(angle) + 180D) / 2D)) % 180;
            if (angleBucket < 0) angleBucket += 180;
            return (angleBucket, (int)GetNormalBucket(normal));
        }
    }

}

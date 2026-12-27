namespace OfficeIMO.Pdf;

internal static partial class PdfAdvancedUnderstandingStages {
    private sealed partial class AdvancedLineGroupingStage {
        /// <summary>
        /// Moves exponents, indices and note marks from their own baselines to the line they belong to. Such a word is
        /// smaller than the word it touches and its baseline is at most half an em away.
        /// </summary>
        private static void AttachRaisedAndLoweredWords(PdfUnderstandingPageContext context, List<BaselineGroup> groups) {
            if (groups.Count < 2) return;
            double largest = 0D, smallest = double.MaxValue;
            foreach (BaselineGroup group in groups) {
                context.ConsumeWork(group.Words.Count);
                foreach (PdfUnderstandingWord word in group.Words) {
                    largest = Math.Max(largest, word.FontSize);
                    smallest = Math.Min(smallest, word.FontSize);
                }
            }
            if (smallest > largest * MaximumScriptScale) return;

            BaselineGroup[] ordered = CopyAndSort(context, groups, static (left, right) => {
                int angle = left.Angle.CompareTo(right.Angle);
                return angle != 0 ? angle : right.Normal.CompareTo(left.Normal);
            });
            var largestSizes = new double[ordered.Length];
            for (int index = 0; index < ordered.Length; index++) {
                foreach (PdfUnderstandingWord word in ordered[index].Words) largestSizes[index] = Math.Max(largestSizes[index], word.FontSize);
            }
            var moves = new List<(BaselineGroup Source, BaselineGroup Target, List<PdfUnderstandingWord> Words)>();
            for (int index = 0; index < ordered.Length; index++) {
                BaselineGroup source = ordered[index];
                if (!HasLargerNeighbor(context, ordered, index, largestSizes, largest)) continue;
                double radians = source.Angle * Math.PI / 180D;
                foreach (List<PdfUnderstandingWord> run in GetTouchingRuns(context, source, radians)) {
                    double size = run.Max(static word => word.FontSize);
                    if (size > largest * MaximumScriptScale) continue;
                    double start = run.Min(word => GetProjectedAlongBounds(word, radians).Start);
                    double end = run.Max(word => GetProjectedAlongBounds(word, radians).End);
                    BaselineGroup? target = null;
                    int targets = 0;
                    for (int step = -1; step <= 1; step += 2) {
                        for (int other = index + step; other >= 0 && other < ordered.Length; other += step) {
                            context.ConsumeWork();
                            double distance = Math.Abs(ordered[other].Normal - source.Normal);
                            if (Math.Abs(ordered[other].Angle - source.Angle) > 0.5D || distance > largest * MaximumScriptOffsetEm) break;
                            if (!Touches(context, ordered[other], radians, start, end, size, distance)) continue;
                            target = ordered[other];
                            targets++;
                        }
                    }
                    // Between two lines it could belong to either.
                    if (target is not null && targets == 1) moves.Add((source, target, run));
                }
            }
            // A mark on a mark stays where it is, so that no word moves to a line that is itself moving.
            var moving = new HashSet<PdfUnderstandingWord>(moves.SelectMany(static move => move.Words));
            var staying = new HashSet<BaselineGroup>();
            foreach (BaselineGroup target in moves.Select(static move => move.Target).Distinct()) {
                context.ConsumeWork(target.Words.Count);
                if (!target.Words.All(moving.Contains)) staying.Add(target);
            }
            moves.RemoveAll(move => !staying.Contains(move.Target));
            // Every line gives up its words in one pass, before any line receives some.
            var moved = new HashSet<PdfUnderstandingWord>(moves.SelectMany(static move => move.Words));
            foreach (BaselineGroup source in moves.Select(static move => move.Source).Distinct()) {
                context.ConsumeWork(source.Words.Count);
                source.Words.RemoveAll(moved.Contains);
                source.AlongOrdered = null;
            }
            foreach ((_, BaselineGroup target, List<PdfUnderstandingWord> words) in moves) {
                context.ConsumeWork(words.Count);
                target.Words.AddRange(words);
                target.AlongOrdered = null;
            }
            groups.RemoveAll(static group => group.Words.Count == 0);
        }

        private const double MaximumScriptScale = 0.85D, MinimumScriptScale = 0.4D;
        private const double MaximumScriptOffsetEm = 0.5D;

        // Few lines have larger text this close to their baseline, so most need no further look.
        private static bool HasLargerNeighbor(PdfUnderstandingPageContext context, BaselineGroup[] ordered, int index, double[] largestSizes,
            double largest) {
            BaselineGroup source = ordered[index];
            double smallest = double.MaxValue;
            foreach (PdfUnderstandingWord word in source.Words) smallest = Math.Min(smallest, word.FontSize);
            for (int step = -1; step <= 1; step += 2) {
                for (int other = index + step; other >= 0 && other < ordered.Length; other += step) {
                    context.ConsumeWork();
                    double distance = Math.Abs(ordered[other].Normal - source.Normal);
                    if (Math.Abs(ordered[other].Angle - source.Angle) > 0.5D || distance > largest * MaximumScriptOffsetEm) break;
                    if (smallest <= largestSizes[other] * MaximumScriptScale && distance <= largestSizes[other] * MaximumScriptOffsetEm) return true;
                }
            }
            return false;
        }

        private static List<List<PdfUnderstandingWord>> GetTouchingRuns(PdfUnderstandingPageContext context, BaselineGroup group, double radians) {
            var runs = new List<List<PdfUnderstandingWord>>();
            PdfUnderstandingWord[] words = OrderAlong(context, group);
            double previousEnd = double.NegativeInfinity;
            foreach (PdfUnderstandingWord word in words) {
                (double start, double end) = GetProjectedAlongBounds(word, radians);
                if (runs.Count == 0 || start - previousEnd > word.FontSize * 0.25D) runs.Add(new List<PdfUnderstandingWord>());
                runs[runs.Count - 1].Add(word);
                previousEnd = Math.Max(previousEnd, end);
            }
            return runs;
        }

        private static bool Touches(PdfUnderstandingPageContext context, BaselineGroup group, double radians,
            double start, double end, double size, double distance) {
            context.ConsumeWork(group.Words.Count);
            foreach (PdfUnderstandingWord word in group.Words) {
                // Next to a brace or initial many times its size, a word is ordinary text.
                if (size > word.FontSize * MaximumScriptScale || size < word.FontSize * MinimumScriptScale || distance > word.FontSize * MaximumScriptOffsetEm) continue;
                (double wordStart, double wordEnd) = GetProjectedAlongBounds(word, radians);
                double reach = word.FontSize * 0.25D;
                if (Math.Abs(start - wordEnd) <= reach || Math.Abs(wordStart - end) <= reach) return true;
            }
            return false;
        }
    }
}

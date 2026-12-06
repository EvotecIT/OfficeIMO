namespace OfficeIMO.Pdf;

internal static partial class PdfAdvancedUnderstandingStages {
    private sealed partial class AdvancedLineGroupingStage {
        /// <summary>
        /// Groups already sorted horizontal words when their exact baselines occupy independent index buckets.
        /// Validates the old spatial search and its cost before committing the alternative.
        /// </summary>
        private static List<BaselineGroup>? TryGroupIsolatedHorizontalBaselines(
            PdfUnderstandingPageContext context,
            (double Angle, PdfUnderstandingWord Word)[] sortedWords) {
            if (sortedWords.Length == 0 || sortedWords[0].Angle != 0D ||
                sortedWords[sortedWords.Length - 1].Angle != 0D) return null;
            long availableWork = context.MaxWorkUnitsPerPage - context.WorkUnitsConsumed;
            if (availableWork < sortedWords.Length) return null;

            var groups = new List<BaselineGroup>();
            // Each group's words are a contiguous range of the sorted input, so they are added once the grouping
            // is known to hold, into lists of their exact size.
            var groupStarts = new List<int>();
            int groupCount = 0;
            double mergeMaximum = context.LayoutOptions.LineMergeMax.ToPoints();
            double mergeTolerance = context.LayoutOptions.LineMergeToleranceEm;
            BaselineGroup? group = null;
            double inputNormal = double.PositiveInfinity;
            int groupBucket = int.MaxValue;
            long legacyWork = 0;

            for (int index = 0; index < sortedWords.Length; index++) {
                context.ThrowIfCancellationRequested();
                if (legacyWork == availableWork) return null;
                (double angle, PdfUnderstandingWord word) = sortedWords[index];
                // Custom source-run lists can execute caller code during enumeration.
                if (word.SourceRuns is not PdfTextSpan[] || IsSelectionAnchor(word)) return null;

                double normal = GetGroupingNormal(word, angle * Math.PI / 180D, selectionAnchor: false);
                double tolerance = Math.Max(0.75D, Math.Min(mergeMaximum, word.FontSize * mergeTolerance));
                // Keep all of the original index arithmetic in its valid integer range.
                if (double.IsNaN(tolerance) || tolerance > (int.MaxValue / 4D) * BaselineNormalBucketHeight) return null;
                int radius = GetNormalBucketRadius(tolerance);
                double bucketValue = GetNormalBucket(normal);
                if (double.IsNaN(bucketValue) ||
                    bucketValue <= (long)int.MinValue + radius ||
                    bucketValue >= (long)int.MaxValue - radius) return null;
                int bucket = (int)bucketValue;
                long probesPerAngle = 2L * radius + 1L;
                long wordWork;
                if (group is null || normal != inputNormal) {
                    if (group is not null && (long)groupBucket - bucket <= radius) return null;

                    // All angles are empty within the radius, including the horizontal angle.
                    wordWork = 1L + (2 * BaselineSearchAngleRadius + 1) * probesPerAngle;
                    group = new BaselineGroup(angle, normal);
                    groups.Add(group);
                    groupStarts.Add(index);
                    groupCount = 0;
                    inputNormal = normal;
                    groupBucket = bucket;
                } else {
                    if (Math.Abs(group.Normal - normal) > tolerance) return null;
                    // The preceding angle buckets are empty. In the horizontal angle, skipped
                    // lower buckets precede the occupied bucket and its single matching group.
                    wordWork = 1L + BaselineSearchAngleRadius * probesPerAngle + radius + 2L;
                }

                if (wordWork > availableWork - legacyWork) return null;
                legacyWork += wordWork;
                groupCount++;
                group.Normal = ((group.Normal * (groupCount - 1)) + normal) / groupCount;
                if (GetNormalBucket(group.Normal) != groupBucket) return null;
            }

            context.ConsumeWork(legacyWork);
            for (int groupIndex = 0; groupIndex < groups.Count; groupIndex++) {
                int start = groupStarts[groupIndex];
                int end = groupIndex + 1 < groupStarts.Count ? groupStarts[groupIndex + 1] : sortedWords.Length;
                List<PdfUnderstandingWord> words = groups[groupIndex].Words;
                words.Capacity = end - start;
                for (int index = start; index < end; index++) words.Add(sortedWords[index].Word);
            }
            return groups;
        }
    }
}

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
                group.Words.Add(word);
                group.Normal = ((group.Normal * (group.Words.Count - 1)) + normal) / group.Words.Count;
                if (GetNormalBucket(group.Normal) != groupBucket) return null;
            }

            context.ConsumeWork(legacyWork);
            return groups;
        }
    }
}

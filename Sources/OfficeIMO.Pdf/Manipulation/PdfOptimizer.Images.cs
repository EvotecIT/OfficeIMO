namespace OfficeIMO.Pdf;

internal static partial class PdfOptimizer {
    private const long OffsetAllowance = 64L;

    /// <summary>Estimates the length <see cref="Optimize(byte[], PdfOptimizationOptions?, PdfLoadOptions?)"/> would return.</summary>
    internal static PdfOptimizationEstimate Estimate(byte[] pdf, PdfOptimizationOptions options, PdfLoadOptions? readOptions) {
        PreparedRewrite prepared = Prepare(pdf, options, readOptions);
        options = prepared.Options;
        PdfImageCompressionStep? step = null;
        PdfImageRecompressor? recompressor = CreateRecompressor(prepared);
        if (recompressor is null || recompressor.IsFullyMeasured) {
            long exact;
            try {
                exact = LimitToOriginal(BuildCandidate(prepared, recompressor, out step).LongLength);
                if (KeepsOriginal(exact)) step = null;
            } catch (OfficeLimitExceededException exception) when (OfficeIMO.Core.Internal.OfficeOutputLimit.Is(exception)) {
                if (!CanReturnOriginalAfterCandidateOutputLimit(pdf, options)) throw new InvalidOperationException(exception.Message, exception);
                (exact, step) = (pdf.LongLength, null);
            }
            return new PdfOptimizationEstimate(pdf.LongLength, exact, exact, exact, isExact: true, FitsTarget(exact, options), step);
        }

        long lossless = RewriteWithoutImages(prepared).LongLength;
        step = PdfImageCompressionStep.ForQuality(options.ImageQuality);
        if (options.TargetSizeBytes is not null && (step is not null || !FitsLossless(prepared, lossless))) {
            step = FindFirstFittingStep(prepared, recompressor, lossless);
        }
        (long expected, long minimum, long maximum) = step is null ? (0L, 0L, 0L) : recompressor.Predict(step);
        long estimated = LimitToOriginal(lossless + expected);
        return new PdfOptimizationEstimate(pdf.LongLength, estimated, LimitToOriginal(lossless + minimum), LimitToOriginal(lossless + maximum),
            isExact: step is null, FitsTarget(estimated, options), step is not null && recompressor.ReducesDetail(step) && !KeepsOriginal(estimated) ? step : null);

        bool KeepsOriginal(long length) => KeepsSmallerOriginal(options) && length >= pdf.LongLength;
        long LimitToOriginal(long length) => KeepsSmallerOriginal(options) ? Math.Min(length, pdf.LongLength) : length;
    }

    private static byte[] BuildCandidate(PreparedRewrite prepared, out PdfImageCompressionStep? images) =>
        BuildCandidate(prepared, CreateRecompressor(prepared), out images);

    /// <summary>Writes the lossless document, the chosen image quality, or the best image quality that fits the target size.</summary>
    private static byte[] BuildCandidate(PreparedRewrite prepared, PdfImageRecompressor? recompressor, out PdfImageCompressionStep? images) {
        PdfOptimizationOptions options = prepared.Options;
        images = PdfImageCompressionStep.ForQuality(options.ImageQuality);
        if (recompressor is null) return prepared.Rewrite(prepared.Objects, options);
        if (options.TargetSizeBytes is null) return Write(images!, options, out images);

        byte[] lossless = RewriteWithoutImages(prepared);
        if (images is null && FitsLossless(prepared, lossless.LongLength)) return prepared.Rewrite(prepared.Objects, options);

        long sizeLimit = GetSizeLimit(options);
        int first = images?.Index ?? 0;
        int index = FindFirstFittingStep(prepared, recompressor, lossless.LongLength).Index;
        // The search uses predicted sizes, so a better step is still tried before settling for this one.
        while (index > first && Fits(index) && Fits(index - 1)) index--;
        while (index < PdfImageCompressionStep.All.Count - 1 && !Fits(index)) index++;
        PdfOptimizationOptions unlimited = WithoutOutputLimit(options);
        while (true) {
            // Only the written file proves that the target is met.
            int actionCount = prepared.Actions.Count, skippedCount = prepared.SkippedActions.Count;
            byte[] candidate = Write(PdfImageCompressionStep.All[index], unlimited, out images);
            if (candidate.LongLength <= sizeLimit) return candidate;
            if (index == PdfImageCompressionStep.All.Count - 1) {
                // The target is a wish that may be missed, but the output limit is not.
                if (candidate.LongLength > options.MaxOutputBytes) {
                    throw OfficeIMO.Core.Internal.OfficeOutputLimit.Create("The smallest compressed PDF exceeds the configured output limit.", options.MaxOutputBytes, candidate.LongLength);
                }
                return candidate;
            }
            prepared.Actions.RemoveRange(actionCount, prepared.Actions.Count - actionCount);
            prepared.SkippedActions.RemoveRange(skippedCount, prepared.SkippedActions.Count - skippedCount);
            index++;
        }

        // Offsets in a smaller file have fewer digits, so a step this close is written to find out.
        bool Fits(int step) => lossless.LongLength + recompressor.Measure(PdfImageCompressionStep.All[step]) - OffsetAllowance <= sizeLimit;
        byte[] Write(PdfImageCompressionStep step, PdfOptimizationOptions writeOptions, out PdfImageCompressionStep? applied) {
            Dictionary<int, PdfIndirectObject> objects = recompressor.Apply(step, prepared.Actions, prepared.SkippedActions);
            applied = recompressor.ReducesDetail(step) ? step : null;
            return prepared.Rewrite(objects, writeOptions);
        }
    }

    /// <summary>Finds the best step whose predicted size fits, or the smallest step when none does.</summary>
    private static PdfImageCompressionStep FindFirstFittingStep(PreparedRewrite prepared, PdfImageRecompressor recompressor, long losslessLength) {
        IReadOnlyList<PdfImageCompressionStep> steps = PdfImageCompressionStep.All;
        int low = PdfImageCompressionStep.ForQuality(prepared.Options.ImageQuality)?.Index ?? 0, high = steps.Count - 1;
        while (low < high) {
            int middle = (low + high) / 2;
            if (losslessLength + recompressor.Predict(steps[middle]).Expected <= GetSizeLimit(prepared.Options)) high = middle;
            else low = middle + 1;
        }
        return steps[low];
    }

    private static PdfImageRecompressor? CreateRecompressor(PreparedRewrite prepared) =>
        prepared.Options.ImageQuality == PdfImageQuality.Original && prepared.Options.TargetSizeBytes is null
            ? null
            : new PdfImageRecompressor(prepared.Source, prepared.Objects, prepared.ReplacedImages, prepared.Options);

    // The limit applies to the document that is returned, and images can still bring that one under it.
    private static byte[] RewriteWithoutImages(PreparedRewrite prepared) => prepared.Rewrite(prepared.Objects, WithoutOutputLimit(prepared.Options));

    private static PdfOptimizationOptions WithoutOutputLimit(PdfOptimizationOptions options) {
        PdfOptimizationOptions copy = options.Clone();
        copy.MaxOutputBytes = null;
        return copy;
    }

    /// <summary>The size the search aims for: the target, or the output limit when that is lower.</summary>
    private static long GetSizeLimit(PdfOptimizationOptions options) => Math.Min(options.TargetSizeBytes ?? long.MaxValue, options.MaxOutputBytes ?? long.MaxValue);

    private static bool FitsLossless(PreparedRewrite prepared, long losslessLength) =>
        losslessLength <= GetSizeLimit(prepared.Options) ||
        KeepsSmallerOriginal(prepared.Options) && losslessLength >= prepared.Pdf.LongLength && prepared.Pdf.LongLength <= GetSizeLimit(prepared.Options);

    private static bool KeepsSmallerOriginal(PdfOptimizationOptions options) => options.KeepOriginalWhenNotSmaller && !options.Linearize;

    private static bool? FitsTarget(long length, PdfOptimizationOptions options) =>
        options.TargetSizeBytes is long target ? length <= target : null;

    /// <summary>A validated source with its lossless changes applied, ready to be written with or without smaller images.</summary>
    private sealed class PreparedRewrite {
        private readonly int _catalogObjectNumber;
        private readonly int? _infoObjectNumber;
        private readonly string _trailerIdEntry;

        internal PreparedRewrite(byte[] pdf, PdfReadDocument source, Dictionary<int, PdfIndirectObject> objects, int catalogObjectNumber,
            int? infoObjectNumber, string trailerIdEntry, Dictionary<int, int> replacedImages, PdfOptimizationOptions options,
            List<PdfOptimizationAction> actions, List<PdfOptimizationSkippedAction> skippedActions) {
            Pdf = pdf;
            Source = source;
            Objects = objects;
            _catalogObjectNumber = catalogObjectNumber;
            _infoObjectNumber = infoObjectNumber;
            _trailerIdEntry = trailerIdEntry;
            ReplacedImages = replacedImages;
            Options = options;
            Actions = actions;
            SkippedActions = skippedActions;
        }

        internal byte[] Pdf { get; }
        internal PdfReadDocument Source { get; }
        internal Dictionary<int, PdfIndirectObject> Objects { get; }
        internal Dictionary<int, int> ReplacedImages { get; }
        internal PdfOptimizationOptions Options { get; }
        internal List<PdfOptimizationAction> Actions { get; }
        internal List<PdfOptimizationSkippedAction> SkippedActions { get; }

        internal byte[] Rewrite(Dictionary<int, PdfIndirectObject> objects, PdfOptimizationOptions options) =>
            RewriteAllObjects(objects, _catalogObjectNumber, _infoObjectNumber, Pdf, _trailerIdEntry, options);
    }
}

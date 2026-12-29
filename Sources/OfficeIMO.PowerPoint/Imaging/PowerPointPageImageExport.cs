using OfficeIMO.Drawing;

namespace OfficeIMO.PowerPoint;

/// <summary>Selects slides and applies one encoding budget over the native Drawing scene.</summary>
internal static class PowerPointPageImageExport {
    internal static OfficeImageExportResult Render(PowerPointSlide slide, OfficeImageExportFormat format,
        PowerPointImageExportOptions options, CancellationToken cancellationToken) =>
        PowerPointSlideImageRenderer.Render(slide, format, options, cancellationToken);

    internal static PowerPointSlideVisualInfo CreateSnapshot(PowerPointSlide slide, PowerPointImageExportOptions options) =>
        PowerPointSlideImageRenderer.CreateSnapshot(slide, options);

    /// <summary>
    /// Renders the selected slides in selector order. Snapshots read the presentation one slide at a time; encoding the
    /// detached snapshots runs in parallel up to <see cref="OfficeImageExportOptions.MaxDegreeOfParallelism"/>.
    /// </summary>
    internal static void RenderPages(PowerPointDocument presentation, OfficeImageExportFormat format,
        PowerPointImageExportOptions options, OfficeImageExportConsumer consumer, CancellationToken cancellationToken) {
        var slides = new List<(int Number, PowerPointSlide Slide)>();
        OfficeImageExportBatchProcessor.RunWithPreflight(options, token => {
            int count = presentation.Slides.Count;
            IEnumerable<int> numbers = options.PageSelector?.ResolveOutputs(count, options.MaxOutputs)
                ?? Enumerable.Range(1, count);
            // A slide the selector names renders even when hidden; without a selector the flag decides.
            bool includeHidden = options.PageSelector != null || options.Includes(PowerPointSlideImageContent.HiddenSlides);
            foreach (int number in numbers) {
                token.ThrowIfCancellationRequested();
                PowerPointSlide slide = presentation.Slides[number - 1];
                if (!includeHidden && slide.Hidden) continue;
                slides.Add((number, slide));
            }
            return slides.Count;
        }, (accept, token) => {
            var imageBudget = new PowerPointSlideImageRenderer.PowerPointEmbeddedImageReadBudget(
                options.MaxEmbeddedImageBytes, options.MaxTotalEmbeddedImageBytes) { ImageCodec = options.ImageCodec };
            var snapshots = new List<(int Number, PowerPointSlide Slide, PowerPointSlideVisualInfo Snapshot)>(slides.Count);
            foreach (var slide in slides) {
                token.ThrowIfCancellationRequested();
                snapshots.Add((slide.Number, slide.Slide, PowerPointSlideImageRenderer.CreateSnapshot(slide.Slide, options, token, imageBudget)));
            }
            // The presentation operation shares source limits and findings across its selected pages.
            var diagnostics = snapshots.SelectMany(item => item.Snapshot.Diagnostics).ToArray();
            var budget = new OfficeImageExportEncodingBudget(options.MaxOutputBytes);
            OfficeImageExportBatchProcessor.ForEachOrdered(snapshots, options.MaxDegreeOfParallelism, (item, index, itemToken) => {
                var snapshot = new PowerPointSlideVisualInfo(item.Snapshot.Drawing, diagnostics);
                OfficeImageExportResult result = PowerPointSlideImageRenderer.Render(item.Slide, format, options, itemToken, budget, snapshot);
                return result.WithIdentity("Slide " + item.Number, "PowerPoint slide " + item.Number).WithSequence(index, snapshots.Count);
            }, accept, token);
        }, consumer, cancellationToken);
    }
}

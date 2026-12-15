using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Drawing;
using OfficeIMO.Project;

namespace OfficeIMO.Workflows;

public static partial class ProjectReportExtensions {
    /// <summary>Renders selected report pages in <see cref="OfficeImageExportOptions.Format"/>, in selector order.</summary>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
    public static IReadOnlyList<OfficeImageExportResult> ToImages(this ProjectView view,
#pragma warning restore RS0026
        ProjectImageExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Images(options, "Project", () => CreateProjectViewImageBatchOperation(view, options).Export(cancellationToken));

    /// <summary>Streams selected report pages to <paramref name="consumer"/> without retaining earlier payloads. Pages already delivered stay delivered if a later page fails.</summary>
    public static void ToImages(this ProjectView view, OfficeImageExportConsumer consumer,
        ProjectImageExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Images(options, "Project", consumer, each =>
            CreateProjectViewImageBatchOperation(view, options).ExportEach(each, cancellationToken));

    /// <summary>Renders selected report pages asynchronously.</summary>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
    public static Task<IReadOnlyList<OfficeImageExportResult>> ToImagesAsync(this ProjectView view,
#pragma warning restore RS0026
        ProjectImageExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.ImagesAsync(options, "Project", () =>
            CreateProjectViewImageBatchOperation(view, options).ExportAsync(cancellationToken));

    /// <summary>Asynchronously delivers selected report pages with backpressure and cooperative cancellation.</summary>
    public static Task ToImagesAsync(this ProjectView view, OfficeImageExportAsyncConsumer consumer,
        ProjectImageExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.ImagesAsync(options, "Project", consumer, each =>
            CreateProjectViewImageBatchOperation(view, options).ExportEachAsync(each, cancellationToken));

    /// <summary>Saves selected report pages to a folder without retaining payloads and returns aggregate conversion evidence.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static OfficeConversionReport SaveAsImages(this ProjectView view, string folderPath,
        ProjectImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        var operation = CreateProjectViewImageBatchOperation(view, options);
        // The report names the format the export used, even if the caller changes its options afterwards.
        OfficeImageExportFormat format = options?.Format ?? OfficeImageExportFormat.Png;
        OfficeImageExportBatchSaveResult saved = operation.SaveFiles(folderPath, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("Project", format, saved, timer.Elapsed, folderPath);
    }

    /// <summary>Asynchronously saves selected report pages to a folder, retaining paths and evidence rather than encoded payloads.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static async Task<OfficeConversionReport> SaveAsImagesAsync(this ProjectView view, string folderPath,
        ProjectImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        var operation = CreateProjectViewImageBatchOperation(view, options);
        // The report names the format the export used, even if the caller changes its options afterwards.
        OfficeImageExportFormat format = options?.Format ?? OfficeImageExportFormat.Png;
        OfficeImageExportBatchSaveResult saved = await operation.SaveFilesAsync(folderPath, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("Project", format, saved, timer.Elapsed, folderPath);
    }

    private static OfficeImageExportBatchOperation<ProjectImageExportOptions> CreateProjectViewImageBatchOperation(
        ProjectView view, ProjectImageExportOptions? options) {
        ArgumentNullException.ThrowIfNull(view);
        ProjectImageExportOptions source = options ?? new ProjectImageExportOptions();
        return new OfficeImageExportBatchOperation<ProjectImageExportOptions>(source, source.Format, source.FileConflict,
            (_, effective) => {
                var results = new List<OfficeImageExportResult>();
                RenderProjectPages(view, effective, results.Add, CancellationToken.None);
                return results.AsReadOnly();
            },
            exportEach: (_, effective, consumer, token) => RenderProjectPages(view, effective, consumer, token));
    }

    private static void RenderProjectPages(ProjectView view, ProjectImageExportOptions effective, OfficeImageExportConsumer consumer, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        // Project report text is shaped by the managed shaper unless the caller supplies another provider.
        effective.TextShapingProvider ??= OfficeManagedTextShapingProvider.Instance;
        var typography = new OfficeRenderingProfile("project-images", effective.Fonts, effective.TextShapingProvider,
            effective.TextShapingLanguage, effective.ImageCodec, effective.Policy);
        var pages = view.Render(typography, token);
        IReadOnlyList<int> selected = effective.PageSelector?.Resolve(pages.Count, effective.MaxOutputs)
            ?? Enumerable.Range(1, pages.Count).ToArray();
        if (selected.Count > effective.MaxOutputs) throw OfficeImageBatchLimit.Exceeded(nameof(effective.MaxOutputs), selected.Count, effective.MaxOutputs);
        // Each page owns a detached drawing, so pages can render concurrently up to MaxDegreeOfParallelism.
        OfficeImageExportBatchProcessor.ForEachOrdered(selected, effective.MaxDegreeOfParallelism, (number, index, pageToken) =>
            OfficeImageExportEvidence.AttachSourceReport(
                pages[number - 1].Drawing.ToImage(effective, pageToken).WithIdentity("Page " + number, "Project"), view.Report)
                .WithSequence(index, selected.Count),
            consumer, token);
    }
}

using OfficeIMO.Core.Internal;
using System.Collections.Generic;
using System.Diagnostics;
using OfficeIMO.Drawing;

namespace OfficeIMO.Word;

public static partial class WordImageExportExtensions {
    /// <summary>Renders a batch using the encoding and selection in the options.</summary>
    public static IReadOnlyList<OfficeImageExportResult> ToImages(this WordDocument document, WordImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Images(options, "Word", () => {
            WordImageExportOptions resolved = NormalizeImageExportOptions(options);
            return CreateImageExportBatchOperation(document, resolved).Export(cancellationToken);
        });

    /// <summary>Renders a batch asynchronously using the same options and evidence contract.</summary>
    public static Task<IReadOnlyList<OfficeImageExportResult>> ToImagesAsync(this WordDocument document, WordImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.ImagesAsync(options, "Word", () => {
            WordImageExportOptions resolved = NormalizeImageExportOptions(options);
            return CreateImageExportBatchOperation(document, resolved).ExportAsync(cancellationToken);
        });

    /// <summary>Streams the selected page images to <paramref name="consumer"/> in page order without retaining earlier payloads.</summary>
    public static void ToImages(this WordDocument document, OfficeImageExportConsumer consumer, WordImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.Images(options, "Word", consumer, each => {
            ArgumentNullException.ThrowIfNull(consumer);
            WordImageExportOptions resolved = NormalizeImageExportOptions(options);
            CreateImageExportBatchOperation(document, resolved).ExportEach(each, cancellationToken);
        });

    /// <summary>Asynchronously delivers the selected page images to <paramref name="consumer"/> in page order.</summary>
    public static Task ToImagesAsync(this WordDocument document, OfficeImageExportAsyncConsumer consumer,
        WordImageExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.ImagesAsync(options, "Word", consumer, each => {
            ArgumentNullException.ThrowIfNull(consumer);
            WordImageExportOptions resolved = NormalizeImageExportOptions(options);
            return CreateImageExportBatchOperation(document, resolved).ExportEachAsync(each, cancellationToken);
        });

    /// <summary>Renders the selected page using the encoding in <see cref="OfficeImageExportOptions.Format"/>.</summary>
    public static OfficeImageExportResult ToImage(this WordDocument document, WordImageExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToImage(options, out report, cancellationToken));

    /// <summary>Renders the selected page and returns its immutable fidelity report.</summary>
    internal static OfficeImageExportResult ToImage(this WordDocument document, WordImageExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        WordImageExportOptions resolved = NormalizeImageExportOptions(options);
        OfficeImageExportResult result = CreateImageExportOperation(document, resolved).Export(cancellationToken);
        report = OfficeImageExportEvidence.CreateReport("Word", result, timer.Elapsed);
        return result;
    }

    /// <summary>Renders the selected page with cancellation and returns the encoded image and its diagnostics.</summary>
    public static Task<OfficeImageExportResult> ToImageAsync(this WordDocument document,
        WordImageExportOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeImageReportDelivery.ImageAsync(options, "Word", async () => {
            cancellationToken.ThrowIfCancellationRequested();
            WordImageExportOptions resolved = NormalizeImageExportOptions(options);
            OfficeImageExportResult result = await CreateImageExportOperation(document, resolved)
                .ExportAsync(cancellationToken).ConfigureAwait(false);
            return result;
        });

    /// <summary>Writes the selected page to a file and returns its fidelity report.</summary>
    public static OfficeConversionReport SaveAsImage(this WordDocument document, string path, WordImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        WordImageExportOptions resolved = NormalizeImageExportOptions(options);
        OfficeImageExportResult result = CreateImageExportOperation(document, resolved).Save(path, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("Word", result, timer.Elapsed);
    }

    /// <summary>Writes the selected page to a caller-owned stream and returns its fidelity report.</summary>
    public static OfficeConversionReport SaveAsImage(this WordDocument document, Stream stream, WordImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        WordImageExportOptions resolved = NormalizeImageExportOptions(options);
        OfficeImageExportResult result = CreateImageExportOperation(document, resolved).Save(stream, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("Word", result, timer.Elapsed);
    }

    /// <summary>Asynchronously writes the selected page to a file and returns its fidelity report.</summary>
    public static async Task<OfficeConversionReport> SaveAsImageAsync(this WordDocument document, string path,
        WordImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        WordImageExportOptions resolved = NormalizeImageExportOptions(options);
        OfficeImageExportResult result = await CreateImageExportOperation(document, resolved)
            .SaveAsync(path, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("Word", result, timer.Elapsed);
    }

    /// <summary>Asynchronously writes the selected page to a caller-owned stream and returns its fidelity report.</summary>
    public static async Task<OfficeConversionReport> SaveAsImageAsync(this WordDocument document, Stream stream,
        WordImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        WordImageExportOptions resolved = NormalizeImageExportOptions(options);
        OfficeImageExportResult result = await CreateImageExportOperation(document, resolved)
            .SaveAsync(stream, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("Word", result, timer.Elapsed);
    }

    /// <summary>Saves the selected pages without retaining their encoded payloads, and returns an aggregate report.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static OfficeConversionReport SaveAsImages(this WordDocument document, string folderPath, WordImageExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        WordImageExportOptions resolved = NormalizeImageExportOptions(options);
        OfficeImageExportBatchSaveResult saved = CreateImageExportBatchOperation(document, resolved).SaveFiles(folderPath, cancellationToken);
        return OfficeImageExportEvidence.CreateReport("Word", resolved.Format, saved, timer.Elapsed, folderPath);
    }

    /// <summary>Asynchronously saves the selected pages without retaining payloads, and returns an aggregate report.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static async Task<OfficeConversionReport> SaveAsImagesAsync(this WordDocument document, string folderPath,
        WordImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        WordImageExportOptions resolved = NormalizeImageExportOptions(options);
        OfficeImageExportBatchSaveResult saved = await CreateImageExportBatchOperation(document, resolved)
            .SaveFilesAsync(folderPath, cancellationToken).ConfigureAwait(false);
        return OfficeImageExportEvidence.CreateReport("Word", resolved.Format, saved, timer.Elapsed, folderPath);
    }
}

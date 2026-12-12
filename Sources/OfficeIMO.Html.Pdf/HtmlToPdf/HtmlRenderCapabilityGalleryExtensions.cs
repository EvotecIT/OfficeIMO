using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Html.Pdf;

/// <summary>Produces reviewable, hash-bound artifacts from the canonical managed HTML renderer.</summary>
public static class HtmlRenderCapabilityGalleryExtensions {
    /// <summary>
    /// Writes the exact HTML input, paged PDF, selected or all-page previews, and manifests with artifact-specific evidence.
    /// </summary>
    public static HtmlCapabilityGalleryManifest SaveRenderCapabilityGallery(
        this HtmlConversionDocument document,
        string directoryPath,
        HtmlRenderCapabilityGalleryOptions options) =>
        SaveRenderCapabilityGallery(document, directoryPath, options, CancellationToken.None);

    /// <summary>Writes a gallery while observing cancellation and the shared rendering deadline and preview budgets.</summary>
    public static HtmlCapabilityGalleryManifest SaveRenderCapabilityGallery(
        this HtmlConversionDocument document,
        string directoryPath,
        HtmlRenderCapabilityGalleryOptions options,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(document);
        ArgumentException.ThrowIfNullOrWhiteSpace(directoryPath);
        ArgumentNullException.ThrowIfNull(options);
        if (options.RenderOptions == null) throw new ArgumentException("Gallery render options cannot be null.", nameof(options));
        if (options.PdfProofOptions == null) throw new ArgumentException("Gallery PDF proof options cannot be null.", nameof(options));
        ArgumentOutOfRangeException.ThrowIfNegative(options.PreviewPageIndex, nameof(options.PreviewPageIndex));
        OfficeImageExportFormat[] formats = options.PreviewFormats.Distinct().ToArray();
        if (formats.Length == 0 || formats.Any(format => !format.IsRaster() && format != OfficeImageExportFormat.Svg))
            throw new ArgumentException("At least one supported preview format is required.", nameof(options));

        HtmlPdfExportOptions pdfOptions = options.RenderOptions.Clone();
        HtmlRenderOptions renderOptions = HtmlPdfRenderedConverter.ResolveRenderOptions(pdfOptions);
        // MaxOutputBytes of the render options budgets the preview images; the proof PDF they are drawn from is not limited by it.
        pdfOptions.MaxOutputBytes = OfficeOutputOptions.DefaultMaxOutputBytes;
        return HtmlRenderEngine.ExecuteWithDeadline(renderOptions, cancellationToken, token =>
            SaveGalleryCore(document, directoryPath, options, pdfOptions, renderOptions, formats, token));
    }

    private static HtmlCapabilityGalleryManifest SaveGalleryCore(
        HtmlConversionDocument document,
        string directoryPath,
        HtmlRenderCapabilityGalleryOptions options,
        HtmlPdfExportOptions pdfOptions,
        HtmlRenderOptions renderOptions,
        OfficeImageExportFormat[] formats,
        CancellationToken cancellationToken) {
        HtmlPdfRenderResult pdfResult = HtmlPdfRenderedConverter.Convert(document, pdfOptions, cancellationToken);
        HtmlRenderDocument rendered = pdfResult.RenderResult!.Document;
        if (!options.PreviewAllPages && options.PreviewPageIndex >= rendered.Pages.Count)
            throw new ArgumentOutOfRangeException(nameof(options.PreviewPageIndex), "The selected preview page does not exist.");

        string directory = Path.GetFullPath(directoryPath);
        Directory.CreateDirectory(directory);
        string prefix = NormalizeFileName(options.Scenario.Id);
        var artifacts = new List<HtmlCapabilityGalleryArtifact>();

        string inputPath = Path.Combine(directory, prefix + ".input.html");
        artifacts.Add(HtmlCapabilityGalleryArtifact.WriteTextFile("source", "input-html", inputPath, "text/html", document.SourceHtml));

        PdfCore.PdfDocumentConversionResult conversion = HtmlPdfConverterExtensions.CreateResult(pdfResult);
        byte[] pdf = conversion.ToBytes(cancellationToken);
        PdfCore.PdfReadDocument previewPages = PdfCore.PdfReadDocument.Open(pdf, options: null, cancellationToken: cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        string pdfPath = Path.Combine(directory, prefix + ".pdf");
        WriteBytes(pdfPath, pdf);
        PdfCore.PdfConversionProofReport proof = conversion.AssessArtifactProof(pdf, options.PdfProofOptions);
        cancellationToken.ThrowIfCancellationRequested();
        HtmlDiagnostic[] pdfDiagnostics = conversion.Warnings.Select(warning => new HtmlDiagnostic(
            warning.Converter, warning.Code, warning.Message,
            warning.Severity == PdfCore.PdfConversionWarningSeverity.Error ? HtmlDiagnosticSeverity.Error :
                warning.Severity == PdfCore.PdfConversionWarningSeverity.Warning ? HtmlDiagnosticSeverity.Warning : HtmlDiagnosticSeverity.Info,
            warning.Source, lossKind: warning.LossKind)).ToArray();
        artifacts.Add(HtmlCapabilityGalleryArtifact.FromFile("pdf", "paged-pdf", pdfPath, "application/pdf")
            .WithEvidence(new HtmlCapabilityGalleryArtifactEvidence(
                proof.DocumentInfo?.PageCount ?? rendered.Pages.Count, null, null, null, "pt", pdfDiagnostics,
                new[] { new HtmlCapabilityGalleryCheck("pdf-proof", proof.IsSatisfied, proof.Summary) })));

        IEnumerable<int> pages = options.PreviewAllPages
            ? Enumerable.Range(0, rendered.Pages.Count) : new[] { options.PreviewPageIndex };
        var previews = pages.SelectMany(pageIndex => formats.Select(format => (PageIndex: pageIndex, Format: format))).ToArray();
        int previewIndex = 0;
        OfficeImageExportBatchProcessor.ForEachOrdered(
            previews,
            renderOptions.MaxDegreeOfParallelism,
            (preview, _, token) => {
                PdfCore.PdfImageExportOptions previewOptions = renderOptions.ToPdfImageOptions(preview.Format, new[] { preview.PageIndex + 1 });
                previewOptions.MaxDegreeOfParallelism = 1;
                return PdfCore.PdfImageExportEngine.Export(previewPages, previewOptions,
                    PdfCore.PdfImageExportEngine.MapConversionDiagnostics(conversion), token)[0];
            },
            image => {
                cancellationToken.ThrowIfCancellationRequested();
                int pageIndex = previews[previewIndex++].PageIndex;
                OfficeImageExportFormat format = image.Format;
                string extension = format.GetFileExtension().TrimStart('.');
                string suffix = options.PreviewAllPages ? ".page-" + (pageIndex + 1).ToString("D4", System.Globalization.CultureInfo.InvariantCulture) : ".preview";
                string imagePath = Path.Combine(directory, prefix + suffix + "." + extension);
                WriteBytes(imagePath, image.Bytes);
                HtmlDiagnostic[] imageDiagnostics = image.Diagnostics.Select(diagnostic => new HtmlDiagnostic(
                    "OfficeIMO.Html.Image", diagnostic.Code, diagnostic.Message,
                    diagnostic.Severity == OfficeImageExportDiagnosticSeverity.Error ? HtmlDiagnosticSeverity.Error :
                        diagnostic.Severity == OfficeImageExportDiagnosticSeverity.Warning ? HtmlDiagnosticSeverity.Warning : HtmlDiagnosticSeverity.Info,
                    diagnostic.Source, lossKind: diagnostic.LossKind)).ToArray();
                artifacts.Add(HtmlCapabilityGalleryArtifact.FromFile(
                    (options.PreviewAllPages ? "page-" + (pageIndex + 1) + "-" : "preview-") + extension,
                    format == OfficeImageExportFormat.Svg ? "searchable-vector-preview" : "page-preview", imagePath, format.GetMimeType())
                    .WithEvidence(new HtmlCapabilityGalleryArtifactEvidence(
                        rendered.Pages.Count, pageIndex + 1, image.Width, image.Height, "px", imageDiagnostics,
                        new[] { new HtmlCapabilityGalleryCheck("image-content", true, "Encoded format and dimensions validated by OfficeImageExportResult.") })));
            },
            cancellationToken,
            renderOptions);
        cancellationToken.ThrowIfCancellationRequested();
        var result = new HtmlCapabilityGalleryResult(options.Scenario, artifacts, rendered.NativeDiagnostics);
        var manifest = new HtmlCapabilityGalleryManifest(
            result,
            document.ProfileContract.Profile,
            roundTripScore: null,
            document.ResourceManifest,
            options.Expectations);
        HtmlCapabilityGalleryArtifact.WriteTextFile(
            "manifest-json",
            "manifest-json",
            Path.Combine(directory, prefix + ".manifest.json"),
            "application/json",
            HtmlCapabilityGalleryManifestJsonWriter.ToJson(manifest));
        HtmlCapabilityGalleryArtifact.WriteTextFile(
            "manifest-markdown",
            "manifest-markdown",
            Path.Combine(directory, prefix + ".manifest.md"),
            "text/markdown",
            HtmlCapabilityGalleryManifestWriter.ToMarkdown(manifest));
        return manifest;
    }

    private static void WriteBytes(string path, byte[] bytes) {
        string? directory = Path.GetDirectoryName(path);
        if (!string.IsNullOrEmpty(directory)) Directory.CreateDirectory(directory);
        OfficeFileCommit.WriteAllBytes(path, bytes);
    }

    private static string NormalizeFileName(string value) {
        var builder = new StringBuilder(value.Length);
        foreach (char character in value) {
            builder.Append(char.IsLetterOrDigit(character) || character is '-' or '_' ? character : '-');
        }
        string normalized = builder.ToString().Trim('-');
        return normalized.Length == 0 ? "html-render-gallery" : normalized;
    }
}

using OfficeIMO.Core.Internal;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

public static partial class OfficeWorkflow {
    private static IEnumerable<string> PairRouteIds => new[] {
        "asciidoc-markdown", "markdown-asciidoc", "latex-markdown", "markdown-latex", "markdown-pptx",
        "rtf-html", "html-rtf", "rtf-markdown", "markdown-rtf", "rtf-docx", "docx-rtf", "pdf-rtf",
        "docx-odt", "odt-docx", "xlsx-ods", "ods-xlsx", "pptx-odp", "odp-pptx", "xlsx-html", "html-xlsx",
        "csv-xlsx", "xlsx-csv", "docx-epub", "markdown-epub", "html-epub", "txt-epub", "rtf-epub", "odt-epub", "ebook-fb2-docx", "epub-docx", "epub-html", "pdf-epub",
        "epub-azw3", "docx-azw3", "markdown-azw3", "html-azw3", "web-articles-epub",
        "onenote-html", "html-onenote", "onenote-markdown", "onenote-pdf",
        "asciidoc-pdf", "latex-pdf", "odt-pdf", "ods-pdf", "odp-pdf", "pdf-markdown"
    };

    // The optional bundle owns only load/convert/save orchestration. Format mapping and loss policy stay in each pair adapter.
    private sealed partial class PairRoute(string id) : IOfficeConversionRoute, IOfficeConversionArtifactValidation,
        IOfficeConversionOutputValidation {
        public string Id => id;

        public async Task<OfficeConversionReport> ConvertAsync(Stream source, Stream destination, OfficeConversionOptions options,
            CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeWorkflowRouteOptions settings = CaptureSettings(options);
            if (options.OutputProfile != OfficeConversionProfile.Faithful)
                throw new ArgumentException("The selected pair supports the Faithful output profile.", nameof(options));
            OfficeConversionReport report = Id switch {
                "markdown-pptx" => await ConvertMarkdownPowerPointAsync(source, destination, options, settings, cancellationToken).ConfigureAwait(false),
                "xlsx-html" or "html-xlsx" => await ConvertExcelHtmlAsync(source, destination, options, settings, cancellationToken).ConfigureAwait(false),
                "docx-epub" or "markdown-epub" or "html-epub" or "txt-epub" or "rtf-epub" or "odt-epub" => await ConvertManuscriptAsync(source, destination, options, settings, cancellationToken).ConfigureAwait(false),
                "web-articles-epub" => await ConvertWebArticlesAsync(source, destination, options, settings, cancellationToken).ConfigureAwait(false),
                "ebook-fb2-docx" or "epub-docx" or "epub-html" => await ConvertEpubAsync(source, destination, options, cancellationToken).ConfigureAwait(false),
                "epub-azw3" => ConvertAzw3(source, destination, options, cancellationToken),
                "docx-azw3" or "markdown-azw3" or "html-azw3" =>
                    await ConvertManuscriptAzw3Async(source, destination, options, settings, cancellationToken).ConfigureAwait(false),
                "csv-xlsx" or "xlsx-csv" => await ConvertExcelCsvAsync(source, destination, options, cancellationToken).ConfigureAwait(false),
                "pdf-epub" => await PdfEpubConversion.ConvertAsync(source, destination, options,
                    settings.PdfEpub, cancellationToken).ConfigureAwait(false),
                "pdf-markdown" => await ConvertPdfMarkdownAsync(source, destination, options, settings, cancellationToken).ConfigureAwait(false),
                "asciidoc-markdown" or "markdown-asciidoc" or "latex-markdown" or "markdown-latex" or "asciidoc-pdf" or "latex-pdf" =>
                    await ConvertTextAsync(source, destination, options, settings, cancellationToken).ConfigureAwait(false),
                "rtf-html" or "html-rtf" or "rtf-markdown" or "markdown-rtf" or "rtf-docx" or "docx-rtf" or "pdf-rtf" =>
                    await ConvertRtfAsync(source, destination, options, settings, cancellationToken).ConfigureAwait(false),
                "docx-odt" or "odt-docx" or "xlsx-ods" or "ods-xlsx" or "pptx-odp" or "odp-pptx" or "odt-pdf" or "ods-pdf" or "odp-pdf" =>
                    await ConvertOpenDocumentAsync(source, destination, options, settings, cancellationToken).ConfigureAwait(false),
                "onenote-html" or "html-onenote" or "onenote-markdown" or "onenote-pdf" =>
                    await ConvertOneNoteAsync(source, destination, options, settings, cancellationToken).ConfigureAwait(false),
                _ => throw new InvalidOperationException("The pair route has no implementation.")
            };
            if (options.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
            return report;
        }

        private OfficeWorkflowRouteOptions CaptureSettings(OfficeConversionOptions options) => options.RouteOptions switch {
            null => new OfficeWorkflowRouteOptions(),
            OfficeWorkflowRouteOptions settings => settings.ForRoute(Id),
            _ => throw new ArgumentException("The selected pair requires OfficeWorkflowRouteOptions.", nameof(options))
        };

        private static async Task<OfficeConversionReport> ConvertMarkdownPowerPointAsync(Stream input, Stream output,
            OfficeConversionOptions options, OfficeWorkflowRouteOptions settings, CancellationToken token) {
            MarkdownToPowerPointOptions conversion = settings.MarkdownPowerPoint ?? new();
            conversion.FailOnLoss |= options.LossPolicy == OfficeLossPolicy.Fail;
            conversion.BaseDirectory ??= options.ResourceDirectory;
            var load = conversion.ReaderOptions?.Clone() ?? OfficeIMO.Markdown.MarkdownLoadOptions.CreateOfficeIMOProfile();
            load.MaxInputBytes = Math.Min(load.MaxInputBytes ?? options.MaxInputBytes, options.MaxInputBytes);
            using var document = await OfficeIMO.Markdown.MarkdownDocument.LoadAsync(input, load, token).ConfigureAwait(false);
            return await SaveModelAsync(await document.ToPowerPointAsync(conversion, token).ConfigureAwait(false),
                model => model.SaveAsync(output, token), token).ConfigureAwait(false);
        }

        private static async Task<OfficeConversionReport> SaveModelAsync<T>(OfficeConversionResult<T> converted,
            Func<T, Task> save, CancellationToken cancellationToken) {
            try {
                cancellationToken.ThrowIfCancellationRequested();
                await OfficeConversionFailures.RunAsync(converted.Report, () => save(converted.Value)).ConfigureAwait(false);
                return converted.Report;
            } finally { (converted.Value as IDisposable)?.Dispose(); }
        }

        private static async Task<OfficeConversionReport> RetainSourceAsync(OfficeConversionReport source,
            Func<Task<OfficeConversionReport>> convert, bool failOnLoss) {
            if (failOnLoss) source.ThrowIfLoss();
            try { return Combine(source, await convert().ConfigureAwait(false)); }
            catch (OfficeConversionException error) {
                throw new OfficeConversionException(error.Message, Combine(source, error.Report), error);
            }
        }

        private static OfficeConversionReport Combine(OfficeConversionReport source, OfficeConversionReport target) =>
            new OfficeConversionReport(source.Source, target.Target, target.OutputPath, target.ItemsWritten, target.Elapsed,
                OfficeConversionFidelityDiagnostics.Flatten(new[] { source, target }));

        public PdfCreateOptions? GetOutputCreationOptions(OfficeConversionOptions options) {
            if (options.RouteOptions is not OfficeWorkflowRouteOptions settings) return null;
            return Id switch {
                "asciidoc-pdf" => settings.AsciiDocPdf?.MarkdownOptions.PdfOptions,
                "latex-pdf" => settings.LatexPdf?.MarkdownOptions.PdfOptions,
                "odt-pdf" => settings.OdtPdf?.WordPdfOptions.PdfOptions,
                "ods-pdf" => settings.OdsPdf?.ExcelPdfOptions.PdfOptions,
                "odp-pdf" => settings.OdpPdf?.PowerPointPdfOptions.PdfOptions,
                "onenote-pdf" => settings.OneNoteVisualPdf?.PdfOptions ?? settings.OneNotePdf?.MarkdownOptions.PdfOptions,
                _ => null
            };
        }

        public PdfLoadOptions? CreateOutputPdfLoadOptions(OfficeConversionOptions options) =>
            ReadEncryptedOutput(GetOutputCreationOptions(options));
    }

    private static PdfLoadOptions? ReadEncryptedOutput(PdfCreateOptions? creation) {
        if (creation?.Encryption == null) return null;
        var load = new PdfLoadOptions { Password = creation.Encryption.OwnerPassword ?? creation.Encryption.UserPassword };
        return creation.Encryption.AesCryptographyProvider is { } provider
            ? PdfLoadOptions.WithAesCryptographyProvider(load, provider) : load;
    }
}

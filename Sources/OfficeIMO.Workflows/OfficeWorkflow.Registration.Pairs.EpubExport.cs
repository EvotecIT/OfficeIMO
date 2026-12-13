using OfficeIMO.Core.Internal;
using OfficeIMO.Epub;
using OfficeIMO.Html;
using OfficeIMO.Fb2;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using System.Text;

namespace OfficeIMO.Workflows;

public static partial class OfficeWorkflow {
    private sealed partial class PairRoute {
        private async Task<OfficeConversionReport> ConvertEpubAsync(Stream input, Stream output,
            OfficeConversionOptions options, CancellationToken token) {
            if (Id == "ebook-fb2-docx") {
                var imported = Fb2Reader.Import(input, options.SourceName!, options.MaxInputBytes, token);
                if (options.LossPolicy == OfficeLossPolicy.Fail) imported.Report.ThrowIfLoss();
                var publication = EpubImportedPublication.Open(imported.Value, token);
                return await ExportPublicationAsync(publication, output, options, token, imported.Report).ConfigureAwait(false);
            }
            var reading = new EpubLoadOptions {
                MaxPackageBytes = options.MaxInputBytes,
                MaxPackageMetadataBytes = Math.Min(4L * 1024 * 1024, options.MaxXmlCharactersInPart),
                IncludeRawHtml = true,
                IncludeResourceData = true,
                ResourceDataFilter = (_, mediaType) => EpubSemanticHtml.IsRaster(mediaType)
            };
            EpubDocument book = await EpubDocument.LoadAsync(input, reading, token).ConfigureAwait(false);
            return await ExportPublicationAsync(book, output, options, token).ConfigureAwait(false);
        }

        private async Task<OfficeConversionReport> ExportPublicationAsync(EpubDocument book, Stream output,
            OfficeConversionOptions options, CancellationToken token, OfficeConversionReport? importReport = null) {
            var parseOptions = HtmlConversionDocumentOptions.UntrustedDefaults;
            if (importReport != null) parseOptions.Limits.MaxHtmlNodes = EpubImportedPublication.MaximumHtmlNodes;
            OfficeConversionResult<string> html = EpubSemanticHtml.Convert(book, parseOptions, token);
            if (options.LossPolicy == OfficeLossPolicy.Fail) html.Report.ThrowIfLoss();
            if (Id == "epub-html") {
                await OfficeConversionFailures.RunAsync(html.Report, () =>
                    OfficeStreamWriter.WriteAllBytesAsync(output, Encoding.UTF8.GetBytes(html.Value), token)).ConfigureAwait(false);
                return html.Report;
            }

            var import = new HtmlWordExportOptions {
                SectionTagHandling = WordHtmlSectionTagHandling.WordSection,
                LinkNoteUrls = false,
                ResourceUrlPolicy = HtmlUrlPolicy.CreateEmbeddedResourceProfile()
            };
            var diagnostics = importReport == null
                ? new List<OfficeDiagnostic>()
                : new List<OfficeDiagnostic>(importReport.Diagnostics);
            HtmlConversionDocument document = PrepareEpubWordAnchors(html.Value, diagnostics, parseOptions, token);
            OfficeConversionResult<WordDocument> converted = await document.ToWordAsync(import, token).ConfigureAwait(false);
            using WordDocument word = converted.Value;
            word.Properties.Title = book.Title;
            word.Properties.Creator = book.Creator;
            if (!string.IsNullOrWhiteSpace(book.Identifier)) {
                word.CustomProperties["EPUB identifier"] = new WordCustomProperty {
                    Value = book.Identifier!, PropertyType = WordCustomPropertyType.Text
                };
            }
            word.Properties.Description = book.Metadata.FirstOrDefault(entry =>
                entry.Kind == EpubMetadataKind.DublinCore && entry.Name == "description")?.Value;
            string[] subjects = book.Metadata.Where(entry => entry.Kind == EpubMetadataKind.DublinCore && entry.Name == "subject")
                .Select(entry => entry.Value).ToArray();
            if (subjects.Length > 0) word.Properties.Subject = string.Join(", ", subjects);

            diagnostics.AddRange(OfficeConversionFidelityDiagnostics.Flatten(new[] { html.Report, converted.Report }));
            if (book.Metadata.Any(entry => entry.Kind == EpubMetadataKind.DublinCore &&
                entry.Name is not ("title" or "creator" or "description" or "subject" or "language" or "identifier")) ||
                book.Metadata.Where(entry => entry.Kind == EpubMetadataKind.DublinCore &&
                    entry.Name is "title" or "creator" or "description" or "language" or "identifier")
                    .GroupBy(entry => entry.Name).Any(group => group.Skip(1).Any()))
                diagnostics.Add(new OfficeDiagnostic("EPUB_DOCX_METADATA_OMITTED", OfficeDiagnosticSeverity.Warning,
                    "Some publication metadata has no mapping in the DOCX export.", book.OpfPath, "OfficeIMO.Workflows",
                    OfficeConversionLossKind.Omission));
            var report = new OfficeConversionReport(importReport == null ? "EPUB" : "FB2", "DOCX", itemsWritten: 1, diagnostics: diagnostics);
            if (options.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
            await OfficeConversionFailures.RunAsync(report, () => word.SaveAsync(output, null, token)).ConfigureAwait(false);
            return report;
        }
    }
}

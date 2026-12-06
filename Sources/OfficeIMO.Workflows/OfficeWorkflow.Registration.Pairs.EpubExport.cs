using OfficeIMO.Core.Internal;
using OfficeIMO.Epub;
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using System.Text;

namespace OfficeIMO.Workflows;

public static partial class OfficeWorkflow {
    private sealed partial class PairRoute {
        private async Task<OfficeConversionReport> ConvertEpubAsync(Stream input, Stream output,
            OfficeConversionOptions options, CancellationToken token) {
            var reading = new EpubLoadOptions {
                MaxPackageBytes = options.MaximumInputBytes,
                MaxPackageMetadataBytes = Math.Min(4L * 1024 * 1024, options.MaximumXmlCharactersInPart),
                IncludeRawHtml = true,
                IncludeResourceData = true,
                ResourceDataFilter = (_, mediaType) => EpubSemanticHtml.IsRaster(mediaType)
            };
            EpubDocument book = await EpubDocument.LoadAsync(input, reading, token).ConfigureAwait(false);
            OfficeConversionResult<string> html = EpubSemanticHtml.Convert(book, token);
            if (options.FailOnLoss) html.Report.ThrowIfLoss();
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
            var diagnostics = new List<OfficeDiagnostic>();
            HtmlConversionDocument document = PrepareEpubWordAnchors(html.Value, diagnostics, token);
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
            var report = new OfficeConversionReport("EPUB", "DOCX", itemsWritten: 1, diagnostics: diagnostics);
            if (options.FailOnLoss) report.ThrowIfLoss();
            await OfficeConversionFailures.RunAsync(report, () => word.SaveAsync(output, null, token)).ConfigureAwait(false);
            return report;
        }
    }
}

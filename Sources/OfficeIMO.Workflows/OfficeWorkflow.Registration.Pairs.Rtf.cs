using OfficeIMO.Html;
using OfficeIMO.Markdown;
using OfficeIMO.Pdf;
using OfficeIMO.Rtf;
using OfficeIMO.Rtf.Markdown;
using OfficeIMO.Rtf.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Rtf;
using OfficeIMO.Word.Html;

namespace OfficeIMO.Workflows;

public static partial class OfficeWorkflow {
    private sealed partial class PairRoute {
        private async Task<OfficeConversionReport> ConvertRtfAsync(Stream input, Stream output, OfficeConversionOptions options,
            OfficeWorkflowRouteOptions settings, CancellationToken token) {
            if (Id.StartsWith("rtf-", StringComparison.Ordinal)) {
                RtfDocument read = await RtfDocument.LoadAsync(input, settings.RtfLoad, cancellationToken: token).ConfigureAwait(false);
                using RtfDocument document = read;
                if (options.Theme != null && Id != "rtf-markdown") document.ApplyTheme(options.Theme);
                var source = new RtfConversionReport();
                source.AddReadDiagnostics(read.Diagnostics, options.SourceName);
                if (Id == "rtf-html") {
                    RtfHtmlExportOptions conversion = settings.RtfHtml ?? new();
                    if (options.LossPolicy == OfficeLossPolicy.Fail) conversion.LossPolicy = OfficeLossPolicy.Fail;
                    return await RetainSourceAsync(source, () => options.TargetPath is { } destination
                        ? HtmlRtfConverterExtensions.SaveAsHtmlForDestinationAsync(document, output, destination, OfficeConverter.WithTargetConflict(conversion, options), token)
                        : document.SaveAsHtmlAsync(output, conversion, token), conversion.LossPolicy == OfficeLossPolicy.Fail).ConfigureAwait(false);
                }
                if (Id == "rtf-markdown") {
                    RtfMarkdownExportOptions conversion = settings.RtfMarkdown ?? new();
                    if (options.LossPolicy == OfficeLossPolicy.Fail) conversion.LossPolicy = OfficeLossPolicy.Fail;
                    return await RetainSourceAsync(source, () => RtfMarkdownConverterExtensions.SaveAsMarkdownWithPicturesAsync(document, output,
                        options.TargetPath, OfficeConverter.WithTargetConflict(conversion, options), token), conversion.LossPolicy == OfficeLossPolicy.Fail).ConfigureAwait(false);
                }
                RtfWordExportOptions word = settings.RtfWord ?? new();
                if (options.LossPolicy == OfficeLossPolicy.Fail) word.LossPolicy = OfficeLossPolicy.Fail;
                return await SaveModelAsync(await read.ToWordAsync(word, token).ConfigureAwait(false),
                    model => model.SaveAsync(output, new WordSaveOptions { MaxOutputBytes = word.MaxOutputBytes }, token), token).ConfigureAwait(false);
            }
            if (Id == "docx-rtf") {
                WordLoadOptions load = OfficeConverter.WordInputOptions(options);
                using WordDocument document = await WordDocument.LoadAsync(input, load, token).ConfigureAwait(false);
                if (options.Theme != null) document.ApplyTheme(options.Theme);
                WordRtfExportOptions conversion = settings.WordRtf ?? new();
                if (options.LossPolicy == OfficeLossPolicy.Fail) conversion.LossPolicy = OfficeLossPolicy.Fail;
                conversion.Output = settings.RtfSave ?? conversion.Output;
                return await RetainSourceAsync(document.CreateLoadReport(options.SourceName!, TimeSpan.Zero),
                    () => document.SaveAsRtfAsync(output, conversion, token), conversion.LossPolicy == OfficeLossPolicy.Fail).ConfigureAwait(false);
            }
            if (Id == "pdf-rtf") {
                PdfLoadOptions load = (options.PdfLoad ?? new()).Clone(options.MaxInputBytes,
                    options.PdfLoad?.Password ?? options.SourcePassword);
                using PdfDocument document = await PdfDocument.LoadAsync(input, load, token).ConfigureAwait(false);
                // The document is read with the load settings it was opened with.
                PdfRtfExportOptions conversion = settings.PdfRtf ?? new();
                if (options.LossPolicy == OfficeLossPolicy.Fail) conversion.LossPolicy = OfficeLossPolicy.Fail;
                return await SaveModelAsync(await document.ToRtfAsync(conversion, token).ConfigureAwait(false),
                    model => model.SaveAsync(output, settings.RtfSave, token), token).ConfigureAwait(false);
            }
            if (Id == "html-rtf") {
                HtmlConversionDocument document = await HtmlConversionDocument.LoadAsync(input, options.HtmlLoad, cancellationToken: token).ConfigureAwait(false);
                if (settings.HtmlRtfImport != null || settings.WordRtf != null) {
                    HtmlWordExportOptions import = settings.HtmlRtfImport ?? new();
                    if (settings.HtmlRtf != null) throw new ArgumentException("Choose semantic HtmlRtf options or the HtmlRtfImport Word import path.");
                    import.BasePath ??= options.ResourceDirectory;
                    if (options.LossPolicy == OfficeLossPolicy.Fail) import.LossPolicy = OfficeLossPolicy.Fail;
                    OfficeConversionResult<WordDocument> converted = await document.ToWordAsync(import, token).ConfigureAwait(false);
                    using WordDocument word = converted.Value;
                    WordRtfExportOptions export = settings.WordRtf ?? new();
                    if (options.LossPolicy == OfficeLossPolicy.Fail) export.LossPolicy = OfficeLossPolicy.Fail;
                    export.Output = settings.RtfSave ?? export.Output;
                    return await RetainSourceAsync(converted.Report, () => word.SaveAsRtfAsync(output, export, token),
                        options.LossPolicy == OfficeLossPolicy.Fail).ConfigureAwait(false);
                }
                HtmlRtfExportOptions conversion = settings.HtmlRtf ?? new();
                if (options.LossPolicy == OfficeLossPolicy.Fail) conversion.LossPolicy = OfficeLossPolicy.Fail;
                conversion.Output = settings.RtfSave ?? conversion.Output;
                return await document.SaveAsRtfAsync(output, conversion, token).ConfigureAwait(false);
            }
            using MarkdownDocument markdown = await LoadMarkdownAsync(input, options, settings, token).ConfigureAwait(false);
            MarkdownRtfExportOptions rtf = settings.MarkdownRtf ?? new();
            if (options.LossPolicy == OfficeLossPolicy.Fail) rtf.LossPolicy = OfficeLossPolicy.Fail;
            rtf.Output = settings.RtfSave ?? rtf.Output;
            return await markdown.SaveAsRtfAsync(output, rtf, token).ConfigureAwait(false);
        }
    }
}

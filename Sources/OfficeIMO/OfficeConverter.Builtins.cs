using OfficeIMO.Core.Internal;
using System.Diagnostics;
using System.Text;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Html;
using OfficeIMO.Markdown.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Excel;
using OfficeIMO.Pdf.PowerPoint;
using OfficeIMO.Pdf.Word;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.Markdown;
using OfficeIMO.Word.Pdf;

namespace OfficeIMO;

public static partial class OfficeConverter {
    private static readonly HashSet<string> BuiltinRouteIds = new HashSet<string>(new[] {
        "email-msg-eml", "email-pdf", "email-tnef-msg", "epub-pdf", "epub-epub", "reader-visio-pdf", "doc-pdf", "docx-pdf", "xls-pdf", "xlsb-pdf", "xlsx-pdf", "ppt-pdf", "pptx-pdf", "markdown-pdf", "html-pdf", "txt-pdf",
        "notebook-pdf", "notebook-markdown", "notebook-html", "notebook-docx", "notebook-source-ipynb", "notebook-source-pdf",
        "word-xml-docx", "spreadsheet-xml-xlsx", "pdf-docx", "pdf-xlsx", "pdf-pptx", "pdf-html", "docx-html", "pptx-html", "docx-markdown", "html-docx", "html-markdown", "markdown-docx", "markdown-html"
    }.Concat(OfficeConversionCapabilityCatalog.All.Where(route => route.Id.StartsWith("native-", StringComparison.Ordinal)).Select(route => route.Id))
        .Concat(DataRouteIds), StringComparer.OrdinalIgnoreCase);

    private static async Task<OfficeConversionReport> ConvertCapturedCoreAsync(Stream input, Stream output,
        OfficeConversionOptions settings, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        ValidateEpubReaderOutput(settings);
        if (IsNativePair(settings)) {
            if (settings.RouteId != null) _ = SelectRoute(settings);
            if (settings.OutputProfile != OfficeConversionProfile.Faithful) throw new ArgumentException("Native Office conversion supports the Faithful output profile.");
            return await ConvertNativeAsync(input, output, settings, token).ConfigureAwait(false);
        }
        ValidateDestinationSaveFormats(settings);
        string id = SelectRoute(settings).Id;
        ValidateThemeRoute(settings, id);
        if (settings.OutputProfile != OfficeConversionProfile.Faithful && id is not ("doc-pdf" or "docx-pdf" or "xls-pdf" or "xlsb-pdf" or "xlsx-pdf" or "ppt-pdf" or "pptx-pdf")
            && !(id is "email-pdf" or "epub-pdf" && settings.OutputProfile == OfficeConversionProfile.TextOnly))
            throw new ArgumentException("The selected route supports only the Faithful output profile.", nameof(settings));
        if (Registrations.TryGetValue(id, out IOfficeConversionRoute? registration)) {
            OfficeConversionReport registeredReport = await registration.ConvertAsync(input, output, settings, token).ConfigureAwait(false);
            if (id is not ("chm-epub" or "book-project-epub") && settings.EpubSave != null && FormatForExtension(Path.GetExtension(settings.TargetName)) == OfficeDocumentFormat.Epub)
                registeredReport = ApplyConvertedEpubReaderProfile(output, settings, registeredReport, token);
            if (settings.LossPolicy == OfficeLossPolicy.Fail) registeredReport.ThrowIfLoss();
            await ApplyRegisteredSaveOptionsAsync(output, settings, registeredReport, token).ConfigureAwait(false);
            await OfficeIMO.Core.Internal.OfficeConversionFailures.RunAsync(registeredReport,
                () => ValidateRegisteredArtifactAsync(registration, output, settings, token)).ConfigureAwait(false);
            return registeredReport;
        }
        var timer = Stopwatch.StartNew();
        OfficeConversionReport result;
        OfficeConversionReport? sourceReport = null;
        try {
        switch (id) {
            case "epub-epub":
                result = WriteReaderProfileEpub(input, output, settings, settings.MaxInputBytes, token);
                break;
            case "email-msg-eml":
            case "email-tnef-msg":
                result = await ConvertEmailArtifactAsync(input, output, settings, id, token).ConfigureAwait(false);
                break;
            case "email-pdf" when settings.OutputProfile != OfficeConversionProfile.TextOnly:
                result = await ConvertEmailPdfAsync(input, output, settings, token).ConfigureAwait(false);
                break;
            case "epub-pdf" when settings.OutputProfile != OfficeConversionProfile.TextOnly:
                result = ConvertEpubPdf(input, output, settings, token);
                break;
            case "email-pdf":
            case "epub-pdf":
            case "reader-visio-pdf":
                result = await ConvertReaderPdfAsync(input, output, settings, token).ConfigureAwait(false);
                break;
            case "word-xml-docx": {
                using WordDocument document = await WordDocument.LoadAsync(input, WordInputOptions(settings), token).ConfigureAwait(false);
                if (document.SourceFormat != WordFileFormat.WordMl2003 &&
                    (document.SourceFormat != WordFileFormat.FlatOpc ||
                     document.SourceFormatDescriptor is not { DocumentKind: OfficeDocumentKind.Document, IsMacroEnabled: false }))
                    throw new NotSupportedException("This route requires Word 2003 XML or a plain Word Flat OPC document.");
                sourceReport = document.CreateLoadReport(settings.SourceName!, timer.Elapsed);
                if (settings.LossPolicy == OfficeLossPolicy.Fail) sourceReport.ThrowIfLoss();
                if (settings.Theme != null) document.ApplyTheme(settings.Theme);
                await document.SaveAsync(output, settings.WordSave, token).ConfigureAwait(false);
                result = new OfficeConversionReport(settings.SourceName!, settings.TargetName!, itemsWritten: 1);
                break;
            }
            case "spreadsheet-xml-xlsx": {
                using ExcelDocument document = await ExcelDocument.LoadAsync(input, ExcelInputOptions(settings), token).ConfigureAwait(false);
                if (document.SourceFormat != ExcelFileFormat.SpreadsheetMl2003)
                    throw new NotSupportedException("This route requires an XML Spreadsheet 2003 workbook.");
                sourceReport = document.CreateLoadReport(settings.SourceName!, timer.Elapsed);
                if (settings.LossPolicy == OfficeLossPolicy.Fail) sourceReport.ThrowIfLoss();
                await document.SaveAsync(output, settings.ExcelSave, token).ConfigureAwait(false);
                result = new OfficeConversionReport(settings.SourceName!, settings.TargetName!, itemsWritten: 1);
                break;
            }
            case "doc-pdf":
            case "docx-pdf":
            case "docx-html":
            case "docx-markdown": {
                WordLoadOptions loadOptions = WordInputOptions(settings);
                if (id == "docx-pdf" && settings.WordLoad == null && settings.Theme == null)
                    loadOptions.AccessMode = DocumentAccessMode.ReadOnly;
                using MemoryStream? borrowed = BorrowCapturedPackage(input, loadOptions.AccessMode);
                using WordDocument document = await WordDocument.LoadAsync(borrowed ?? input, loadOptions, token).ConfigureAwait(false);
                sourceReport = document.CreateLoadReport(settings.SourceName!, timer.Elapsed);
                if (settings.LossPolicy == OfficeLossPolicy.Fail) sourceReport.ThrowIfLoss();
                if (settings.Theme != null) document.ApplyTheme(settings.Theme);
                if (id is "doc-pdf" or "docx-pdf") {
                    WordPdfExportOptions options = settings.Word ?? new WordPdfExportOptions().Profile(ExportProfile(settings.OutputProfile)); if (settings.LossPolicy == OfficeLossPolicy.Fail) options.LossPolicy = OfficeLossPolicy.Fail;
                    result = await document.SaveAsPdfAsync(output, options, token).ConfigureAwait(false);
                } else if (id == "docx-html") {
                    WordHtmlExportOptions options = settings.WordHtml ?? new(); if (settings.LossPolicy == OfficeLossPolicy.Fail) options.LossPolicy = OfficeLossPolicy.Fail;
                    result = settings.TargetPath is { } destination
                        ? await WordHtmlConverterExtensions.SaveAsHtmlForDestinationAsync(document, output, destination, WithTargetConflict(options, settings), token).ConfigureAwait(false)
                        : await document.SaveAsHtmlAsync(output, options, token).ConfigureAwait(false);
                } else {
                    WordMarkdownExportOptions options = settings.WordMarkdown ?? new(); if (settings.LossPolicy == OfficeLossPolicy.Fail) options.LossPolicy = OfficeLossPolicy.Fail;
                    result = settings.TargetPath is { } destination
                        ? await WordMarkdownConverterExtensions.SaveAsMarkdownForDestinationAsync(document, output, destination, WithTargetConflict(options, settings), token).ConfigureAwait(false)
                        : await document.SaveAsMarkdownAsync(output, options, token).ConfigureAwait(false);
                }
                break;
            }
            case "xls-pdf":
            case "xlsb-pdf":
            case "xlsx-pdf": {
                using ExcelDocument document = await ExcelDocument.LoadAsync(input, ExcelInputOptions(settings), token).ConfigureAwait(false);
                sourceReport = document.CreateLoadReport(settings.SourceName!, timer.Elapsed);
                if (settings.LossPolicy == OfficeLossPolicy.Fail) sourceReport.ThrowIfLoss();
                ExcelPdfExportOptions options = settings.Excel ?? new ExcelPdfExportOptions().Profile(ExportProfile(settings.OutputProfile)); if (settings.LossPolicy == OfficeLossPolicy.Fail) options.LossPolicy = OfficeLossPolicy.Fail;
                result = await document.SaveAsPdfAsync(output, options, token).ConfigureAwait(false);
                break;
            }
            case "ppt-pdf":
            case "pptx-pdf":
            case "pptx-html": {
                PowerPointLoadOptions loadOptions = PowerPointInputOptions(settings);
                // A PPTX to PDF route only reads the presentation. Opening it read-only keeps
                // disposal from rewriting every package entry the conversion read. Caller-supplied
                // load options keep the access they asked for.
                if (id == "pptx-pdf" && settings.PowerPointLoad == null) loadOptions.AccessMode = DocumentAccessMode.ReadOnly;
                using MemoryStream? borrowed = BorrowCapturedPackage(input, loadOptions.AccessMode);
                using PowerPointDocument document = await PowerPointDocument.LoadAsync(borrowed ?? input, loadOptions, token).ConfigureAwait(false);
                sourceReport = document.CreateLoadReport(settings.SourceName!, timer.Elapsed);
                if (settings.LossPolicy == OfficeLossPolicy.Fail) sourceReport.ThrowIfLoss();
                if (id == "pptx-html") result = await ConvertPowerPointHtmlAsync(document, output, settings, token).ConfigureAwait(false);
                else {
                    PowerPointPdfExportOptions options = settings.PowerPoint ?? new PowerPointPdfExportOptions().Profile(ExportProfile(settings.OutputProfile)); if (settings.LossPolicy == OfficeLossPolicy.Fail) options.LossPolicy = OfficeLossPolicy.Fail;
                    result = await document.SaveAsPdfAsync(output, options, token).ConfigureAwait(false);
                }
                break;
            }
            case "pdf-docx":
            case "pdf-xlsx":
            case "pdf-pptx":
            case "pdf-html": {
                using PdfDocument document = PdfDocument.Load(input, (settings.PdfLoad ?? new()).Clone(settings.MaxInputBytes, settings.PdfLoad?.Password ?? settings.SourcePassword), token);
                if (id == "pdf-docx") {
                    PdfWordExportOptions options = settings.PdfWord ?? new(); options.ReadOptions = WithLoadPageSelection(options.ReadOptions, settings.PdfLoad); if (settings.LossPolicy == OfficeLossPolicy.Fail) options.LossPolicy = OfficeLossPolicy.Fail;
                    result = await SaveConvertedAsync(await document.ToWordAsync(options, token).ConfigureAwait(false),
                        model => model.SaveAsync(output, OfficeConversionOutput.WithinLimit(settings.WordSave?.Clone() ?? new(), options), token)).ConfigureAwait(false);
                } else if (id == "pdf-xlsx") {
                    PdfExcelExportOptions options = settings.PdfExcel ?? new(); options.ReadOptions = WithLoadPageSelection(options.ReadOptions, settings.PdfLoad); if (settings.LossPolicy == OfficeLossPolicy.Fail) options.LossPolicy = OfficeLossPolicy.Fail;
                    result = await SaveConvertedAsync(await document.ToExcelAsync(options, token).ConfigureAwait(false),
                        model => model.SaveAsync(output, OfficeConversionOutput.WithinLimit(settings.ExcelSave?.Clone() ?? new(), options), token)).ConfigureAwait(false);
                } else if (id == "pdf-pptx") {
                    PdfPowerPointExportOptions options = settings.PdfPowerPoint ?? new(); options.ReadOptions = WithLoadPageSelection(options.ReadOptions, settings.PdfLoad); if (settings.LossPolicy == OfficeLossPolicy.Fail) options.LossPolicy = OfficeLossPolicy.Fail;
                    result = await SaveConvertedAsync(await document.ToPowerPointAsync(options, token).ConfigureAwait(false),
                        model => model.SaveAsync(output, OfficeConversionOutput.WithinLimit(settings.PowerPointSave?.Clone() ?? new(), options), token)).ConfigureAwait(false);
                } else {
                    PdfHtmlExportOptions options = settings.PdfHtml?.Clone() ?? new();
                    // The load options carry the page selection unless the HTML options choose their own pages.
                    if (options.PageRanges == null) options.ReadOptions = WithLoadPageSelection(options.ReadOptions, settings.PdfLoad);
                    if (settings.LossPolicy == OfficeLossPolicy.Fail) options.LossPolicy = OfficeLossPolicy.Fail;
                    // A character takes at least one byte, so a smaller byte limit also stops the rendering early.
                    bool byteLimitApplies = settings.MaxOutputBytes < (options.MaxOutputCharacters ?? int.MaxValue);
                    if (byteLimitApplies) options.MaxOutputCharacters = (int)settings.MaxOutputBytes;
                    try {
                        result = settings.TargetPath is { } destination
                            ? await PdfHtmlConverterExtensions.SaveAsHtmlForDestinationAsync(document, output, destination, WithTargetConflict(options, settings), token).ConfigureAwait(false)
                            : await document.SaveAsHtmlAsync(output, options, token).ConfigureAwait(false);
                    }
                    catch (OfficeLimitExceededException error) when (byteLimitApplies && error.LimitName == nameof(PdfHtmlExportOptions.MaxOutputCharacters)) {
                        throw OfficeOutputLimit.Create("The HTML output exceeded the configured " + settings.MaxOutputBytes + " bytes while it was being rendered.", settings.MaxOutputBytes, innerException: error);
                    }
                }
                break;
            }
            case "notebook-pdf":
            case "notebook-markdown":
            case "notebook-html":
            case "notebook-docx":
            case "notebook-source-ipynb":
            case "notebook-source-pdf":
                result = await ConvertNotebookAsync(id, input, output, settings, token).ConfigureAwait(false);
                break;
            case "markdown-pdf":
            case "markdown-docx":
            case "markdown-html": {
                MarkdownLoadOptions? callerLoad = id == "markdown-html" ? settings.MarkdownHtml?.AssignedReaderOptions
                    : id == "markdown-docx" ? settings.MarkdownWord?.AssignedReaderOptions : null;
                MarkdownLoadOptions load = id == "markdown-html" ? callerLoad?.Clone() ?? new()
                    : id == "markdown-docx" ? (settings.MarkdownWord ?? new()).CreateReaderOptions() : new();
                load.MaxInputBytes = Math.Min(load.MaxInputBytes ?? settings.MaxInputBytes, settings.MaxInputBytes);
                // The document is converted once and disposed, so only caller code can read its source
                // information: HTML renderers and extensions receive parsed blocks with their source spans.
                // Reader options the caller passed keep their own setting.
                load.CaptureSyntaxTree = callerLoad?.CaptureSyntaxTree
                    ?? (id == "markdown-html" && settings.MarkdownHtml?.HasCallerRenderHooks == true);
                using MarkdownDocument document = await MarkdownDocument.LoadAsync(input, load, token).ConfigureAwait(false);
                if (id == "markdown-pdf") {
                    MarkdownPdfExportOptions options = settings.Markdown ?? new(); if (settings.LossPolicy == OfficeLossPolicy.Fail) options.LossPolicy = OfficeLossPolicy.Fail;
                    if (settings.Theme != null) options.Theme ??= MarkdownVisualTheme.FromOfficeTheme(settings.Theme);
                    options.BaseDirectory ??= settings.ResourceDirectory;
                    result = await document.SaveAsPdfAsync(output, options, token).ConfigureAwait(false);
                } else if (id == "markdown-docx") {
                    MarkdownWordExportOptions options = ConfigureMarkdownHtml(settings.MarkdownWord, token); if (settings.LossPolicy == OfficeLossPolicy.Fail) options.LossPolicy = OfficeLossPolicy.Fail;
                    if (settings.Theme != null) options.Theme ??= MarkdownVisualTheme.FromOfficeTheme(settings.Theme);
                    options.SourceDirectory ??= settings.ResourceDirectory;
                    result = await SaveConvertedAsync(await document.ToWordAsync(options, token).ConfigureAwait(false),
                        model => model.SaveAsync(output, settings.WordSave, token)).ConfigureAwait(false);
                } else {
                    MarkdownHtmlExportOptions options = ConfigureThemedMarkdownHtml(settings); if (settings.LossPolicy == OfficeLossPolicy.Fail) options.LossPolicy = OfficeLossPolicy.Fail;
                    result = settings.TargetPath is { } destination
                        ? await document.SaveAsHtmlForDestinationAsync(output, destination, WithTargetConflict(options, settings), token).ConfigureAwait(false)
                        : await document.SaveAsHtmlAsync(output, options, token).ConfigureAwait(false);
                }
                break;
            }
            case "html-docx":
            case "html-markdown":
            case "html-pdf": {
                HtmlConversionDocumentOptions sourceOptions = settings.HtmlLoad ?? new();
                if (sourceOptions.BaseUri == null && settings.ResourceDirectory != null)
                    sourceOptions.BaseUri = new Uri(settings.ResourceSourcePath ?? Path.Combine(settings.ResourceDirectory, settings.SourceName!));
                if (settings.ResourceDirectory != null && settings.HtmlLoad == null) sourceOptions.ResourceUrlPolicy = OfficeHtmlResourceResolver.CreateResourcePolicy();
                var document = await HtmlConversionDocument.LoadAsync(input, sourceOptions, cancellationToken: token).ConfigureAwait(false);
                if (settings.Theme != null && id == "html-pdf") document = document.WithTheme(settings.Theme);
                if (id == "html-docx") {
                    HtmlWordExportOptions options = settings.HtmlWord ?? new(); if (settings.LossPolicy == OfficeLossPolicy.Fail) options.LossPolicy = OfficeLossPolicy.Fail;
                    options.Theme ??= settings.Theme;
                    result = await SaveConvertedAsync(await document.ToWordAsync(options, token).ConfigureAwait(false),
                        model => model.SaveAsync(output, settings.WordSave, token)).ConfigureAwait(false);
                } else if (id == "html-markdown") {
                    HtmlMarkdownExportOptions options = settings.HtmlMarkdown ?? new(); if (settings.LossPolicy == OfficeLossPolicy.Fail) options.LossPolicy = OfficeLossPolicy.Fail;
                    result = await document.SaveAsMarkdownAsync(output, options, token).ConfigureAwait(false);
                } else {
                    HtmlPdfExportOptions? rendering = settings.ResourceDirectory == null ? settings.Html
                        : OfficeHtmlResourceResolver.CreateOptions(settings.ResourceSourcePath ?? Path.Combine(settings.ResourceDirectory, settings.SourceName!),
                            Math.Max(0L, settings.MaxInputBytes - input.Length), settings.ResourceSnapshots, settings.Html);
                    PdfDocumentConversionResult converted = await document.ConvertToPdfWithEvidenceAsync(rendering, token).ConfigureAwait(false);
                    using PdfDocument model = converted.Value;
                    PdfSaveResult saved = settings.LossPolicy == OfficeLossPolicy.Fail
                        ? await PdfConversionEvidence.SaveLosslessAsync(converted, "Html", output, timer, token).ConfigureAwait(false)
                        : await PdfConversionEvidence.RunOutputAsync(converted, "Html", () => converted.SaveAsync(output, token)).ConfigureAwait(false);
                    result = PdfConversionEvidence.CreateReport("Html", saved.ConversionReports, elapsed: timer.Elapsed,
                        itemsWritten: saved.Pipeline.Output?.PageCount ?? 0);
                }
                break;
            }
            case "txt-pdf": {
                PdfDocumentConversionResult converted = PdfPlainTextConverter.ToPdfDocumentResult(input, settings.PlainText, settings.MaxInputBytes, token);
                using PdfDocument model = converted.Value;
                PdfSaveResult saved = settings.LossPolicy == OfficeLossPolicy.Fail
                    ? await PdfConversionEvidence.SaveLosslessAsync(converted, "Text", output, timer, token).ConfigureAwait(false)
                    : await PdfConversionEvidence.RunOutputAsync(converted, "Text", () => converted.SaveAsync(output, token)).ConfigureAwait(false);
                result = PdfConversionEvidence.CreateReport("Text", saved.ConversionReports, elapsed: timer.Elapsed,
                    itemsWritten: saved.Pipeline.Output?.PageCount ?? 0);
                break;
            }
            default:
                if (!IsDataRoute(id)) throw new NotSupportedException("Register the owning adapter before executing this route.");
                result = ConvertData(id, input, output, settings, token);
                break;
        }
        } catch (OfficeConversionException error) when (sourceReport != null) {
            var report = new OfficeConversionReport(settings.SourceName!, settings.TargetName!,
                elapsed: timer.Elapsed, diagnostics: sourceReport.Diagnostics.Concat(ReferenceEquals(sourceReport, error.Report) ? Array.Empty<OfficeDiagnostic>() :
                    error.Report.Diagnostics));
            throw new OfficeConversionException(error.Message, report, OfficeConversionFailures.Cause(error));
        }
        return new OfficeConversionReport(settings.SourceName!, result.Target, itemsWritten: result.ItemsWritten,
            elapsed: timer.Elapsed, diagnostics: (sourceReport?.Diagnostics ?? Array.Empty<OfficeDiagnostic>()).Concat(result.Diagnostics));
    }

    // The load options carry the page selection unless the export options choose their own pages.
    private static PdfLoadOptions WithLoadPageSelection(PdfLoadOptions read, PdfLoadOptions? load) {
        if (load?.PageSelection == null || read.PageSelection != null) return read;
        PdfLoadOptions selected = read.Clone();
        selected.PageSelection = load.PageSelection;
        return selected;
    }

    private static OfficeConversionCapability SelectRoute(OfficeConversionOptions settings) {
        var route = FindRoute(settings);
        if (route != null) return route;
        if (settings.RouteId != null)
            throw new ArgumentException("The explicit conversion route must match the source and target filenames.");
        throw new NotSupportedException("No unique executable route matches the input and output. Register the owning adapter or choose RouteId for ambiguous formats.");
    }

    private static OfficeConversionCapability? FindRoute(OfficeConversionOptions settings) {
        if (settings.RouteId is { } requested) {
            OfficeConversionCapability? exact = Routes.SingleOrDefault(route => string.Equals(route.Id, requested, StringComparison.OrdinalIgnoreCase));
            return exact != null && HasSourceExtension(exact, OfficeConversionCapabilityCatalog.GetSourceExtension(settings.SourceName))
                && string.Equals(exact.TargetExtension, Path.GetExtension(settings.TargetName), StringComparison.OrdinalIgnoreCase) ? exact : null;
        }
        string source = OfficeConversionCapabilityCatalog.GetSourceExtension(settings.SourceName), target = Path.GetExtension(settings.TargetName ?? string.Empty);
        IReadOnlyList<OfficeConversionCapability> routes = Routes;
        string? preferred = OfficeConversionCapabilityCatalog.PreferredRouteId(source, target);
        OfficeConversionCapability? single = null;
        int matchCount = 0;
        for (int i = 0; i < routes.Count; i++) {
            OfficeConversionCapability route = routes[i];
            if (!string.Equals(route.TargetExtension, target, StringComparison.OrdinalIgnoreCase) || !HasSourceExtension(route, source)) continue;
            if (preferred != null && route.Id == preferred) return route;
            single = route;
            matchCount++;
        }

        return matchCount == 1 ? single : null;
    }

    private static PdfExportProfile ExportProfile(OfficeConversionProfile profile) => profile switch {
        OfficeConversionProfile.Faithful => PdfExportProfile.Faithful,
        OfficeConversionProfile.Lightweight => PdfExportProfile.Lightweight,
        OfficeConversionProfile.PrintReady => PdfExportProfile.PrintReady,
        OfficeConversionProfile.TextOnly => PdfExportProfile.TextOnly,
        _ => throw new ArgumentOutOfRangeException(nameof(profile))
    };

    private static Task WriteTextAsync(Stream stream, string text, CancellationToken token) =>
        OfficeRuntimeCompatibility.WriteAllAsync(stream, Encoding.UTF8.GetBytes(text), token);
}

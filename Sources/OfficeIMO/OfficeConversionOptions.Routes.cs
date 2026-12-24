namespace OfficeIMO;

public sealed partial class OfficeConversionOptions {
    /// <summary>
    /// Returns a copy that keeps only the settings the route uses: format settings for other sources and targets, and
    /// <see cref="RouteOptions"/> for built-in routes, are cleared, as a conversion through the route clears them. A host
    /// can ask which settings a route reads, or check a route's settings before it converts. A shared
    /// <see cref="OfficeOutputOptions.Culture"/> is cleared for a route that formats no values, so a mixed batch can set one.
    /// </summary>
    /// <param name="routeId">An executable route identifier from <see cref="OfficeConverter.Routes"/>.</param>
    /// <exception cref="ArgumentException">The route is not executable, or a setting such as a theme or EPUB reader profile does not apply to it.</exception>
    public OfficeConversionOptions ForRoute(string routeId) => ForRoute(OfficeConverter.FindExecutionRoute(routeId)
        ?? throw new ArgumentException("Choose an executable conversion route.", nameof(routeId)));

    internal OfficeConversionOptions ForRoute(OfficeConversionExecutionRoute route) {
        OfficeConversionOptions copy = Snapshot();
        string id = route.Id;
        OfficeConverter.ValidateThemeRoute(copy, id);
        if (OfficeConverter.FormatForExtension(route.TargetExtension) != OfficeDocumentFormat.Epub) {
            if (copy.EpubProfile != Epub.EpubReaderProfile.Standard)
                throw new ArgumentException("EPUB reader profiles require EPUB output.", nameof(route));
            copy.EpubSave = null;
        }
        copy.RouteId = id;
        if (!OfficeConverter.UsesCulture(id, copy.OutputProfile)) copy.Culture = null;
        if (OfficeConverter.FormatForExtension(route.TargetExtension) != OfficeDocumentFormat.Csv) copy.CsvSave = null;
        if (id is not ("doc-pdf" or "docx-pdf")) copy.WordPdf = null;
        if (id is not ("xlsx-pdf" or "xls-pdf" or "xlsb-pdf")) copy.ExcelPdf = null;
        if (id is not ("pptx-pdf" or "ppt-pdf")) copy.PowerPointPdf = null;
        if (id != "markdown-pdf") copy.MarkdownPdf = null;
        if (id is not ("notebook-pdf" or "notebook-source-pdf")) copy.JupyterPdf = null;
        if (id != "notebook-html") copy.JupyterHtml = null;
        if (id != "notebook-docx") copy.JupyterWord = null;
        if (id != "notebook-markdown") copy.JupyterMarkdown = null;
        if (id != "html-pdf" && (id != "epub-pdf" || copy.OutputProfile == OfficeConversionProfile.TextOnly)) copy.HtmlPdf = null;
        if (id != "docx-html") copy.WordHtml = null;
        if (id != "pptx-html") copy.PowerPointHtml = null;
        if (id != "docx-markdown") copy.WordMarkdown = null;
        if (id != "markdown-docx") copy.MarkdownWord = null;
        if (id != "markdown-html") copy.MarkdownHtml = null;
        if (id != "html-markdown") copy.HtmlMarkdown = null;
        if (id != "html-docx") copy.HtmlWord = null;
        if (id != "pdf-docx") copy.PdfWord = null;
        if (id != "pdf-xlsx") copy.PdfExcel = null;
        if (id != "pdf-pptx") copy.PdfPowerPoint = null;
        if (id != "pdf-html") copy.PdfHtml = null;
        if (id != "txt-pdf") copy.PlainTextPdf = null;
        if (!route.SourceExtensions.Any(extension => OfficeConverter.FormatForExtension(extension) == OfficeDocumentFormat.Word)) copy.WordLoad = null;
        if (!route.SourceExtensions.Any(extension => OfficeConverter.FormatForExtension(extension) == OfficeDocumentFormat.Excel)) copy.ExcelLoad = null;
        if (!route.SourceExtensions.Any(extension => OfficeConverter.FormatForExtension(extension) == OfficeDocumentFormat.PowerPoint)) copy.PowerPointLoad = null;
        if (!route.SourceExtensions.Any(extension => OfficeConverter.FormatForExtension(extension) == OfficeDocumentFormat.Pdf)) copy.PdfLoad = null;
        if (!route.SourceExtensions.Any(extension => OfficeConverter.FormatForExtension(extension) == OfficeDocumentFormat.Html)) copy.HtmlLoad = null;
        if (OfficeConverter.FormatForExtension(route.TargetExtension) != OfficeDocumentFormat.Word) copy.WordSave = null;
        if (OfficeConverter.FormatForExtension(route.TargetExtension) != OfficeDocumentFormat.Excel) copy.ExcelSave = null;
        if (OfficeConverter.FormatForExtension(route.TargetExtension) != OfficeDocumentFormat.PowerPoint) copy.PowerPointSave = null;
        if (id is not ("email-pdf" or "epub-pdf" or "reader-visio-pdf")) { copy.Reader = null; copy.ReaderPdf = null; copy.ReaderPipeline = null; }
        if (id != "email-pdf") { copy.ReaderEmail = null; copy.EmailPdf = null; }
        if (id != "epub-pdf") copy.ReaderEpub = null;
        if (id != "reader-visio-pdf") copy.ReaderVisio = null;
        if (OfficeConverter.IsBuiltinRoute(id)) copy.RouteOptions = null;
        return copy;
    }
}

using OfficeIMO.Internal;
using OfficeIMO.Pdf.Word;
using OfficeIMO.Pdf.PowerPoint;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint.Pdf;
using OfficeIMO.Word.Pdf;
using OfficeIMO.Markdown.Pdf;
using OfficeIMO.Rtf.Pdf;
using OfficeIMO.OpenDocument.Odg.Pdf;
using OfficeIMO.Visio.Pdf;
using OfficeIMO.Xps;
using OfficeIMO.Chm;
using OfficeIMO.DjVu.Pdf;
using OfficeIMO.Publisher;
using System.Text.Json.Serialization;

namespace OfficeIMO.Workflows;

/// <summary>Route-specific settings captured before a conversion starts. Unspecified values retain each route's defaults.</summary>
internal sealed partial class OfficeWorkflowRenderingOptions {
    /// <summary>Runtime password for encrypted DOCX, XLSX, PPTX and CBR inputs. Never serialized into checkpoint settings.</summary>
    [JsonIgnore]
    public string? SourcePassword { get; set; }
    /// <summary>Existing Word renderer settings for DOC and DOCX input.</summary>
    public WordPdfExportOptions? Word { get; set; }
    /// <summary>Existing Excel renderer settings for XLSX input.</summary>
    public ExcelPdfExportOptions? Excel { get; set; }
    /// <summary>Existing presentation renderer settings for PPTX input.</summary>
    public PowerPointPdfExportOptions? PowerPoint { get; set; }
    /// <summary>Existing HTML renderer settings for HTML, CHM topics, and imported ebooks. Workflow resource access remains scoped to the source.</summary>
    public HtmlPdfExportOptions? Html { get; set; }
    /// <summary>CHM topic selection and aggregate conversion budgets.</summary>
    public ChmConversionOptions? Chm { get; set; }
    /// <summary>Existing Markdown renderer settings.</summary>
    public MarkdownPdfExportOptions? Markdown { get; set; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public Notebook.Pdf.NotebookPdfExportOptions? NotebookPdf { get; set; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public Notebook.Html.NotebookHtmlExportOptions? NotebookHtml { get; set; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public Notebook.Word.NotebookWordExportOptions? NotebookWord { get; set; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public Notebook.Markdown.NotebookMarkdownExportOptions? NotebookMarkdown { get; set; }
    /// <summary>Existing RTF renderer settings.</summary>
    public RtfPdfExportOptions? Rtf { get; set; }
    /// <summary>Draw page projection and PDF settings for ODG/FODG input.</summary>
    public OdgPdfExportOptions? Draw { get; set; }
    /// <summary>Cached diagram-page projection and PDF settings for VSDX, VDX and VTX input. Explicit settings require DiagramPages mode.</summary>
    public VisioPdfExportOptions? Visio { get; set; }
    /// <summary>Native Publisher decoding and projection limits, valid only for PUB-to-PDF conversion.</summary>
    public PublisherLoadOptions? PublisherRead { get; set; }
    /// <summary>Shared PDF output settings for recovered Publisher pages.</summary>
    public PdfCreateOptions? PublisherPdf { get; set; }
    /// <summary>Rejects source or PDF-stage conversion losses for drawing, publication and DjVu PDF routes before publication.</summary>
    public bool FailOnLoss { get; set; }
    /// <summary>Native XPS/OpenXPS semantic preservation and PDF output settings.</summary>
    public XpsPdfExportOptions? Xps { get; set; }
    /// <summary>Scanned-page PDF and stored-text settings. Workflow OCR uses separate explicit OCR operations.</summary>
    public DjVuPdfExportOptions? DjVu { get; set; }
    /// <summary>Literal-text settings, valid only for the TXT-to-PDF route.</summary>
    public PdfTextImportOptions? PlainText { get; set; }
    /// <summary>Known legacy DOC import loss blocks output unless explicitly accepted.</summary>
    public OfficeConversionLossPolicy LegacyDocLossPolicy { get; set; } = OfficeConversionLossPolicy.Block;
    /// <summary>Optional source PDF page ranges, for example 1-3,5. Other source formats do not accept this setting.</summary>
    public string? PageRanges { get; set; }
    /// <summary>PDF-to-Word reconstruction or rendered-page strategy.</summary>
    public WordPdfImportMode? WordMode { get; set; }
    /// <summary>PDF-to-PowerPoint reconstruction or rendered-page strategy.</summary>
    public PowerPointPdfImportMode? PowerPointMode { get; set; }
    /// <summary>Resolution for visual PDF-to-Word or PDF-to-PowerPoint pages, from 36 through 600 DPI.</summary>
    public double? RasterDpi { get; set; }
    /// <summary>Worksheet canvas or flowing table layout for Excel-to-PDF conversion.</summary>
    public ExcelPdfWorksheetLayoutMode? WorksheetLayout { get; set; }
    /// <summary>Semantic or positioned review HTML for PDF-to-HTML conversion.</summary>
    public PdfHtmlProfile? HtmlProfile { get; set; }
    /// <summary>Applies verified lossless compression after conversion to PDF. Other destination formats reject true.</summary>
    public bool CompressPdfOutput { get; set; }

    /// <summary>Creates an independent settings copy.</summary>
    public OfficeWorkflowRenderingOptions Clone() {
        var copy = (OfficeWorkflowRenderingOptions)MemberwiseClone();
        copy.PlainText = PlainText?.Clone();
        copy.Word = Word?.Clone();
        copy.Excel = Excel?.Clone();
        copy.PowerPoint = PowerPoint?.Clone();
        copy.Html = Html?.ClonePdf();
        copy.Markdown = Markdown?.Clone();
        copy.NotebookPdf = NotebookPdf?.Clone();
        copy.NotebookHtml = NotebookHtml?.Clone();
        copy.NotebookWord = NotebookWord?.Clone();
        copy.NotebookMarkdown = NotebookMarkdown?.Clone();
        copy.Rtf = Rtf?.Clone();
        copy.Draw = Draw?.Clone();
        copy.Visio = Visio?.Clone();
        copy.Xps = Xps?.Clone();
        copy.Chm = Chm?.Clone();
        copy.DjVu = DjVu?.Clone();
        copy.PublisherRead = PublisherRead?.Clone();
        copy.PublisherPdf = PublisherPdf?.Clone();
        return copy;
    }

    /// <summary>Selects settings applicable to one route in a mixed-format batch.</summary>
    public OfficeWorkflowRenderingOptions ForRoute(string routeId) {
        OfficeWorkflowRoute route = OfficeWorkflowCatalog.FindExecutable(routeId)
            ?? throw new ArgumentException("Choose an executable conversion route.", nameof(routeId));
        return ForRoute(route);
    }

    /// <summary>Selects settings using the executable route captured from the configured runner.</summary>
    internal OfficeWorkflowRenderingOptions ForRoute(OfficeWorkflowRoute route) {
        string routeId = route.Id;
        var copy = Clone();
        if (!UsesSourcePassword(routeId)) copy.SourcePassword = null;
        if (routeId is not "doc-pdf" and not "docx-pdf") copy.Word = null;
        if (routeId != "xlsx-pdf") { copy.Excel = null; copy.WorksheetLayout = null; }
        if (routeId != "pptx-pdf") copy.PowerPoint = null;
        if (!UsesHtmlPdfSettings(route)) copy.Html = null;
        if (routeId is not "chm-pdf" and not "chm-markdown" and not "chm-epub") copy.Chm = null;
        if (routeId != "markdown-pdf") copy.Markdown = null;
        if (routeId is not ("notebook-pdf" or "notebook-source-pdf")) copy.NotebookPdf = null;
        if (routeId != "notebook-html") copy.NotebookHtml = null;
        if (routeId != "notebook-docx") copy.NotebookWord = null;
        if (routeId != "notebook-markdown") copy.NotebookMarkdown = null;
        if (routeId != "rtf-pdf") copy.Rtf = null;
        if (routeId != "odg-pdf") copy.Draw = null;
        if (routeId != "visio-pdf") copy.Visio = null;
        if (routeId != "publisher-pdf") { copy.PublisherRead = null; copy.PublisherPdf = null; }
        if (routeId is not "odg-pdf" and not "visio-pdf" and not "djvu-pdf" and not "publisher-pdf") copy.FailOnLoss = false;
        if (routeId != "djvu-pdf") copy.DjVu = null;
        if (routeId != "xps-pdf") copy.Xps = null;
        if (routeId != "txt-pdf") copy.PlainText = null;
        if (routeId != "doc-pdf") copy.LegacyDocLossPolicy = OfficeConversionLossPolicy.Block;
        if (!route.SupportsPageSelection) copy.PageRanges = null;
        if (routeId != "pdf-docx") copy.WordMode = null;
        if (routeId != "pdf-pptx") copy.PowerPointMode = null;
        if (copy.WordMode != WordPdfImportMode.VisualPages && copy.PowerPointMode is not
            PowerPointPdfImportMode.VisualPages and not PowerPointPdfImportMode.HybridVisualAndEditableTables) copy.RasterDpi = null;
        if (routeId != "pdf-html") copy.HtmlProfile = null;
        if (!route.SupportsPdfCompression) copy.CompressPdfOutput = false;
        return copy;
    }

    private static bool UsesSourcePassword(string routeId) => routeId is
        "docx-pdf" or "xlsx-pdf" or "pptx-pdf" or
        "ebook-cbr-epub" or "ebook-cbr-pdf" or "ebook-cbr-html" or "ebook-cbr-markdown" or "ebook-cbr-cbz";

    internal OfficeWorkflowRenderingOptions Snapshot(OfficeWorkflowRoute route) {
        OfficeWorkflowRenderingOptions copy = Clone();
        if (copy.SourcePassword != null && !UsesSourcePassword(route.Id))
            throw new ArgumentException("A source password is supported for DOCX, XLSX, PPTX and CBR conversion.");
        if ((copy.Word != null && route.Id is not "doc-pdf" and not "docx-pdf") ||
            (copy.Excel != null && route.Id != "xlsx-pdf") || (copy.PowerPoint != null && route.Id != "pptx-pdf") ||
            (copy.Html != null && !UsesHtmlPdfSettings(route)) || (copy.Markdown != null && route.Id != "markdown-pdf") ||
            (copy.NotebookPdf != null && route.Id is not ("notebook-pdf" or "notebook-source-pdf")) ||
            (copy.Rtf != null && route.Id != "rtf-pdf") || (copy.Draw != null && route.Id != "odg-pdf") ||
            (copy.Visio != null && route.Id != "visio-pdf") || (copy.Xps != null && route.Id != "xps-pdf") || (copy.DjVu != null && route.Id != "djvu-pdf") ||
            ((copy.PublisherRead != null || copy.PublisherPdf != null) && route.Id != "publisher-pdf"))
            throw new ArgumentException("Renderer settings must match the selected conversion route.");
        if (copy.Chm != null && route.Id is not "chm-pdf" and not "chm-markdown" and not "chm-epub")
            throw new ArgumentException("CHM settings require a compiled-help conversion route.");
        if (copy.DjVu?.OcrEngine != null)
            throw new ArgumentException("Use the native asynchronous DjVu converter or the explicit OCR workflow for OCR engines.");
        if (copy.Visio != null && (copy.Visio.Mode != VisioPdfProjectionMode.DiagramPages ||
            copy.Visio.VisioOptions != null || copy.Visio.ProjectionOptions != null))
            throw new ArgumentException("Visio workflow conversion requires DiagramPages settings.");
        if (copy.Html?.ResourceResolver != null)
            throw new ArgumentException("Workflow HTML resources use the scoped source resolver. Use the native HTML adapter for runtime custom resolvers.");
        if (copy.FailOnLoss && route.Id is not "odg-pdf" and not "visio-pdf" and not "djvu-pdf" and not "publisher-pdf")
            throw new ArgumentException("Lossless acceptance requires a drawing, publication or DjVu PDF route.");
        if (copy.PlainText != null && route.Id != "txt-pdf") throw new ArgumentException("Plain-text settings require TXT-to-PDF conversion.");
        if (copy.LegacyDocLossPolicy is not OfficeConversionLossPolicy.Block and not OfficeConversionLossPolicy.Allow ||
            (route.Id != "doc-pdf" && copy.LegacyDocLossPolicy != OfficeConversionLossPolicy.Block))
            throw new ArgumentException("Legacy import loss can be accepted only for DOC-to-PDF conversion.");
        if (!(copy.PageRanges == null || string.IsNullOrWhiteSpace(copy.PageRanges))) {
            if (!route.SupportsPageSelection) throw new ArgumentException("Page ranges require a PDF input route.");
            if (copy.PageRanges.Length > 2048) throw new ArgumentException("The page selection is too long.");
            _ = PdfPageSelection.Parse(copy.PageRanges);
        }
        if (copy.WordMode.HasValue && (route.Id != "pdf-docx" || !OfficeRuntimeCompatibility.IsDefined(copy.WordMode.Value)))
            throw new ArgumentException("Choose a supported PDF-to-Word import mode.");
        if (copy.PowerPointMode.HasValue && (route.Id != "pdf-pptx" || !OfficeRuntimeCompatibility.IsDefined(copy.PowerPointMode.Value)))
            throw new ArgumentException("Choose a supported PDF-to-PowerPoint import mode.");
        if (copy.WorksheetLayout.HasValue && (route.Id != "xlsx-pdf" || !OfficeRuntimeCompatibility.IsDefined(copy.WorksheetLayout.Value)))
            throw new ArgumentException("Worksheet layout is valid only for Excel-to-PDF conversion.");
        if (copy.HtmlProfile.HasValue && (route.Id != "pdf-html" || !OfficeRuntimeCompatibility.IsDefined(copy.HtmlProfile.Value)))
            throw new ArgumentException("HTML layout is valid only for PDF-to-HTML conversion.");
        if (copy.CompressPdfOutput && !route.SupportsPdfCompression)
            throw new ArgumentException("PDF compression requires a PDF output route.");
        bool visual = copy.WordMode == WordPdfImportMode.VisualPages || copy.PowerPointMode is
            PowerPointPdfImportMode.VisualPages or PowerPointPdfImportMode.HybridVisualAndEditableTables;
        if (copy.RasterDpi is double dpi && (!visual || !OfficeRuntimeCompatibility.IsFinite(dpi) || dpi < 36 || dpi > 600))
            throw new ArgumentException("Rendering resolution requires visual PDF pages and must be between 36 and 600 DPI.");
        return copy;
    }

    private static bool UsesHtmlPdfSettings(OfficeWorkflowRoute route) =>
        route.Id is "html-pdf" or "chm-pdf" ||
        (route.TargetExtension == ".pdf" && OfficeWorkflow.IsImportedEbookRoute(route.Id));

    internal PdfCreateOptions? GetOutputPdfOptions() => Word?.PdfOptions ?? Excel?.PdfOptions ?? PowerPoint?.PdfOptions
        ?? Html?.PdfOptions ?? Markdown?.PdfOptions ?? NotebookPdf?.MarkdownOptions.PdfOptions
        ?? Rtf?.PdfOptions ?? Draw?.PdfOptions ?? Visio?.PdfOptions ?? PlainText?.PdfOptions ?? Xps?.PdfOptions ?? DjVu?.PdfOptions ?? PublisherPdf;

    internal PdfLoadOptions? CreateReadOptions() => (PageRanges == null || string.IsNullOrWhiteSpace(PageRanges)) ? null
        : new PdfLoadOptions { PageSelection = PdfPageSelection.Parse(PageRanges) };
}

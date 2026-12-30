using OfficeIMO.Internal;
using System.Text.Json.Serialization;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Email;
using OfficeIMO.Reader.Visio;
using OfficeIMO.Epub;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Html;
using OfficeIMO.Markdown.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Excel;
using OfficeIMO.Pdf.PowerPoint;
using OfficeIMO.Pdf.Word;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using OfficeIMO.PowerPoint.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.Markdown;
using OfficeIMO.Word.Pdf;

namespace OfficeIMO;

/// <summary>Conversion policy and settings owned by the selected format adapters.</summary>
/// <remarks>
/// The shared settings apply to the whole conversion, in addition to any adapter settings below: <see cref="OfficeLossPolicy.Fail"/>
/// rejects reported loss before the destination is written, <see cref="OfficeOutputOptions.MaxOutputBytes"/> bounds the output and
/// <see cref="OfficeOutputOptions.FileConflict"/> decides what happens to an existing file. A file conversion often picks its own
/// output name, so an existing file is refused unless you choose otherwise. MSG to EML and TNEF to MSG conversions refuse an item
/// the target has no form for, such as an Outlook note in EML, with either loss policy; save it with OfficeIMO.Email to accept that.
/// <see cref="OfficeOutputOptions.Culture"/> formats the numbers, dates and chart labels a route writes as text, and reads those of
/// CSV sources; a culture on the format's own settings takes precedence, null keeps the format's default, and a route that formats
/// no values rejects it. The router reports no progress, so <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed partial class OfficeConversionOptions : OfficeOutputOptions {
    /// <summary>Default output limit of a routed conversion, 256 MiB.</summary>
    public static long DefaultConversionMaxOutputBytes => 256L * 1024 * 1024;

    /// <summary>Creates options that refuse to overwrite an existing file and bound the output to <see cref="DefaultConversionMaxOutputBytes"/>.</summary>
    public OfficeConversionOptions() {
        FileConflict = OfficeFileConflictPolicy.Fail;
        MaxOutputBytes = DefaultConversionMaxOutputBytes;
    }

    /// <summary>Applies verified lossless compression to completed PDF output before publication.</summary>
    public bool CompressPdfOutput { get; set; }

    /// <summary>Cross-format output intent; explicit adapter settings take precedence.</summary>
    public OfficeConversionProfile OutputProfile { get; set; } = OfficeConversionProfile.Faithful;
    /// <summary>Optional common appearance for supported Word, Markdown and HTML routes. Null preserves the source-driven defaults; explicit adapter styling takes precedence.</summary>
    /// <remarks>Unsupported routes reject the theme. Themes are execution-only in saved and checkpointed batches.</remarks>
    public OfficeTheme? Theme { get; set; }
    /// <summary>Maximum complete input size, in bytes.</summary>
    public long MaxInputBytes { get; set; } = 512L * 1024 * 1024;
    /// <summary>Maximum XML characters in an Open XML package part.</summary>
    public long MaxXmlCharactersInPart { get; set; } = 256L * 1024 * 1024;
    /// <summary>Optional canonical route identifier when file extensions are ambiguous.</summary>
    public string? RouteId { get; set; }
    /// <summary>Physical source filename for stream conversion; its extension distinguishes native format variants.</summary>
    public string? SourceName { get; set; }
    /// <summary>Optional source format override. Matching native filename variants are retained; other extensions use the format's default codec.</summary>
    public OfficeDocumentFormat? SourceFormat { get; set; }
    /// <summary>Optional exact source codec extension, such as .md for Markdown stored in a .txt file. Source identity and resource paths remain unchanged.</summary>
    public string? SourceExtension { get; set; }
    /// <summary>Physical target filename for stream conversion; its extension distinguishes native format variants.</summary>
    public string? TargetName { get; set; }
    /// <summary>Runtime source password. Saved jobs never contain password values.</summary>
    [JsonIgnore]
    public string? SourcePassword { get; set; }
    /// <summary>Native legacy/Open XML compatibility strategy.</summary>
    public OfficeCompatibilityMode CompatibilityMode { get; set; } = OfficeCompatibilityMode.StrictNative;
    /// <summary>Retains original source bytes in an inert carrier when the chosen native conversion policy permits it.</summary>
    public bool EmbedSourceWhenLossy { get; set; }
    /// <summary>Maximum columns retained by Excel visual fallback.</summary>
    public int VisualFallbackMaxColumns { get; set; } = 128;
    /// <summary>Maximum rows retained by Excel visual fallback.</summary>
    public int VisualFallbackMaxRows { get; set; } = 1024;
    /// <summary>Word-to-PDF rendering settings, also used to draw the pages of a Word visual fallback.</summary>
    public WordPdfExportOptions? WordPdf { get; set; }
    /// <summary>Excel-to-PDF rendering settings.</summary>
    public ExcelPdfExportOptions? ExcelPdf { get; set; }
    /// <summary>PowerPoint-to-PDF rendering settings.</summary>
    public PowerPointPdfExportOptions? PowerPointPdf { get; set; }
    /// <summary>Markdown-to-PDF rendering settings.</summary>
    public MarkdownPdfExportOptions? MarkdownPdf { get; set; }
    /// <summary>Jupyter Notebook PDF presentation and saved-output settings.</summary>
    public Jupyter.Pdf.JupyterPdfExportOptions? JupyterPdf { get; set; }
    /// <summary>Notebook content selection and presentation for standalone HTML.</summary>
    public Jupyter.Html.JupyterHtmlExportOptions? JupyterHtml { get; set; }
    /// <summary>Notebook content selection and presentation for editable Word reports.</summary>
    public Jupyter.Word.JupyterWordExportOptions? JupyterWord { get; set; }
    /// <summary>Notebook content selection and media limits for standalone Markdown.</summary>
    public Jupyter.Markdown.JupyterMarkdownExportOptions? JupyterMarkdown { get; set; }
    /// <summary>HTML source decoding, base URI and parsing limits.</summary>
    public HtmlLoadOptions? HtmlLoad { get; set; }
    /// <summary>Source-neutral Reader extraction limits and policies.</summary>
    public ReaderOptions? Reader { get; set; }
    /// <summary>Email parsing, attachments and concealed-text policy.</summary>
    public ReaderEmailOptions? ReaderEmail { get; set; }
    /// <summary>EPUB writer settings for EPUB output, such as the reader profile. Null keeps the package the route writes.</summary>
    public EpubSaveOptions? EpubSave { get; set; }

    /// <summary>EPUB parsing and resource policy.</summary>
    public EpubLoadOptions? ReaderEpub { get; set; }
    /// <summary>Visio semantic fallback and preview policies.</summary>
    public ReaderVisioOptions? ReaderVisio { get; set; }
    /// <summary>Reader-to-PDF pagination, resource and attachment policy.</summary>
    public ReaderPdfExportOptions? ReaderPdf { get; set; }
    /// <summary>Styled email-to-PDF header, body, attachment-list and page settings. The TextOnly output profile uses the Reader projection instead.</summary>
    public OfficeIMO.Email.EmailPdfExportOptions? EmailPdf { get; set; }
    /// <summary>HTML-to-PDF rendering and resource settings.</summary>
    public HtmlPdfExportOptions? HtmlPdf { get; set; }
    /// <summary>PDF-to-HTML semantic or positioned review settings.</summary>
    public PdfHtmlExportOptions? PdfHtml { get; set; }
    /// <summary>Literal text-to-PDF settings.</summary>
    public PdfTextImportOptions? PlainTextPdf { get; set; }
    /// <summary>PDF source parsing and page selection.</summary>
    public PdfLoadOptions? PdfLoad { get; set; }
    /// <summary>PDF-to-Word reconstruction settings.</summary>
    public PdfWordExportOptions? PdfWord { get; set; }
    /// <summary>PDF-to-Excel reconstruction settings.</summary>
    public PdfExcelExportOptions? PdfExcel { get; set; }
    /// <summary>CSV formatting for a recognized table. OCR export writes every source row as data; omitted settings escape spreadsheet formulas.</summary>
    public OfficeIMO.Csv.CsvSaveOptions? CsvSave { get; set; }
    /// <summary>Structured-data settings for JSON, JSON Lines, YAML, XML, CSV and worksheet data routes, such as Select and RootName.</summary>
    public OfficeIMO.Data.Conversions.DataConversionOptions? Data { get; set; }
    /// <summary>PDF-to-PowerPoint reconstruction settings.</summary>
    public PdfPowerPointExportOptions? PdfPowerPoint { get; set; }
    /// <summary>Word source access, native decoding and package-security settings.</summary>
    public WordLoadOptions? WordLoad { get; set; }
    /// <summary>Excel source access, native decoding and package-security settings.</summary>
    public ExcelLoadOptions? ExcelLoad { get; set; }
    /// <summary>PowerPoint source access, native decoding and package-security settings.</summary>
    public PowerPointLoadOptions? PowerPointLoad { get; set; }
    /// <summary>Word destination persistence settings.</summary>
    public WordSaveOptions? WordSave { get; set; }
    /// <summary>Excel destination persistence settings.</summary>
    public ExcelSaveOptions? ExcelSave { get; set; }
    /// <summary>PowerPoint destination persistence settings.</summary>
    public PowerPointSaveOptions? PowerPointSave { get; set; }
    /// <summary>Word-to-Markdown settings.</summary>
    public WordMarkdownExportOptions? WordMarkdown { get; set; }
    /// <summary>Markdown-to-Word settings.</summary>
    public MarkdownWordExportOptions? MarkdownWord { get; set; }
    /// <summary>Word-to-HTML settings.</summary>
    public WordHtmlExportOptions? WordHtml { get; set; }
    /// <summary>PowerPoint-to-HTML semantic or visual-review settings.</summary>
    public PowerPointHtmlExportOptions? PowerPointHtml { get; set; }
    /// <summary>HTML-to-Word settings.</summary>
    public HtmlWordExportOptions? HtmlWord { get; set; }
    /// <summary>Markdown-to-HTML settings.</summary>
    public MarkdownHtmlExportOptions? MarkdownHtml { get; set; }
    /// <summary>HTML-to-Markdown settings.</summary>
    public HtmlMarkdownExportOptions? HtmlMarkdown { get; set; }
    /// <summary>Adapter-owned settings for a registered route, independently captured before execution.</summary>
    [JsonIgnore]
    public IOfficeConversionRouteOptions? RouteOptions { get; set; }
    /// <summary>Host ownership policy checked immediately before staging and publication.</summary>
    [JsonIgnore]
    public IOfficePublicationGuard? PublicationGuard { get; set; }

    internal OfficeDocumentReader? ReaderPipeline { get; set; }

    internal IReadOnlyDictionary<string, byte[]>? ResourceSnapshots { get; set; }

    /// <summary>
    /// The folder that relative resources of an in-memory source, such as images, stylesheets and links in HTML or Markdown,
    /// resolve against. File conversions use the source file's folder and ignore this value; without it, in-memory sources
    /// resolve no relative resources.
    /// </summary>
    [JsonIgnore]
    public string? ResourceDirectory { get; set; }
    internal string? ResourceSourcePath { get; set; }

    /// <summary>Full path of the file a conversion publishes, so routes bind their sidecars and links to it; null for stream output.</summary>
    internal string? TargetPath { get; set; }

    /// <summary>
    /// Creates an independent copy of the format settings and conversion policies. Values are checked when a conversion starts, not here.
    /// <see cref="RouteOptions"/> is copied through its own <see cref="IOfficeConversionRouteOptions.Clone"/>.
    /// </summary>
    public OfficeConversionOptions Clone() => (OfficeConversionOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = (OfficeConversionOptions)MemberwiseClone();
        CopyOutputOptionsTo(copy);
        copy.WordPdf = WordPdf?.Clone(); copy.ExcelPdf = ExcelPdf?.Clone(); copy.PowerPointPdf = PowerPointPdf?.Clone();
        copy.HtmlLoad = HtmlLoad?.Clone();
        copy.Reader = Reader?.Copy();
        copy.ReaderEmail = ReaderEmail == null ? null : EmailArtifactReaderAdapter.Clone(ReaderEmail);
        copy.ReaderEpub = OfficeIMO.Reader.Epub.OfficeDocumentReaderBuilderEpubExtensions.Clone(ReaderEpub);
        copy.ReaderVisio = ReaderVisioOptionsCloner.CloneNullable(ReaderVisio);
        copy.ReaderPipeline = ReaderPipeline;
        copy.ReaderPdf = ReaderPdf?.Clone();
        copy.EmailPdf = EmailPdf?.Clone();
        copy.HtmlPdf = HtmlPdf?.Clone(); copy.PdfHtml = PdfHtml?.Clone(); copy.PlainTextPdf = PlainTextPdf?.Clone();
        copy.MarkdownPdf = MarkdownPdf?.Clone(); copy.PdfLoad = PdfLoad?.Clone();
        copy.JupyterPdf = JupyterPdf?.Clone();
        copy.JupyterHtml = JupyterHtml?.Clone();
        copy.JupyterWord = JupyterWord?.Clone();
        copy.JupyterMarkdown = JupyterMarkdown?.Clone();
        copy.PdfWord = PdfWord?.Clone(); copy.PdfExcel = PdfExcel?.Clone(); copy.PdfPowerPoint = PdfPowerPoint?.Clone();
        copy.CsvSave = CsvSave?.Clone();
        copy.EpubSave = EpubSave?.Clone();
        copy.Data = Data?.Clone();
        copy.WordLoad = WordLoad?.Snapshot(); copy.ExcelLoad = ExcelLoad?.Snapshot(); copy.PowerPointLoad = PowerPointLoad?.Snapshot();
        copy.WordSave = WordSave?.Clone(); copy.ExcelSave = ExcelSave?.Clone(); copy.PowerPointSave = PowerPointSave?.Clone();
        copy.WordMarkdown = WordMarkdown?.Clone();
        copy.MarkdownWord = MarkdownWord?.Clone();
        copy.WordHtml = WordHtml?.Clone(); copy.HtmlWord = HtmlWord?.Clone();
        copy.PowerPointHtml = PowerPointHtml?.Clone();
        copy.MarkdownHtml = MarkdownHtml?.Clone(); copy.HtmlMarkdown = HtmlMarkdown?.Clone();
        copy.RouteOptions = RouteOptions?.Clone();
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        if (MaxInputBytes < 1) throw new ArgumentOutOfRangeException(nameof(MaxInputBytes), MaxInputBytes, "MaxInputBytes must be positive.");
        if (MaxXmlCharactersInPart < 1)
            throw new ArgumentOutOfRangeException(nameof(MaxXmlCharactersInPart), MaxXmlCharactersInPart, "MaxXmlCharactersInPart must be positive.");
        if (Progress != null) throw new ArgumentException("Routed conversions report no progress, so Progress must stay null.", nameof(Progress));
        if (!OfficeRuntimeCompatibility.IsDefined(CompatibilityMode) || !OfficeRuntimeCompatibility.IsDefined(OutputProfile))
            throw new ArgumentException("Choose a supported output profile and compatibility policy.");
        if (SourceFormat is { } sourceFormat && (sourceFormat == OfficeDocumentFormat.Unknown || !OfficeRuntimeCompatibility.IsDefined(sourceFormat)))
            throw new ArgumentException("Choose a supported source format override.", nameof(SourceFormat));
        string? sourceExtension = OfficeConverter.NormalizeSourceExtension(SourceExtension);
        if (SourceFormat.HasValue && sourceExtension != null && OfficeConverter.FormatForExtension(sourceExtension) != SourceFormat.Value)
            throw new ArgumentException("SourceFormat and SourceExtension must name the same source family.");
        EpubSave?.Validate();
    }

    /// <summary>The reader profile of EPUB output, Standard when none was chosen.</summary>
    internal EpubReaderProfile EpubProfile => EpubSave?.ReaderProfile ?? EpubReaderProfile.Standard;

    // The checked copy one conversion works on.
    internal OfficeConversionOptions Snapshot() {
        Validate();
        OfficeConversionOptions copy = Clone();
        copy.SourceExtension = OfficeConverter.NormalizeSourceExtension(SourceExtension);
        copy.Reader = Reader == null ? null : DocumentReaderEngine.NormalizeOptions(Reader);
        copy.RouteOptions = RouteOptions?.Snapshot();
        return copy;
    }
}

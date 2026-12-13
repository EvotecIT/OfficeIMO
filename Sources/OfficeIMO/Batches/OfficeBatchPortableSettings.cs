using OfficeIMO.Epub;
using System.Text.Json;
using System.Text.Json.Serialization;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Word;
using OfficeIMO.Pdf.PowerPoint;
using OfficeIMO.Jupyter.Html;
using OfficeIMO.Jupyter.Markdown;
using OfficeIMO.Jupyter.Pdf;
using OfficeIMO.Markdown.Pdf;
using OfficeIMO.Jupyter.Word;

namespace OfficeIMO;

// Saved definitions retain the existing portable settings boundary. Native renderer
// instances, callbacks and credentials remain execution-only rather than silently disappearing.
internal sealed class OfficeBatchPortableSettings {
    public OfficeDocumentFormat? SourceFormat { get; set; }
    public string? SourceExtension { get; set; }
    public OfficeIMO.Word.Pdf.WordPdfExportOptions? Word { get; set; }
    public bool FailOnLoss { get; set; }
    public bool WordFailOnLoss { get; set; }
    public bool CompressPdfOutput { get; set; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public EpubReaderProfile EpubReaderProfile { get; set; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)]
    public bool EpubGrayscale { get; set; }
    public string? PageRanges { get; set; }
    public WordPdfImportMode? WordMode { get; set; }
    public PowerPointPdfImportMode? PowerPointMode { get; set; }
    public double? RasterDpi { get; set; }
    public ExcelPdfWorksheetLayoutMode? WorksheetLayout { get; set; }
    public PdfHtmlProfile? HtmlProfile { get; set; }
    public string? TextEncoding { get; set; }
    public int TabSize { get; set; } = 8;
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public PortableJupyterPdfSettings? JupyterPdf { get; set; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public PortableJupyterHtmlSettings? JupyterHtml { get; set; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public PortableJupyterWordSettings? JupyterWord { get; set; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public PortableJupyterMarkdownSettings? JupyterMarkdown { get; set; }

    internal OfficeConversionOptions CreateOptions() => new OfficeConversionOptions {
        SourceFormat = SourceFormat, SourceExtension = SourceExtension,
        EpubSave = EpubReaderProfile == EpubReaderProfile.Standard && !EpubGrayscale ? null
            : new EpubSaveOptions { ReaderProfile = EpubReaderProfile, GrayscaleImages = EpubGrayscale },
        LossPolicy = FailOnLoss ? OfficeLossPolicy.Fail : OfficeLossPolicy.Report, Word = CaptureWord(Word), WordLoad = WordFailOnLoss ? new OfficeIMO.Word.WordLoadOptions { FailOnLoss = true } : null, CompressPdfOutput = CompressPdfOutput,
        PdfLoad = PageRanges == null ? null : new PdfLoadOptions { PageSelection = PdfPageSelection.Parse(PageRanges) },
        PdfWord = WordMode == null ? null : new PdfWordExportOptions { Mode = WordMode.Value, PageImages = PageImages(new PdfWordExportOptions().PageImages, RasterDpi) },
        PdfPowerPoint = PowerPointMode == null ? null : new PdfPowerPointExportOptions { Mode = PowerPointMode.Value, PageImages = PageImages(new PdfPowerPointExportOptions().PageImages, RasterDpi) },
        Excel = WorksheetLayout == null ? null : new ExcelPdfExportOptions { WorksheetLayout = WorksheetLayout.Value },
        PdfHtml = HtmlProfile == null ? null : new PdfHtmlExportOptions { Profile = HtmlProfile.Value },
        PlainText = TextEncoding == null && TabSize == 8 ? null : new PdfTextImportOptions { EncodingName = TextEncoding, TabSize = TabSize },
        JupyterPdf = JupyterPdf?.CreateOptions(), JupyterHtml = JupyterHtml?.CreateOptions(),
        JupyterWord = JupyterWord?.CreateOptions(), JupyterMarkdown = JupyterMarkdown?.CreateOptions()
    }.Clone();

    internal static OfficeBatchPortableSettings Capture(OfficeConversionOptions options) {
        ArgumentNullException.ThrowIfNull(options);
        if (options.SourceFormat is { } format && (format == OfficeDocumentFormat.Unknown || !OfficeIMO.Internal.OfficeRuntimeCompatibility.IsDefined(format)))
            throw new ArgumentException("Choose a supported source format override.", nameof(options));
        options.EpubSave?.Validate();
        var result = new OfficeBatchPortableSettings {
            EpubReaderProfile = options.EpubProfile, EpubGrayscale = options.EpubSave?.GrayscaleImages == true,
            SourceFormat = options.SourceFormat, SourceExtension = OfficeConverter.NormalizeSourceExtension(options.SourceExtension),
            Word = CaptureWord(options.Word),
            FailOnLoss = options.LossPolicy == OfficeLossPolicy.Fail, WordFailOnLoss = options.WordLoad?.FailOnLoss == true, CompressPdfOutput = options.CompressPdfOutput, PageRanges = options.PdfLoad?.PageSelection?.ToString(),
            WordMode = options.PdfWord?.Mode, PowerPointMode = options.PdfPowerPoint?.Mode,
            RasterDpi = Dpi(options.PdfWord?.PageImages) ?? Dpi(options.PdfPowerPoint?.PageImages),
            WorksheetLayout = options.Excel?.WorksheetLayout, HtmlProfile = options.PdfHtml?.Profile,
            TextEncoding = options.PlainText?.EncodingName, TabSize = options.PlainText?.TabSize ?? 8,
            JupyterPdf = CaptureNotebookPdf(options.JupyterPdf), JupyterHtml = PortableJupyterHtmlSettings.Capture(options.JupyterHtml),
            JupyterWord = PortableJupyterWordSettings.Capture(options.JupyterWord), JupyterMarkdown = PortableJupyterMarkdownSettings.Capture(options.JupyterMarkdown)
        };
        if (result.TextEncoding?.Length > 128) throw new InvalidDataException("Text encoding names cannot exceed 128 characters.");
        OfficeConversionOptions baseline = result.CreateOptions();
        if (options.EpubSave != null && OfficeBatchRendererSettings.DescribeEpub(options.EpubSave) !=
            OfficeBatchRendererSettings.DescribeEpub(baseline.EpubSave ?? new EpubSaveOptions()))
            throw new NotSupportedException("Saved batches keep the EPUB reader profile and grayscale setting. Other EPUB settings remain execution-only.");
        if (options.Theme != null || options.SourcePassword != null || options.CsvSave != null || options.PowerPoint != null || options.Html != null ||
            options.Markdown != null || options.ExcelLoad != null || options.PowerPointLoad != null ||
            options.WordSave != null || options.ExcelSave != null || options.PowerPointSave != null || options.RouteOptions != null ||
            options.Reader != null || options.ReaderPdf != null || options.ReaderEmail != null || options.ReaderEpub != null || options.ReaderVisio != null ||
            options.PdfExcel != null || options.WordMarkdown != null || options.MarkdownWord != null || options.WordHtml != null ||
            options.HtmlWord != null || options.MarkdownHtml != null || options.HtmlMarkdown != null || options.HtmlLoad != null || options.PowerPointHtml != null ||
            options.CompatibilityMode != baseline.CompatibilityMode || options.EmbedSourceWhenLossy ||
            options.VisualFallbackMaxColumns != baseline.VisualFallbackMaxColumns || options.VisualFallbackMaxRows != baseline.VisualFallbackMaxRows)
            throw new NotSupportedException("Saved batches support portable scalar settings and secret references. Advanced renderer objects and runtime callbacks remain execution-only.");
        if (!Same(options.WordLoad, baseline.WordLoad, OfficeBatchConfigurationJsonContext.Default.WordLoadOptions) ||
            !Same(options.Excel, baseline.Excel, OfficeBatchConfigurationJsonContext.Default.ExcelPdfExportOptions) ||
            !Same(options.PdfWord, baseline.PdfWord, OfficeBatchConfigurationJsonContext.Default.PdfWordExportOptions) ||
            !Same(options.PdfPowerPoint, baseline.PdfPowerPoint, OfficeBatchConfigurationJsonContext.Default.PdfPowerPointExportOptions) ||
            !Same(options.PdfHtml, baseline.PdfHtml, OfficeBatchConfigurationJsonContext.Default.PdfHtmlExportOptions) ||
            !Same(options.PlainText, baseline.PlainText, OfficeBatchConfigurationJsonContext.Default.PdfTextImportOptions) ||
            !Same(options.PdfLoad, baseline.PdfLoad, OfficeBatchConfigurationJsonContext.Default.PdfLoadOptions))
            throw new NotSupportedException("Advanced native settings cannot be captured by this saved-batch version.");
        return result;
    }

    private static OfficeIMO.Word.Pdf.WordPdfExportOptions? CaptureWord(OfficeIMO.Word.Pdf.WordPdfExportOptions? options) {
        if (options == null) return null;
        // Document metadata, the resource policy, the body font and text fallbacks are portable; other low-level PDF
        // settings, culture and progress callbacks stay execution-only.
        var defaults = new OfficeIMO.Word.Pdf.WordPdfExportOptions();
        PdfCreateOptions pdf = options.PdfOptions.Clone();
        pdf.Metadata = new PdfDocumentMetadata();
        pdf.ResourcePolicy = PdfResourcePolicy.CreateDefault();
        if (pdf.FontFamily != null) pdf.FontFamily = null;
        pdf.TextFallbacks = defaults.PdfOptions.TextFallbacks;
        if (!Same(pdf, defaults.PdfOptions, OfficeBatchPdfSettingsJsonContext.Default.PdfOptions) ||
            options.DateTimeFields != defaults.DateTimeFields || options.Culture != null || options.Progress != null || options.OnReport != null)
            throw new NotSupportedException("Saved Word PDF settings support renderer properties and resource policies. Low-level PDF configuration and live field updates remain execution-only.");
        return options.Clone();
    }

    private static PortableJupyterPdfSettings? CaptureNotebookPdf(JupyterPdfExportOptions? options) {
        if (options == null) return null;
        // The title and author are saved; every other layout setting must keep its default.
        MarkdownPdfExportOptions layout = options.MarkdownOptions.Clone();
        PdfDocumentMetadata metadata = layout.PdfOptions.Metadata;
        layout.PdfOptions.Metadata = new PdfDocumentMetadata { Subject = metadata.Subject, Keywords = metadata.Keywords };
        if (layout.RemoteImageResolver != null || options.Culture != null || options.Progress != null || options.OnReport != null ||
            options.FileConflict != OfficeFileConflictPolicy.Replace || options.MaxOutputBytes != OfficeOutputOptions.DefaultMaxOutputBytes ||
            !Same(layout, new JupyterPdfExportOptions().MarkdownOptions, OfficeBatchConfigurationJsonContext.Default.MarkdownPdfExportOptions)) {
            throw new NotSupportedException("Saved notebook PDF jobs retain content and title settings. Advanced PDF layout settings remain execution-only.");
        }
        return new PortableJupyterPdfSettings(options.IncludeCode, options.IncludeOutputs, options.IncludeExecutionCounts,
            metadata.Title, metadata.Author, options.LossPolicy == OfficeLossPolicy.Fail);
    }

    /// <summary>Output limits, conflict handling, culture and progress belong to the run, so a saved notebook job can't carry them.</summary>
    internal static void RequireDefaultOutput(OfficeOutputOptions options) {
        if (options.Culture != null || options.Progress != null || options.OnReport != null || options.FileConflict != OfficeFileConflictPolicy.Replace ||
            options.MaxOutputBytes != OfficeOutputOptions.DefaultMaxOutputBytes)
            throw new NotSupportedException("Saved notebook jobs retain content and title settings. File conflict, output limit, culture and progress settings remain execution-only.");
    }

    // Saved batches keep the raster resolution as DPI; page images store it as a scale of 96 DPI.
    private static PdfImageExportOptions PageImages(PdfImageExportOptions defaults, double? dpi) {
        var images = defaults;
        if (dpi.HasValue) images.Scale = dpi.Value / 96D;
        return images;
    }

    private static double? Dpi(PdfImageExportOptions? images) => images == null ? null : images.Scale * 96D;

    internal static bool Same<T>(T? value, T? baseline, System.Text.Json.Serialization.Metadata.JsonTypeInfo<T> type) where T : class, new() =>
        JsonSerializer.Serialize(value ?? new T(), type) == JsonSerializer.Serialize(baseline ?? new T(), type);
}

// A saved job may leave out settings, so each parameter carries the default of the options it restores.
internal sealed record PortableJupyterPdfSettings(bool IncludeCode = true, bool IncludeOutputs = true, bool IncludeExecutionCounts = true,
    string? Title = null, string? Author = null, bool FailOnLoss = false) {
    internal JupyterPdfExportOptions CreateOptions() {
        var options = new JupyterPdfExportOptions {
            IncludeCode = IncludeCode, IncludeOutputs = IncludeOutputs, IncludeExecutionCounts = IncludeExecutionCounts,
            LossPolicy = FailOnLoss ? OfficeLossPolicy.Fail : OfficeLossPolicy.Report
        };
        options.MarkdownOptions.PdfOptions.Metadata.Title = Title;
        options.MarkdownOptions.PdfOptions.Metadata.Author = Author;
        return options;
    }
}

internal sealed record PortableJupyterWordSettings(bool IncludeCode = true, bool IncludeOutputs = true, bool IncludeExecutionCounts = true,
    string? Title = null, string? Author = null, bool FailOnLoss = false) {
    internal static PortableJupyterWordSettings? Capture(JupyterWordExportOptions? options) {
        if (options == null) return null;
        OfficeBatchPortableSettings.RequireDefaultOutput(options);
        return new PortableJupyterWordSettings(options.IncludeCode, options.IncludeOutputs, options.IncludeExecutionCounts,
            options.Title, options.Author, options.LossPolicy == OfficeLossPolicy.Fail);
    }

    internal JupyterWordExportOptions CreateOptions() => new JupyterWordExportOptions {
        IncludeCode = IncludeCode, IncludeOutputs = IncludeOutputs, IncludeExecutionCounts = IncludeExecutionCounts,
        Title = Title, Author = Author, LossPolicy = FailOnLoss ? OfficeLossPolicy.Fail : OfficeLossPolicy.Report
    };
}

internal sealed record PortableJupyterMarkdownSettings(bool IncludeCode = true, bool IncludeOutputs = true, bool IncludeExecutionCounts = true,
    bool PreserveMarkdownSource = false, string? Title = null, string? Author = null, bool FailOnLoss = false, int MaxImageBytes = 5 * 1024 * 1024) {
    internal static PortableJupyterMarkdownSettings? Capture(JupyterMarkdownExportOptions? options) {
        if (options == null) return null;
        OfficeBatchPortableSettings.RequireDefaultOutput(options);
        return new PortableJupyterMarkdownSettings(options.IncludeCode, options.IncludeOutputs, options.IncludeExecutionCounts,
            options.PreserveMarkdownSource, options.Title, options.Author, options.LossPolicy == OfficeLossPolicy.Fail, options.MaxImageBytes);
    }

    internal JupyterMarkdownExportOptions CreateOptions() => new JupyterMarkdownExportOptions {
        IncludeCode = IncludeCode, IncludeOutputs = IncludeOutputs, IncludeExecutionCounts = IncludeExecutionCounts,
        PreserveMarkdownSource = PreserveMarkdownSource, Title = Title, Author = Author, MaxImageBytes = MaxImageBytes,
        LossPolicy = FailOnLoss ? OfficeLossPolicy.Fail : OfficeLossPolicy.Report
    };
}

internal sealed record PortableJupyterHtmlSettings(PortableJupyterMarkdownSettings? ProjectionOptions = null, bool Fragment = false,
    OfficeIMO.Markdown.MarkdownHtmlStyle Style = OfficeIMO.Markdown.MarkdownHtmlStyle.Clean, bool IncludeInteractiveWidgets = false,
    bool IncludeInteractiveCharts = false, bool FailOnLoss = false) {
    internal static PortableJupyterHtmlSettings? Capture(JupyterHtmlExportOptions? options) {
        if (options == null) return null;
        OfficeBatchPortableSettings.RequireDefaultOutput(options);
        bool fragment = options.HtmlOptions.DocumentOutput.Shell == OfficeHtmlShell.Fragment;
        OfficeIMO.Markdown.MarkdownHtmlStyle style = options.HtmlOptions.Style;
        // The shell and style are saved; every other HTML setting must keep its default.
        var defaults = new JupyterHtmlExportOptions { HtmlOptions = { DocumentOutput = { Shell = options.HtmlOptions.DocumentOutput.Shell }, Style = style } };
        if (options.HtmlOptions.HasCallerRenderHooks || options.HtmlOptions.ExternalTextResolver != null ||
            !OfficeBatchPortableSettings.Same(options.HtmlOptions, defaults.HtmlOptions, OfficeBatchConfigurationJsonContext.Default.MarkdownHtmlExportOptions))
            throw new NotSupportedException("Saved notebook HTML jobs retain content settings, the shell and the style. Other HTML settings remain execution-only.");
        return new PortableJupyterHtmlSettings(PortableJupyterMarkdownSettings.Capture(options.ProjectionOptions), fragment, style,
            options.IncludeInteractiveWidgets, options.IncludeInteractiveCharts, options.LossPolicy == OfficeLossPolicy.Fail);
    }

    internal JupyterHtmlExportOptions CreateOptions() => new JupyterHtmlExportOptions {
        ProjectionOptions = ProjectionOptions?.CreateOptions() ?? new(),
        HtmlOptions = { DocumentOutput = { Shell = Fragment ? OfficeHtmlShell.Fragment : OfficeHtmlShell.Document }, Style = Style },
        IncludeInteractiveWidgets = IncludeInteractiveWidgets, IncludeInteractiveCharts = IncludeInteractiveCharts,
        LossPolicy = FailOnLoss ? OfficeLossPolicy.Fail : OfficeLossPolicy.Report
    };
}

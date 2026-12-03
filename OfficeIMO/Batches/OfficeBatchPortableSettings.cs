using OfficeIMO.Epub;
using System.Text.Json;
using System.Text.Json.Serialization;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Word;
using OfficeIMO.Pdf.PowerPoint;
using OfficeIMO.Notebook.Html;
using OfficeIMO.Notebook.Markdown;
using OfficeIMO.Notebook.Pdf;
using OfficeIMO.Notebook.Word;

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
    public PortableNotebookPdfSettings? NotebookPdf { get; set; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public NotebookHtmlExportOptions? NotebookHtml { get; set; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public NotebookWordExportOptions? NotebookWord { get; set; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public NotebookMarkdownExportOptions? NotebookMarkdown { get; set; }

    internal OfficeConversionOptions CreateOptions() => new OfficeConversionOptions {
        SourceFormat = SourceFormat, SourceExtension = SourceExtension,
        EpubReaderProfile = EpubReaderProfile, EpubGrayscale = EpubGrayscale,
        FailOnLoss = FailOnLoss, Word = CaptureWord(Word), WordLoad = WordFailOnLoss ? new OfficeIMO.Word.WordLoadOptions { FailOnLoss = true } : null, CompressPdfOutput = CompressPdfOutput,
        PdfLoad = PageRanges == null ? null : new PdfLoadOptions { PageSelection = PdfPageSelection.Parse(PageRanges) },
        PdfWord = WordMode == null ? null : new PdfWordExportOptions { Mode = WordMode.Value, Dpi = RasterDpi ?? 144D },
        PdfPowerPoint = PowerPointMode == null ? null : new PdfPowerPointExportOptions { Mode = PowerPointMode.Value, Dpi = RasterDpi ?? 144D },
        Excel = WorksheetLayout == null ? null : new ExcelPdfExportOptions { WorksheetLayout = WorksheetLayout.Value },
        PdfHtml = HtmlProfile == null ? null : new PdfHtmlExportOptions { Profile = HtmlProfile.Value },
        PlainText = TextEncoding == null && TabSize == 8 ? null : new PdfTextImportOptions { EncodingName = TextEncoding, TabSize = TabSize },
        NotebookPdf = NotebookPdf?.CreateOptions(), NotebookHtml = NotebookHtml?.Clone(),
        NotebookWord = NotebookWord?.Clone(), NotebookMarkdown = NotebookMarkdown?.Clone()
    }.Clone();

    internal static OfficeBatchPortableSettings Capture(OfficeConversionOptions options) {
        ArgumentNullException.ThrowIfNull(options);
        if (options.SourceFormat is { } format && (format == OfficeDocumentFormat.Unknown || !OfficeIMO.Internal.OfficeRuntimeCompatibility.IsDefined(format)))
            throw new ArgumentException("Choose a supported source format override.", nameof(options));
        EpubSaveOptions.ValidateReaderSettings(options.EpubReaderProfile, options.EpubGrayscale);
        var result = new OfficeBatchPortableSettings {
            EpubReaderProfile = options.EpubReaderProfile, EpubGrayscale = options.EpubGrayscale,
            SourceFormat = options.SourceFormat, SourceExtension = OfficeConverter.NormalizeSourceExtension(options.SourceExtension),
            Word = CaptureWord(options.Word),
            FailOnLoss = options.FailOnLoss, WordFailOnLoss = options.WordLoad?.FailOnLoss == true, CompressPdfOutput = options.CompressPdfOutput, PageRanges = options.PdfLoad?.PageSelection?.ToString(),
            WordMode = options.PdfWord?.Mode, PowerPointMode = options.PdfPowerPoint?.Mode,
            RasterDpi = options.PdfWord?.Dpi ?? options.PdfPowerPoint?.Dpi,
            WorksheetLayout = options.Excel?.WorksheetLayout, HtmlProfile = options.PdfHtml?.Profile,
            TextEncoding = options.PlainText?.EncodingName, TabSize = options.PlainText?.TabSize ?? 8,
            NotebookPdf = CaptureNotebookPdf(options.NotebookPdf), NotebookHtml = options.NotebookHtml?.Clone(),
            NotebookWord = options.NotebookWord?.Clone(), NotebookMarkdown = options.NotebookMarkdown?.Clone()
        };
        if (result.TextEncoding?.Length > 128) throw new InvalidDataException("Text encoding names cannot exceed 128 characters.");
        OfficeConversionOptions baseline = result.CreateOptions();
        if (options.Theme != null || options.SourcePassword != null || options.CsvSave != null || options.PowerPoint != null || options.Html != null ||
            options.Markdown != null || options.ExcelLoad != null || options.PowerPointLoad != null ||
            options.WordSave != null || options.ExcelSave != null || options.PowerPointSave != null || options.RegisteredSettings != null ||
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
        if (options.PdfOptions != null || options.DateTimeFieldUpdateOptions != null)
            throw new NotSupportedException("Saved Word PDF settings support renderer properties and resource policies. Low-level PDF configuration and live field updates remain execution-only.");
        return options.Clone();
    }

    private static PortableNotebookPdfSettings? CaptureNotebookPdf(NotebookPdfExportOptions? options) {
        if (options == null) return null;
        var layout = options.MarkdownOptions;
        if (layout.PdfOptions != null || layout.RemoteImageResolver != null ||
            !Same(layout, new NotebookPdfExportOptions().MarkdownOptions, OfficeBatchConfigurationJsonContext.Default.MarkdownPdfExportOptions)) {
            throw new NotSupportedException("Saved notebook PDF jobs retain content and title settings. Advanced PDF layout settings remain execution-only.");
        }
        return new PortableNotebookPdfSettings(options.IncludeCode, options.IncludeOutputs, options.IncludeExecutionCounts,
            options.Title, options.Author, options.FailOnLoss);
    }
    private static bool Same<T>(T? value, T? baseline, System.Text.Json.Serialization.Metadata.JsonTypeInfo<T> type) where T : class, new() =>
        JsonSerializer.Serialize(value ?? new T(), type) == JsonSerializer.Serialize(baseline ?? new T(), type);
}

internal sealed record PortableNotebookPdfSettings(bool IncludeCode, bool IncludeOutputs, bool IncludeExecutionCounts,
    string? Title, string? Author, bool FailOnLoss) {
    internal NotebookPdfExportOptions CreateOptions() => new() {
        IncludeCode = IncludeCode, IncludeOutputs = IncludeOutputs, IncludeExecutionCounts = IncludeExecutionCounts,
        Title = Title, Author = Author, FailOnLoss = FailOnLoss
    };
}

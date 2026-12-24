using OfficeIMO.Epub;
using System.Text.Json.Serialization;
using OfficeIMO.Pdf;
using OfficeIMO.Html.Pdf;

namespace OfficeIMO;

internal sealed record OfficeBatchRenderingConfiguration(string Route, OfficeConversionProfile OutputProfile,
    OfficeBatchRendererSettings Options, string Host, long MaxXmlCharactersInPart);

[JsonSourceGenerationOptions(IncludeFields = true, GenerationMode = JsonSourceGenerationMode.Metadata, Converters = new[] { typeof(OfficeBatchExecutor.PdfConfigurationConverter), typeof(OfficeLengthFingerprintConverter), typeof(OfficeColorFingerprintConverter), typeof(CultureFingerprintConverter) })]
[JsonSerializable(typeof(OfficeBatchRenderingConfiguration))]
internal partial class OfficeBatchConfigurationJsonContext : JsonSerializerContext { }

[JsonSourceGenerationOptions(IncludeFields = true, GenerationMode = JsonSourceGenerationMode.Metadata, Converters = new[] { typeof(OfficeLengthFingerprintConverter), typeof(OfficeColorFingerprintConverter) })]
[JsonSerializable(typeof(PdfCreateOptions), TypeInfoPropertyName = "PdfOptions")]
internal partial class OfficeBatchPdfSettingsJsonContext : JsonSerializerContext { }


// Checkpoints capture the established scalar/native-renderer contract. New callback-rich
// import routes remain available in ordinary batches until their provider identity is durable.
internal sealed record OfficeBatchRendererSettings {
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public OfficeDocumentFormat? SourceFormat { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? SourceExtension { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public System.Globalization.CultureInfo? Culture { get; init; }
    public OfficeIMO.Word.WordLoadOptions? WordLoad { get; init; }
    public OfficeIMO.Excel.ExcelLoadOptions? ExcelLoad { get; init; }
    public OfficeIMO.PowerPoint.PowerPointLoadOptions? PowerPointLoad { get; init; }
    public OfficeIMO.Word.WordSaveOptions? WordSave { get; init; }
    public OfficeIMO.Excel.ExcelSaveOptions? ExcelSave { get; init; }
    public OfficeIMO.PowerPoint.PowerPointSaveOptions? PowerPointSave { get; init; }
    public OfficeLossPolicy LossPolicy { get; init; }
    public bool CompressPdfOutput { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? EpubSave { get; init; }
    public OfficeCompatibilityMode CompatibilityMode { get; init; }
    public bool EmbedSourceWhenLossy { get; init; }
    public int VisualFallbackMaxColumns { get; init; }
    public int VisualFallbackMaxRows { get; init; }
    public OfficeIMO.Word.Pdf.WordPdfExportOptions? Word { get; init; }
    public OfficeIMO.Excel.Pdf.ExcelPdfExportOptions? Excel { get; init; }
    public OfficeIMO.PowerPoint.Pdf.PowerPointPdfExportOptions? PowerPoint { get; init; }
    public OfficeIMO.Html.Pdf.HtmlPdfExportOptions? Html { get; init; }
    public OfficeIMO.Markdown.Pdf.MarkdownPdfExportOptions? Markdown { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public OfficeIMO.Jupyter.Pdf.JupyterPdfExportOptions? JupyterPdf { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public OfficeIMO.Jupyter.Html.JupyterHtmlExportOptions? JupyterHtml { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public OfficeIMO.Jupyter.Word.JupyterWordExportOptions? JupyterWord { get; init; }
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public OfficeIMO.Jupyter.Markdown.JupyterMarkdownExportOptions? JupyterMarkdown { get; init; }
    public OfficeIMO.Pdf.Word.PdfWordExportOptions? PdfWord { get; init; }
    public OfficeIMO.Pdf.PowerPoint.PdfPowerPointExportOptions? PdfPowerPoint { get; init; }
    public PdfLoadOptions? PdfLoad { get; init; }
    public PdfHtmlExportOptions? PdfHtml { get; init; }
    public PdfTextImportOptions? PlainText { get; init; }
    internal static OfficeBatchRendererSettings Capture(OfficeConversionOptions options) => new() {
        SourceFormat = options.SourceFormat, SourceExtension = options.SourceExtension, Culture = options.Culture,
        EpubSave = options.EpubSave == null ? null : DescribeEpub(options.EpubSave),
        WordLoad = options.WordLoad, ExcelLoad = options.ExcelLoad, PowerPointLoad = options.PowerPointLoad,
        WordSave = options.WordSave, ExcelSave = options.ExcelSave, PowerPointSave = options.PowerPointSave,
        LossPolicy = options.LossPolicy, CompressPdfOutput = options.CompressPdfOutput, CompatibilityMode = options.CompatibilityMode,
        EmbedSourceWhenLossy = options.EmbedSourceWhenLossy,
        VisualFallbackMaxColumns = options.VisualFallbackMaxColumns, VisualFallbackMaxRows = options.VisualFallbackMaxRows,
        Word = options.WordPdf, Excel = options.ExcelPdf, PowerPoint = options.PowerPointPdf, Html = options.HtmlPdf,
        Markdown = options.MarkdownPdf, JupyterPdf = options.JupyterPdf, PdfWord = options.PdfWord, PdfPowerPoint = options.PdfPowerPoint,
        JupyterHtml = options.JupyterHtml, JupyterWord = options.JupyterWord, JupyterMarkdown = options.JupyterMarkdown,
        PdfLoad = options.PdfLoad, PdfHtml = options.PdfHtml, PlainText = options.PlainTextPdf
    };

    /// <summary>Every EPUB writer setting that can change the output; the batch owns the output limit, loss policy and file conflict.</summary>
    internal static string DescribeEpub(EpubSaveOptions options) => FormattableString.Invariant(
        $"{options.ReaderProfile}|{options.GrayscaleImages}|{options.CompressEntries}|{options.MaxExpandedBytes}|{options.MaxEntries}|{options.RemoveInvalidatedSignatures}|{options.ObfuscateFonts}|{options.ModifiedAt:O}");
}

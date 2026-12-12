using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Html;
using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.Markdown;
using OfficeIMO.Word.Pdf;

namespace OfficeIMO.ReleaseComparison;

/// <summary>Conversions between Word, Excel, PDF, Markdown and HTML.</summary>
internal static class ConversionWorkloads {
    private static string? _markdown;
    private static string? _html;

    private static string MarkdownText => _markdown ??= File.ReadAllText(Fixtures.Markdown);
    private static string HtmlText => _html ??= File.ReadAllText(Fixtures.Html);

    internal static byte[] WordToPdf() => WordToPdf(Fixtures.WordReport);

    internal static byte[] WordToPdf(string path) {
        using WordDocument document = WordDocument.Load(path);
        using var output = new MemoryStream();
        document.SaveAsPdf(output);
        return output.ToArray();
    }

    /// <summary>The 10,000-row workbook, every cell laid out across pages.</summary>
    internal static byte[] ExcelToPdf() {
        using ExcelDocument document = ExcelDocument.Load(Fixtures.Excel10k);
        using var output = new MemoryStream();
        document.SaveAsPdf(output);
        return output.ToArray();
    }

    internal static string WordToMarkdown() {
        using WordDocument document = WordDocument.Load(Fixtures.WordReport);
        return document.ToMarkdown().ToMarkdown();
    }

    internal static byte[] MarkdownToWord() {
        using WordDocument document = MarkdownDocument.Parse(MarkdownText).ToWord();
        return document.ToBytes();
    }

    internal static string WordToHtml() {
        using WordDocument document = WordDocument.Load(Fixtures.WordReport);
        return document.ToHtml();
    }

    internal static byte[] HtmlToWord() {
        using WordDocument document = HtmlConversionDocument.Parse(HtmlText).ToWord();
        return document.ToBytes();
    }

    internal static string HtmlToMarkdown() => HtmlConversionDocument.Parse(HtmlText).ToMarkdown().ToMarkdown();

    internal static string MarkdownToHtml() => MarkdownDocument.Parse(MarkdownText).ToHtml();
}

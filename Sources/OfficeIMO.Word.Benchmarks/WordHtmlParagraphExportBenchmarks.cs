using System.Globalization;
using AngleSharp.Html.Parser;
using BenchmarkDotNet.Attributes;
using OfficeIMO.Word.Html;

namespace OfficeIMO.Word.Benchmarks;

/// <summary>
/// Measures Word-to-HTML export of many short paragraphs (plain, formatted runs, headings and centred) at two
/// sizes, so time and allocation growth between the sizes shows the per-paragraph cost of the export.
/// </summary>
[MemoryDiagnoser]
[BenchmarkCategory("Word", "Html")]
public class WordHtmlParagraphExportBenchmarks {
    private WordDocument _document = null!;

    [Params(1000, 4000)]
    public int ParagraphCount { get; set; }

    [GlobalSetup]
    public void Setup() {
        _document = WordDocument.Create();
        for (int index = 0; index < ParagraphCount; index++) {
            string number = index.ToString(CultureInfo.InvariantCulture);
            switch (index % 4) {
                case 0:
                    _document.AddParagraph("Plain paragraph " + number);
                    break;
                case 1:
                    WordParagraph paragraph = _document.AddParagraph("Lead " + number + " ");
                    paragraph.AddText("bold").Bold = true;
                    paragraph.AddText(" and ");
                    paragraph.AddText("coloured").Color = OfficeColor.Parse("c00000");
                    break;
                case 2:
                    _document.AddParagraph("Heading " + number).Style = WordParagraphStyles.Heading2;
                    break;
                default:
                    _document.AddParagraph("Centred " + number).ParagraphAlignment = WordParagraphAlignment.Center;
                    break;
            }
        }
        WordBenchmarkCorpus.Check("OfficeIMO", string.Empty,
            $"ParagraphCount={ParagraphCount}; every paragraph exports as a paragraph or heading",
            Validate);
    }

    [GlobalCleanup]
    public void Cleanup() => _document.Dispose();

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:ParagraphsToHtml")]
    public int ParagraphsToHtml() => _document.ToHtml().Length;

    private void Validate() {
        var html = new HtmlParser().ParseDocument(_document.ToHtml());
        int headings = html.QuerySelectorAll("h2").Length;
        int paragraphs = html.QuerySelectorAll("p").Length;
        if (headings != ParagraphCount / 4 || headings + paragraphs < ParagraphCount) {
            throw new InvalidOperationException(
                $"The document exported {headings} headings and {paragraphs} paragraphs for {ParagraphCount} Word paragraphs.");
        }
    }
}

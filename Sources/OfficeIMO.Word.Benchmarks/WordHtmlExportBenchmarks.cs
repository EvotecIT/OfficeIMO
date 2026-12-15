using System.Globalization;
using AngleSharp.Html.Parser;
using BenchmarkDotNet.Attributes;
using OfficeIMO.Word.Html;

namespace OfficeIMO.Word.Benchmarks;

/// <summary>
/// Measures Word-to-HTML export of one paragraph split into many runs at three sizes, so time and allocation
/// growth between the sizes shows whether per-run work scales linearly with the paragraph's run count.
/// </summary>
[MemoryDiagnoser]
[BenchmarkCategory("Word", "Html")]
public class WordHtmlExportBenchmarks {
    private WordDocument _document = null!;

    [Params(500, 2000, 8000)]
    public int RunCount { get; set; }

    [GlobalSetup]
    public void Setup() {
        _document = WordDocument.Create();
        WordParagraph paragraph = _document.AddParagraph();
        for (int index = 0; index < RunCount; index++) {
            WordParagraph run = paragraph.AddText("Run " + index.ToString(CultureInfo.InvariantCulture) + " ");
            // Alternating formatting keeps every run its own element.
            if (index % 2 == 0) run.Bold = true;
            else run.Italic = true;
        }
        WordBenchmarkCorpus.Check("OfficeIMO", string.Empty,
            $"RunCount={RunCount}; the paragraph exports every run as its own bold or italic element",
            Validate);
    }

    [GlobalCleanup]
    public void Cleanup() => _document.Dispose();

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:LongParagraphToHtml")]
    public int LongParagraphToHtml() => _document.ToHtml().Length;

    private void Validate() {
        var html = new HtmlParser().ParseDocument(_document.ToHtml());
        int bold = html.QuerySelectorAll("p strong").Length;
        int italic = html.QuerySelectorAll("p em").Length;
        if (bold != (RunCount + 1) / 2 || italic != RunCount / 2) {
            throw new InvalidOperationException(
                $"The paragraph exported {bold} bold and {italic} italic runs; expected {(RunCount + 1) / 2} and {RunCount / 2}.");
        }
    }
}

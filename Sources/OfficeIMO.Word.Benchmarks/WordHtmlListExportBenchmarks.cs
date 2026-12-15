using System.Globalization;
using AngleSharp.Html.Parser;
using BenchmarkDotNet.Attributes;
using OfficeIMO.Word.Html;

namespace OfficeIMO.Word.Benchmarks;

/// <summary>
/// Measures Word-to-HTML export of list-heavy documents (bulleted and numbered lists with nested items) at two
/// sizes, so time and allocation growth between the sizes shows the per-item cost of resolving list markers.
/// </summary>
[MemoryDiagnoser]
[BenchmarkCategory("Word", "Html")]
public class WordHtmlListExportBenchmarks {
    private WordDocument _document = null!;

    [Params(250, 1000)]
    public int ListCount { get; set; }

    [GlobalSetup]
    public void Setup() {
        _document = WordDocument.Create();
        for (int index = 0; index < ListCount; index++) {
            string number = index.ToString(CultureInfo.InvariantCulture);
            _document.AddParagraph("List " + number);
            WordList list = _document.AddList(index % 2 == 0 ? WordListStyle.Bulleted : WordListStyle.Numbered);
            list.AddItem("First item " + number);
            list.AddItem("Nested item " + number, 1);
            list.AddItem("Second item " + number);
        }
        WordBenchmarkCorpus.Check("OfficeIMO", string.Empty,
            $"ListCount={ListCount}; every list item exports as an HTML list item",
            Validate);
    }

    [GlobalCleanup]
    public void Cleanup() => _document.Dispose();

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:ListsToHtml")]
    public int ListsToHtml() => _document.ToHtml().Length;

    private void Validate() {
        var html = new HtmlParser().ParseDocument(_document.ToHtml());
        int items = html.QuerySelectorAll("li").Length;
        if (items != ListCount * 3) {
            throw new InvalidOperationException($"The document exported {items} list items; expected {ListCount * 3}.");
        }
    }
}

using System.Globalization;
using AngleSharp.Html.Parser;
using BenchmarkDotNet.Attributes;
using OfficeIMO.Word.Html;

namespace OfficeIMO.Word.Benchmarks;

/// <summary>
/// Measures Word-to-HTML export of picture-heavy documents (one distinct 21 KB PNG per paragraph, embedded as base64 data
/// URIs) at two sizes, so time and allocation growth between the sizes shows the per-image cost of writing image sources.
/// </summary>
[MemoryDiagnoser]
[BenchmarkCategory("Word", "Html")]
public class WordHtmlImageExportBenchmarks {
    private WordDocument _document = null!;

    [Params(100, 400)]
    public int ImageCount { get; set; }

    [GlobalSetup]
    public void Setup() {
        _document = WordDocument.Create();
        for (int index = 0; index < ImageCount; index++) {
            WordParagraph paragraph = _document.AddParagraph("Picture " + index.ToString(CultureInfo.InvariantCulture));
            using var image = new MemoryStream(WordBenchmarkImages.Image(index), writable: false);
            paragraph.AddImage(image, null, null, new OfficeIMO.Word.WordImageOptions { FileName = "picture" + index.ToString(CultureInfo.InvariantCulture) + ".png" });
        }
        WordBenchmarkCorpus.Check("OfficeIMO", string.Empty,
            $"ImageCount={ImageCount}; every picture exports as an image with a base64 data URI",
            Validate);
    }

    [GlobalCleanup]
    public void Cleanup() => _document.Dispose();

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:ImagesToHtml")]
    public int ImagesToHtml() => _document.ToHtml().Length;

    private void Validate() {
        var html = new HtmlParser().ParseDocument(_document.ToHtml());
        int images = html.QuerySelectorAll("img[src^='data:image/png;base64,']").Length;
        if (images != ImageCount) {
            throw new InvalidOperationException($"The document exported {images} embedded images; expected {ImageCount}.");
        }
    }
}

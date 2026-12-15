using System.Globalization;
using AngleSharp.Html.Parser;
using BenchmarkDotNet.Attributes;
using OfficeIMO.Word.Html;

namespace OfficeIMO.Word.Benchmarks;

/// <summary>
/// Measures Word-to-HTML export of comment-heavy documents (one commented paragraph per comment, each comment with a
/// reply) at two sizes, so time growth between the sizes shows the per-comment cost of resolving comment threads.
/// </summary>
[MemoryDiagnoser]
[BenchmarkCategory("Word", "Html")]
public class WordHtmlCommentExportBenchmarks {
    private WordDocument _document = null!;
    private readonly WordHtmlExportOptions _options = new() { IncludeComments = true };

    [Params(250, 1000)]
    public int CommentCount { get; set; }

    [GlobalSetup]
    public void Setup() {
        _document = WordDocument.Create();
        for (int index = 0; index < CommentCount; index++) {
            string number = index.ToString(CultureInfo.InvariantCulture);
            WordParagraph paragraph = _document.AddParagraph("Commented paragraph " + number);
            WordComment comment = paragraph.AddComment("Comment " + number, "Reviewer", "R");
            comment.AddReply("Reply " + number, "Author", "A");
        }
        WordBenchmarkCorpus.Check("OfficeIMO", string.Empty,
            $"CommentCount={CommentCount}; every comment exports one reference into its thread",
            Validate);
    }

    [GlobalCleanup]
    public void Cleanup() => _document.Dispose();

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:CommentsToHtml")]
    public int CommentsToHtml() => _document.ToHtml(_options).Length;

    private void Validate() {
        var html = new HtmlParser().ParseDocument(_document.ToHtml(_options));
        int references = html.QuerySelectorAll("a[id^='commentref']").Length;
        if (references != CommentCount) {
            throw new InvalidOperationException($"The document exported {references} comment references; expected {CommentCount}.");
        }
    }
}

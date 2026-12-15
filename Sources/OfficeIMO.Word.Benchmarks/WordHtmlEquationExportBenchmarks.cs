using AngleSharp.Html.Parser;
using BenchmarkDotNet.Attributes;
using OfficeIMO.Word.Html;

namespace OfficeIMO.Word.Benchmarks;

/// <summary>
/// Measures Word-to-HTML export of one paragraph that alternates text runs and inline equations at three sizes,
/// so time and allocation growth between the sizes shows whether equation placement scales linearly.
/// </summary>
[MemoryDiagnoser]
[BenchmarkCategory("Word", "Html")]
public class WordHtmlEquationExportBenchmarks {
    private const string Equation = "<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:r><m:t>x</m:t></m:r></m:oMath>";
    private WordDocument _document = null!;

    [Params(100, 400, 1600)]
    public int EquationCount { get; set; }

    [GlobalSetup]
    public void Setup() {
        _document = WordDocument.Create();
        WordParagraph paragraph = _document.AddParagraph();
        for (int index = 0; index < EquationCount; index++) {
            paragraph.AddText(" text ");
            paragraph.AddEquation(Equation);
        }
        WordBenchmarkCorpus.Check("OfficeIMO", string.Empty,
            $"EquationCount={EquationCount}; the paragraph exports every equation as MathML in place",
            Validate);
    }

    [GlobalCleanup]
    public void Cleanup() => _document.Dispose();

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:EquationParagraphToHtml")]
    public int EquationParagraphToHtml() => _document.ToHtml().Length;

    private void Validate() {
        var html = new HtmlParser().ParseDocument(_document.ToHtml());
        int math = html.QuerySelectorAll("p math").Length;
        if (math != EquationCount) {
            throw new InvalidOperationException($"The paragraph exported {math} equations; expected {EquationCount}.");
        }
    }
}

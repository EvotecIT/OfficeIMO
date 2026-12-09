#if !NETFRAMEWORK
using BenchmarkDotNet.Attributes;

namespace OfficeIMO.Pdf.Benchmarks.Comparisons;

/// <summary>
/// Generates the report with OfficeIMO and miPDFlib doing the same work: the same page size, margins, faces, fixed
/// column weights and outline, and no save-time loss check. Unlike <see cref="PdfGenerationBenchmarks"/>, which
/// measures each library's defaults, this suite isolates layout and writing speed. It is not a published comparison;
/// run it on its own filter.
/// </summary>
[MemoryDiagnoser]
public class MiPdfLikeForLikeGenerationBenchmarks {
    private PdfBenchmarkScenario _scenario = null!;

    [Params(PdfBenchmarkScale.Medium, PdfBenchmarkScale.High)]
    public PdfBenchmarkScale Scale { get; set; }

    [GlobalSetup]
    public void Setup() {
        BenchmarkAffinityGuard.Validate();
        _scenario = PdfBenchmarkScenario.Get(Scale);
        Validate("OfficeIMO", OfficeIMO());
        Validate("miPDFlib", MiPdf());
    }

    [Benchmark(Baseline = true)]
    public byte[] OfficeIMO() => OfficeImoPdfGenerator.GenerateLikeMiPdf(_scenario);

    [Benchmark]
    public byte[] MiPdf() => MiPdfComparisonEngines.GenerateWithBoldHeadings(_scenario);

    private void Validate(string library, byte[] bytes) =>
        PdfBenchmarkValidation.Record(
            library,
            "LikeForLike",
            $"Scale={Scale}; reopened with PdfPig, {_scenario.PageCount} pages with every title, narrative and table row",
            () => PdfBenchmarkValidation.ValidateGenerated(bytes, _scenario, library));
}
#endif

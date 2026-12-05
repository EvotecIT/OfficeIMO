#if !NETFRAMEWORK
using System.Globalization;
using System.Text;
using BenchmarkDotNet.Attributes;

namespace OfficeIMO.Pdf.Benchmarks.Comparisons;

/// <summary>
/// Compares layout analysis and Markdown export of identical bytes: OfficeIMO's <c>ExtractMarkdown</c> and miPDFlib's
/// <c>PdfLayoutExport.ToMarkdown</c>, both with default options. Each operation opens the bytes and exports the whole
/// document. Only cases where both exports recover every page title as a heading, every narrative and every table row
/// with its exact cells are measured; <c>markdown-structure</c> scores every producer and scale, including the rest.
/// </summary>
[MemoryDiagnoser]
[RankColumn]
public class PdfMarkdownExtractionBenchmarks {
    private byte[] _pdf = null!;
    private PdfBenchmarkScenario _scenario = null!;

    // From Medium up, miPDFlib's default export leaves out the page titles of the QuestPDF, PeachPDF, MigraDoc and
    // iText reports (and the first narrative of MigraDoc's pages), and on OfficeIMO's report it joins the Amount and
    // Status columns at every scale, so those cases are not equivalent work.
    [Params(PdfBenchmarkScale.Easy)]
    public PdfBenchmarkScale Scale { get; set; }

    [Params(PdfBenchmarkProducer.QuestPDF, PdfBenchmarkProducer.PeachPDF, PdfBenchmarkProducer.MigraDoc, PdfBenchmarkProducer.IText)]
    public PdfBenchmarkProducer Producer { get; set; }

    [GlobalSetup]
    public void Setup() {
        _scenario = PdfBenchmarkScenario.Get(Scale);
        _pdf = PdfPreparedReadInputs.Resolve(Producer, _scenario);
        Validate(nameof(OfficeIMO), OfficeIMO());
        Validate(nameof(MiPdf), MiPdf());
    }

    [Benchmark(Baseline = true)]
    [BenchmarkCategory("library:OfficeIMO", "case:Default")]
    public string OfficeIMO() => PdfMarkdownEngines.OfficeImo(_pdf);

    [Benchmark]
    [BenchmarkCategory("library:miPDFlib", "case:Default")]
    public string MiPdf() => MiPdfComparisonEngines.ExtractMarkdown(_pdf);

    private void Validate(string engine, string markdown) =>
        PdfBenchmarkValidation.Record(
            PdfBenchmarkValidation.LibraryId(engine),
            PdfBenchmarkValidation.CaseId(engine),
            $"Producer={Producer}; Scale={Scale}; every page title as a heading, every narrative and every table row with its exact cells",
            () => PdfMarkdownStructureValidation.Validate(markdown, _scenario, engine + " reading " + Producer));
}

internal static class PdfMarkdownEngines {
    internal static string OfficeImo(byte[] pdf) {
        using var input = new MemoryStream(pdf, writable: false);
        using PdfDocument document = PdfDocument.Load(input);
        return document.ExtractMarkdown();
    }

    /// <summary>Scores both Markdown exports on every producer's report at every scale and writes a Markdown table.</summary>
    internal static int RunStructureReport(string[] args) {
        var engines = new (string Name, Func<byte[], string> Export)[] {
            ("OfficeIMO", OfficeImo),
            ("miPDFlib", MiPdfComparisonEngines.ExtractMarkdown)
        };
        var report = new StringBuilder();
        report.AppendLine("| Producer | Scale | Engine | Equivalent | Headings | Narratives | Own paragraph | Table rows | Header rows as table headers |");
        report.AppendLine("| --- | --- | --- | --- | ---: | ---: | ---: | ---: | ---: |");
        foreach (PdfBenchmarkScale scale in new[] { PdfBenchmarkScale.Easy, PdfBenchmarkScale.Medium, PdfBenchmarkScale.High }) {
            PdfBenchmarkScenario scenario = PdfBenchmarkScenario.Get(scale);
            foreach (PdfBenchmarkProducer producer in Enum.GetValues<PdfBenchmarkProducer>()) {
                byte[] pdf = PdfPreparedReadInputs.Resolve(producer, scenario);
                foreach ((string name, Func<byte[], string> export) in engines) {
                    PdfMarkdownStructureScore score = PdfMarkdownStructureValidation.Score(export(pdf), scenario);
                    report.AppendLine(string.Create(CultureInfo.InvariantCulture,
                        $"| {producer} | {scale} | {name} | {(score.IsEquivalent ? "yes" : "no")} | {score.Headings}/{score.PageCount} | {score.Paragraphs}/{score.ExpectedParagraphs} | {score.SeparateParagraphs}/{score.ExpectedParagraphs} | {score.Rows}/{score.ExpectedRows} | {score.HeaderLines}/{score.PageCount} |"));
                }
            }
        }

        Console.Write(report.ToString());
        string? output = null;
        for (int index = 1; index < args.Length - 1; index++) {
            if (string.Equals(args[index], "--output", StringComparison.OrdinalIgnoreCase)) output = args[index + 1];
        }
        if (output != null) {
            string path = Path.GetFullPath(output);
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            File.WriteAllText(path, report.ToString());
        }

        return 0;
    }
}
#endif

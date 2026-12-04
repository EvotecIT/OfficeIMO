using BenchmarkDotNet.Attributes;

namespace OfficeIMO.Pdf.Benchmarks.Comparisons;

/// <summary>
/// Plain and layout-aware text extraction on two PDFs from other producers: a two-page Microsoft Word export
/// with embedded TrueType subsets, and a two-column ReportLab page. Each operation opens the bytes and reads
/// every page, as a caller extracting text from a file does.
/// </summary>
[MemoryDiagnoser]
public class PdfFixtureTextExtractionBenchmarks {
    private byte[] _pdf = null!;

    [Params(
        "Documents/WordPageFootnotes/richnote-table-late-fragment.microsoft-word.pdf",
        "EnglishLayout/english-columns-native.pdf")]
    public string Fixture { get; set; } = string.Empty;

    [GlobalSetup]
    public void Setup() {
        _pdf = File.ReadAllBytes(Path.Combine(FindTestAssets(), Fixture));
        if (ExtractText().Trim().Length == 0 || ExtractMarkdown().Trim().Length == 0) {
            throw new InvalidOperationException($"{Fixture} produced no text.");
        }
    }

    [Benchmark(Baseline = true)]
    public string ExtractText() {
        PdfDocument document = PdfDocument.Load(_pdf);
        var text = new System.Text.StringBuilder();
        foreach (PdfReadPage page in document.Pages) text.Append(page.ExtractText()).Append('\f');
        return text.ToString();
    }

    [Benchmark]
    public string ExtractMarkdown() => PdfDocument.Load(_pdf).ExtractMarkdown();

    private static string FindTestAssets() {
        // Build output can live outside the repository, so the location recorded at build time comes first.
        string? recorded = typeof(PdfFixtureTextExtractionBenchmarks).Assembly.GetCustomAttributes(typeof(System.Reflection.AssemblyMetadataAttribute), false)
            .Cast<System.Reflection.AssemblyMetadataAttribute>().FirstOrDefault(attribute => attribute.Key == "RepositoryRoot")?.Value;
        if (!string.IsNullOrEmpty(recorded) && Directory.Exists(Path.Combine(recorded, "Sources", "OfficeIMO.TestAssets"))) return Path.Combine(recorded, "Sources", "OfficeIMO.TestAssets");
        for (DirectoryInfo? directory = new(AppContext.BaseDirectory); directory != null; directory = directory.Parent) {
            string candidate = Path.Combine(directory.FullName, "Sources", "OfficeIMO.TestAssets");
            if (Directory.Exists(candidate) && File.Exists(Path.Combine(directory.FullName, "OfficeIMO.slnx"))) {
                return candidate;
            }
        }

        throw new InvalidOperationException("OfficeIMO.TestAssets was not found above " + AppContext.BaseDirectory + ".");
    }
}

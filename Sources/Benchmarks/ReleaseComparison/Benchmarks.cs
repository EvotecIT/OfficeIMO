using BenchmarkDotNet.Attributes;
using BenchmarkDotNet.Configs;
using BenchmarkDotNet.Diagnosers;
using BenchmarkDotNet.Exporters.Json;
using BenchmarkDotNet.Jobs;
using BenchmarkDotNet.Toolchains.InProcess.Emit;

namespace OfficeIMO.ReleaseComparison;

/// <summary>
/// BenchmarkDotNet's default job (pilot, warm-up and as many measured iterations as the error bound needs) with
/// allocations, run in process so a copied build output is enough on the measuring machine.
/// </summary>
public sealed class ComparisonConfig : ManualConfig {
    public ComparisonConfig() {
        AddJob(Job.Default.WithToolchain(InProcessEmitToolchain.Instance));
        AddDiagnoser(MemoryDiagnoser.Default);
        AddExporter(JsonExporter.Full);
    }
}

/// <summary>
/// For lanes that take seconds per operation: the default job with one invocation per iteration and at most 30
/// measured iterations, so a lane finishes in minutes rather than hours.
/// </summary>
public sealed class LargeComparisonConfig : ManualConfig {
    public LargeComparisonConfig() {
        AddJob(Job.Default.WithInvocationCount(1).WithUnrollFactor(1).WithMaxIterationCount(30).WithToolchain(InProcessEmitToolchain.Instance));
        AddDiagnoser(MemoryDiagnoser.Default);
        AddExporter(JsonExporter.Full);
    }
}

[Config(typeof(ComparisonConfig))]
public class WordBenchmarks {
    private string _compareOutput = string.Empty;

    [GlobalSetup]
    public void Setup() => _compareOutput = Path.Combine(Path.GetTempPath(), "officeimo-release-compare-" + Environment.ProcessId + ".docx");

    [GlobalCleanup]
    public void Cleanup() => File.Delete(_compareOutput);

    [Benchmark] public byte[] CreateReport() => WordWorkloads.CreateReport();
    [Benchmark] public byte[] CreateTables() => WordWorkloads.CreateTables();
    [Benchmark] public byte[] CreateImages() => WordWorkloads.CreateImages();
    [Benchmark] public byte[] CreateObjectTables() => WordWorkloads.CreateObjectTables();
    [Benchmark] public long OpenAndReadAll() => WordWorkloads.ReadAll(Fixtures.WordReport);
    [Benchmark] public byte[] OpenEditSave() => WordWorkloads.OpenEditSave();
    [Benchmark] public byte[] FindAndReplace() => WordWorkloads.FindAndReplace();
    [Benchmark] public byte[] FillTemplate() => WordWorkloads.FillTemplate();
    [Benchmark] public byte[] MailMerge() => WordWorkloads.MailMerge();
    // Not a benchmark: 3.6.2's comparer marks none of the changed paragraphs, so the two sides do different work.
    // validate and loop still run it.
    public long Compare() => WordWorkloads.Compare(_compareOutput);
}

[Config(typeof(LargeComparisonConfig))]
public class WordLargeBenchmarks {
    [Benchmark] public byte[] CreateLarge() => WordWorkloads.CreateLarge();
    [Benchmark] public long OpenAndReadAllLarge() => WordWorkloads.ReadAll(Fixtures.WordLarge);
}

[Config(typeof(ComparisonConfig))]
public class ConversionBenchmarks {
    [Benchmark] public byte[] WordToPdf() => ConversionWorkloads.WordToPdf();
    [Benchmark] public string HtmlToMarkdown() => ConversionWorkloads.HtmlToMarkdown();
    [Benchmark] public string WordToMarkdown() => ConversionWorkloads.WordToMarkdown();
    [Benchmark] public byte[] MarkdownToWord() => ConversionWorkloads.MarkdownToWord();
    [Benchmark] public string WordToHtml() => ConversionWorkloads.WordToHtml();
    [Benchmark] public byte[] HtmlToWord() => ConversionWorkloads.HtmlToWord();
    [Benchmark] public string MarkdownToHtml() => ConversionWorkloads.MarkdownToHtml();
}

[Config(typeof(LargeComparisonConfig))]
public class ConversionLargeBenchmarks {
    [Benchmark] public byte[] ExcelToPdf() => ConversionWorkloads.ExcelToPdf();
    [Benchmark] public byte[] WordLargeToPdf() => ConversionWorkloads.WordToPdf(Fixtures.WordLarge);
}

[Config(typeof(LargeComparisonConfig))]
public class ExcelBenchmarks {
    [Benchmark] public byte[] Write100k() => ExcelWorkloads.Write100k();
    [Benchmark] public long OpenAndReadAll100k() => ExcelWorkloads.ReadAll();
    [Benchmark] public byte[] OpenEditSave100k() => ExcelWorkloads.OpenEditSave();
}

[Config(typeof(ComparisonConfig))]
public class PowerPointBenchmarks {
    [Benchmark] public byte[] CreateDeck() => PowerPointWorkloads.CreateDeck(Content.DeckSlides);
    [Benchmark] public long OpenAndReadAll() => PowerPointWorkloads.ReadAll(Fixtures.PowerPointDeck);
    [Benchmark] public byte[] OpenEditSave() => PowerPointWorkloads.OpenEditSave();
    [Benchmark] public byte[] ReplaceText() => PowerPointWorkloads.ReplaceText();
}

[Config(typeof(LargeComparisonConfig))]
public class PowerPointLargeBenchmarks {
    [Benchmark] public byte[] CreateLargeDeck() => PowerPointWorkloads.CreateDeck(Content.LargeDeckSlides);
    [Benchmark] public long OpenAndReadAllLarge() => PowerPointWorkloads.ReadAll(Fixtures.PowerPointLarge);
}

[Config(typeof(ComparisonConfig))]
public class PdfBenchmarks {
    [Benchmark] public byte[] Generate() => PdfWorkloads.Generate();
    [Benchmark] public string ExtractText() => PdfWorkloads.ExtractText();
    [Benchmark] public string ExtractMarkdown() => PdfWorkloads.ExtractMarkdown();
    [Benchmark] public long ExtractTables() => PdfWorkloads.ExtractTables();
    [Benchmark] public byte[] MergeTwo() => PdfWorkloads.Merge(2);
    [Benchmark] public byte[] MergeFive() => PdfWorkloads.Merge(Content.MergeCopies);
}

[Config(typeof(LargeComparisonConfig))]
public class PdfLargeBenchmarks {
    [Benchmark] public byte[] GenerateLarge() => PdfWorkloads.Generate(Content.LargePdfSections);
    [Benchmark] public string ExtractTextLarge() => PdfWorkloads.ExtractText(Fixtures.PdfLarge);
}

[Config(typeof(ComparisonConfig))]
public class ReaderBenchmarks {
    [Benchmark] public int ReadWord() => ReaderWorkloads.Read(Fixtures.WordReport);
    [Benchmark] public int ReadExcel() => ReaderWorkloads.Read(Fixtures.Excel10k);
    [Benchmark] public int ReadPowerPoint() => ReaderWorkloads.Read(Fixtures.PowerPointDeck);
    [Benchmark] public int ReadPdf() => ReaderWorkloads.Read(Fixtures.PdfReport);
}

[Config(typeof(ComparisonConfig))]
public class CsvBenchmarks {
    [Benchmark] public long Parse100k() => CsvWorkloads.Parse();
    [Benchmark] public string Write100k() => CsvWorkloads.Write();
}

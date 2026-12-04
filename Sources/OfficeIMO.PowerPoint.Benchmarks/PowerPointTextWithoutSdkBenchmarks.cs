using BenchmarkDotNet.Attributes;

namespace OfficeIMO.PowerPoint.Benchmarks;

/// <summary>Counts slides and extracts Markdown from a saved deck.</summary>
[MemoryDiagnoser]
[BenchmarkCategory("Performance")]
[GroupBenchmarksBy(BenchmarkDotNet.Configs.BenchmarkLogicalGroupRule.ByCategory)]
public class PowerPointTextWithoutSdkBenchmarks {
    private byte[] _deck = Array.Empty<byte>();

    [Params(200)]
    public int Slides { get; set; }

    [GlobalSetup]
    public void Setup() {
        _deck = PowerPointUnchangedSaveWorkload.ReadDeck(Slides);
        if (CountWithoutSdk() != Slides) throw new InvalidOperationException("The deck has the wrong slide count.");
        if (!ExtractWithoutSdk().Any(chunk => !string.IsNullOrEmpty(chunk.Markdown)))
            throw new InvalidOperationException("No slide text was extracted.");
    }

    [Benchmark]
    [BenchmarkCategory("Count")]
    public int CountWithoutSdk() {
        using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(_deck, writable: false));
        return presentation.Slides.Count;
    }

    [Benchmark]
    [BenchmarkCategory("Extract")]
    public List<PowerPointExtractChunk> ExtractWithoutSdk() {
        using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(_deck, writable: false));
        return presentation.ExtractMarkdownChunks().ToList();
    }
}

using BenchmarkDotNet.Attributes;

namespace OfficeIMO.PowerPoint.Benchmarks;

/// <summary>Loads a deck, replaces text on every slide and saves the presentation.</summary>
[MemoryDiagnoser]
[BenchmarkCategory("Performance")]
public class PowerPointReplaceWithoutSdkBenchmarks {
    private byte[] _deck = Array.Empty<byte>();

    [Params(200)]
    public int Slides { get; set; }

    [GlobalSetup]
    public void Setup() {
        _deck = PowerPointUnchangedSaveWorkload.ReadDeck(Slides);
        using var presentation = PowerPointDocument.Load(new MemoryStream(_deck, writable: false));
        int count = presentation.ReplaceAll("point", "item");
        string savedText = Text(presentation.ToBytes());
        if (count == 0 || !savedText.Contains("item", StringComparison.Ordinal))
            throw new InvalidOperationException("The replacement did not appear in the saved deck.");
    }

    [Benchmark]
    public byte[] WithoutSdk() {
        using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(_deck, writable: false));
        presentation.ReplaceAll("point", "item");
        return presentation.ToBytes();
    }

    private static string Text(byte[] package) {
        using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(package, writable: false));
        return string.Concat(presentation.ExtractMarkdownChunks().Select(chunk => chunk.Text));
    }
}

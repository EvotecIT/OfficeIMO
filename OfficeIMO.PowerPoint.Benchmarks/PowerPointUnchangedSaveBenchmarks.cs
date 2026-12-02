using BenchmarkDotNet.Attributes;
using BenchmarkDotNet.Engines;
using System.IO.Compression;

namespace OfficeIMO.PowerPoint.Benchmarks;

/// <summary>Loads a saved deck and writes it again without edits.</summary>
[MemoryDiagnoser]
[BenchmarkCategory("Performance")]
public class PowerPointUnchangedSaveBenchmarks {
    private byte[] _deck = Array.Empty<byte>();

    [Params(200)]
    public int Slides { get; set; }

    [GlobalSetup]
    public void Setup() {
        _deck = PowerPointUnchangedSaveWorkload.ReadDeck(Slides);
        PowerPointUnchangedSaveWorkload.Check(_deck, WithoutSdk());
    }

    [Benchmark]
    public byte[] WithoutSdk() {
        using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(_deck, writable: false));
        return presentation.ToBytes();
    }
}

/// <summary>
/// The first load and save in a fresh process. Setup reads the deck bytes without parsing a presentation.
/// </summary>
[SimpleJob(RunStrategy.ColdStart, launchCount: 15, warmupCount: 0, iterationCount: 1)]
[BenchmarkCategory("Performance")]
public class PowerPointUnchangedSaveFirstCallBenchmarks {
    private byte[] _deck = Array.Empty<byte>();

    [Params(200)]
    public int Slides { get; set; }

    [GlobalSetup]
    public void Setup() => _deck = PowerPointUnchangedSaveWorkload.ReadDeck(Slides);

    [Benchmark]
    public byte[] WithoutSdk() {
        using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(_deck, writable: false));
        return presentation.ToBytes();
    }
}

internal static class PowerPointUnchangedSaveWorkload {
    private static string DeckPath(int slides) => Path.Combine(Path.GetTempPath(), "officeimo-unchanged-save-v2-" + slides + ".pptx");

    // The deck the model benchmarks write, saved once through PowerPointDocument so its document properties are
    // complete as PowerPoint writes them, and kept in a file so a cold run reads bytes only.
    internal static byte[] ReadDeck(int slides) {
        string path = DeckPath(slides);
        if (!File.Exists(path)) {
            using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(PowerPointModelWorkload.CreateWithSdk(slides), writable: false));
            File.WriteAllBytes(path, presentation.ToBytes());
        }
        return File.ReadAllBytes(path);
    }

    internal static void Check(byte[] deck, byte[] saved) {
        Dictionary<string, long> expected = Parts(deck);
        Dictionary<string, long> actual = Parts(saved);
        if (!expected.Keys.OrderBy(name => name, StringComparer.Ordinal).SequenceEqual(actual.Keys.OrderBy(name => name, StringComparer.Ordinal))) {
            throw new InvalidOperationException("The save wrote a different set of parts.");
        }
        using var reopened = PowerPointDocument.Load(new MemoryStream(saved, writable: false));
        using var original = PowerPointDocument.Load(new MemoryStream(deck, writable: false));
        if (reopened.Slides.Count != original.Slides.Count) {
            throw new InvalidOperationException("The saved deck has the wrong slide count.");
        }
    }

    private static Dictionary<string, long> Parts(byte[] package) {
        using var archive = new ZipArchive(new MemoryStream(package, writable: false), ZipArchiveMode.Read);
        return archive.Entries.ToDictionary(entry => entry.FullName, entry => entry.Length, StringComparer.Ordinal);
    }
}

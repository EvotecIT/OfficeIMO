using BenchmarkDotNet.Attributes;

namespace OfficeIMO.PowerPoint.Benchmarks;

/// <summary>
/// Loads the saved 200-slide deck, removes every tenth slide, moves ten slides from the end to the front, and saves it.
/// </summary>
[MemoryDiagnoser]
[BenchmarkCategory("Performance")]
public class PowerPointSlideOrderWithoutSdkBenchmarks {
    private byte[] _deck = Array.Empty<byte>();

    [Params(200)]
    public int Slides { get; set; }

    [GlobalSetup]
    public void Setup() {
        _deck = PowerPointUnchangedSaveWorkload.ReadDeck(Slides);
        using var original = PowerPointDocument.Load(new MemoryStream(_deck, writable: false));
        List<string> expected = SlideText(original).ToList();
        for (int index = Slides - 10; index >= 0; index -= 10) expected.RemoveAt(index);
        using var saved = PowerPointDocument.Load(new MemoryStream(WithoutSdk(), writable: false));
        if (!expected.TakeLast(10).Concat(expected.Take(expected.Count - 10)).SequenceEqual(SlideText(saved)))
            throw new InvalidOperationException("The saved slides differ from the expected order.");
    }

    [Benchmark]
    public byte[] WithoutSdk() {
        using PowerPointDocument presentation = PowerPointDocument.Load(new MemoryStream(_deck, writable: false));
        Edit(presentation);
        return presentation.ToBytes();
    }

    private void Edit(PowerPointDocument presentation) {
        for (int index = Slides - 10; index >= 0; index -= 10) presentation.RemoveSlide(index);
        int count = presentation.Slides.Count;
        for (int moved = 0; moved < 10; moved++) presentation.MoveSlide(count - 1, 0);
    }

    private static IEnumerable<string> SlideText(PowerPointDocument presentation) =>
        presentation.Slides.Select(slide => string.Join("\n", slide.TextBoxes.Select(box => box.Text)));
}

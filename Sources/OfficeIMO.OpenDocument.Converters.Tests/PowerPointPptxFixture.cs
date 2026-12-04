using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.OpenDocument.Converters.Tests;

/// <summary>Authors producer markup in a saved deck before loading the fixture through OfficeIMO.</summary>
internal sealed class PowerPointPptxFixture : IDisposable {
    private readonly MemoryStream _bytes = new();
    private PresentationDocument? _package;

    internal PowerPointPptxFixture(PowerPointDocument seed) {
        byte[] bytes = seed.ToBytes();
        _bytes.Write(bytes, 0, bytes.Length);
        _bytes.Position = 0;
        _package = PresentationDocument.Open(_bytes, true);
    }

    internal PresentationDocument Package => _package
        ?? throw new InvalidOperationException("The fixture has already been loaded.");

    internal PowerPointDocument Load() {
        Package.Dispose();
        _package = null;
        return PowerPointDocument.Load(new MemoryStream(_bytes.ToArray(), writable: false));
    }

    public void Dispose() {
        _package?.Dispose();
        _bytes.Dispose();
    }
}

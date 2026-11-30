using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.Tests;

internal static class PowerPointPackageFixture {
    internal static PresentationDocument Open(PowerPointDocument document) =>
        Open(document.CapturePackageBytes());

    internal static PresentationDocument Open(byte[] package) =>
        PresentationDocument.Open(new MemoryStream(package, writable: false), false);

    internal static byte[] Edit(PowerPointDocument document, Action<PresentationDocument> edit) {
        using var stream = new MemoryStream();
        stream.Write(document.ToBytes());
        stream.Position = 0;
        using (var package = PresentationDocument.Open(stream, true)) {
            edit(package);
        }
        return stream.ToArray();
    }

    internal static PowerPointDocument LoadEdited(PowerPointDocument document, Action<PresentationDocument> edit) =>
        PowerPointDocument.Load(new MemoryStream(Edit(document, edit)));
}

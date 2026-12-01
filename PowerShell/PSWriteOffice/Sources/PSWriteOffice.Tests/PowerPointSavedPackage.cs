using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.PowerPoint;

namespace PSWriteOffice.Tests;

internal static class PowerPointSavedPackage {
    internal static PresentationDocument Open(PowerPointDocument document) =>
        PresentationDocument.Open(new MemoryStream(document.ToBytes(), writable: false), false);
}

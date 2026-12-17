using System.Runtime.CompilerServices;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Core;
using UglyToad.PdfPig.Fonts.Standard14Fonts;
using UglyToad.PdfPig.Writer;

namespace OfficeIMO.Tests;

internal static class PdfPigInitialization {
    // PdfPig 0.1.14 can miss /F1 when parallel tests first read a standard font,
    // even from independent streams of identical bytes. Initialize its reader once
    // using its own writer so the fixture is independent of the engine under test.
#pragma warning disable CA2255 // Test assembly startup only.
    [ModuleInitializer]
    internal static void ReadStandardFont() {
        using var builder = new PdfDocumentBuilder();
        var font = builder.AddStandard14Font(Standard14Font.Helvetica);
        builder.AddPage(100, 100).AddText("A", 10, new PdfPoint(10, 50), font);
        using var document = PdfDocument.Open(builder.Build());
        _ = document.GetPage(1).Text;
    }
#pragma warning restore CA2255
}

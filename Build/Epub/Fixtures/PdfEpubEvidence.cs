using OfficeIMO;
using OfficeIMO.TestAssets;
using OfficeIMO.Workflows;

internal static class PdfEpubEvidence {
    internal static async Task<Dictionary<string, byte[]>> CreateAsync() {
        var publications = new Dictionary<string, byte[]>(StringComparer.Ordinal);
        string scan = Path.Combine(AppContext.BaseDirectory, "PdfEpub");
        await ConvertAsync("pdf-hybrid", PdfEpubFixture.Mixed(File.ReadAllBytes(Path.Combine(scan, "phototest.png"))));
        await ConvertAsync("pdf-scanned", File.ReadAllBytes(Path.Combine(scan, "phototest.pdf")));
        await ConvertAsync("pdf-bookmarkless", PdfEpubFixture.WithoutBookmarks());
        return publications;

        async Task ConvertAsync(string name, byte[] bytes) {
            using var input = new MemoryStream(bytes, writable: false);
            using var output = new MemoryStream();
            await OfficeConverter.ConvertAsync(input, OfficeDocumentFormat.Pdf, output, OfficeDocumentFormat.Epub,
                new OfficeConversionOptions {
                    RegisteredSettings = new OfficeWorkflowRouteSettings { PdfEpub = new PdfEpubOptions { RenderDpi = 72 } }
                });
            publications.Add(name, output.ToArray());
        }
    }
}

using System.Text;
using OfficeIMO.Pdf;
using OfficeIMO.Studio.Features.Reader;
using OfficeIMO.Studio.Features.Workspace;

namespace OfficeIMO.Studio.Tests;

public sealed class PdfRestrictedRasterGeometryTests {
    [Theory]
    [InlineData(0)]
    [InlineData(90)]
    public async Task RestrictedRasterUsesPhysicalPageGeometryForDeviceScaleAndBudget(int rotation) {
        string path = Path.Combine(Path.GetTempPath(), $"officeimo-restricted-geometry-{Guid.NewGuid():N}.pdf");
        byte[] source = Encoding.ASCII.GetBytes($"""
            %PDF-1.7
            1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj
            2 0 obj << /Type /Pages /Count 1 /Kids [3 0 R] >> endobj
            3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /UserUnit 2 /Rotate {rotation} /Resources << >> >> endobj
            trailer << /Root 1 0 R /Size 4 >>
            %%EOF
            """);
        byte[] encrypted = PdfDocument.Load(new System.IO.MemoryStream(source)).Security.Encrypt(new PdfStandardEncryptionOptions("reader") {
            OwnerPassword = "owner", AllowedPermissions = PdfStandardPermissions.None
        }).Pdf;
        await File.WriteAllBytesAsync(path, encrypted);
        try {
            using var workspace = await PdfWorkspace.OpenAsync(path, default, password: "reader");
            PdfDocumentSession session = PdfDocumentSession.FromWorkspace(workspace);
            PdfPageScene scene = await session.LoadPageSceneAsync(1, default);
            Assert.True(scene.RequiresRasterFallback);
            PdfPageInteractionMap interactions = Assert.IsType<PdfPageInteractionMap>(scene.Interactions);
            Assert.Empty(interactions.Regions);
            Assert.Empty(interactions.TextRegions);
            Assert.Empty(scene.Drawing.Elements);
            double width = rotation == 90 ? 1584D : 1224D;
            double height = rotation == 90 ? 1224D : 1584D;
            // A 100% page box has half as many display units as the physical drawing at UserUnit 2.
            double scale = PdfRasterScale.Compose(0.5D, 3D, scene.Drawing.Width, scene.Drawing.Height,
                StudioPdfSecurityPolicy.MaxRasterPixels);
            Assert.Equal(width, scene.Drawing.Width);
            Assert.Equal(height, scene.Drawing.Height);
            Assert.Equal(1.5D, scale);
            PdfRenderedPage rendered = await session.RenderPageAsync(1, scale, default);
            Assert.Equal((int)(width * scale), rendered.PixelWidth);
            Assert.Equal((int)(height * scale), rendered.PixelHeight);
            Assert.True((long)rendered.PixelWidth * rendered.PixelHeight <= StudioPdfSecurityPolicy.MaxRasterPixels);
        } finally { File.Delete(path); }
    }

    // Words and lines placed on their own, without a space or line break in the text.
    private const string SeparatePieces = "BT /F2 12 Tf 72 700 Td (Hello) Tj ET BT /F2 12 Tf 120 700 Td (World) Tj ET BT /F2 12 Tf 72 660 Td (Next) Tj ET";

    [Theory]
    [InlineData("BT /F2 12 Tf 72 700 Td (Readable) Tj ET BT /F1 12 Tf 72 650 Td <FFFF> Tj ET", 0, "Readable", PdfStandardPermissions.Accessibility)] // A font without a text mapping.
    [InlineData("", 1001, null, PdfStandardPermissions.Accessibility)] // More text than one page may hand over.
    [InlineData(SeparatePieces, 0, "Hello World\nNext", PdfStandardPermissions.Accessibility)]
    [InlineData(SeparatePieces, 0, "Hello World\nNext", PdfStandardPermissions.Accessibility | PdfStandardPermissions.CopyContents)]
    public async Task ScreenReadersGetTheReadablePageText(string content, int lines, string? expected, PdfStandardPermissions permissions) {
        for (int line = 0; line < lines; line++) content += "BT /F2 1 Tf 72 700 Td (" + new string('a', 100) + ") Tj ET ";
        byte[] source = Encoding.ASCII.GetBytes($"""
            %PDF-1.7
            1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj
            2 0 obj << /Type /Pages /Count 1 /Kids [3 0 R] >> endobj
            3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 5 0 R /Resources << /Font << /F1 4 0 R /F2 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >> >> endobj
            4 0 obj << /Type /Font /Subtype /Type0 /BaseFont /TestCid /Encoding /UniJIS-UCS2-H /DescendantFonts [6 0 R] >> endobj
            5 0 obj << /Length {content.Length} >> stream

            """.ReplaceLineEndings("\n") + content + """

            endstream endobj
            6 0 obj << /Type /Font /Subtype /CIDFontType0 /BaseFont /TestCid /CIDSystemInfo << /Registry (Adobe) /Ordering (Japan1) /Supplement 0 >> /DW 1000 >> endobj
            trailer << /Root 1 0 R /Size 7 >>
            %%EOF
            """.ReplaceLineEndings("\n"));
        string path = Path.Combine(Path.GetTempPath(), $"officeimo-restricted-text-{Guid.NewGuid():N}.pdf");
        await File.WriteAllBytesAsync(path, PdfDocument.Load(new MemoryStream(source)).Security.Encrypt(new PdfStandardEncryptionOptions("reader") {
            OwnerPassword = "owner", AllowedPermissions = permissions
        }).Pdf);
        try {
            using var workspace = await PdfWorkspace.OpenAsync(path, default, password: "reader");
            PdfPageScene scene = await PdfDocumentSession.FromWorkspace(workspace).LoadPageSceneAsync(1, default);
            Assert.Equal(!permissions.HasFlag(PdfStandardPermissions.CopyContents), scene.DeniesCopying);
            string text = scene.AccessibleText!.ReplaceLineEndings("\n").Trim();
            if (expected is null) Assert.Equal(100_000, text.Count(character => character == 'a')); // Up to the limit.
            else Assert.Equal(expected, text);
        } finally { File.Delete(path); }
    }
}

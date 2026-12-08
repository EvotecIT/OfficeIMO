using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.PowerPoint;
using Xunit;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests;

public class PowerPointEmbeddedFontTests {
    private static byte[] Font(string face) =>
        File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Fonts", "OfficeIMOBaselineSans-" + face + ".ttf"));

    [Fact]
    public void Embedded_faces_are_listed_read_back_and_removed() {
        byte[] regular = Font("Regular"), bold = Font("Bold");
        using var stream = new MemoryStream();
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            presentation.AddSlide();
            PowerPointEmbeddedFont embedded = presentation.EmbedFont(regular);
            Assert.Equal(PowerPointFontStyle.Regular, embedded.Style);
            presentation.EmbedFont(bold);
            presentation.EmbedFont(bold);
            Assert.Throws<ArgumentException>(() => presentation.EmbedFont(new byte[] { 1, 2, 3 }));
            Assert.Empty(presentation.ValidateWithSchema());
            presentation.Save();
        }

        stream.Position = 0;
        string typeface;
        using (PowerPointDocument reopened = PowerPointDocument.Load(stream)) {
            IReadOnlyList<PowerPointEmbeddedFont> fonts = reopened.EmbeddedFonts;
            Assert.Equal(new[] { PowerPointFontStyle.Regular, PowerPointFontStyle.Bold }, fonts.Select(font => font.Style));
            typeface = fonts[0].Typeface;
            Assert.Equal(typeface, fonts[1].Typeface);
            Assert.Equal(regular, fonts[0].GetFontData());
            Assert.Equal(bold, fonts[1].GetFontData());
        }

        stream.Position = 0;
        using (PresentationDocument oracle = PresentationDocument.Open(stream, false)) {
            P.Presentation presentation = oracle.PresentationPart!.Presentation;
            Assert.True(presentation.EmbedTrueTypeFonts!.Value);
            P.EmbeddedFont font = Assert.Single(presentation.EmbeddedFontList!.Elements<P.EmbeddedFont>());
            Assert.Equal(typeface, font.Font!.Typeface!.Value);
            // Re-embedding the bold face replaced it rather than leaving a second part behind.
            Assert.Equal(2, oracle.PresentationPart.FontParts.Count());
        }
        Assert.Equal(2, FontEntries(stream));

        stream.Position = 0;
        using (PowerPointDocument reopened = PowerPointDocument.Load(stream)) {
            Assert.True(reopened.RemoveEmbeddedFont(typeface));
            Assert.False(reopened.RemoveEmbeddedFont(typeface));
            Assert.Empty(reopened.EmbeddedFonts);
            reopened.Save();
        }

        // The font parts go with their relationships.
        Assert.Equal(0, FontEntries(stream));
        stream.Position = 0;
        using PresentationDocument cleaned = PresentationDocument.Open(stream, false);
        Assert.Empty(cleaned.PresentationPart!.FontParts);
        Assert.Null(cleaned.PresentationPart.Presentation.EmbeddedFontList);
    }

    private static int FontEntries(MemoryStream stream) {
        using var archive = new System.IO.Compression.ZipArchive(new MemoryStream(stream.ToArray()), System.IO.Compression.ZipArchiveMode.Read);
        return archive.Entries.Count(entry => entry.FullName.EndsWith(".fntdata", StringComparison.OrdinalIgnoreCase));
    }
}

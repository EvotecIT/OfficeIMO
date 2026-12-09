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

    // The face is told apart by the style flags, not by weight, and a Macintosh Roman family name keeps its accents and
    // comes before a name in another language.
    [Fact]
    public void Embedded_faces_take_style_from_the_style_flags_and_names_from_their_encoding() {
        byte[] font = Font("Regular");
        int os2 = Table(font, "OS/2"), name = Table(font, "name");
        font[os2 + 4] = 0x02;
        font[os2 + 5] = 0x58;
        // The family name record becomes a Macintosh Roman one spelling "Officé", with 0x8E for the é.
        int record = name + 6;
        while (Read(font, record + 6) != 1) record += 12;
        int text = name + Read(font, name + 4) + Read(font, record + 10);
        byte[] family = System.Text.Encoding.ASCII.GetBytes("OfficeIMO Baseline Sans");
        family[5] = 0x8E;
        Buffer.BlockCopy(family, 0, font, text, family.Length);
        font[record] = 0; font[record + 1] = 1;
        font[record + 2] = 0; font[record + 3] = 0;
        font[record + 4] = 0; font[record + 5] = 0;
        font[record + 8] = 0; font[record + 9] = (byte)family.Length;
        // A Japanese Windows family record, made from the style name's, doesn't take the place of the English one.
        int japanese = name + 6;
        while (Read(font, japanese + 6) != 2) japanese += 12;
        Assert.Equal(3, Read(font, japanese));
        font[japanese + 4] = 0x04; font[japanese + 5] = 0x11;
        font[japanese + 6] = 0; font[japanese + 7] = 1;

        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        presentation.AddSlide();
        PowerPointEmbeddedFont embedded = presentation.EmbedFont(font);
        Assert.Equal(PowerPointFontStyle.Regular, embedded.Style);
        Assert.Equal("Offic\u00E9IMO Baseline Sans", embedded.Typeface);
    }

    private static int Read(byte[] data, int offset) => (data[offset] << 8) | data[offset + 1];

    private static int Table(byte[] font, string tag) {
        for (int index = 0; index < Read(font, 4); index++) {
            int entry = 12 + index * 16;
            if (System.Text.Encoding.ASCII.GetString(font, entry, 4) == tag) return (font[entry + 8] << 24) | (font[entry + 9] << 16) | (font[entry + 10] << 8) | font[entry + 11];
        }
        throw new InvalidDataException("The font has no " + tag + " table.");
    }

    private static int FontEntries(MemoryStream stream) {
        using var archive = new System.IO.Compression.ZipArchive(new MemoryStream(stream.ToArray()), System.IO.Compression.ZipArchiveMode.Read);
        return archive.Entries.Count(entry => entry.FullName.EndsWith(".fntdata", StringComparison.OrdinalIgnoreCase));
    }
}

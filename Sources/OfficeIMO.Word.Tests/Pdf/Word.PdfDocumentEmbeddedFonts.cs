using System.IO.Compression;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void SaveAsPdf_KeepsTextWhenTheDocumentEmbedsADamagedFont() {
        const string family = "OfficeIMO Damaged Embedded Face";
        var package = new MemoryStream();
        using (WordDocument source = WordDocument.Create()) {
            source.AddParagraph("Hello").FontFamily = family;
            source.Save(package);
        }

        // A face with a TrueType signature and nothing else: no table directory the PDF engine can read.
        var face = new byte[32];
        face[1] = 0x01;
        EmbedFont(package, family, face, string.Empty);
        package.Position = 0;
        using WordDocument document = WordDocument.Load(package);
        using PdfDocument pdf = document.ToPdf(new WordPdfExportOptions());

        Assert.Contains("Hello", PdfDocument.Load(new MemoryStream(pdf.ToBytes())).Reader.Text(), StringComparison.Ordinal);
    }

    // An installed East Asian font makes its lines 30 percent taller. One that comes with the document does so by the character set of
    // its font table entry, not by its code pages, and never in complex script text.
    [Theory]
    [InlineData("80", false, 26D)]
    [InlineData("80", true, 20D)]
    [InlineData("00", false, 20D)]
    public void SaveAsPdf_CharacterSetDecidesTheLineHeightOfAnEmbeddedEastAsianFont(string characterSet, bool rightToLeft, double advance) {
        const string family = "OfficeIMO Embedded East Asian Face";
        var package = new MemoryStream();
        using (WordDocument source = WordDocument.Create()) {
            foreach (string text in new[] { "AAA", "BBB" }) {
                WordParagraph paragraph = source.AddParagraph(text);
                paragraph.SpacingBefore = paragraph.SpacingAfter = OfficeLength.Zero;
                paragraph.LineSpacing = OfficeLineSpacing.Multiple(1);
                paragraph.EditRun(run => {
                    run.RunProperties = new W.RunProperties(new W.RunFonts { Ascii = family, HighAnsi = family, ComplexScript = family },
                        new W.FontSize { Val = "40" }, new W.FontSizeComplexScript { Val = "40" });
                    if (rightToLeft) run.RunProperties.AppendChild(new W.RightToLeftText());
                });
            }
            source.Save(package);
        }
        EmbedFont(package, family, ManagedTextShapingTestAssets.CreateEastAsianFontWithLineBoxMetrics(800, -200, 0, 200, 'A', 'B'),
            "<w:charset w:val=\"" + characterSet + "\"/>");

        package.Position = 0;
        using WordDocument document = WordDocument.Load(package);
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions()).ToBytes());
        double Baseline(string letter) => pdf.GetPage(1).Letters.First(item => item.Value == letter).StartBaseLine.Y;
        Assert.Equal(advance, Baseline("A") - Baseline("B"), 1);
    }

    // Each part of a run goes by the character set of the font that draws it.
    [Fact]
    public void SaveAsPdf_IdeographsBesideLatinTextTakeTheLineHeightOfTheirOwnEmbeddedFont() {
        const string latin = "OfficeIMO Embedded Latin Face", eastAsian = "OfficeIMO Embedded East Asian Face";
        var package = new MemoryStream();
        using (WordDocument source = WordDocument.Create()) {
            for (int line = 0; line < 2; line++) {
                WordParagraph paragraph = source.AddParagraph("A\u6F22");
                paragraph.SpacingBefore = paragraph.SpacingAfter = OfficeLength.Zero;
                paragraph.LineSpacing = OfficeLineSpacing.Multiple(1);
                paragraph.EditRun(run => run.RunProperties = new W.RunProperties(
                    new W.RunFonts { Ascii = latin, HighAnsi = latin, EastAsia = eastAsian }, new W.FontSize { Val = "40" }));
            }
            source.Save(package);
        }
        // Both names stand for one face, which only their character sets tell apart.
        EmbedFont(package, latin, ManagedTextShapingTestAssets.CreateEastAsianFontWithLineBoxMetrics(800, -200, 0, 200, 'A', '\u6F22'),
            "<w:charset w:val=\"00\"/>", eastAsian, "<w:charset w:val=\"80\"/>");

        package.Position = 0;
        using WordDocument document = WordDocument.Load(package);
        using var pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions()).ToBytes());
        double[] baselines = pdf.GetPage(1).Letters.Where(item => item.Value == "A").Select(item => item.StartBaseLine.Y).ToArray();
        Assert.Equal(26D, baselines[0] - baselines[1], 1);
    }

    private static void EmbedFont(Stream package, string family, byte[] face, string declaration, string? otherFamily = null, string? otherDeclaration = null) {
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            using (Stream entry = archive.CreateEntry("word/fonts/font1.odttf").Open()) entry.Write(face, 0, face.Length);
            string types = ReadReviewMarkupEntry(archive, "[Content_Types].xml");
            ReplaceReviewMarkupEntry(archive, "[Content_Types].xml", types.Replace("</Types>",
                "<Default Extension=\"odttf\" ContentType=\"application/vnd.openxmlformats-officedocument.obfuscatedFont\"/></Types>"));
            ReplaceReviewMarkupEntry(archive, "word/_rels/fontTable.xml.rels",
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rIdFont1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/font\" Target=\"fonts/font1.odttf\"/>" +
                "</Relationships>");
            string fonts = ReadReviewMarkupEntry(archive, "word/fontTable.xml");
            int end = fonts.LastIndexOf("</w:fonts>", StringComparison.Ordinal);
            Assert.True(end > 0);
            static string Font(string name, string? declaration) => "<w:font w:name=\"" + name + "\">" + declaration +
                "<w:embedRegular xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rIdFont1\"/></w:font>";
            ReplaceReviewMarkupEntry(archive, "word/fontTable.xml", fonts.Insert(end,
                Font(family, declaration) + (otherFamily == null ? string.Empty : Font(otherFamily, otherDeclaration))));
        }
    }

    [Fact]
    public void ReadableFaceCacheValidatesASharedFaceOnceAndKeepsEachFamily() {
        if (!PdfEmbeddedFontFamily.TryFromSystem("Arial", out PdfEmbeddedFontFamily? arial)) return;
        byte[] face = arial!.Regular;
        var faces = new PdfEmbeddedFontFamily.ReadableFaceCache();

        // Font table entries for several families can point at one part, which the extractor yields as one array.
        Assert.True(PdfEmbeddedFontFamily.TryFromReadableFaces("Shared Face One", face, null, null, null, out PdfEmbeddedFontFamily? first, faces));
        Assert.True(PdfEmbeddedFontFamily.TryFromReadableFaces("Shared Face Two", face, null, null, null, out PdfEmbeddedFontFamily? second, faces));

        Assert.Same(first!.RegularSnapshot, second!.RegularSnapshot);
        Assert.NotSame(face, first.RegularSnapshot);
    }
}

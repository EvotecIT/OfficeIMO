using System.IO.Compression;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;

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
            ReplaceReviewMarkupEntry(archive, "word/fontTable.xml", fonts.Insert(end,
                "<w:font w:name=\"" + family + "\"><w:embedRegular xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rIdFont1\"/></w:font>"));
        }

        package.Position = 0;
        using WordDocument document = WordDocument.Load(package);
        using PdfDocument pdf = document.ToPdf(new WordPdfExportOptions());

        Assert.Contains("Hello", PdfDocument.Load(new MemoryStream(pdf.ToBytes())).Reader.Text(), StringComparison.Ordinal);
    }
}

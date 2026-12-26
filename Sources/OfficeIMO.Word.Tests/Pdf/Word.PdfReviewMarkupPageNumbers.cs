using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // Word fills in the number again on every page, so it keeps its own colour among tracked text.
    [Theory]
    [InlineData("ins", "t", "instrText", 0)]
    [InlineData("del", "delText", "delInstrText", 1)]
    public void SaveAsPdf_TrackedPageNumberKeepsItsColour(string revision, string text, string code, int strikes) {
        string Run(string content) => "<w:r><w:rPr><w:color w:val=\"00FF00\"/></w:rPr>" + content + "</w:r>";
        string Label(string label) => Run("<w:" + text + " xml:space=\"preserve\">" + label + "</w:" + text + ">");
        using var package = new MemoryStream();
        using (WordDocument source = WordDocument.Create()) {
            source.AddParagraph("Body");
            source.PageSetup.Footer.AddParagraph("placeholder");
            source.Save(package);
        }
        using (var archive = new System.IO.Compression.ZipArchive(package, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true)) {
            string footer = archive.Entries.Single(entry => entry.FullName.StartsWith("word/footer", StringComparison.Ordinal) && ReadReviewMarkupEntry(archive, entry.FullName).Contains("placeholder")).FullName;
            ReplaceReviewMarkupEntry(archive, footer, "<w:ftr " + ReviewMarkupWordNamespaces + "><w:p><w:" + revision + " w:id=\"5\" " + ReviewMarkupRevision + ">" + Label("Page ") +
                Run("<w:fldChar w:fldCharType=\"begin\"/>") + Run("<w:" + code + "> PAGE </w:" + code + ">") + Run("<w:fldChar w:fldCharType=\"separate\"/>") + Label("7") +
                Run("<w:fldChar w:fldCharType=\"end\"/>") + "</w:" + revision + "></w:p></w:ftr>");
        }
        package.Position = 0;
        using WordDocument document = WordDocument.Load(package);
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);

        var letters = pdf.GetPage(1).Letters;
        var number = Assert.Single(letters, letter => letter.Value == "1");
        Assert.Equal((0D, 1D, 0D), number.Color.ToRGBValues());
        Assert.NotEqual((0D, 1D, 0D), letters.First(letter => letter.Value == "g").Color.ToRGBValues());
        double middle = number.GlyphRectangle.Centroid.X;
        Assert.Equal(strikes, pdf.GetPage(1).Paths.Select(path => path.GetBoundingRectangle()).Count(box => box is { Height: < 2D } line && line.Left < middle && line.Right > middle));
    }
}

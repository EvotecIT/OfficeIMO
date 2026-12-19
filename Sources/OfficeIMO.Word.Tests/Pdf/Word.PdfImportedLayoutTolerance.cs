using System.IO.Compression;
using System.Text.RegularExpressions;
using OfficeIMO;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using OfficeIMO.Drawing;

namespace OfficeIMO.Tests;

/// <summary>
/// Values Word itself accepts in documents from other producers (out-of-range page sizes,
/// negative or oversized margins, unit-suffixed settings, palette-indexed VML colours) still
/// convert, the way Word lays them out, instead of failing the export.
/// </summary>
public partial class Word {
    private const string ImportedLayoutPageMargins =
        "<w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>";

    private static string ImportedLayoutParagraph(string text, string runProperties = "") =>
        "<w:p><w:r>" + (runProperties.Length == 0 ? string.Empty : "<w:rPr>" + runProperties + "</w:rPr>") +
        "<w:t xml:space=\"preserve\">" + text + "</w:t></w:r></w:p>";

    [Fact]
    public void SaveAsPdf_ClampsAPageLargerThanWordAllowsToTheLargestWordPage() {
        using PdfPigDocument pdf = ConvertImportedLayoutDocument(ImportedLayoutParagraph("Body"),
            "<w:pgSz w:w=\"40000\" w:h=\"40000\"/>" + ImportedLayoutPageMargins);

        UglyToad.PdfPig.Content.Page page = pdf.GetPage(1);
        Assert.Equal(22D * 72D, page.Width, 1);
        Assert.Equal(22D * 72D, page.Height, 1);
        Assert.Contains("Body", page.Text);
    }

    [Fact]
    public void SaveAsPdf_NegativeVerticalMarginsKeepTheirDistanceAndIgnoreTheHeaderAndFooter() {
        string margins = "<w:pgMar w:top=\"-1440\" w:right=\"1440\" w:bottom=\"-1440\" w:left=\"1440\" w:header=\"2880\" w:footer=\"2880\" w:gutter=\"0\"/>";
        using PdfPigDocument pdf = ConvertImportedLayoutDocument(ImportedLayoutParagraph("Body"),
            "<w:pgSz w:w=\"12240\" w:h=\"15840\"/>" + margins,
            footerXml: "<w:ftr " + SilentOmissionNamespaces + ">" + ImportedLayoutParagraph("Footer") + "</w:ftr>");

        UglyToad.PdfPig.Content.Page page = pdf.GetPage(1);
        UglyToad.PdfPig.Content.Word body = Assert.Single(page.GetWords(), word => word.Text == "Body");
        // A negative top margin is measured from the page edge like a positive one; Word doesn't move the
        // text below the header, which may overlap it.
        Assert.InRange(page.Height - body.BoundingBox.Top, 72D - 1D, 72D + 18D);
        Assert.Contains("Footer", page.Text);
    }

    [Fact]
    public void SaveAsPdf_MarginsTallerThanThePageStillLeaveRoomForText() {
        string margins = "<w:pgMar w:top=\"9000\" w:right=\"1440\" w:bottom=\"9000\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>";
        using PdfPigDocument pdf = ConvertImportedLayoutDocument(ImportedLayoutParagraph("Body"),
            "<w:pgSz w:w=\"12240\" w:h=\"15840\"/>" + margins);

        Assert.Contains("Body", string.Concat(pdf.GetPages().Select(page => page.Text)));
    }

    [Fact]
    public void SaveAsPdf_FooterDistanceBeyondTheBottomMarginKeepsTheFooter() {
        string margins = "<w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"200\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>";
        using PdfPigDocument pdf = ConvertImportedLayoutDocument(ImportedLayoutParagraph("Body"),
            "<w:pgSz w:w=\"12240\" w:h=\"15840\"/>" + margins,
            footerXml: "<w:ftr " + SilentOmissionNamespaces + ">" + ImportedLayoutParagraph("Footer") + "</w:ftr>");

        string text = pdf.GetPage(1).Text;
        Assert.Contains("Body", text);
        Assert.Contains("Footer", text);
    }

    [Fact]
    public void SaveAsPdf_CharacterScaleOutsideWordsRangeDrawsTheTextUnscaled() {
        using PdfPigDocument pdf = ConvertImportedLayoutDocument(
            ImportedLayoutParagraph("Scaled", "<w:w w:val=\"700\"/>"),
            "<w:pgSz w:w=\"12240\" w:h=\"15840\"/>" + ImportedLayoutPageMargins);

        Assert.Contains("Scaled", pdf.GetPage(1).Text);
    }

    [Fact]
    public void SaveAsPdf_SymbolFontPrivateUseTextDrawsTheCharactersItStandsFor() {
        string body =
            ImportedLayoutParagraph("", "<w:rFonts w:ascii=\"Symbol\" w:hAnsi=\"Symbol\"/>") +
            ImportedLayoutParagraph(" Item", "<w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\"/>");
        using PdfPigDocument pdf = ConvertImportedLayoutDocument(body,
            "<w:pgSz w:w=\"12240\" w:h=\"15840\"/>" + ImportedLayoutPageMargins);

        string text = pdf.GetPage(1).Text;
        Assert.Contains("αβ", text);
        Assert.Contains("•", text);
        Assert.DoesNotContain("", text);
    }

    [Fact]
    public void SaveAsPdf_CharacterNoFontCoversIsDrawnAsAMissingGlyphAndReported() {
        // U+0378 is unassigned, so no installed font has a glyph for it on any system.
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Body \u0378 end");
        document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "Cell \u0378";

        using var output = new MemoryStream();
        OfficeConversionReport report = document.SaveAsPdf(output);

        using PdfPigDocument pdf = PdfPigDocument.Open(output.ToArray());
        string text = pdf.GetPage(1).Text;
        Assert.Matches("Body\\s*[\u25A1?]\\s*end", text);
        Assert.Matches("Cell\\s*[\u25A1?]", text);
        Assert.Contains("Body \u0378 end", OfficeIMO.Pdf.PdfReadDocument.Open(output.ToArray()).ExtractText(), StringComparison.Ordinal);
        Assert.Contains(report.Diagnostics, diagnostic =>
            diagnostic.Code == OfficeDiagnosticCodes.TextGlyphReplaced && diagnostic.Message.Contains("U+0378", StringComparison.Ordinal));
    }

    [Fact]
    public void SaveAsPdf_ShapeWiderThanTheColumnIsScaledToTheColumn() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Before");
        document.AddShape(OfficePresetShapeType.Rectangle, OfficeLength.Points(1000), OfficeLength.Points(50), new WordShapeOptions { FillColor = OfficeColor.Black, Vml = true });
        document.AddParagraph("After");

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false })
            .ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Before", text);
        Assert.Contains("After", text);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_InlineImageWiderThanItsParagraphStillDraws(bool inTable) {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = inTable ? document.AddTable(1, 3).Rows[0].Cells[0].Paragraphs[0] : document.AddParagraph();
        paragraph.AddText("Before");
        using var image = new MemoryStream(OfficeIMO.Tests.Pdf.PdfPngTestImages.CreateRgbPng(4, 1));
        paragraph.AddImage(image, OfficeLength.Points(800), OfficeLength.Points(200), new OfficeIMO.Word.WordImageOptions { FileName = "wide.png" });
        paragraph.AddText("After");

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false })
            .ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        string text = string.Concat(pdf.GetPages().Select(page => page.Text));
        Assert.Contains("Before", text);
        Assert.Contains("After", text);
        Assert.Single(pdf.GetPages().SelectMany(page => page.GetImages()));
    }

    [Theory]
    [InlineData("ins")]
    [InlineData("del")]
    public void SaveAsPdf_TrackedLinkedPictureConverts(string revision) {
        var package = new MemoryStream();
        using (WordDocument authored = WordDocument.Create()) {
            WordParagraph paragraph = authored.AddParagraph("Text");
            using var image = new MemoryStream(OfficeIMO.Tests.Pdf.PdfPngTestImages.CreateRgbPng(2, 1));
            paragraph.AddImage(image, OfficeLength.Points(40), OfficeLength.Points(20), new OfficeIMO.Word.WordImageOptions { FileName = "tracked.png" });
            authored.Save(package);
        }
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            string xml = ReadReviewMarkupEntry(archive, "word/document.xml");
            Match picture = Regex.Match(xml, "<w:r\\b(?:(?!<w:r\\b).)*?<w:drawing>.*?</w:r>", RegexOptions.Singleline);
            Assert.True(picture.Success);
            // A click link on the picture, as producers write it on the drawing's properties.
            string run = Regex.Replace(picture.Value, "(<wp:docPr\\b[^>]*?)\\s*/>",
                "$1><a:hlinkClick xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" r:id=\"rIdPictureLink\"/></wp:docPr>");
            Assert.Contains("hlinkClick", run);
            ReplaceReviewMarkupEntry(archive, "word/document.xml", xml.Substring(0, picture.Index) +
                "<w:" + revision + " w:id=\"90\" w:author=\"Reviewer\" w:date=\"2024-01-01T00:00:00Z\">" + run + "</w:" + revision + ">" +
                xml.Substring(picture.Index + picture.Length));
            string relationships = ReadReviewMarkupEntry(archive, "word/_rels/document.xml.rels");
            ReplaceReviewMarkupEntry(archive, "word/_rels/document.xml.rels", relationships.Replace("</Relationships>",
                "<Relationship Id=\"rIdPictureLink\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" " +
                "Target=\"https://example.com/\" TargetMode=\"External\"/></Relationships>"));
        }
        package.Position = 0;
        using WordDocument document = WordDocument.Load(package);

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false })
            .ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Contains("Text", pdf.GetPage(1).Text);
    }

    [Theory]
    [InlineData("720", 720)]
    [InlineData("36pt", 720)]
    [InlineData("0.5in", 720)]
    [InlineData("3pc", 720)]
    [InlineData("3.03pc", 727)]
    [InlineData("99999999", null)]
    [InlineData("wide", null)]
    public void DefaultTabStop_ReadsUnitValues(string value, int? expectedTwips) {
        using WordDocument document = LoadImportedLayoutDocument(ImportedLayoutParagraph("Body"),
            "<w:pgSz w:w=\"12240\" w:h=\"15840\"/>" + ImportedLayoutPageMargins, defaultTabStop: value);

        Assert.Equal(expectedTwips, (int?)document.Settings.DefaultTabStop?.ToTwips());
    }

    [Fact]
    public void VmlShapeColorWithAPaletteIndexReadsTheNamedColor() {
        string body = "<w:p><w:r><w:pict><v:rect style=\"width:50pt;height:20pt\" fillcolor=\"black [3213]\" strokecolor=\"#FF0000 [3204]\"/></w:pict></w:r></w:p>";
        using WordDocument document = LoadImportedLayoutDocument(body,
            "<w:pgSz w:w=\"12240\" w:h=\"15840\"/>" + ImportedLayoutPageMargins);

        WordShape shape = Assert.Single(document.Shapes);
        Assert.Equal(OfficeColor.Black, shape.FillColor);
        Assert.Equal(OfficeColor.Parse("#FF0000"), shape.StrokeColor);
    }

    private static PdfPigDocument ConvertImportedLayoutDocument(string bodyXml, string sectionProperties, string? footerXml = null) {
        using WordDocument document = LoadImportedLayoutDocument(bodyXml, sectionProperties, footerXml);
        return PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false })
            .ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
    }

    private static WordDocument LoadImportedLayoutDocument(string bodyXml, string sectionProperties,
        string? footerXml = null, string? defaultTabStop = null) {
        var package = new MemoryStream();
        using (WordDocument template = WordDocument.Create()) {
            template.AddParagraph("placeholder");
            template.Save(package);
        }

        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            string footerReference = footerXml == null ? string.Empty : "<w:footerReference w:type=\"default\" r:id=\"rIdImportedFooter\"/>";
            ReplaceReviewMarkupEntry(archive, "word/document.xml",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:document " + SilentOmissionNamespaces + "><w:body>" +
                bodyXml + "<w:sectPr>" + footerReference + sectionProperties + "</w:sectPr></w:body></w:document>");
            if (footerXml != null) {
                AddSilentOmissionPart(archive, "footer1.xml", "rIdImportedFooter", footerXml,
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer",
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml");
            }
            if (defaultTabStop != null) {
                string settings = ReadReviewMarkupEntry(archive, "word/settings.xml");
                string element = "<w:defaultTabStop w:val=\"" + defaultTabStop + "\"/>";
                settings = Regex.IsMatch(settings, "<w:defaultTabStop\\b[^>]*/>")
                    ? Regex.Replace(settings, "<w:defaultTabStop\\b[^>]*/>", element)
                    : Regex.Replace(settings, "(<w:settings\\b[^>]*>)", "$1" + element);
                ReplaceReviewMarkupEntry(archive, "word/settings.xml", settings);
            }
        }

        package.Position = 0;
        return WordDocument.Load(package);
    }
}

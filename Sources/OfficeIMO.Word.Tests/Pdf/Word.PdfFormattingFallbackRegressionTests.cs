using DocumentFormat.OpenXml;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;
using V = DocumentFormat.OpenXml.Vml;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public sealed class WordPdfFormattingFallbackRegressionTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void HiddenRunsCannotInflateTheRenderedBlankParagraph(bool minimum) {
        double Baseline(bool hidden) {
            using var document = WordDocument.Create();
            var blank = document.AddParagraph();
            blank.Edit(paragraphXml => {
                paragraphXml.ParagraphProperties = new W.ParagraphProperties(
                    new W.ParagraphMarkRunProperties(new W.FontSize { Val = "22" }),
                    new W.SpacingBetweenLines { Before = "0", After = "0", Line = minimum ? "400" : "240",
                        LineRule = minimum ? W.LineSpacingRuleValues.AtLeast : W.LineSpacingRuleValues.Auto });
                if (hidden) paragraphXml.Append(new W.Run(new W.RunProperties(new W.Vanish(), new W.FontSize { Val = "144" }), new W.Text("Invisible")));
            });
            document.AddParagraph("Marker");
            using var pdf = PdfPigDocument.Open(document.ToPdf(Options()).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
            Assert.DoesNotContain("Invisible", pdf.GetPage(1).Text);
            return pdf.GetPage(1).Letters.First(letter => letter.Value == "M").StartBaseLine.Y;
        }
        Assert.Equal(Baseline(false), Baseline(true), precision: 3);
    }

    // Word sets the marker at two thirds of its reference size, rounded down to a whole half point;
    // without a reference size it follows the paragraph's 11 pt body text.
    [Theory]
    [InlineData(false, false, 14, 9D)]
    [InlineData(false, true, 16, 10.5D)]
    [InlineData(true, false, 14, 9D)]
    [InlineData(false, false, 0, 7D)]
    public void GeneratedNoteMarkerUsesItsSourceReferenceSizeInAMixedParagraph(bool table, bool endnote, int referencePoints, double markerPoints) {
        using var document = WordDocument.Create();
        var paragraph = table ? document.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0] : document.AddParagraph();
        paragraph.Edit(paragraphXml => {
            paragraphXml.RemoveAllChildren<W.Run>();
            paragraphXml.Append(Text("Small ", 8), Text("Body", 11));
        });
        if (endnote) paragraph.AddEndNote("Endnote text");
        else paragraph.AddFootNote("Footnote text");
        paragraph.Edit(paragraphXml => {
            OpenXmlElement reference = endnote ? paragraphXml.Descendants<W.EndnoteReference>().Single() :
                paragraphXml.Descendants<W.FootnoteReference>().Single();
            var referenceRun = (W.Run)reference.Parent!;
            referenceRun.RunProperties ??= new W.RunProperties();
            referenceRun.RunProperties.FontSize = referencePoints > 0 ? new W.FontSize { Val = (referencePoints * 2).ToString() } : null;
        });
        using var pdf = PdfPigDocument.Open(document.ToPdf(Options()).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        double baseline = pdf.GetPage(1).Letters.First(letter => letter.Value == "B").StartBaseLine.Y;
        var marker = Assert.Single(pdf.GetPage(1).Letters, letter => letter.Value == (endnote ? "i" : "1") && letter.StartBaseLine.Y > baseline + .1);
        Assert.Equal(markerPoints, marker.PointSize, precision: 3);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ConfiguredDefaultTableFontAndLeadingReachTheRenderedUnstyledCell(bool authored) {
        using var document = WordDocument.Create();
        WordPartXml.EditStyles(document, styles => {
            styles.DocDefaults?.ParagraphPropertiesDefault?.ParagraphPropertiesBaseStyle?.RemoveAllChildren<W.SpacingBetweenLines>();
            foreach (var style in styles.Elements<W.Style>().Where(style => style.StyleId?.Value == "Normal"))
                style.StyleParagraphProperties?.RemoveAllChildren<W.SpacingBetweenLines>();
        });
        var table = document.AddTable(1, 1);
        table.Edit(tableXml => tableXml.TableProperties!.TableStyle?.Remove());
        var paragraph = table.Rows[0].Cells[0].Paragraphs[0];
        paragraph.Edit(paragraphXml => {
            paragraphXml.RemoveAllChildren<W.Run>();
            paragraphXml.ParagraphProperties = new W.ParagraphProperties(new W.SpacingBetweenLines { Before = "0", After = "0" });
            paragraphXml.Append(new W.Run(new W.Text("A"), new W.Break(), new W.Text("B"), new W.Break(), new W.Text("C")));
        });
        if (authored) {
            paragraph.Edit(paragraphXml => {
                paragraphXml.Elements<W.Run>().Single().RunProperties = new W.RunProperties(new W.FontSize { Val = "36" });
                paragraphXml.ParagraphProperties.SpacingBetweenLines!.Line = "480";
                paragraphXml.ParagraphProperties.SpacingBetweenLines.LineRule = W.LineSpacingRuleValues.Exact;
            });
        }
        var options = Options();
        options.PdfOptions!.DefaultTableStyle = new PdfTableStyle {
            FontSize = global::OfficeIMO.OfficeLength.Points(12.5), LineHeight = 1.4, HeaderRowCount = 0, CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0), CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0),
            BorderWidth = global::OfficeIMO.OfficeLength.Points(0), SpacingBefore = global::OfficeIMO.OfficeLength.Points(0), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0)
        };
        using var pdf = PdfPigDocument.Open(document.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters.Where(letter => letter.Value is "A" or "B" or "C").ToArray();
        Assert.Equal(3, letters.Length);
        Assert.All(letters, letter => Assert.Equal(authored ? 18D : 12.5D, letter.PointSize, precision: 3));
        Assert.Equal(authored ? 24D : 17.5D, letters[0].StartBaseLine.Y - letters[1].StartBaseLine.Y, precision: 3);
        Assert.Equal(authored ? 24D : 17.5D, letters[1].StartBaseLine.Y - letters[2].StartBaseLine.Y, precision: 3);
    }

    [Fact]
    public void VmlFormattedBreakAfterTextLeavesTheLineHeights() {
        using var document = WordDocument.Create();
        var content = new W.Paragraph(Text("A", 11),
            new W.Run(new W.RunProperties(new W.FontSize { Val = "64" }), new W.Break()),
            Text("B", 11), new W.Run(new W.RunProperties(new W.FontSize { Val = "22" }), new W.Break()), Text("C", 11));
        var shape = new V.Shape(new V.TextBox(new W.TextBoxContent(content))) {
            Id = "FormattedBreakBox", Type = "#_x0000_t202", Style = "position:absolute;left:72pt;top:72pt;width:420pt;height:240pt"
        };
        var cover = new W.SdtBlock(new W.SdtProperties(new W.SdtContentDocPartObject(
            new W.DocPartGallery { Val = "Cover Pages" }, new W.DocPartUnique())),
            new W.SdtContentBlock(new W.Paragraph(new W.Run(new W.Picture(shape)))));
        WordPartXml.EditBody(document, body => body.InsertBefore(cover, body.Elements<W.SectionProperties>().FirstOrDefault()));
        using var pdf = PdfPigDocument.Open(document.ToPdf(Options()).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters.Where(letter => letter.Value is "A" or "B" or "C").ToArray();
        Assert.Equal(3, letters.Length);
        Assert.Equal(13.2D, letters[1].StartBaseLine.Y - letters[2].StartBaseLine.Y, precision: 3);
        // As in Word, a break ending a line of text adds no height of its own font.
        Assert.Equal(13.2D, letters[0].StartBaseLine.Y - letters[1].StartBaseLine.Y, precision: 3);
    }

    [Theory]
    [InlineData("link", false)]
    [InlineData("link", true)]
    [InlineData("footnote", false)]
    [InlineData("footnote", true)]
    [InlineData("endnote", false)]
    [InlineData("endnote", true)]
    public void ConfiguredTableTypographyReachesLinksAndNoteReferences(string kind, bool authored) {
        using var document = WordDocument.Create();
        var table = document.AddTable(1, 1);
        table.Edit(tableXml => tableXml.TableProperties!.TableStyle?.Remove());
        var paragraph = table.Rows[0].Cells[0].Paragraphs[0];
        paragraph.Edit(paragraphXml => {
            paragraphXml.RemoveAllChildren<W.Run>();
            paragraphXml.Append(new W.Run(new W.Text("Body ")));
        });
        if (kind == "link") paragraph.AddHyperlink("Linked", new Uri("https://example.com/"));
        else if (kind == "footnote") paragraph.AddFootNote("Note text");
        else paragraph.AddEndNote("Note text");
        paragraph.Edit(paragraphXml => {
            var sourceRun = paragraphXml.Descendants<W.Run>().Last();
            sourceRun.RunProperties ??= new W.RunProperties();
            sourceRun.RunProperties.FontSize = authored ? new W.FontSize { Val = "36" } : null;
        });
        var options = Options();
        options.PdfOptions!.DefaultTableStyle = new PdfTableStyle { FontSize = global::OfficeIMO.OfficeLength.Points(12.5), HeaderRowCount = 0 };
        using var pdf = PdfPigDocument.Open(document.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var body = pdf.GetPage(1).Letters.First(letter => letter.Value == "B");
        Assert.Equal(12.5D, body.PointSize, precision: 3);
        if (kind == "link") Assert.Equal(authored ? 18D : 12.5D,
            pdf.GetPage(1).Letters.First(letter => letter.Value == "L").PointSize, precision: 3);
        else {
            var marker = Assert.Single(pdf.GetPage(1).Letters, letter => letter.Value == (kind == "endnote" ? "i" : "1") && letter.StartBaseLine.Y > body.StartBaseLine.Y + .1);
            // Word sets the marker at two thirds of its size, rounded down to a whole half point: 12 pt for
            // 18 pt and 8 pt for 12.5 pt. PDF text sizes are serialized to hundredths of a point.
            Assert.InRange(Math.Abs(marker.PointSize - (authored ? 12D : 8D)), 0D, .01D);
        }
    }

    private static W.Run Text(string text, int points) => new(new W.RunProperties(new W.FontSize { Val = (points * 2).ToString() }),
        new W.Text(text) { Space = SpaceProcessingModeValues.Preserve });
    private static WordPdfExportOptions Options() => new WordPdfExportOptions {
        IncludePageNumbers = false,
        PdfOptions = new PdfCreateOptions { CompressContentStreams = false, ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
    };
}

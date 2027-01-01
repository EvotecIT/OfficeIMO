using DocumentFormat.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.Word.Pdf;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using V = DocumentFormat.OpenXml.Vml;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Wps = DocumentFormat.OpenXml.Office2010.Word.DrawingShape;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // A floating body box keeps its anchor position whatever its paragraph also holds and however the box is painted.
    // Text after it follows the body, not the box.
    [Theory]
    [InlineData("inlinePicture")]
    [InlineData("pageBreakAfter")]
    [InlineData("themeStyle")]
    [InlineData("ellipse")]
    [InlineData("percentageOffset")]
    public void SaveAsPdf_BodyTextBoxFloatsBesideOtherContentAndPaint(string scenario) {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("BODYTEXT");
        WordTextBox box = paragraph.AddText(string.Empty).AddTextBox("BOXTEXT", new WordTextBoxOptions { Wrapping = WordTextWrapping.InFrontOfText });
        box.RelativeWidthPercentage = 0;
        box.RelativeHeightPercentage = 0;
        box.Width = OfficeLength.Points(200D);
        box.Height = OfficeLength.Points(60D);
        box.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
        box.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Page;
        box.HorizontalPositionOffset = OfficeLength.Points(300D);
        box.VerticalPositionOffset = OfficeLength.Points(400D);
        if (scenario == "inlinePicture") {
            using var source = new MemoryStream(OfficeRasterImageEncoder.Encode(new OfficeRasterImage(4, 4, OfficeColor.Red), OfficeImageExportFormat.Png));
            paragraph.AddImage(source, OfficeLength.Points(40D), OfficeLength.Points(40D), new WordImageOptions { FileName = "inline.png" });
        }
        if (scenario == "pageBreakAfter") paragraph.AddBreak(WordBreakType.Page);
        if (scenario is "themeStyle" or "ellipse" or "percentageOffset")
            WordNodeXml.Edit<DW.Anchor>(document, box.AnchorNode, anchor => {
                Wps.ShapeProperties properties = anchor.Descendants<Wps.ShapeProperties>().Single();
                if (scenario == "ellipse") properties.GetFirstChild<A.PresetGeometry>()!.Preset = A.ShapeTypeValues.Ellipse;
                if (scenario == "themeStyle") {
                    properties.RemoveAllChildren<A.SolidFill>();
                    anchor.Descendants<Wps.WordprocessingShape>().Single().InsertAfter(new Wps.ShapeStyle(
                        new A.LineReference(new A.SchemeColor { Val = A.SchemeColorValues.Accent1 }) { Index = 0U },
                        new A.FillReference(new A.SchemeColor { Val = A.SchemeColorValues.Accent1 }) { Index = 1U },
                        new A.EffectReference(new A.SchemeColor { Val = A.SchemeColorValues.Accent1 }) { Index = 0U },
                        new A.FontReference(new A.SchemeColor { Val = A.SchemeColorValues.Light1 }) { Index = A.FontCollectionIndexValues.Minor }), properties);
                }
                if (scenario == "percentageOffset") {
                    // Word keeps the percentage in the choice and the distance it stands for in the fallback.
                    DW.HorizontalPosition stored = anchor.GetFirstChild<DW.HorizontalPosition>()!;
                    var percentage = new OpenXmlUnknownElement("wp14", "pctPosHOffset", "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing");
                    percentage.InnerXml = "49000";
                    anchor.ReplaceChild(new AlternateContent(
                        new AlternateContentChoice(new DW.HorizontalPosition(percentage) { RelativeFrom = DW.HorizontalRelativePositionValues.Page }) { Requires = "wp14" },
                        new AlternateContentFallback(stored.CloneNode(true))), stored);
                }
            });
        document.AddParagraph("AFTER");

        byte[] bytes = document.ToPdf().ToBytes();
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var page = pdf.GetPage(1);
        var boxText = Assert.Single(page.GetWords(), word => word.Text == "BOXTEXT").BoundingBox;
        // The ellipse's text rectangle starts 14.6% of the box inside its frame.
        double inset = scenario == "ellipse" ? 200D * .1464D : 0D;
        Assert.InRange(boxText.Left, 300D + inset, 315D + inset);
        Assert.InRange(page.Height - boxText.Top, 400D, 425D);
        var after = Assert.Single(pdf.GetPage(scenario == "pageBreakAfter" ? 2 : 1).GetWords(), word => word.Text == "AFTER").BoundingBox;
        // The inline picture is the tallest thing the body lays out before the next paragraph.
        Assert.InRange(page.Height - after.Top, 72D, 160D);
        if (scenario == "themeStyle") {
            var rendered = OfficeIMO.Pdf.PdfDocument.Load(bytes).Render.Pages(new OfficeIMO.Pdf.PdfImageExportOptions { Scale = 72 / 96D, PageSelector = OfficePageSelector.From(1) })[0];
            Assert.True(OfficePngReader.TryDecode(rendered.Bytes!, out OfficeRasterImage? bitmap));
            byte[] pixels = bitmap!.GetPixels();
            int index = (410 * bitmap.Width + 480) * 4;
            Assert.False(pixels[index] > 250 && pixels[index + 1] > 250 && pixels[index + 2] > 250, "The theme fill the style names is painted.");
        }
    }

    // A legacy box floats at the position its style gives. When it is turned, its text stays upright in the area it then covers.
    [Theory]
    [InlineData(0)]
    [InlineData(90)]
    public void SaveAsPdf_LegacyBodyTextBoxFloatsAtItsStyledPosition(int rotation) {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("BEFORE");
        var shape = new V.Rectangle(new V.TextBox(new W.TextBoxContent(new W.Paragraph(new W.Run(new W.Text("LEGACYBOX"))))) { Inset = "0,0,0,0" }) {
            Id = "LegacyBox", Stroked = false,
            Style = "position:absolute;margin-left:200pt;margin-top:300pt;width:120pt;height:40pt;z-index:1;" +
                "mso-position-horizontal-relative:page;mso-position-vertical-relative:page" + (rotation == 0 ? "" : ";rotation:" + rotation)
        };
        WordPartXml.EditBody(document, body => body.InsertAfter(new W.Paragraph(new W.Run(new W.Picture(shape)), new W.Run(new W.Text("ANCHOR"))),
            body.Elements<W.Paragraph>().Last()));
        document.AddParagraph("AFTER");

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf().ToBytes());
        var page = pdf.GetPage(1);
        var letters = page.Letters.Where(letter => "LEGACYBOX".Contains(letter.Value) && page.Height - letter.StartBaseLine.Y > 200D).ToList();
        Assert.Equal(9, letters.Count);
        double x = letters[0].StartBaseLine.X, y = page.Height - letters[0].StartBaseLine.Y;
        if (rotation == 0) {
            Assert.Equal(200D, x, 0);
            Assert.InRange(y, 300D, 320D);
        } else {
            // The turned box covers 40 by 120 points from (240, 260).
            Assert.Equal(240D, x, 0);
            Assert.InRange(y, 260D, 280D);
        }
        var words = page.GetWords().ToList();
        double anchor = Assert.Single(words, word => word.Text == "ANCHOR").BoundingBox.Bottom, after = Assert.Single(words, word => word.Text == "AFTER").BoundingBox.Bottom;
        Assert.InRange(anchor - after, 5D, 30D);
    }
}

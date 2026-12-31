using System.IO.Compression;
using System.Text.RegularExpressions;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // A body text box with no wrapping floats at its anchor position and leaves the body text where it is.
    // A box that stays in the flow moves the paragraphs anchoring the others, so then every body box stays there.
    // The flow also keeps a box placed from a line that text before it can move, and boxes that must not overlap a peer.
    [Theory]
    [InlineData("alone")]
    // A picture without wrapping in the same paragraph floats at its own position beside the box.
    [InlineData("pictureBeside")]
    [InlineData("wrappingPeer")]
    // A position from the column is measured from the column of the paragraph.
    [InlineData("columnInColumns")]
    [InlineData("lineAfterText")]
    [InlineData("disallowedOverlapPeer")]
    public void SaveAsPdf_BodyTextBoxWithoutWrappingFloatsAtItsAnchor(string scenario) {
        using WordDocument document = WordDocument.Create();
        if (scenario == "columnInColumns") document.Sections[0].ColumnCount = 2;
        WordParagraph paragraph = document.AddParagraph("BODYTEXT");
        WordTextBox box = paragraph.AddText(string.Empty).AddTextBox("BOXTEXT", new WordTextBoxOptions { Wrapping = WordTextWrapping.InFrontOfText });
        box.HorizontalPositionRelativeFrom = scenario == "columnInColumns" ? WordHorizontalRelativePosition.Column : WordHorizontalRelativePosition.Page;
        box.VerticalPositionRelativeFrom = scenario == "lineAfterText" ? WordVerticalRelativePosition.Line : WordVerticalRelativePosition.Page;
        box.HorizontalPositionOffset = OfficeLength.Points(300D);
        box.VerticalPositionOffset = OfficeLength.Points(400D);
        if (scenario == "pictureBeside") {
            using var source = new MemoryStream(OfficeIMO.Drawing.OfficeRasterImageEncoder.Encode(
                new OfficeIMO.Drawing.OfficeRasterImage(4, 4, OfficeIMO.OfficeColor.Red), OfficeIMO.OfficeImageExportFormat.Png));
            WordImage picture = paragraph.AddImage(source, OfficeLength.Points(40D), OfficeLength.Points(40D), new WordImageOptions { FileName = "logo.png", Wrapping = WordTextWrapping.InFrontOfText });
            picture.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
            picture.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Page;
            picture.HorizontalPositionOffset = OfficeLength.Points(100D);
            picture.VerticalPositionOffset = OfficeLength.Points(500D);
        }
        document.AddParagraph("AFTER");
        // A fixed-size peer that wraps text; one that grows with its text keeps the bounded flow.
        if (scenario == "wrappingPeer")
            document.AddParagraph("PEER").AddText(string.Empty).AddTextBox("PEERBOX", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square }).AutoFit = WordTextBoxAutoFitType.NoAutoFit;
        if (scenario == "disallowedOverlapPeer") {
            document.AddParagraph("PEER").AddText(string.Empty).AddTextBox("PEERBOX", new WordTextBoxOptions { Wrapping = WordTextWrapping.InFrontOfText });
            box.AnchorNode().SetAttribute("allowOverlap", "0");
        }

        byte[] bytes = document.ToPdf().ToBytes();
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var page = pdf.GetPage(1);
        double pageHeight = page.Height;
        if (scenario == "pictureBeside") {
            var placement = Assert.Single(OfficeIMO.Pdf.PdfDocument.Load(bytes).Images.GetPlacements());
            Assert.Equal(100D, placement.X, 1);
            Assert.Equal(500D, pageHeight - placement.Y - placement.Height, 1);
        }
        var words = page.GetWords().ToList();
        var boxText = Assert.Single(words, word => word.Text == "BOXTEXT").BoundingBox;
        var body = Assert.Single(words, word => word.Text == "BODYTEXT").BoundingBox;
        var after = Assert.Single(words, word => word.Text == "AFTER").BoundingBox;
        // A peer box that wraps text floats as well, so only the remaining scenarios keep the box in the flow.
        if (scenario is not ("alone" or "pictureBeside" or "wrappingPeer" or "columnInColumns")) {
            Assert.True(pageHeight - boxText.Top < 400D, "The box stays in the flow with its paragraph.");
            return;
        }
        // The box text starts inside the box, past its 7.2pt left inset.
        double origin = scenario == "columnInColumns" ? body.Left : 0D;
        Assert.InRange(boxText.Left - origin, 300D, 315D);
        Assert.InRange(pageHeight - boxText.Top, 400D, 420D);
        // The next paragraph follows the body text directly, with no room taken by the box.
        Assert.InRange(body.Bottom - after.Bottom, 5D, 30D);
    }

    // The document's first paragraph keeps its space before when it anchors a floating box.
    [Fact]
    public void SaveAsPdf_FirstParagraphAnchoringATextBoxKeepsItsSpaceBefore() {
        static double TitleTop(bool withBox) {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph("TITLE");
            paragraph.SpacingBefore = OfficeLength.Points(24D);
            if (withBox) {
                WordTextBox box = paragraph.AddText(string.Empty).AddTextBox("BOXTEXT", new WordTextBoxOptions { Wrapping = WordTextWrapping.InFrontOfText });
                box.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
                box.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Page;
                box.HorizontalPositionOffset = OfficeLength.Points(300D);
                box.VerticalPositionOffset = OfficeLength.Points(400D);
            }
            using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf().ToBytes());
            return Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "TITLE").BoundingBox.Top;
        }

        Assert.Equal(TitleTop(withBox: false), TitleTop(withBox: true), 2);
    }

    // A box that resizes to fit its text keeps every line, even past its stored height.
    [Theory]
    [InlineData(20D)]
    // A stored height no taller than the box's insets still grows to its text.
    [InlineData(5D)]
    public void SaveAsPdf_BodyTextBoxThatFitsItsTextKeepsTheOverflowingLines(double storedHeight) {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("BODYTEXT");
        WordTextBox box = paragraph.AddText(string.Empty).AddTextBox("LINE1", new WordTextBoxOptions { Wrapping = WordTextWrapping.InFrontOfText });
        box.RelativeWidthPercentage = 0;
        box.RelativeHeightPercentage = 0;
        box.Width = OfficeLength.Points(100D);
        box.Height = OfficeLength.Points(storedHeight);
        for (int line = 2; line <= 6; line++) box.Paragraphs[0].AddParagraph("LINE" + line);
        box.AutoFit = WordTextBoxAutoFitType.ResizeShapeToFitText;
        box.FillColor = OfficeIMO.OfficeColor.FromRgb(0, 200, 0);
        byte[] bytes = document.ToPdf().ToBytes();
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var page = pdf.GetPage(1);
        // The last line is painted, not clipped at the stored 20pt height.
        var last = Assert.Single(page.GetWords(), word => word.Text == "LINE6").BoundingBox;
        // The fill grows with the text, so it still lies under and just below the last line.
        var rendered = OfficeIMO.Pdf.PdfDocument.Load(bytes).Render.Pages(new OfficeIMO.Pdf.PdfImageExportOptions { Scale = 72 / 96D, PageSelector = OfficePageSelector.From(1) })[0];
        Assert.True(OfficeIMO.Drawing.OfficePngReader.TryDecode(rendered.Bytes!, out var bitmap));
        int x = (int)Math.Round(last.Left + 1D), y = (int)Math.Round(page.Height - last.Bottom + 2D);
        int index = (y * bitmap!.Width + x) * 4;
        byte[] pixels = bitmap.GetPixels();
        Assert.True(pixels[index] < 60 && pixels[index + 1] > 150 && pixels[index + 2] < 60,
            $"Expected the box fill below the last line, found {pixels[index]},{pixels[index + 1]},{pixels[index + 2]}.");
    }
    // A rounded box floats like a plain one, with its text inside the corners: the shape's text rectangle
    // is inset by 29.289% of the corner radius (16.667% of the shorter side). Both outlines carry the miter
    // limit of 8 Word writes on most outlines, which leaves square corners unchanged.
    [Fact]
    public void SaveAsPdf_RoundedBodyTextBoxFloatsWithItsTextInsideTheCorners() {
        static (double Left, double Top) MeasureBoxText(bool rounded) {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph("BODYTEXT");
            WordTextBox box = paragraph.AddText(string.Empty).AddTextBox("BOXTEXT", new WordTextBoxOptions { Wrapping = WordTextWrapping.InFrontOfText });
            box.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
            box.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Page;
            box.HorizontalPositionOffset = OfficeLength.Points(300D);
            box.VerticalPositionOffset = OfficeLength.Points(400D);
            box.RelativeWidthPercentage = 0;
            box.RelativeHeightPercentage = 0;
            box.Width = OfficeLength.Points(200D);
            box.Height = OfficeLength.Points(60D);
            box.AutoFit = WordTextBoxAutoFitType.NoAutoFit;
            OfficeXmlNode properties = box.ShapePropertiesNode();
            if (rounded) properties.Child(WordXml.A, "prstGeom").SetAttribute("prst", "roundRect");
            OfficeXmlNode outline = properties.Append(properties.CreateElement(WordXml.A, "ln"));
            outline.SetAttribute("w", "12700");
            outline.Append(outline.CreateElement(WordXml.A, "solidFill"))
                .Append(outline.CreateElement(WordXml.A, "srgbClr")).SetAttribute("val", "000000");
            outline.Append(outline.CreateElement(WordXml.A, "miter")).SetAttribute("lim", "800000");
            document.AddParagraph("AFTER");
            using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf().ToBytes());
            var page = pdf.GetPage(1);
            var text = Assert.Single(page.GetWords(), word => word.Text == "BOXTEXT").BoundingBox;
            return (text.Left, page.Height - text.Top);
        }

        (double plainLeft, double plainTop) = MeasureBoxText(rounded: false);
        (double roundedLeft, double roundedTop) = MeasureBoxText(rounded: true);
        double inset = 60D * 0.16667D * 0.29289D;
        Assert.InRange(plainTop, 400D, 420D);
        Assert.Equal(plainLeft + inset, roundedLeft, 1);
        Assert.Equal(plainTop + inset, roundedTop, 1);
    }
    // Full corners on a box whose height is not a whole number of points float at the box position. A corner
    // guide given as a formula takes the preset's own corners and leaves the box where it is anchored.
    [Theory]
    [InlineData("val 50000")]
    [InlineData("*/ 50000 1 2")]
    public void SaveAsPdf_RoundedBodyTextBoxWithAnyCornerGuideConverts(string formula) {
        using WordDocument document = WordDocument.Create();
        WordTextBox box = document.AddParagraph("BODYTEXT").AddText(string.Empty).AddTextBox("BOXTEXT", new WordTextBoxOptions { Wrapping = WordTextWrapping.InFrontOfText });
        box.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
        box.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Page;
        box.HorizontalPositionOffset = OfficeLength.Points(300D);
        box.VerticalPositionOffset = OfficeLength.Points(400D);
        box.RelativeWidthPercentage = 0;
        box.RelativeHeightPercentage = 0;
        box.Width = OfficeLength.Points(200D);
        box.Height = OfficeLength.Emus(800000L);
        OfficeXmlNode geometry = box.ShapePropertiesNode().Child(WordXml.A, "prstGeom");
        geometry.SetAttribute("prst", "roundRect");
        OfficeXmlNode guides = geometry.Child(WordXml.A, "avLst");
        if (guides.IsNone) guides = geometry.Append(geometry.CreateElement(WordXml.A, "avLst"));
        OfficeXmlNode guide = guides.Append(guides.CreateElement(WordXml.A, "gd"));
        guide.SetAttribute("name", "adj");
        guide.SetAttribute("fmla", formula);
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf().ToBytes());
        var page = pdf.GetPage(1);
        var text = Assert.Single(page.GetWords(), word => word.Text == "BOXTEXT").BoundingBox;
        Assert.InRange(page.Height - text.Top, 400D, 430D);
    }

    // A text box that wraps the body keeps its own text out of its wrap area: its text sits where the same box
    // without wrapping puts it, near the page bottom and, aligned to the box bottom, right at its paragraph.
    [Theory]
    [InlineData("t", 6858000)]
    [InlineData("b", 0)]
    public void SaveAsPdf_SquareWrappedTextBoxDoesNotWrapItsOwnText(string textAnchor, long offset) {
        double MeasureFirstLineTop(string wrap) {
            const string Indent = "<w:pPr><w:ind w:left=\"720\"/></w:pPr>";
            const string Paragraphs = "<w:p>" + Indent + "<w:r><w:t>FIRST</w:t></w:r></w:p><w:p>" + Indent + "<w:r><w:t>SECOND</w:t></w:r></w:p>";
            string anchor = "<w:r><w:drawing><wp:anchor xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" " +
                "distT=\"0\" distB=\"0\" distL=\"114300\" distR=\"114300\" simplePos=\"0\" relativeHeight=\"2\" behindDoc=\"0\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\">" +
                "<wp:simplePos x=\"0\" y=\"0\"/><wp:positionH relativeFrom=\"column\"><wp:align>left</wp:align></wp:positionH>" +
                $"<wp:positionV relativeFrom=\"paragraph\"><wp:posOffset>{offset}</wp:posOffset></wp:positionV>" +
                $"<wp:extent cx=\"4000000\" cy=\"1270000\"/><wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/><wp:{wrap}/><wp:docPr id=\"5\" name=\"Box\"/><wp:cNvGraphicFramePr/>" +
                "<a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\">" +
                "<wps:wsp xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:cNvSpPr txBox=\"1\"/>" +
                "<wps:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"4000000\" cy=\"1270000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>" +
                "<a:ln w=\"12700\"><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill><a:miter lim=\"800000\"/></a:ln></wps:spPr>" +
                $"<wps:txbx><w:txbxContent>{Paragraphs}</w:txbxContent></wps:txbx><wps:bodyPr wrap=\"square\" anchor=\"{textAnchor}\"><a:noAutofit/></wps:bodyPr>" +
                "</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>";
            using var package = new MemoryStream();
            using (WordDocument document = WordDocument.Create(package)) {
                document.AddParagraph("BODYTEXT");
                document.Save();
            }
            using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
                ZipArchiveEntry entry = archive.GetEntry("word/document.xml")!;
                string xml;
                using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
                entry.Delete();
                using var writer = new StreamWriter(archive.CreateEntry("word/document.xml").Open());
                writer.Write(Regex.Replace(xml, "BODYTEXT</w:t></w:r>", match => match.Value + anchor));
            }
            package.Position = 0;
            using WordDocument loaded = WordDocument.Load(package);
            using var pdf = new MemoryStream();
            loaded.SaveAsPdf(pdf);
            using PdfPigDocument output = PdfPigDocument.Open(pdf.ToArray());
            var words = output.GetPage(1).GetWords().ToList();
            var first = Assert.Single(words, word => word.Text == "FIRST").BoundingBox;
            var second = Assert.Single(words, word => word.Text == "SECOND").BoundingBox;
            Assert.InRange(first.Bottom - second.Bottom, 10D, 30D);
            return first.Top;
        }

        Assert.Equal(MeasureFirstLineTop("wrapNone"), MeasureFirstLineTop("wrapSquare wrapText=\"bothSides\""), 1);
    }
}


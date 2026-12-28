using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using UglyToad.PdfPig.Core;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// What the objects, marks and moved text of a line do to its height, and paragraphs placed in frames.
public sealed partial class WordPdfWordLayoutTests {
    // A frame keeps its place when its paragraph has shading or a border, and the text around it is not pushed down.
    [Theory]
    [InlineData(true, false)]
    [InlineData(false, true)]
    public void SaveAsPdf_ShadedOrBorderedFrameStandsAtItsPlace(bool shaded, bool bordered) {
        string look = (bordered ? Box() : string.Empty) + (shaded ? Shade("FFFF00") : string.Empty);
        using PdfPigDocument pdf = Render(Line("<w:framePr w:w=\"2000\" w:h=\"1200\" w:hRule=\"exact\" w:wrap=\"around\" w:vAnchor=\"page\" w:hAnchor=\"page\" w:x=\"6000\" w:y=\"6000\"/>" +
            look + Exact20, "FRAMED") + Line(Exact20, "BODY"));
        Assert.Equal(300D, Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "FRAMED").BoundingBox.Left, 1.5D);
        // The top border and its distance, 6 points together, lie inside the frame.
        Assert.Equal(PageHeight - 300D - (bordered ? 6D : 0D) - 16D, Baseline(pdf, "FRAMED"), 1);
        Assert.Equal(PageHeight - Margin - 16D, Baseline(pdf, "BODY"), 1);
        // The shading fills the height of the frame, below its only line too.
        if (shaded) Assert.Equal(60D, Assert.Single(Painted(pdf, 1, 1D, 1D, 0D)).Height, 0.1D);
        else Assert.NotEmpty(Painted(pdf, 1, 0D, 0D, 1D));
    }

    // The line of a paragraph that only anchors a text box has the font of the paragraph mark. The text of the box is not its text.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_ParagraphWithOnlyATextBoxHasTheLineOfItsMark(bool header) {
        double Next(string anchor) {
            string paragraph = "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"360\" w:lineRule=\"auto\"/><w:rPr><w:rFonts w:ascii=\"Tall Face\" w:hAnsi=\"Tall Face\"/><w:sz w:val=\"40\"/></w:rPr></w:pPr>" + anchor + "</w:p>";
            string story = paragraph + Line(Exact20, "NEXT");
            using WordDocument document = header ? Load(Paragraph("BODY", 240), story) : Load(story);
            var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
            foreach ((string name, short ascent) in new[] { ("Tall Face", (short)1500), ("Low Face", (short)700) })
                options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(name, ManagedTextShapingTestAssets.CreateFontWithLineBoxMetrics(ascent, -300, 0, 300, Enumerable.Range(32, 95).ToArray())));
            using PdfPigDocument pdf = Export(document, options);
            return Baseline(pdf, "NEXT");
        }
        const string font = "<w:rPr><w:rFonts w:ascii=\"Low Face\" w:hAnsi=\"Low Face\"/><w:sz w:val=\"20\"/></w:rPr>";
        string box = "<w:r>" + font + AnchoredShape(7, 0, 60D, "FFFFFF", $"<w:p><w:r>{font}<w:t>BOX</w:t></w:r></w:p>", "t") + "</w:r>";
        Assert.Equal(Next(string.Empty), Next(box), 0.1D);
    }

    // A header or footer that is too tall moves the text down or up, except when the margin is negative.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SaveAsPdf_NegativeMarginLetsATallHeaderOrFooterOverlapTheText(bool top) {
        double Body(double height, double margin) {
            string story = Line($"<w:spacing w:before=\"0\" w:after=\"0\" w:line=\"{Twips(height)}\" w:lineRule=\"exact\"/>", "STORY");
            using WordDocument document = Load(string.Concat(Enumerable.Range(1, 60).Select(line => Line(Exact20, "L" + line))), top ? story : null, top ? null : story);
            if (top) document.Sections[0].PageSetup.Margins.Top = OfficeLength.Points(margin);
            else document.Sections[0].PageSetup.Margins.Bottom = OfficeLength.Points(margin);
            using PdfPigDocument pdf = Export(document);
            return top ? Baseline(pdf, "L1") : pdf.GetPage(1).GetWords().Count(word => word.Text.StartsWith("L", StringComparison.Ordinal));
        }
        Assert.Equal(Body(20D, -72D), Body(200D, -72D));
        Assert.NotEqual(Body(20D, 72D), Body(200D, 72D));
    }

    // A line break after a picture ends a line like the last one of a paragraph: the break's own font doesn't count.
    [Fact]
    public void SaveAsPdf_LineBreakAfterAPictureAddsNoHeight() {
        double Next(string content) {
            using PdfPigDocument pdf = Render(Paragraph("TOP", 240) + content);
            return Baseline(pdf, "TOP") - Baseline(pdf, "NEXT");
        }
        double paragraphs = Next(Paragraph(null, 360, InlinePicture(0D)) + Paragraph("NEXT", 360));
        Assert.Equal(paragraphs, Next(Paragraph("NEXT", 360, InlinePicture(0D) + "</w:r><w:r><w:rPr><w:sz w:val=\"80\"/></w:rPr><w:br/>")), 0.15D);
    }

    // The effect extent of a shape in the line of text keeps the same room as that of a picture.
    [Theory]
    [InlineData("")]
    [InlineData("</w:r><w:r><w:t>beside</w:t>")]
    public void SaveAsPdf_InlineShapeKeepsTheRoomOfItsEffects(string text) {
        double Next(string content) {
            using PdfPigDocument pdf = Render(Paragraph("TOP", 240) + Paragraph(null, 240, content + text) + Paragraph("NEXT", 240));
            return Baseline(pdf, "TOP") - Baseline(pdf, "NEXT");
        }
        Assert.Equal(Next(InlinePicture(10D)), Next(Inline(10D, Shape(0, 100D, BoxHeight, "<a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill>", "<a:noFill/>", null, "t"))), 0.15D);
    }

    // A shape in the line of text keeps its size and the room of its effects where the line, the cell or the page is smaller.
    [Theory]
    [InlineData(600D, 40D, 0D)]
    [InlineData(200D, 40D, 100D)]
    [InlineData(200D, 900D, 0D)]
    public void SaveAsPdf_InlineShapeKeepsItsSizePastTheEndOfItsLine(double width, double height, double cell) {
        string shape = Inline(10D, Shape(0, width, height, "<a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill>", "<a:noFill/>", null, "t"), width, height);
        string paragraph = Paragraph("TEXT", 240, shape);
        using PdfPigDocument pdf = Render(cell > 0D ? Table(cell, Row(Cell(cell, paragraph))) + Paragraph("END", 240) : paragraph);
        PdfRectangle painted = Assert.Single(pdf.GetPages().SelectMany(page => Painted(pdf, page.Number, 1D, 0D, 0D)));
        Assert.Equal(width, painted.Width, 0.3D);
        Assert.Equal(height, painted.Height, 0.3D);
        Assert.Equal(Margin + 10D + (cell > 0D ? 5.4D : 0D), painted.Left, 0.3D);
    }

    // The strike of a run lies behind a shape in it, also when the shape is deleted. An older VML shape has none.
    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void SaveAsPdf_StrikeOfAnInlineShapeLiesBehindIt(bool vml, bool deleted) {
        string shape = vml ? "<w:pict><v:rect xmlns:v=\"urn:schemas-microsoft-com:vml\" style=\"width:100pt;height:40pt\" fillcolor=\"#FF0000\" stroked=\"f\"/></w:pict>"
            : Inline(0D, Shape(0, 100D, BoxHeight, "<a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill>", "<a:noFill/>", null, "t"));
        string run = "<w:r><w:rPr>" + (deleted ? null : "<w:strike/>") + "</w:rPr>" + shape + "</w:r>";
        if (deleted) run = "<w:del w:id=\"5\" w:author=\"Reviewer\" w:date=\"2026-12-03T21:09:00Z\">" + run + "</w:del>";
        using WordDocument document = Load("<w:p>" + run + "<w:r><w:t>TEXT</w:t></w:r></w:p>");
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, Markup = WordPdfMarkupView.Inline })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        // The change bar stands upright, so what is wide is the shape or a line across it.
        double[] painted = pdf.GetPage(1).Paths.Where(path => !path.IsClipping).Select(path => path.GetBoundingRectangle()!.Value)
            .Where(box => box.Width > 90D).Select(box => box.Height).ToArray();
        Assert.Equal(vml ? 1 : 2, painted.Length);
        Assert.InRange(painted.Last(), BoxHeight - 0.5D, BoxHeight + 0.5D);
    }

    // Spacing below single takes from the top of the line. Text lowered by 6 points takes a sixth of that from the cut.
    [Fact]
    public void SaveAsPdf_LoweredTextMovesTheBaselineOfACompressedLine() {
        double Text(int position) {
            using PdfPigDocument pdf = Render(Paragraph("TEXT", 200, $"<w:rPr><w:position w:val=\"{position}\"/></w:rPr><w:t xml:space=\"preserve\">low </w:t>"));
            return Baseline(pdf, "TEXT");
        }
        Assert.Equal(1D, Text(0) - Text(-12), 0.05D);
    }

    // The mark of an empty paragraph in a cell counts, whatever the cell says, when the paragraph has any border property.
    [Theory]
    [InlineData("w:val=\"none\" w:sz=\"0\" w:space=\"0\"", 30D)]
    [InlineData("w:val=\"nil\"", 0D)]
    [InlineData("w:val=\"none\" w:sz=\"0\" w:space=\"4\"", 0D)]
    public void SaveAsPdf_HiddenEndMarkOfAParagraphWithABorderPropertyKeepsItsLine(string border, double hidden) {
        double Next(string properties) {
            string empty = Line($"<w:pBdr><w:left {border} w:color=\"auto\"/></w:pBdr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"600\" w:lineRule=\"exact\"/>", null);
            using PdfPigDocument pdf = Render(Table(200D, Row(Cell(200D, Exact("CELL", 20D) + empty, properties))) + Exact("AFTER", 20D));
            return Baseline(pdf, "AFTER");
        }
        Assert.Equal(hidden, Next("<w:hideMark/>") - Next(string.Empty), 0.1D);
    }

    // The last paragraph of a cell decides, also when it stands in a content control.
    [Theory]
    [InlineData(true, 0D)]
    [InlineData(false, 30D)]
    public void SaveAsPdf_HiddenEndMarkInAContentControlFollowsItsOwnParagraph(bool lastHasBorder, double hidden) {
        static string Bordered(bool border, string? text, double height) => Line((border ? "<w:pBdr><w:left w:val=\"nil\"/></w:pBdr>" : null) +
            $"<w:spacing w:before=\"0\" w:after=\"0\" w:line=\"{Twips(height)}\" w:lineRule=\"exact\"/>", text);
        double Next(string? properties) {
            using PdfPigDocument pdf = Render(Table(200D, Row(Cell(200D, Bordered(!lastHasBorder, "CELL", 20D) +
                "<w:sdt><w:sdtContent>" + Bordered(lastHasBorder, null, 30D) + "</w:sdtContent></w:sdt>", properties))) + Exact("AFTER", 20D));
            return Baseline(pdf, "AFTER");
        }
        Assert.Equal(hidden, Next("<w:hideMark/>") - Next(null), 0.1D);
    }

    // A row with turned text is as high as the line of its first paragraph, also when that stands in a content control.
    [Fact]
    public void SaveAsPdf_TurnedTextInAContentControlKeepsTheHeightOfItsRow() {
        static double After(string start, string end) {
            string text = Line("<w:rPr><w:sz w:val=\"60\"/></w:rPr>", "X");
            using PdfPigDocument pdf = Render(Table(200D, Row(Cell(200D, start + text + end, "<w:textDirection w:val=\"btLr\"/>"))) + Exact("AFTER", 20D));
            return Baseline(pdf, "AFTER");
        }
        Assert.Equal(After("", ""), After("<w:sdt><w:sdtContent>", "</w:sdtContent></w:sdt>"), 0.1D);
    }

    // A content control bound to a property shows its value in place of other text, also when that text is tracked. Text that is the
    // value already, and that of a control which is itself deleted, keeps its review marks.
    [Theory]
    [InlineData("<w:ins {0}><w:r><w:t>Typed</w:t></w:r></w:ins>", "Property", false)]
    [InlineData("<w:r><w:t>Old</w:t></w:r><w:del {0}><w:r><w:delText>Typed</w:delText></w:r></w:del>", "Property", false)]
    [InlineData("<w:del {0}><w:r><w:delText>Typed</w:delText></w:r></w:del>", "Property", false)]
    [InlineData("<w:ins {0}><w:r><w:t>Property</w:t></w:r></w:ins>", "Property", true)]
    [InlineData("<w:customXmlDelRangeEnd w:id=\"8\"/><w:del {0}><w:r><w:delText>Typed</w:delText></w:r></w:del>", "Typed", true)]
    [InlineData("<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:zz=\"urn:unknown\"><mc:Choice Requires=\"zz\"><w:del {0}><w:r><w:delText>Typed</w:delText></w:r></w:del></mc:Choice><mc:Fallback><w:del {0}><w:r><w:delText>Typed</w:delText></w:r></w:del></mc:Fallback></mc:AlternateContent>", "Property", false)]
    [InlineData("<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:zz=\"urn:unknown\"><mc:Choice Requires=\"zz\"><w:ins {0}><w:r><w:t>Property</w:t></w:r></w:ins></mc:Choice><mc:Fallback><w:ins {0}><w:r><w:t>Property</w:t></w:r></w:ins></mc:Fallback></mc:AlternateContent>", "Property", true)]
    public void SaveAsPdf_BoundControlShowsThePropertyUnlessItsTextIsTheSame(string content, string expected, bool tracked) {
        content = content.Replace("{0}", "w:id=\"9\" w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\"");
        foreach (string place in new[] { "line", "block", "cell" }) {
            string control = "<w:sdt><w:sdtPr><w:alias w:val=\"Title\"/><w:dataBinding w:xpath=\"/ns1:coreProperties[1]/ns0:title[1]\" w:storeItemID=\"{6C3C8BC8-F283-45AE-878A-BAB7291924A1}\"/></w:sdtPr><w:sdtContent>";
            string end = "</w:sdtContent></w:sdt>", range = content.StartsWith("<w:customXml", StringComparison.Ordinal) ? content.Substring(0, content.IndexOf('>') + 1) : string.Empty;
            string paragraph = "<w:p>" + content.Substring(range.Length) + "</w:p>";
            using WordDocument document = Load((place switch {
                    "line" => "<w:p>" + control + content + end + "</w:p>",
                    "block" => control + range + paragraph + end,
                    _ => Table(200D, "<w:tr>" + control + range + Cell(200D, paragraph) + end + "</w:tr>")
                }) + "<w:p><w:r><w:t>PLAIN</w:t></w:r></w:p>");
            document.Properties.Title = "Property";
            using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, Markup = WordPdfMarkupView.Inline })
                .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
            var words = pdf.GetPage(1).GetWords().ToList();
            Assert.Equal(new[] { expected, "PLAIN" }, words.Select(word => word.Text));
            // The author's color marks tracked text.
            Assert.All(words[0].Letters, letter => Assert.Equal(tracked, letter.Color.ToRGBValues() != words[1].Letters[0].Color.ToRGBValues()));
        }
    }

    // A table that follows the text has nothing to align with, so its alignment is a small distance and replaces tblpY.
    [Theory]
    [InlineData("top", -4)]
    [InlineData("center", -8)]
    [InlineData("bottom", -12)]
    [InlineData("inside", -16)]
    [InlineData("outside", -20)]
    public void SaveAsPdf_AlignedTableInTheTextIsMovedByItsAlignment(string alignment, int twips) {
        double CellTop(string position) {
            using PdfPigDocument pdf = Render(Exact("ONE", 20D) + Table(100D, Row(Cell(100D, Exact("CELL", 20D))), $"<w:tblpPr w:vertAnchor=\"text\" w:horzAnchor=\"margin\" {position}/>") + Exact("TWO", 20D));
            return Baseline(pdf, "CELL");
        }
        Assert.Equal(CellTop($"w:tblpY=\"{twips}\""), CellTop($"w:tblpY=\"400\" w:tblpYSpec=\"{alignment}\""), 0.01D);
    }
}

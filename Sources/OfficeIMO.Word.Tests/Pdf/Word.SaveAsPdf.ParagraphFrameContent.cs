using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

// Content inside a placed paragraph frame keeps what the same paragraph has outside one.
public partial class Word {
    [Fact]
    public void SaveAsPdf_BookmarkInsideBodyFrameStaysALinkTarget() {
        using WordDocument document = CreateFrameDocument();
        WordParagraph framed = document.AddParagraph("FRAMEDTARGET");
        framed.AddBookmark("FrameTarget");
        AddFrameParagraph(framed, "around", "text", "margin", x: 1, width: 2880);
        document.AddParagraph("Body text beside the frame.");
        document.AddParagraph(string.Empty).AddBookmarkLink("GOTOFRAME", "FrameTarget");

        using PdfPigDocument pdf = RenderFramePdf(document);
        var page = pdf.GetPage(1);
        Assert.Contains("FRAMEDTARGET", page.Text);
        Assert.Contains(page.GetAnnotations(), annotation => annotation.Type == UglyToad.PdfPig.Annotations.AnnotationType.Link);
    }

    [Fact]
    public void SaveAsPdf_ListItemInsideFrameKeepsItsMarker() {
        using WordDocument document = CreateFrameDocument();
        WordList list = document.AddList(WordListStyle.LowerLetterWithDot);
        WordParagraph framed = list.AddItem("FRAMEDITEM");
        AddFrameParagraph(framed, "around", "text", "margin", x: 1, width: 2880);
        document.AddParagraph("Body text beside the frame.");

        using PdfPigDocument pdf = RenderFramePdf(document);
        var words = pdf.GetPage(1).GetWords().ToList();
        var item = words.Single(word => word.Text == "FRAMEDITEM");
        Assert.Contains(words, word => word.Text == "a." && Math.Abs(word.Letters[0].StartBaseLine.Y - item.Letters[0].StartBaseLine.Y) < .5D &&
            word.BoundingBox.Right <= item.BoundingBox.Left);
    }

    [Theory]
    [InlineData("header")]
    [InlineData("footer")]
    public void SaveAsPdf_PictureInsideRunningFrameUsesItsStoryImage(string story) {
        using WordDocument document = CreateFrameDocument();
        WordHeaderFooter target = story == "header" ? document.PageSetup.Header : document.PageSetup.Footer;
        WordParagraph framed = target.AddParagraph();
        framed.AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(32), OfficeIMO.OfficeLength.Pixels(32));
        AddFrameParagraph(framed, "around", "text", "margin", xAlign: "right", y: 1);
        target.AddParagraph("ANCHOR");
        document.AddParagraph("Body without pictures.");

        using PdfPigDocument pdf = RenderFramePdf(document);
        var image = Assert.Single(pdf.GetPage(1).GetImages());
        Assert.Equal(FramePageWidth - FrameMargin, image.Bounds.Right, 0);
    }

    [Fact]
    public void SaveAsPdf_FramedParagraphWithPageBreakBeforeStartsANewPage() {
        using WordDocument document = CreateFrameDocument();
        document.AddParagraph("Intro.");
        WordParagraph framed = document.AddParagraph("FRAMED");
        framed.PageBreakBeforeOverride = true;
        AddFrameParagraph(framed, "notBeside", "text", "margin", x: 1, width: 2880);
        using PdfPigDocument pdf = RenderFramePdf(document);
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("FRAMED", pdf.GetPage(2).Text);
    }

    [Theory]
    [InlineData("shading")]
    [InlineData("border")]
    [InlineData("chart")]
    public void SaveAsPdf_DecoratedFrameKeepsOrdinaryParagraphRendering(string content) {
        // Shading, borders and charts are drawn by the ordinary paragraph route, so such a frame
        // stays on it and reports the approximation instead of losing them.
        using WordDocument document = CreateFrameDocument();
        WordParagraph framed;
        if (content == "chart") {
            WordChart chart = document.AddChart(OfficeIMO.OfficeChartType.BarClustered,
                new OfficeIMO.OfficeChartData(new[] { "A", "B" }, new[] { new OfficeIMO.OfficeSeries("Values", new[] { 2D, 3D }) { Color = OfficeIMO.OfficeColor.Parse("276749") } }),
                new WordChartOptions { Title = "Frame chart" });
            framed = document.Paragraphs.Last(paragraph => paragraph.Chart != null);
        } else {
            framed = document.AddParagraph("FRAMED");
            if (content == "shading") framed.ParagraphFillColor = OfficeIMO.OfficeColor.Parse("E6F2FF");
            else {
                framed.Borders.BottomStyle = WordBorderStyle.Single;
                framed.Borders.BottomColor = OfficeIMO.OfficeColor.Parse("FF0000");
                framed.Borders.BottomSize = OfficeIMO.OfficeLength.Points(2);
            }
        }
        AddFrameParagraph(framed, "around", "text", "margin", x: 1, width: 4320);
        document.AddParagraph("Body text.");

        var result = document.ConvertToPdfWithEvidence(new WordPdfExportOptions { IncludePageNumbers = false });
        Assert.Contains(result.Warnings, warning => warning.Code == "native-paragraph-frame-flattened");
    }

    [Fact]
    public void SaveAsPdf_DefaultTableStyleDoesNotFormatFrameText() {
        using WordDocument document = CreateFrameDocument();
        WordPartXml.EditStyles(document, styles => {
            foreach (var existing in styles.Elements<DocumentFormat.OpenXml.Wordprocessing.Style>()
                         .Where(style => style.Type?.Value == DocumentFormat.OpenXml.Wordprocessing.StyleValues.Table)) existing.Default = null;
            styles.Append(new DocumentFormat.OpenXml.Wordprocessing.Style(
                new DocumentFormat.OpenXml.Wordprocessing.StyleName { Val = "Bold Grid" },
                new DocumentFormat.OpenXml.Wordprocessing.StyleRunProperties(new DocumentFormat.OpenXml.Wordprocessing.Bold())) {
                Type = DocumentFormat.OpenXml.Wordprocessing.StyleValues.Table, StyleId = "BoldGrid", Default = true
            });
        });
        WordParagraph framed = document.AddParagraph("FRAMED");
        AddFrameParagraph(framed, "around", "text", "margin", x: 1, width: 2880);
        document.AddParagraph("Body text.");

        using PdfPigDocument pdf = RenderFramePdf(document);
        var word = FindFrameWord(pdf, "FRAMED");
        Assert.DoesNotContain("Bold", word.Letters[0].FontName ?? string.Empty, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void SaveAsPdf_FrameWithTextBoxKeepsLaterListMarkers() {
        // A text box inside the first framed paragraph must not shift which source each later
        // framed paragraph resolves its list marker from.
        using WordDocument document = CreateFrameDocument();
        WordParagraph boxed = document.AddParagraph("BOXHOST");
        boxed.AddTextBox("INNERBOX", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
        AddFrameParagraph(boxed, "around", "text", "margin", x: 1, width: 2880);
        WordList list = document.AddList(WordListStyle.LowerLetterWithDot);
        WordParagraph item = list.AddItem("FRAMEDITEM");
        AddFrameParagraph(item, "around", "text", "margin", x: 1, width: 2880);
        document.AddParagraph("Body text.");

        using PdfPigDocument pdf = RenderFramePdf(document);
        var words = pdf.GetPage(1).GetWords().ToList();
        var framedItem = words.Single(word => word.Text == "FRAMEDITEM");
        Assert.Contains(words, word => word.Text == "a." && Math.Abs(word.Letters[0].StartBaseLine.Y - framedItem.Letters[0].StartBaseLine.Y) < .5D);
    }

    [Theory]
    [InlineData("frame")]
    [InlineData("picture")]
    [InlineData("landscape section")]
    public void SaveAsPdf_FootnoteStaysAtThePageBottomBesideFloatsAndOtherPageWidths(string neighbor) {
        using WordDocument document = CreateFrameDocument();
        if (neighbor == "frame") AddFrameParagraph(document.AddParagraph("FRAMED"), "around", "text", "margin", x: 1, width: 2880);
        if (neighbor == "picture")
            document.AddParagraph("Picture").AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(32),
                OfficeIMO.OfficeLength.Pixels(32), new WordImageOptions { Wrapping = WordTextWrapping.Square });
        document.AddParagraph("Body with a note.").AddFootnote("NOTETEXT");
        if (neighbor == "landscape section") {
            WordSection next = document.AddSection();
            next.PageSetup.Orientation = OfficeIMO.OfficePageOrientation.Landscape;
            document.AddParagraph("Wide");
        }

        using PdfPigDocument pdf = RenderFramePdf(document);
        var note = pdf.GetPage(1).GetWords().Single(word => word.Text.EndsWith("NOTETEXT", StringComparison.Ordinal));
        Assert.InRange(note.BoundingBox.Bottom, FrameMargin, FrameMargin + 12D);
    }

    [Fact]
    public void SaveAsPdf_LongFootnoteBeforeANarrowerContinuousSectionStaysOnThePage() {
        using WordDocument document = CreateFrameDocument();
        document.AddParagraph("Body with a note.").AddFootnote("NOTESTART " + string.Concat(Enumerable.Repeat("words of a long note ", 600)) + "NOTEEND");
        WordSection next = document.AddSection(WordSectionBreakType.Continuous);
        next.PageSetup.Margins.Left = global::OfficeIMO.OfficeLength.Points(144D);
        document.AddParagraph("NARROW");

        using PdfPigDocument pdf = RenderFramePdf(document);
        var words = pdf.GetPages().SelectMany(page => page.GetWords()).ToList();
        Assert.Contains(words, word => word.Text == "NOTEEND");
        Assert.All(words, word => Assert.InRange(word.BoundingBox.Right, 0D, 612D - FrameMargin + 1D));
    }

    [Fact]
    public void SaveAsPdf_HeaderLineWithOnlyAPictureKeepsItsLineSpacing() {
        // Word multiplies the line of a lone inline picture like a line of text, so 1.5 lines push the body lower.
        double single = MeasureBodyBelowHeaderPicture(1D);
        Assert.True(MeasureBodyBelowHeaderPicture(1.5D) - single > 4D);
    }

    private double MeasureBodyBelowHeaderPicture(double lines) {
        using WordDocument document = CreateFrameDocument();
        WordParagraph header = document.PageSetup.Header.AddParagraph();
        header.AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Points(80), OfficeIMO.OfficeLength.Points(80));
        header.Edit(xml => (xml.ParagraphProperties ??= new DocumentFormat.OpenXml.Wordprocessing.ParagraphProperties()).AddChild(
            new DocumentFormat.OpenXml.Wordprocessing.SpacingBetweenLines {
                Before = "0", After = "0", Line = (lines * 240D).ToString("0", System.Globalization.CultureInfo.InvariantCulture),
                LineRule = DocumentFormat.OpenXml.Wordprocessing.LineSpacingRuleValues.Auto
            }, true));
        document.AddParagraph("BODY");
        using PdfPigDocument pdf = RenderFramePdf(document);
        return pdf.GetPage(1).Height - FindFrameWord(pdf, "BODY").BoundingBox.Top;
    }

    [Fact]
    public void SaveAsPdf_FramedHeadingKeepsItsOutlineEntry() {
        using WordDocument document = CreateFrameDocument();
        WordParagraph heading = document.AddParagraph("FRAMEDHEADING");
        heading.Style = WordParagraphStyle.Heading1;
        AddFrameParagraph(heading, "around", "text", "margin", x: 1, width: 2880);
        document.AddParagraph("Body text.");

        using PdfPigDocument pdf = RenderFramePdf(document);
        Assert.True(pdf.TryGetBookmarks(out var bookmarks));
        Assert.Contains(bookmarks.GetNodes(), node => node.Title.Contains("FRAMEDHEADING"));
    }

    [Theory]
    [InlineData("smartart")]
    [InlineData("equation")]
    [InlineData("textbox")]
    [InlineData("floating-picture")]
    [InlineData("footnote")]
    [InlineData("page-field")]
    [InlineData("split-page-field")]
    public void SaveAsPdf_FrameWithContentTheFrameCannotDrawKeepsOrdinaryRendering(string content) {
        // Content outside the frame projection keeps the ordinary paragraph route, which draws
        // it, and the frame approximation is reported.
        using WordDocument document = CreateFrameDocument();
        WordParagraph framed = document.AddParagraph("FRAMED ");
        switch (content) {
            case "smartart":
                framed.Edit(xml => xml.Append(new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.Drawing(
                    new DocumentFormat.OpenXml.Drawing.Wordprocessing.Inline(
                        new DocumentFormat.OpenXml.Drawing.Wordprocessing.Extent { Cx = 914400, Cy = 914400 },
                        new DocumentFormat.OpenXml.Drawing.Wordprocessing.DocProperties { Id = 9001U, Name = "Diagram" },
                        new DocumentFormat.OpenXml.Drawing.Graphic(new DocumentFormat.OpenXml.Drawing.GraphicData {
                            Uri = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
                        }))))));
                break;
            case "equation":
                framed.Edit(xml => xml.Append(new DocumentFormat.OpenXml.Math.OfficeMath(new DocumentFormat.OpenXml.Math.Run(
                    new DocumentFormat.OpenXml.Math.Text("x")))));
                break;
            case "textbox":
                framed.AddTextBox("INNERBOX", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
                break;
            case "floating-picture":
                framed.AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeIMO.OfficeLength.Pixels(32),
                    OfficeIMO.OfficeLength.Pixels(32), new WordImageOptions { Wrapping = WordTextWrapping.Square });
                break;
            case "footnote":
                framed.AddFootnote("NOTE");
                break;
            case "page-field":
                framed.AddField(WordFieldType.Page);
                break;
            case "split-page-field":
                // The instruction " PAGE " is split across two runs, as Word often writes it.
                framed.Edit(xml => xml.Append(
                    new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.FieldChar { FieldCharType = DocumentFormat.OpenXml.Wordprocessing.FieldCharValues.Begin }),
                    new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.FieldCode(" PA") { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve }),
                    new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.FieldCode("GE ") { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve }),
                    new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.FieldChar { FieldCharType = DocumentFormat.OpenXml.Wordprocessing.FieldCharValues.Separate }),
                    new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.Text("1")),
                    new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.FieldChar { FieldCharType = DocumentFormat.OpenXml.Wordprocessing.FieldCharValues.End })));
                break;
        }
        AddFrameParagraph(framed, "around", "text", "margin", x: 1, width: 2880);
        document.AddParagraph("Body text.");

        var result = document.ConvertToPdfWithEvidence(new WordPdfExportOptions { IncludePageNumbers = false });
        Assert.Contains(result.Warnings, warning => warning.Code == "native-paragraph-frame-flattened");
    }

    [Fact]
    public void SaveAsPdf_FrameTextKeepsTheSectionLineGrid() {
        // Word lays frame lines on the section's line grid, at the same pitch as body lines.
        using WordDocument document = CreateFrameDocument();
        WordPartXml.EditSectionProperties(document.Sections[0], properties => {
            var grid = properties.GetFirstChild<DocumentFormat.OpenXml.Wordprocessing.DocGrid>()
                ?? properties.AppendChild(new DocumentFormat.OpenXml.Wordprocessing.DocGrid());
            grid.Type = DocumentFormat.OpenXml.Wordprocessing.DocGridValues.Lines;
            grid.LinePitch = 480;
        });
        WordParagraph framed = document.AddParagraph("FRAMEA FRAMEB FRAMEC FRAMED FRAMEE FRAMEF");
        AddFrameParagraph(framed, "around", "text", "margin", x: 1, width: 2880);
        document.AddParagraph(string.Join(" ", Enumerable.Range(1, 60).Select(index => "w" + index.ToString("00"))));

        using PdfPigDocument pdf = RenderFramePdf(document);
        var words = pdf.GetPage(1).GetWords().ToList();
        double Baseline(string token) => words.Single(word => word.Text == token).Letters[0].StartBaseLine.Y;
        double framePitch = Baseline("FRAMEA") - Baseline("FRAMED");
        double bodyPitch = Baseline("w01") - words.First(word => word.Text.StartsWith("w", StringComparison.Ordinal) &&
            word.Letters[0].StartBaseLine.Y < Baseline("w01") - 1D).Letters[0].StartBaseLine.Y;
        Assert.Equal(bodyPitch, framePitch, 1);
    }

    [Fact]
    public void SaveAsPdf_SectionMarkOnlyFrameIsNotProjected() {
        using WordDocument document = CreateFrameDocument();
        document.AddParagraph("First section.");
        document.AddSection(WordSectionBreakType.Continuous);
        WordPartXml.EditBody(document, body => {
            // The first section's properties sit in the mark of its last paragraph.
            var markProperties = (DocumentFormat.OpenXml.Wordprocessing.ParagraphProperties)body
                .Descendants<DocumentFormat.OpenXml.Wordprocessing.SectionProperties>().First().Parent!;
            markProperties.AddChild(new DocumentFormat.OpenXml.Wordprocessing.FrameProperties {
                Width = "2880", Wrap = DocumentFormat.OpenXml.Wordprocessing.TextWrappingValues.Around,
                VerticalPosition = DocumentFormat.OpenXml.Wordprocessing.VerticalAnchorValues.Text,
                HorizontalPosition = DocumentFormat.OpenXml.Wordprocessing.HorizontalAnchorValues.Margin, X = "1"
            }, true);
        });
        document.Sections[1].AddParagraph("SECONDSECTION text");

        using PdfPigDocument pdf = RenderFramePdf(document);
        Assert.Equal(1, pdf.NumberOfPages);
        Assert.Equal(FrameMargin, FindFrameWord(pdf, "SECONDSECTION").BoundingBox.Left, 0);
    }

    [Theory]
    [InlineData("cross-paragraph-field")]
    [InlineData("field-before-control")]
    [InlineData("bidi")]
    [InlineData("keep-next")]
    [InlineData("hidden-run")]
    [InlineData("content-control")]
    [InlineData("automatic-spacing")]
    public void SaveAsPdf_FrameWhoseContextTheCopyLosesKeepsOrdinaryRendering(string context) {
        using WordDocument document = CreateFrameDocument();
        WordParagraph framed;
        if (context == "cross-paragraph-field") {
            // A PAGE field that starts in the previous paragraph and ends in the framed one.
            WordParagraph opening = document.AddParagraph("Opening ");
            opening.Edit(xml => xml.Append(
                new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.FieldChar { FieldCharType = DocumentFormat.OpenXml.Wordprocessing.FieldCharValues.Begin }),
                new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.FieldCode(" PAGE ") { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve })));
            framed = document.AddParagraph();
            framed.Edit(xml => xml.Append(
                new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.FieldChar { FieldCharType = DocumentFormat.OpenXml.Wordprocessing.FieldCharValues.Separate }),
                new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.Text("1")),
                new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.FieldChar { FieldCharType = DocumentFormat.OpenXml.Wordprocessing.FieldCharValues.End }),
                new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.Text(" FRAMED"))));
        } else {
            framed = document.AddParagraph("FRAMED");
            framed.Edit(xml => {
                DocumentFormat.OpenXml.Wordprocessing.ParagraphProperties properties = xml.ParagraphProperties ??= new DocumentFormat.OpenXml.Wordprocessing.ParagraphProperties();
                DocumentFormat.OpenXml.Wordprocessing.Run run = xml.Elements<DocumentFormat.OpenXml.Wordprocessing.Run>().First();
                switch (context) {
                    case "bidi": properties.AddChild(new DocumentFormat.OpenXml.Wordprocessing.BiDi(), true); break;
                    case "keep-next": properties.AddChild(new DocumentFormat.OpenXml.Wordprocessing.KeepNext(), true); break;
                    case "automatic-spacing":
                        properties.AddChild(new DocumentFormat.OpenXml.Wordprocessing.SpacingBetweenLines { BeforeAutoSpacing = true, AfterAutoSpacing = true }, true);
                        break;
                    case "hidden-run":
                        xml.Append(new DocumentFormat.OpenXml.Wordprocessing.Run(
                            new DocumentFormat.OpenXml.Wordprocessing.RunProperties(new DocumentFormat.OpenXml.Wordprocessing.Vanish()),
                            new DocumentFormat.OpenXml.Wordprocessing.Text("HIDDEN")));
                        break;
                    case "content-control":
                        run.Remove();
                        xml.Append(new DocumentFormat.OpenXml.Wordprocessing.SdtRun(new DocumentFormat.OpenXml.Wordprocessing.SdtProperties(),
                            new DocumentFormat.OpenXml.Wordprocessing.SdtContentRun(run)));
                        break;
                }
            });
        }
        AddFrameParagraph(framed, "around", "text", "margin", x: 1, width: 2880);
        if (context == "field-before-control")
            // The field opens before the content control that holds the frame and ends after it.
            WordPartXml.EditBody(document, body => {
                static DocumentFormat.OpenXml.Wordprocessing.Paragraph Field(DocumentFormat.OpenXml.Wordprocessing.FieldCharValues type) =>
                    new(new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.FieldChar { FieldCharType = type }));
                DocumentFormat.OpenXml.Wordprocessing.Paragraph xml = body.Elements<DocumentFormat.OpenXml.Wordprocessing.Paragraph>().Single(item => item.InnerText == "FRAMED");
                var control = new DocumentFormat.OpenXml.Wordprocessing.SdtBlock(new DocumentFormat.OpenXml.Wordprocessing.SdtProperties());
                xml.InsertBeforeSelf(Field(DocumentFormat.OpenXml.Wordprocessing.FieldCharValues.Begin));
                xml.InsertAfterSelf(Field(DocumentFormat.OpenXml.Wordprocessing.FieldCharValues.End));
                xml.InsertBeforeSelf(control);
                xml.Remove();
                control.Append(new DocumentFormat.OpenXml.Wordprocessing.SdtContentBlock(xml));
            });
        document.AddParagraph("Body text.");

        var result = document.ConvertToPdfWithEvidence(new WordPdfExportOptions { IncludePageNumbers = false });
        Assert.Contains(result.Warnings, warning => warning.Code == "native-paragraph-frame-flattened");
    }

    [Fact]
    public void SaveAsPdf_OutsideHeaderFrameMirrorsOnEvenPages() {
        // Word puts an outside-aligned header frame at the right margin on odd pages and
        // at the left margin on even pages.
        using WordDocument document = CreateFrameDocument();
        AddFrameParagraph(document.PageSetup.Header.AddParagraph("SIDEFRAME"), "around", "text", "margin", y: 1, width: 1440);
        document.PageSetup.Header.Edit(document, header => {
            var frame = header.Descendants<DocumentFormat.OpenXml.Wordprocessing.FrameProperties>().Single();
            frame.XAlign = DocumentFormat.OpenXml.Wordprocessing.HorizontalAlignmentValues.Outside;
        });
        document.PageSetup.Header.AddParagraph("ANCHOR");
        document.AddParagraph("Page one.").AddBreak(WordBreakType.Page);
        document.AddParagraph("Page two.");

        using PdfPigDocument pdf = RenderFramePdf(document);
        double OddLeft() => pdf.GetPage(1).GetWords().Single(word => word.Text == "SIDEFRAME").BoundingBox.Left;
        double EvenLeft() => pdf.GetPage(2).GetWords().Single(word => word.Text == "SIDEFRAME").BoundingBox.Left;
        Assert.Equal(FramePageWidth - FrameMargin - 72D, OddLeft(), 0);
        Assert.Equal(FrameMargin, EvenLeft(), 0);
    }

    [Fact]
    public void SaveAsPdf_TallFooterFrameStaysOnThePageWithoutRaisingTheFooter() {
        // Word lets the footer keep its height and moves a frame that would cross the page
        // edge up until it fits.
        using WordDocument document = CreateFrameDocument();
        document.Sections[0].PageSetup.Margins.FooterDistance = OfficeIMO.OfficeLength.Points(18D);
        WordParagraph framed = document.PageSetup.Footer.AddParagraph("TALLFRAME");
        framed.SpacingAfter = OfficeIMO.OfficeLength.Points(0D);
        AddFrameParagraph(framed, "around", "text", "margin", x: 1, y: 1, width: 2880);
        document.PageSetup.Footer.Edit(document, footer => {
            var frame = footer.Descendants<DocumentFormat.OpenXml.Wordprocessing.FrameProperties>().Single();
            frame.Height = 800U;
            frame.HeightType = DocumentFormat.OpenXml.Wordprocessing.HeightRuleValues.Exact;
        });
        document.PageSetup.Footer.AddParagraph("FOOTANCHOR").SpacingAfter = OfficeIMO.OfficeLength.Points(0D);
        document.AddParagraph("Body.");
        double alone = MeasureFooterAnchorWithoutFrame();

        using PdfPigDocument pdf = RenderFramePdf(document);
        var top = FindFrameWord(pdf, "TALLFRAME");
        Assert.Equal(alone, FindFrameWord(pdf, "FOOTANCHOR").Letters[0].StartBaseLine.Y, 1);
        // The 40 pt frame ends at the page edge, so its first line sits about 28 pt up.
        Assert.InRange(top.Letters[0].StartBaseLine.Y, 26D, 31D);
        Assert.Equal(FrameMargin + 144D, FindFrameWord(pdf, "FOOTANCHOR").BoundingBox.Left, 0);

        double MeasureFooterAnchorWithoutFrame() {
            using WordDocument plain = CreateFrameDocument();
            plain.Sections[0].PageSetup.Margins.FooterDistance = OfficeIMO.OfficeLength.Points(18D);
            plain.PageSetup.Footer.AddParagraph("FOOTANCHOR").SpacingAfter = OfficeIMO.OfficeLength.Points(0D);
            plain.AddParagraph("Body.");
            using PdfPigDocument plainPdf = RenderFramePdf(plain);
            return FindFrameWord(plainPdf, "FOOTANCHOR").Letters[0].StartBaseLine.Y;
        }
    }

    [Theory]
    [InlineData("frame")]
    [InlineData("table")]
    public void SaveAsPdf_MarginAnchoredFloatInContinuousSectionUsesItsMargins(string kind) {
        // Word places a left-aligned, margin-anchored frame or floating table in a continuous
        // section against that section's left margin on the shared page.
        using WordDocument document = CreateFrameDocument();
        document.AddParagraph("Alpha");
        WordSection continuous = document.AddSection(WordSectionBreakType.Continuous);
        continuous.PageSetup.Margins.Left = OfficeIMO.OfficeLength.Points(144D);
        if (kind == "frame") {
            WordParagraph framed = continuous.AddParagraph("FLOATED");
            AddFrameParagraph(framed, "around", "text", "margin", xAlign: "left", y: 1, width: 2160);
        } else {
            WordTable table = continuous.AddTable(1, 1);
            table.Rows[0].Cells[0].Paragraphs[0].Text = "FLOATED";
            table.Edit(xml => xml.TableProperties!.TablePositionProperties = new DocumentFormat.OpenXml.Wordprocessing.TablePositionProperties {
                VerticalAnchor = DocumentFormat.OpenXml.Wordprocessing.VerticalAnchorValues.Text,
                HorizontalAnchor = DocumentFormat.OpenXml.Wordprocessing.HorizontalAnchorValues.Margin,
                TablePositionXAlignment = DocumentFormat.OpenXml.Wordprocessing.HorizontalAlignmentValues.Left,
                TablePositionY = 1
            });
        }
        continuous.AddParagraph("Beside the float.");

        using PdfPigDocument pdf = RenderFramePdf(document);
        var floated = FindFrameWord(pdf, "FLOATED");
        Assert.InRange(floated.BoundingBox.Left, 143.5D, 150D);
    }
}

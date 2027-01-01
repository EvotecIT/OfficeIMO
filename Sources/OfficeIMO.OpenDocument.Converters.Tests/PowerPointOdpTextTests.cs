using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenDocument.Converters.Tests;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenDocument;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests;

public sealed class PowerPointOdpTextTests {
    private static readonly XNamespace Draw = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
    private static readonly XNamespace Svg = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0";
    private static readonly XNamespace Presentation = "urn:oasis:names:tc:opendocument:xmlns:presentation:1.0";

    [Fact]
    public void LargeReviewDeckKeepsEveryCommentParagraph() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream());
        var author = new PowerPointCommentAuthor("Editor");
        string notes = string.Join("\n", Enumerable.Range(1, 200).Select(i => $"Review-{i:D3}"));
        for (int slide = 0; slide < 101; slide++) {
            var page = source.AddSlide(PowerPointSlideLayoutType.Blank);
            for (int comment = 0; comment < 5; comment++)
                page.AddClassicComment($"{slide}-{comment}\n{notes}", author);
        }

        OdpDocument converted = source.ConvertToOdpWithEvidence().Value;
        XNamespace office = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
        XNamespace text = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
        XElement[] annotations = converted.Package.GetXml("content.xml").Descendants(office + "annotation").ToArray();
        Assert.Equal(505, annotations.Length);
        for (int i = 0; i < annotations.Length; i++)
            Assert.Equal($"{i / 5}-{i % 5}\n{notes}", string.Join("\n", annotations[i].Elements(text + "p").Select(line => line.Value)));
    }

    [Fact]
    public void ShrunkTextIsWrittenAtTheSizeThatShowsAndSingleLinesDontWrap() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
        PowerPointTextBox shrunk = slide.AddTextBox("Shrunk words");
        slide.AddTextBox("One line");
        shrunk.Paragraphs[0].Runs[0].FontSize = OfficeLength.Points(19.3D);
        shrunk.Paragraphs[0].LineSpacing = OfficeLineSpacing.Multiple(1D);
        shrunk.TextAutoFit = PowerPointTextAutoFit.Normal;
        shrunk.TextAutoFitOptions = new PowerPointTextAutoFitOptions(70D, 20D);
        var stream = new MemoryStream();
        byte[] bytes = source.ToBytes();
        stream.Write(bytes, 0, bytes.Length);
        using (PresentationDocument package = PresentationDocument.Open(stream, true))
            package.PresentationPart!.SlideParts.Single().Slide!.Descendants<A.BodyProperties>().Last().Wrap = A.TextWrappingValues.None;
        stream.Position = 0;
        using PowerPointDocument deck = PowerPointDocument.Load(stream);

        OdpDocument converted = deck.ConvertToOdpWithEvidence().Value;
        Assert.Equal(A.TextWrappingValues.None, ReadWrapping());
        OdpTextBox[] boxes = converted.Slides[0].Shapes.OfType<OdpTextBox>().ToArray();
        Assert.Equal(14D, boxes[0].Paragraphs[0].Runs[0].FontSize!.Value.ToPoints(), 2);
        Assert.Equal(0.8D, boxes[0].Paragraphs[0].LineSpacing!.Value.MultipleValue!.Value, 3);
        Assert.Null(boxes[0].WrapText);
        Assert.False(boxes[1].WrapText);
        Assert.True(boxes[1].AutoGrowWidth);

        // Text wraps where a box may not grow any further.
        boxes[1].WrapText = null;
        boxes[1].TextBoxMaximumWidth = OfficeLength.Points(40D);
        Assert.NotEqual(A.TextWrappingValues.None, ReadWrapping());

        A.TextWrappingValues? ReadWrapping() {
            using PowerPointDocument back = converted.ToPowerPoint();
            using PresentationDocument package = PresentationDocument.Open(new MemoryStream(back.ToBytes()), false);
            return package.PresentationPart!.SlideParts.Single().Slide!.Descendants<A.BodyProperties>().Last().Wrap?.Value;
        }
    }

    [Fact]
    public void TextThatIsToldToFitIsWrittenSmallerAndTextWithoutAStoredScaleAtItsFullSize() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream());
        PowerPointTextBox box = source.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox(string.Join(" ", Enumerable.Repeat("words", 60)));
        (box.Width, box.Height) = (OfficeLength.Points(200D), OfficeLength.Points(100D));
        box.Paragraphs[0].Runs[0].FontSize = OfficeLength.Points(20D);
        box.TextAutoFit = PowerPointTextAutoFit.Normal;
        double fitted = ReadSize();
        Assert.True(fitted < 20D && fitted == Math.Round(fitted));

        // PowerPoint opens a box that states no scale at its full size.
        box.TextAutoFitOptions = new PowerPointTextAutoFitOptions(null);
        Assert.Equal(20D, ReadSize());

        double ReadSize() => source.ConvertToOdpWithEvidence().Value.Slides[0].Shapes.OfType<OdpTextBox>().Single().Paragraphs[0].Runs[0].FontSize!.Value.ToPoints();
    }

    [Fact]
    public void AnUnderlineKeepsItsColorOnStruckTextAndShowsAgainWhenItIsAskedFor() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream());
        PowerPointTextRun run = source.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox("Struck words").Paragraphs.Single().Runs.Single();
        run.Underline = true;
        run.Strikethrough = true;

        using PowerPointDocument red = PowerPointDocument.Load(WithFill(source, new A.SolidFill(new A.RgbColorModelHex { Val = "FF0000" })));
        using PowerPointDocument back = red.ConvertToOdpWithEvidence().Value.ToPowerPoint();
        A.RunProperties read = ReadRun(back);
        Assert.Equal(A.TextStrikeValues.SingleStrike, read.Strike!.Value);
        Assert.Equal("FF0000", read.GetFirstChild<A.UnderlineFill>()!.Descendants<A.RgbColorModelHex>().Single().Val!.Value);

        using PowerPointDocument hidden = PowerPointDocument.Load(WithFill(source, new A.NoFill()));
        hidden.Slides.Single().TextBoxes.Single().Paragraphs.Single().Runs.Single().Underline = true;
        Assert.Null(ReadRun(hidden).GetFirstChild<A.UnderlineFill>());

        static MemoryStream WithFill(PowerPointDocument deck, DocumentFormat.OpenXml.OpenXmlElement fill) {
            var stream = new MemoryStream();
            byte[] bytes = deck.ToBytes();
            stream.Write(bytes, 0, bytes.Length);
            using (PresentationDocument package = PresentationDocument.Open(stream, true))
                package.PresentationPart!.SlideParts.Single().Slide!.Descendants<A.RunProperties>().Single().AddChild(new A.UnderlineFill(fill));
            stream.Position = 0;
            return stream;
        }

        static A.RunProperties ReadRun(PowerPointDocument deck) {
            using PresentationDocument package = PresentationDocument.Open(new MemoryStream(deck.ToBytes()), false);
            return (A.RunProperties)package.PresentationPart!.SlideParts.Single().Slide!.Descendants<A.RunProperties>().Single().CloneNode(true);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CellMarginsAreWrittenInTheStandardPropertiesAndReadFromTheExtensionToo(bool extension) {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream());
        PowerPointTableCell cell = source.AddSlide(PowerPointSlideLayoutType.Blank).AddTable(1, 1).GetCell(0, 0);
        cell.Text = "Cell";
        cell.PaddingLeft = OfficeLength.Points(12);
        cell.PaddingTop = OfficeLength.Points(1);

        OdpDocument converted = source.ConvertToOdpWithEvidence().Value;
        // PowerPoint reads the margins only there.
        XElement properties = Assert.Single(converted.Package.GetXml("content.xml").Descendants(OdfNamespaces.Style + "table-cell-properties"),
            static element => element.Attribute(OdfNamespaces.Fo + "padding-left") != null);
        if (extension) {
            XAttribute[] margins = properties.Attributes().Where(static attribute => attribute.Name.LocalName.StartsWith("padding", StringComparison.Ordinal)).ToArray();
            margins.Remove();
            properties.Parent!.Element(OdfNamespaces.LoExt + "graphic-properties")!.Add(margins);
        }

        using PowerPointDocument back = converted.ConvertToPowerPointWithEvidence().Value;
        PowerPointTableCell copy = Assert.Single(back.Slides[0].Shapes.OfType<PowerPointTable>()).GetCell(0, 0);
        Assert.Equal(12D, copy.PaddingLeft!.Value.ToPoints(), 1);
        Assert.Equal(1D, copy.PaddingTop!.Value.ToPoints(), 1);
    }

    [Fact]
    public void ACellWithoutTextKeepsTheHeightOfItsFontSize() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream());
        source.AddSlide(PowerPointSlideLayoutType.Blank).AddTable(1, 1).GetCell(0, 0).FontSize = OfficeLength.Points(11.5);

        OdpDocument converted = source.ConvertToOdpWithEvidence().Value;
        OdpParagraph paragraph = Assert.Single(Assert.Single(converted.Slides[0].Shapes.OfType<OdpTable>()).Cell(0, 0).Paragraphs);
        Assert.Equal(11.5D, paragraph.FontSize!.Value.ToPoints(), 2);
    }

    [Fact]
    public void GroupsDiagramsChartsAndCommentsKeepTheirText() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
        PowerPointTextBox first = slide.AddTextBox("Grouped", Box(10, 10)), second = slide.AddTextBox("Pair", Box(150, 10));
        PowerPointGroupShape group = slide.GroupShapes(new PowerPointShape[] { first, second }, "Team");
        group.AltText = "Two boxes";
        group.Left = OfficeLength.Points(110);
        slide.GroupShapes(new PowerPointShape[] { slide.AddTextBox("Secret", Box(10, 60)), slide.AddTextBox("Hidden", Box(150, 60)) }).Hidden = true;
        slide.AddSmartArt(OfficeDiagramKind.Process, new[] { "Plan", "Build" });
        PowerPointChart chart = slide.AddChart(OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "North", "South" }, new[] { new OfficeSeries("Sales", new[] { 1D, 2D }) }));
        chart.AltText = "Sales by region";
        slide.AddClassicComment("Check\nthis", new PowerPointCommentAuthor("Ann"));
        slide.AddComment("Agreed?", new PowerPointCommentAuthor("Ben")).AddReply(new PowerPointCommentAuthor("Ann"), "Yes");

        OdfConversionResult<OdpDocument> result = source.ConvertToOdpWithEvidence();
        OdpDocument target = OdpDocument.Load(new MemoryStream(result.Value.ToBytes()));
        XElement page = target.Package.GetXml("content.xml").Descendants(Draw + "page").Single();
        XElement team = page.Elements(Draw + "g").Single(element => ((string?)element.Attribute(Draw + "name"))!.StartsWith("Team", StringComparison.Ordinal));
        Assert.Equal("Two boxes", (string?)team.Element(Svg + "desc"));
        Assert.Equal(new[] { "Grouped", "Pair" }, team.Elements(Draw + "frame").Select(frame => frame.Value));
        Assert.Equal("110pt", (string?)team.Elements(Draw + "frame").First().Attribute(Svg + "x"));
        Assert.Equal(new[] { "Secret", "Hidden" }, page.Descendants(Draw + "frame")
            .Where(frame => (string?)frame.Attribute(Presentation + "visibility") == "hidden").Select(frame => frame.Value));
        Assert.Contains("Plan", page.Value);
        Assert.Contains("Build", page.Value);
        Assert.Equal("Sales by region\nSales\nNorth\nSouth", Assert.Single(page.Elements(Draw + "frame").Elements(Svg + "desc")).Value);
        Assert.DoesNotContain(result.Report.Mappings, mapping => mapping.Feature is "shapes" or "source-comments");

        // Comments and descriptions come back too.
        using PowerPointDocument back = target.ToPowerPoint();
        Assert.Equal(new[] { ("Ann", "Check\nthis"), ("Ben", "Agreed?"), ("Ann", "Yes") },
            back.Slides[0].ClassicComments.Select(comment => (comment.Author.Name, comment.Text)));
        Assert.Contains(back.Slides[0].Images, image => image.AltText?.Contains("North") == true);
    }

    [Fact]
    public void TablesAndTextBoxesKeepTheirSizesAndTextPlacementInBothDirections() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
        PowerPointTable table = slide.AddTable(2, 2, new PowerPointTableOptions { Left = OfficeLength.Points(20), Top = OfficeLength.Points(20), Width = OfficeLength.Points(300), Height = OfficeLength.Points(100) });
        table.Columns[0].Width = OfficeLength.Points(200);
        table.Columns[1].Width = OfficeLength.Points(100);
        table.Rows[1].Height = OfficeLength.Points(70);
        table.GetCell(0, 0).Text = "Header";
        table.GetCell(1, 0).Text = "Body";
        table.GetCell(1, 1).FillColor = OfficeColor.Red;
        table.GetCell(1, 1).Borders(PowerPointTableCellBorders.Left, OfficeColor.Navy, OfficeLength.Points(2), OfficeStrokeDashStyle.Dash);
        PowerPointTextBox box = slide.AddTextBox("Centered", Box(20, 200));
        box.TextVerticalAlignment = OfficeTextVerticalAlignment.Center;
        box.TextMarginLeft = OfficeLength.Points(12);

        OdpDocument odp = source.ToOdp();
        Assert.Equal(OdfTextAreaVerticalAlignment.Middle, odp.Slides[0].Shapes.OfType<OdpTextBox>().Single().TextVerticalAlignment);
        using PowerPointDocument target = odp.ToPowerPoint();
        PowerPointTable copy = target.Slides[0].Tables.Single();
        Assert.Equal(new[] { 200D, 100D }, copy.Columns.Select(column => column.Width!.Value.ToPoints()));
        Assert.Equal(70D, copy.Rows[1].Height!.Value.ToPoints());
        // The header of the default table style is white on the accent color.
        Assert.Equal(OfficeColor.FromRgb(0x3F, 0x64, 0xD7), copy.GetCell(0, 0).FillColor);
        Assert.Equal(OfficeColor.White, copy.GetCell(0, 0).Color);
        Assert.True(copy.GetCell(0, 0).Bold);
        Assert.False(copy.GetCell(1, 0).Bold);
        Assert.Equal(OfficeColor.Red, copy.GetCell(1, 1).FillColor);
        Assert.Equal(OfficeColor.Navy, copy.GetCell(1, 1).BorderColor);
        PowerPointTextBox copiedBox = target.Slides[0].TextBoxes.Single();
        Assert.Equal(OfficeTextVerticalAlignment.Center, copiedBox.TextVerticalAlignment);
        Assert.Equal(12D, copiedBox.TextMarginLeft!.Value.ToPoints());
    }

    [Fact]
    public void ListsIndentsAndSpacingAreKeptInBothDirections() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream());
        PowerPointTextBox box = source.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox("Plain text", Box(20, 20));
        box.Paragraphs[0].SpacingAfter = OfficeLength.Points(9);
        Place(box.AddBullet("Bullet"), 0).BulletSizePercent = 75;
        Place(box.AddBullet("Inner"), 1);
        Place(box.AddNumberedItem("Third", PowerPointNumberingScheme.RomanLowerCharacterParenBoth, 3), 0);
        Place(box.AddNumberedItem("Letter", PowerPointNumberingScheme.AlphaLowerCharacterParenR), 1);
        Place(box.AddNumberedItem("Fourth", PowerPointNumberingScheme.RomanLowerCharacterParenBoth, 3), 0);
        box.AddParagraph("Between").LineSpacing = OfficeLineSpacing.Multiple(1.5);
        Place(box.AddNumberedItem("Deep", 5), 2);

        OdfConversionResult<OdpDocument> conversion = source.ConvertToOdpWithEvidence();
        Assert.Contains(conversion.Report.ForFeature("text-lists"), static mapping => mapping.Status == OdfConversionMappingStatus.Converted && mapping.Count == 6);
        Assert.Empty(conversion.Report.ForFeature("paragraph-layout"));
        XElement content = conversion.Value.Package.GetXml("content.xml").Root!;
        // Items that count on share a list, and a deeper item belongs to the one above it.
        XElement fourth = content.Descendants(OdfNamespaces.Text + "p").Single(static paragraph => paragraph.Value == "Fourth").Parent!;
        Assert.StartsWith("Third", ((XElement)fourth.PreviousNode!).Value, StringComparison.Ordinal);
        Assert.Equal(3, content.Descendants(OdfNamespaces.Text + "p").Single(static paragraph => paragraph.Value == "Deep").Ancestors(OdfNamespaces.Text + "list").Count());

        using PowerPointDocument target = conversion.Value.ToPowerPoint();
        IReadOnlyList<PowerPointParagraph> copies = target.Slides[0].TextBoxes.Single().Paragraphs;
        Assert.Equal(box.Paragraphs.Select(Describe), copies.Select(Describe));
        Assert.Equal(75, copies[1].BulletSizePercent);
    }

    [Fact]
    public void ListsInTableCellsAreKeptInBothDirections() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream());
        PowerPointTable table = source.AddSlide(PowerPointSlideLayoutType.Blank).AddTable(1, 2);
        table.GetCell(0, 0).SetBullets(new[] { "One", "Two" });
        table.GetCell(0, 1).SetNumberedList(new[] { "Four", "Five" }, start: 4);

        OdpDocument odp = source.ToOdp();
        Assert.Equal(new[] { "One", "Two" }, odp.Slides[0].Shapes.OfType<OdpTable>().Single().Rows[0].Cells[0].Paragraphs.Select(static paragraph => paragraph.Text));
        using PowerPointDocument target = odp.ToPowerPoint();
        PowerPointTable copy = target.Slides[0].Tables.Single();
        Assert.Equal(table.GetCell(0, 0).Paragraphs.Select(Describe), copy.GetCell(0, 0).Paragraphs.Select(Describe));
        Assert.Equal(table.GetCell(0, 1).Paragraphs.Select(Describe), copy.GetCell(0, 1).Paragraphs.Select(Describe));
    }

    [Fact]
    public void TextTakesItsSizeWeightAndLinkColorFromTheLayoutAndTheme() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = source.AddSlide(0, source.GetLayoutIndex("Title and Content"));
        PowerPointTextBox title = slide.AddTextBox("Title", Box(20, 20));
        title.PlaceholderType = PowerPointPlaceholderType.Title;
        PowerPointTextBox body = slide.AddTextBox("First", Box(20, 120));
        body.PlaceholderType = PowerPointPlaceholderType.Body;
        body.PlaceholderIndex = 1;
        body.AddParagraph("Second").Level = 1;
        PowerPointTextBox links = slide.AddTextBox("Link", Box(20, 220));
        links.Paragraphs[0].Runs[0].Hyperlink = new Uri("https://example.org/");
        PowerPointTextRun red = links.AddParagraph("Red link").Runs[0];
        red.Hyperlink = new Uri("https://example.org/");
        red.Color = OfficeColor.Red;
        red.HyperlinkUsesTextColor = true;

        OdpTextBox[] boxes = source.ToOdp().Slides[0].Shapes.OfType<OdpTextBox>().ToArray();
        OdpRun heading = boxes[0].Paragraphs[0].Runs.Single();
        Assert.Equal((32D, true), (heading.FontSize!.Value.ToPoints(), heading.Bold));
        double[] sizes = boxes[1].Paragraphs.Select(static paragraph => paragraph.Runs.Single().FontSize!.Value.ToPoints()).ToArray();
        Assert.True(sizes[0] > sizes[1], string.Join(", ", sizes));
        Assert.Equal(new OfficeColor?[] { OfficeColor.FromRgb(0x3F, 0x64, 0xD7), OfficeColor.Red },
            boxes[2].Paragraphs.Select(static paragraph => paragraph.InlineNodes.Single().Hyperlink!.Color));
    }

    [Fact]
    public void ListLabelsKeepTheirOwnColorSizeAndThemeFont() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream());
        PowerPointTextBox box = source.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox("Links", Box(20, 20));
        PowerPointParagraph item = box.AddBullet("Link");
        item.Runs[0].Hyperlink = new Uri("https://example.org/");
        item.Runs[0].FontSize = OfficeLength.Points(12);
        item.AddText(" and larger text").FontSize = OfficeLength.Points(24);
        item.BulletSize = OfficeLength.Points(18);
        item.BulletFontFamily = "+mj-lt";

        OdpDocument odp = source.ToOdp();
        XElement level = odp.Package.GetXml("content.xml").Descendants(OdfNamespaces.Text + "list-level-style-bullet").Single();
        XElement label = level.Element(OdfNamespaces.Style + "text-properties")!;
        Assert.Equal("#1b2433", ((string?)label.Attribute(OdfNamespaces.Fo + "color"))?.ToLowerInvariant());
        Assert.Equal("150%", (string?)label.Attribute(OdfNamespaces.Fo + "font-size"));
        Assert.False(string.IsNullOrEmpty((string?)label.Attribute(OdfNamespaces.Fo + "font-family")));

        level.SetAttributeValue(OdfNamespaces.Text + "bullet-relative-size", "40%");
        using PowerPointDocument target = odp.ToPowerPoint();
        Assert.Equal(40, target.Slides[0].TextBoxes.Single().Paragraphs[1].BulletSizePercent);
    }

    [Fact]
    public void TheWideLineUnderAHeaderRowIsWrittenForBothRows() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream());
        source.AddSlide(PowerPointSlideLayoutType.Blank).AddTable(3, 2);

        using PowerPointDocument target = source.ToOdp().ToPowerPoint();
        using var result = new PowerPointPptxFixture(target);
        A.TableCellProperties[] cells = result.Package.PresentationPart!.SlideParts.First().Slide!.Descendants<A.TableCell>().Select(static cell => cell.TableCellProperties!).ToArray();
        Assert.Equal((38100, 38100, 12700), (cells[0].BottomBorderLineProperties!.Width!.Value, cells[2].TopBorderLineProperties!.Width!.Value, cells[4].TopBorderLineProperties!.Width!.Value));
    }

    [Fact]
    public void ACellThatSpansFarMoreThanItsTableIsConverted() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream());
        source.AddSlide(PowerPointSlideLayoutType.Blank).AddTable(2, 2).GetCell(0, 0).Text = "Wide";
        using var fixture = new PowerPointPptxFixture(source);
        A.TableCell cell = fixture.Package.PresentationPart!.SlideParts.First().Slide!.Descendants<A.TableCell>().First();
        cell.GridSpan = int.MaxValue;
        cell.RowSpan = int.MaxValue;

        using PowerPointDocument loaded = fixture.Load();
        OdpTable table = loaded.ToOdp().Slides[0].Shapes.OfType<OdpTable>().Single();
        Assert.Equal((2, "Wide"), (table.Rows.Count, table.Cell(0, 0).Text));
    }

    [Fact]
    public void FormattingOfATextBoxListStyleIsReportedOnlyWhereItIsLost() {
        static OdfConversionReport Report(string level, bool cell) {
            using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream());
            PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
            if (cell) slide.AddTable(1, 1).GetCell(0, 0).Text = "Text";
            else slide.AddTextBox("Text", Box(20, 20));
            using var fixture = new PowerPointPptxFixture(source);
            fixture.Package.PresentationPart!.SlideParts.First().Slide!.Descendants<A.ListStyle>().Single().InnerXml =
                "<a:lvl1pPr xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" " + level + "</a:lvl1pPr>";
            using PowerPointDocument loaded = fixture.Load();
            return loaded.ConvertToOdpWithEvidence().Report;
        }

        OdfConversionReport box = Report("marL=\"914400\"><a:defRPr b=\"1\" sz=\"2400\"/>", cell: false);
        Assert.Empty(box.ForFeature("text-typography").Concat(box.ForFeature("paragraph-layout")));
        Assert.NotEmpty(Report("marL=\"0\"><a:defRPr spc=\"300\"/>", cell: false).ForFeature("text-typography"));
        Assert.NotEmpty(Report("rtl=\"1\">", cell: false).ForFeature("paragraph-layout"));
        Assert.NotEmpty(Report("marL=\"914400\">", cell: true).ForFeature("paragraph-layout"));
    }

    private static PowerPointParagraph Place(PowerPointParagraph paragraph, int level) {
        paragraph.IndentStart = OfficeLength.Points(18 * (level + 1));
        paragraph.FirstLineIndent = OfficeLength.Points(-18);
        paragraph.SpacingBefore = OfficeLength.Points(6);
        if (level > 0) paragraph.Level = level;
        return paragraph;
    }

    private static string Describe(PowerPointParagraph paragraph) => string.Join("|", paragraph.Text, paragraph.Level ?? 0, paragraph.BulletCharacter, paragraph.NumberingScheme,
        paragraph.IsNumbered ? paragraph.NumberingStartAt ?? 1 : 0, Points(paragraph.IndentStart), Points(paragraph.FirstLineIndent), Points(paragraph.SpacingBefore),
        Points(paragraph.SpacingAfter), paragraph.LineSpacing?.MultipleValue ?? 1D);

    private static double Points(OfficeLength? length) => Math.Round(length?.ToPoints() ?? 0D, 2);

    [Fact]
    public void LinksAndDoubleBordersOfAStyledTableAreKeptInBothDirections() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream());
        PowerPointTable table = source.AddSlide(PowerPointSlideLayoutType.Blank).AddTable(2, 2);
        table.GetCell(0, 0).Text = "Header";
        table.GetCell(0, 0).Paragraphs[0].Runs[0].Hyperlink = new Uri("https://example.org/");
        table.GetCell(0, 0).Paragraphs[0].Runs[0].HyperlinkUsesTextColor = true;
        using var fixture = new PowerPointPptxFixture(source);
        fixture.Package.PresentationPart!.SlideParts.First().Slide!.Descendants<A.TableCell>().Last().TableCellProperties = new A.TableCellProperties(
            new A.LeftBorderLineProperties(new A.SolidFill(new A.RgbColorModelHex { Val = "FF0000" })) { Width = 38100, CompoundLineType = A.CompoundLineValues.Double });

        using PowerPointDocument loaded = fixture.Load();
        using PowerPointDocument target = loaded.ToOdp().ToPowerPoint();
        PowerPointTable copy = target.Slides[0].Tables.Single();
        PowerPointTextRun link = copy.GetCell(0, 0).Paragraphs[0].Runs.Single();
        Assert.Equal((OfficeColor.White, true, new Uri("https://example.org/")), (link.Color, link.Bold, link.Hyperlink));
        using var result = new PowerPointPptxFixture(target);
        A.LeftBorderLineProperties border = result.Package.PresentationPart!.SlideParts.First().Slide!.Descendants<A.TableCell>().Last().TableCellProperties!.LeftBorderLineProperties!;
        Assert.Equal((38100, "FF0000"), (border.Width!.Value, border.Descendants<A.RgbColorModelHex>().Single().Val!.Value));
        Assert.Equal(A.CompoundLineValues.Double, border.CompoundLineType!.Value);
    }

    [Fact]
    public void TableColorsFollowTheColorMapOfADarkTemplate() {
        using PowerPointDocument source = PowerPointDocument.Create();
        PowerPointSlide slide = source.AddSlide();
        PowerPointTable table = slide.AddTable(1, 1);
        table.GetCell(0, 0).Text = "Light on dark";
        using var stream = new MemoryStream();
        source.Save(stream);
        using (PresentationDocument package = PresentationDocument.Open(stream, true)) {
            foreach (SlideMasterPart master in package.PresentationPart!.SlideMasterParts) {
                P.ColorMap map = master.SlideMaster!.ColorMap!;
                map.Text1 = A.ColorSchemeIndexValues.Light1;
                map.Background1 = A.ColorSchemeIndexValues.Dark1;
            }
            A.TableCell cell = package.PresentationPart.SlideParts.Single().Slide!.Descendants<A.TableCell>().Single();
            cell.Descendants<A.Run>().Single().RunProperties = new A.RunProperties(new A.SolidFill(new A.SchemeColor { Val = A.SchemeColorValues.Text1 }));
            cell.TableCellProperties = new A.TableCellProperties(new A.SolidFill(new A.SchemeColor { Val = A.SchemeColorValues.Background1 }));
        }
        stream.Position = 0;
        using PowerPointDocument dark = PowerPointDocument.Load(stream);

        XDocument content = dark.ConvertToOdpWithEvidence().Value.Package.GetXml("content.xml");

        XNamespace fo = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0";
        Assert.Contains("#ffffff", content.Descendants().Attributes(fo + "color").Select(color => color.Value.ToLowerInvariant()));
        Assert.Contains("#1b2433", content.Descendants().Attributes(fo + "background-color").Concat(content.Descendants().Attributes(Draw + "fill-color")).Select(color => color.Value.ToLowerInvariant()));
    }

    [Fact]
    public void LightTextKeepsItsColorOnADarkMaster() {
        using PowerPointDocument source = PowerPointDocument.Create();
        PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
        slide.AddTextBox("Shape", Box(20, 20));
        slide.AddTable(1, 1).GetCell(0, 0).Text = "Cell";
        using var fixture = new PowerPointPptxFixture(source);
        SlidePart part = fixture.Package.PresentationPart!.SlideParts.Single();
        part.Slide!.CommonSlideData!.Background = null;
        part.SlideLayoutPart!.SlideLayout!.CommonSlideData!.Background = null;
        part.SlideLayoutPart.SlideMasterPart!.SlideMaster!.CommonSlideData!.Background = new P.Background(
            new P.BackgroundProperties(new A.SolidFill(new A.RgbColorModelHex { Val = "101820" })));
        A.TableCell cell = part.Slide.Descendants<A.TableCell>().Single();
        cell.TableCellProperties = new A.TableCellProperties(new A.NoFill());
        foreach (A.Run run in part.Slide.Descendants<A.Run>())
            run.RunProperties = new A.RunProperties(new A.SolidFill(new A.SchemeColor { Val = A.SchemeColorValues.Background1 }));

        using PowerPointDocument dark = fixture.Load();
        OdpSlide converted = dark.ToOdp().Slides[0];

        Assert.Equal(OfficeColor.White, converted.Shapes.OfType<OdpTextBox>().Single().Paragraphs.Single().Runs.Single().Color);
        Assert.Equal(OfficeColor.White, converted.Shapes.OfType<OdpTable>().Single().Cell(0, 0).Paragraphs.Single().Runs.Single().Color);
    }

    [Fact]
    public void ColumnsWithoutAWidthShareWhatTheOthersLeave() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream());
        source.AddSlide(PowerPointSlideLayoutType.Blank).AddTable(1, 3, new PowerPointTableOptions { Width = OfficeLength.Points(300), Height = OfficeLength.Points(30) })
            .Columns[0].Width = OfficeLength.Points(200);
        OdpDocument odp = source.ToOdp();
        OdpTable table = odp.Slides[0].Shapes.OfType<OdpTable>().Single();
        table.Element.Descendants().Where(element => element.Name.LocalName == "table-column").Skip(1).Attributes().Remove();
        table.Bounds = new OfficeRect(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Points(300), OfficeLength.Points(30));

        using PowerPointDocument target = odp.ToPowerPoint();
        Assert.Equal(new[] { 200D, 50D, 50D }, target.Slides[0].Tables.Single().Columns.Select(column => column.Width!.Value.ToPoints()));
    }

    [Fact]
    public void ADiagramInsideAMovedAndScaledGroupKeepsItsPlace() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
        PowerPointSmartArt diagram = slide.AddSmartArt(OfficeDiagramKind.ChevronProcess, new[] { "Plan", "Build" }, Box(0, 0));
        double[] before = Lefts(source);
        Assert.Equal(2, before.Length);
        PowerPointGroupShape group = slide.GroupShapes(new PowerPointShape[] { diagram, slide.AddTextBox("Pair", Box(120, 0)) });
        group.Left = OfficeLength.Points(100);
        group.Width = OfficeLength.Points(480);

        Assert.Equal(before.Select(left => 100D + 2D * left), Lefts(source), (expected, actual) => Math.Abs(expected - actual) < 0.1D);

        static double[] Lefts(PowerPointDocument document) => document.ToOdp().Package.GetXml("content.xml").Descendants()
            .Where(element => element.Value is "Plan" or "Build" && element.Attribute(Svg + "x") != null)
            .Select(element => double.Parse(((string)element.Attribute(Svg + "x")!).Replace("pt", ""), System.Globalization.CultureInfo.InvariantCulture)).ToArray();
    }

    [Fact]
    public void LayoutTextAndPlaceholderPositionsAreKept() {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream());
        source.AddSlide(PowerPointSlideLayoutType.TitleOnly).AddTitle("Results");
        using var fixture = new PowerPointPptxFixture(source);
        SlidePart part = fixture.Package.PresentationPart!.SlideParts.First();
        P.Shape title = part.Slide!.Descendants<P.Shape>().Single(shape => shape.InnerText == "Results");
        title.ShapeProperties!.RemoveAllChildren<A.Transform2D>();
        P.ShapeTree layout = part.SlideLayoutPart!.SlideLayout!.CommonSlideData!.ShapeTree!;
        layout.Append(new P.Shape(
            new P.NonVisualShapeProperties(new P.NonVisualDrawingProperties { Id = 900U, Name = "Stamp" },
                new P.NonVisualShapeDrawingProperties(), new P.ApplicationNonVisualDrawingProperties()),
            new P.ShapeProperties(new A.Transform2D(new A.Offset { X = 127000L, Y = 254000L }, new A.Extents { Cx = 1270000L, Cy = 254000L }),
                new A.PresetGeometry { Preset = A.ShapeTypeValues.Rectangle }),
            new P.TextBody(new A.BodyProperties(), new A.Paragraph(new A.Run(new A.Text("Confidential"))))));

        using PowerPointDocument loaded = fixture.Load();
        OdpDocument converted = loaded.ToOdp();
        OdpTextBox[] boxes = converted.Slides[0].Shapes.OfType<OdpTextBox>().ToArray();
        // The text of the layout is on the master page that the slide uses.
        XElement shown = Assert.Single(converted.MasterPages, page => page.Name == converted.Slides[0].MasterPageName).Element;
        Assert.Equal("10pt", (string?)Assert.Single(shown.Elements(), static item => item.Value == "Confidential").Attribute(Svg + "x"));
        Assert.True(Assert.Single(boxes, box => box.Element.Value == "Results").Bounds.Width > OfficeLength.Points(100));
    }

    [Fact]
    public void NestedGroupsConvertUpToTheGroupDepthLimit() {
        using (PowerPointDocument supported = LoadNestedGroups(100)) {
            Assert.Equal(100, Assert.Single(supported.ToOdp().Slides).Element.Descendants(Draw + "g").Count());
        }

        using PowerPointDocument deeper = LoadNestedGroups(140);
        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => deeper.ToOdp());
        Assert.Equal("MaxGroupDepth", exception.LimitName);
    }

    private static PowerPointDocument LoadNestedGroups(int levels) {
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream());
        source.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox("Inner", Box(10, 10));
        using var fixture = new PowerPointPptxFixture(source);
        P.ShapeTree tree = fixture.Package.PresentationPart!.SlideParts.First().Slide!.CommonSlideData!.ShapeTree!;
        DocumentFormat.OpenXml.OpenXmlElement content = tree.Elements<P.Shape>().Single();
        content.Remove();
        for (uint level = 0; level < levels; level++) {
            content = new P.GroupShape(
                new P.NonVisualGroupShapeProperties(new P.NonVisualDrawingProperties { Id = 1000U + level, Name = "Group" },
                    new P.NonVisualGroupShapeDrawingProperties(), new P.ApplicationNonVisualDrawingProperties()),
                new P.GroupShapeProperties(), content);
        }
        tree.Append(content);
        return fixture.Load();
    }

    private static OfficeRect Box(double left, double top) => new(OfficeLength.Points(left), OfficeLength.Points(top), OfficeLength.Points(120), OfficeLength.Points(30));
}

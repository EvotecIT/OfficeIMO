using System.Globalization;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.PowerPoint;
using OfficeIMO.Pdf.Word;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenDocument.Odp.Pdf;
using OfficeIMO.PowerPoint.OpenDocument;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using OfficeIMO.TestSupport;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

/// <summary>What a slide keeps of the page it is made from: the painting order, the pictures and shapes, and the text boxes.</summary>
public sealed class PdfPowerPointPageLayoutTests {
    private const string Drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private const string Fonts = "/Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >> " +
        "/F2 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding << /Type /Encoding /Differences [97 /afii10087 /afii10077 /afii10071 /u1D400] >> >> >>";

    [Fact]
    public void ObjectsStackInThePaintingOrderAndAPageWideFillBecomesTheBackground() {
        using PowerPointDocument deck = Convert(Build(
            "0 0.2 0.4 rg 0 0 300 200 re f 1 0 0 rg 20 20 100 100 re f q 60 0 0 60 80 80 cm /Im1 Do Q 0 1 0 rg 100 100 60 60 re f " +
            "0 g BT /F1 14 Tf 30 60 Td (On the red square) Tj ET",
            "/XObject << /Im1 5 0 R >>", Image));

        PowerPointSlide slide = Assert.Single(deck.Slides);
        Assert.Equal(OfficeColor.FromRgb(0, 51, 102), slide.BackgroundColor);
        PowerPointShape[] shapes = slide.Shapes.ToArray();
        Assert.Equal(4, shapes.Length);
        Assert.Equal(OfficeColor.FromRgb(255, 0, 0), shapes[0].FillColor);
        Assert.IsType<PowerPointImage>(shapes[1]);
        Assert.Equal(OfficeColor.FromRgb(0, 255, 0), shapes[2].FillColor);
        Assert.Equal("On the red square", Assert.IsType<PowerPointTextBox>(shapes[3]).Text);
    }

    [Fact]
    public void TheBackgroundAndTheCardBehindATableStay() {
        OfficeColor background = OfficeColor.FromRgb(255, 224, 176), card = OfficeColor.FromRgb(32, 64, 160);
        using PowerPointDocument source = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
        slide.BackgroundColor = background;
        slide.AddShape(OfficePresetShapeType.Rectangle, OfficeLength.Points(60), OfficeLength.Points(110), OfficeLength.Points(560), OfficeLength.Points(230)).FillColor = card;
        PowerPointTable table = slide.AddTable(3, 3, new PowerPointTableOptions {
            Left = OfficeLength.Points(85), Top = OfficeLength.Points(140), Width = OfficeLength.Points(510), Height = OfficeLength.Points(170)
        });
        for (int cell = 0; cell < 9; cell++) table.GetCell(cell / 3, cell % 3).Text = "Cell " + (cell + 1).ToString(CultureInfo.InvariantCulture);

        using PowerPointDocument deck = Convert(source.ToPdf().ToBytes());

        PowerPointSlide converted = Assert.Single(deck.Slides);
        Assert.Single(converted.Tables);
        Assert.Equal(background, converted.BackgroundColor);
        PowerPointShape kept = Assert.Single(converted.Shapes, static shape => shape is not PowerPointTable);
        Assert.Equal(card, kept.FillColor);
        Assert.Equal(560D, kept.Width.ToPoints(), 0);
    }

    [Fact]
    public void ATurnedPictureKeepsItsSizeCentreAndAngle() {
        // 80 x 40 points, turned 30 degrees to the left around its lower left corner.
        using PowerPointDocument deck = Convert(Build("q 69.282 40 -20 34.641 100 50 cm /Im1 Do Q", "/XObject << /Im1 5 0 R >>", Image));

        PowerPointImage picture = Assert.IsType<PowerPointImage>(Assert.Single(Assert.Single(deck.Slides).Shapes));
        Assert.Equal(80D, picture.Width.ToPoints(), 1);
        Assert.Equal(40D, picture.Height.ToPoints(), 1);
        Assert.Equal(330D, ((picture.Rotation ?? 0D) + 360D) % 360D, 1);
        Assert.Equal(100D + (69.282D - 20D) / 2D, picture.Left.ToPoints() + 40D, 1);
        Assert.Equal(200D - 50D - (40D + 34.641D) / 2D, picture.Top.ToPoints() + 20D, 1);
    }

    [Fact]
    public void ContentWithoutAnEditableFormIsKeptAsATransparentPictureInItsPlace() {
        PdfDocument source = PdfDocument.Load(Build("1 0 0 rg 0 0 300 100 re f q /GS1 gs 0 0 1 rg 40 40 200 120 re f Q",
            "/ExtGState << /GS1 << /Type /ExtGState /SMask << /Type /Mask /S /Luminosity /G 5 0 R >> >> >>",
            Stream("/Type /XObject /Subtype /Form /BBox [0 0 300 200] /Group << /S /Transparency /CS /DeviceGray >> /Resources << /Shading << /S1 << /ShadingType 2 /ColorSpace /DeviceGray /Coords [40 0 240 0] /Function << /FunctionType 2 /Domain [0 1] /C0 [0] /C1 [1] /N 1 >> /Extend [true true] >> >> >>", "/S1 sh")));
        PdfPowerPointConversionResult result = source.ConvertToPowerPointWithEvidence(PdfPowerPointExportOptions.CreateEditableContent());
        using PowerPointDocument deck = result.Value;

        PowerPointImage picture = Assert.Single(Assert.Single(deck.Slides).Shapes.OfType<PowerPointImage>());
        Assert.Contains(result.Report.Warnings, static warning => warning.Code == "pdf-vector-figure-rasterized");
        OfficeRasterImage pixels = OfficeRasterImageDecoder.Decode(picture.ToBytes());
        Assert.InRange(picture.Width.ToPoints(), 180D, 202D);
        Assert.InRange(pixels.GetPixel(pixels.Width / 10, pixels.Height / 2).A, 1, 80);
        Assert.InRange(pixels.GetPixel(pixels.Width * 9 / 10, pixels.Height / 2).A, 180, 255);
    }

    [Fact]
    public void LettersDrawnAsShapesInNestedFormsComeOnceAndLeaveTheDrawingWhole() {
        // The orders of drawings this deep in forms are too close together to tell letters and shapes apart.
        string[] forms = Enumerable.Range(0, 4).Select(level => Stream(
            "/Type /XObject /Subtype /Form /BBox [0 0 300 200] /Resources << " + (level < 3
                ? "/XObject << /Fm " + (6 + level).ToString(CultureInfo.InvariantCulture) + " 0 R >>"
                : "/Font << /T3 << /Type /Font /Subtype /Type3 /FontBBox [0 0 1000 1000] /FontMatrix [0.001 0 0 0.001 0 0] /FirstChar 65 /LastChar 66 /Widths [800 800] " +
                  "/Encoding << /Type /Encoding /Differences [65 /A /B] >> /CharProcs << /A 9 0 R /B 9 0 R >> /ToUnicode 10 0 R >> >>") + " >>",
            level < 3 ? "/Fm Do" : "0 0 1 rg 20 20 30 60 re f BT /T3 20 Tf 60 100 Td (AB) Tj ET 0 0 1 rg 70 20 30 40 re f 120 20 30 50 re f")).ToArray();
        using PowerPointDocument deck = Convert(Build("/Fm Do", "/XObject << /Fm 5 0 R >>", forms.Concat(new[] {
            Stream(string.Empty, "800 0 0 0 700 700 d1 0 0 700 700 re f"),
            Stream(string.Empty, "/CIDInit /ProcSet findresource begin 12 dict begin begincmap 1 begincodespacerange <00> <FF> endcodespacerange 2 beginbfchar <41> <0041> <42> <0042> endbfchar endcmap end end")
        }).ToArray()));

        PowerPointShape[] shapes = Assert.Single(deck.Slides).Shapes.ToArray();
        Assert.Equal("AB", Assert.Single(shapes.OfType<PowerPointTextBox>(), static box => box.Text.Length > 0).Text);
        Assert.Equal(3, shapes.Count(static shape => shape.FillColor == OfficeColor.FromRgb(0, 0, 255)));
        Assert.Equal(4, shapes.Length);
    }

    [Fact]
    public void ParagraphsOfAColumnShareOneTextBoxThatShrinksInsteadOfRunningOver() {
        string[] left = {
            "Paragraphs that follow each other in a", "column belong to one text box, so that the", "second moves down with the first one.",
            "Here the font of the page is much narrow-", "er than the one that the slide shows, and", "all of this text needs more lines there."
        };
        string[] right = { "The next column is narrower, has its own", "box and starts beside the first one, not in", "the middle of its sentences." };
        var content = new StringBuilder("0 g BT /F1 10 Tf 70 Tz ");
        for (int index = 0; index < left.Length; index++) content.Append(FormattableString.Invariant($"1 0 0 1 20 {170 - index * 12 - (index > 2 ? 8 : 0)} Tm ({left[index]}) Tj "));
        for (int index = 0; index < right.Length; index++) content.Append(FormattableString.Invariant($"1 0 0 1 165 {170 - index * 12} Tm ({right[index]}) Tj "));
        using PowerPointDocument deck = Convert(Build(content.Append("ET").ToString(), string.Empty));

        PowerPointTextBox[] boxes = Assert.Single(deck.Slides).TextBoxes.ToArray();
        Assert.True(boxes.Length == 2, string.Join(" | ", boxes.Select(static box => box.Text)));
        Assert.Equal(2, boxes[0].Paragraphs.Count());
        Assert.Contains("much narrower than", boxes[0].Text, StringComparison.Ordinal);
        Assert.StartsWith("The next column is narrower, has its own box and starts", boxes[1].Text, StringComparison.Ordinal);
        Assert.InRange(boxes[0].TextAutoFitOptions?.FontScalePercent ?? 100D, 40D, 99D);
    }

    [Fact]
    public void ASqueezedListLineDoesNotShrinkTheOthersWhereEachOfThemFits() {
        using PowerPointDocument deck = Convert(Build("0 g BT /F1 10 Tf 1 0 0 1 20 150 Tm (\\225 An item in ordinary letters that is as long as this) Tj " +
            "1 0 0 1 20 136 Tm 50 Tz (\\225 An item in narrow letters) Tj ET", string.Empty));

        PowerPointTextBox box = Assert.Single(Assert.Single(deck.Slides).TextBoxes);
        Assert.Equal(2, box.Paragraphs.Count());
        Assert.All(box.Paragraphs, static paragraph => Assert.Equal(10D, paragraph.Runs[0].FontSize!.Value.ToPoints(), 1));
        Assert.Null(box.TextAutoFitOptions?.FontScalePercent);
    }

    [Fact]
    public void EveryWordOfThePageComesOnceAlsoWhereNoTableCanBeTold() {
        // A header with four stacked columns below it, text cut a little by its clip, Cyrillic letters known by glyph name, and struck text.
        string[] names = { "Alpha", "Bravo", "Charlie", "Delta", "Echo", "Foxtrot" };
        var content = new StringBuilder("0 g BT /F1 9 Tf ");
        var expected = new List<string>();
        void Write(string text, double x, double y) {
            content.Append(FormattableString.Invariant($"1 0 0 1 {x} {y} Tm ({text}) Tj "));
            expected.AddRange(text.Split(' '));
        }
        string[] heads = { "Model", "Left", "Middle", "Right" };
        for (int column = 0; column < heads.Length; column++) Write(heads[column], 20 + column * 65, 180);
        for (int row = 0; row < names.Length; row++) {
            Write(names[row], 20, 166 - row * 10);
            for (int column = 1; column < heads.Length; column++) Write((column * 100 + row).ToString(CultureInfo.InvariantCulture) + ".5", 20 + column * 65, 166 - row * 10);
        }
        content.Append("ET q 20 78.5 200 9 re W n BT /F1 9 Tf ");
        Write("Registration closes on Friday", 20, 80);
        content.Append("ET Q BT /F1 9 Tf ");
        Write("Cancelled meeting", 20, 60);
        content.Append("/F2 9 Tf 1 0 0 1 20 40 Tm (abc) Tj ET 20 62.4 76 0.6 re f");
        expected.Add("\u0445\u043B\u0451");
        using PowerPointDocument deck = Convert(Build(content.ToString(), string.Empty));

        PowerPointSlide slide = Assert.Single(deck.Slides);
        PowerPointTextBox[] boxes = slide.TextBoxes.ToArray();
        IEnumerable<string> cells = slide.Tables.SelectMany(static table => Enumerable.Range(0, table.RowCount * table.ColumnCount)
            .Select(index => table.GetCell(index / table.ColumnCount, index % table.ColumnCount).Text));
        string[] words = boxes.Select(static box => box.Text).Concat(cells).SelectMany(static text => text.Split(new[] { ' ', '\n', '\r', '\v' }, StringSplitOptions.RemoveEmptyEntries)).ToArray();
        Assert.Equal(expected.OrderBy(static word => word, StringComparer.Ordinal), words.OrderBy(static word => word, StringComparer.Ordinal));
        PowerPointTextBox struck = Assert.Single(boxes, static box => box.Text == "Cancelled meeting");
        Assert.All(struck.Paragraphs.SelectMany(static paragraph => paragraph.Runs), static run => Assert.True(run.Strikethrough));
    }

    [Fact]
    public void TurnedTextStaysOnItsBaselineAndALineInAnotherColourStaysALine() {
        using PowerPointDocument deck = Convert(Build("0 g BT /F1 10 Tf 0 1 -1 0 100 50 Tm (Axis title) Tj 1 0 0 1 150 100 Tm (Linked words) Tj ET 1 0 0 rg 150 97 58 1 re f", string.Empty));

        PowerPointSlide slide = Assert.Single(deck.Slides);
        PowerPointTextBox axis = Assert.Single(slide.TextBoxes, static box => box.Text == "Axis title");
        Assert.InRange(axis.Left.ToPoints() + axis.Width.ToPoints() / 2D, 94D, 98.5D);
        Assert.InRange(axis.Top.ToPoints() + axis.Height.ToPoints() / 2D + axis.Width.ToPoints() / 2D, 149D, 151D);
        PowerPointTextBox words = Assert.Single(slide.TextBoxes, static box => box.Text == "Linked words");
        Assert.All(words.Paragraphs.SelectMany(static paragraph => paragraph.Runs), static run => Assert.False(run.Underline));
        Assert.Contains(slide.Shapes, static shape => shape.FillColor == OfficeColor.FromRgb(255, 0, 0) || shape.StrokeColor == OfficeColor.FromRgb(255, 0, 0));
    }

    private static byte[] BuildLinks() {
        const string link = "<< /Type /Annot /Subtype /Link /Border [0 0 0] /A << /S /URI /URI (https://example.org/) >> /Rect ";
        // The words stand 40 points apart: a thin red line, a thick red line, no line, and lines under a link and other words in the style of the text beside them.
        return Build("0 g BT /F1 10 Tf 1 0 0 1 20 170 Tm (Thin words) Tj 1 0 0 1 20 130 Tm (Thick words) Tj 1 0 0 1 20 90 Tm (Bare words) Tj " +
            "1 0 0 1 20 50 Tm (See ) Tj 1 0 0 1 42.23 50 Tm (page words) Tj 1 0 0 1 20 20 Tm (Some ) Tj 1 0 0 1 49.46 20 Tm (marked words here) Tj 0 1 -1 0 250 40 Tm (Turned words with a link) Tj ET " +
            "1 0 0 rg 20 168.3 50 0.6 re f 20 127 53.4 1.4 re f 0 g 42.23 48.3 52.2 0.6 re f 49.46 18.3 63.4 0.6 re f",
            // Closes the resources so that the links become an entry of the page.
            ">> /Annots [5 0 R 6 0 R 7 0 R 8 0 R 9 0 R] /PieceInfo <<",
            link + "[20 167 70 180] >>", link + "[20 127 73.4 140] >>", link + "[20 87 70 100] >>", link + "[42.23 47 94.4 60] >>", link + "[240 121 253 160] >>");
    }

    [Fact]
    public void TextAndLinksHaveTheUnderlinesOfThePage() {
        using PowerPointDocument deck = Convert(BuildLinks());

        PowerPointSlide slide = Assert.Single(deck.Slides);
        XElement xml = XElement.Parse(PackageEntries.ReadText(deck.ToBytes(), "ppt/slides/slide1.xml"));
        (bool Underline, string Fill) thin = Read("Thin words"), thick = Read("Thick words"), bare = Read("Bare words"), page = Read("page words");
        Assert.True(thin.Underline);
        Assert.Contains("FF0000", thin.Fill, StringComparison.Ordinal);
        Assert.Contains("noFill", thick.Fill, StringComparison.Ordinal);
        Assert.Contains("noFill", bare.Fill, StringComparison.Ordinal);
        Assert.Equal(string.Empty, page.Fill);
        XElement turned = Assert.Single(xml.Descendants(XName.Get("r", Drawing)), static run => run.Value.Contains("link", StringComparison.Ordinal));
        Assert.Equal("a link", turned.Value);
        Assert.Single(turned.Descendants(XName.Get("hlinkClick", Drawing)));
        // A line under some words is their underline, wherever the page splits the text. Only the thick line stays a line.
        Assert.Equal("marked words", Assert.Single(xml.Descendants(XName.Get("r", Drawing)), static run => run.Value.StartsWith("marked", StringComparison.Ordinal)).Value);
        Assert.Equal(new[] { OfficeColor.FromRgb(255, 0, 0) }, slide.Shapes.Where(static shape => shape is not PowerPointTextBox).Select(static shape => shape.FillColor!.Value));

        (bool Underline, string Fill) Read(string text) {
            XNamespace a = Drawing;
            XElement run = Assert.Single(xml.Descendants(a + "r"), run => run.Element(a + "t")!.Value.Trim() == text).Element(a + "rPr")!;
            Assert.NotNull(run.Element(a + "hlinkClick"));
            return ((string?)run.Attribute("u") == "sng", run.Element(a + "uFill")?.ToString() ?? string.Empty);
        }
    }

    [Fact]
    public void WordsWithUnderlinesOfTheirOwnKeepTheSpaceBesideTextThatIsCutOffAndABarStays() {
        // The clip cuts through the last word, which is left out. The bar has the colour of the words above it.
        using PowerPointDocument deck = Convert(Build("0 g BT /F1 10 Tf 20 170 Td (Red Blue) Tj ET q 66 165 6 20 re W n BT /F1 10 Tf 64 170 Td (hidden) Tj ET Q " +
            "1 0 0 rg 20 168.3 18.3 0.6 re f 0 0 1 rg 41.1 168.3 20 0.6 re f 0 g 0 G BT /F1 10 Tf 20 100 Td (Barred words) Tj ET 1.9 w 20 98.3 m 79 98.3 l S", string.Empty));

        PowerPointSlide slide = Assert.Single(deck.Slides);
        PowerPointTextBox box = Assert.Single(slide.TextBoxes, static box => box.Text.Contains("Blue", StringComparison.Ordinal));
        Assert.Equal("Red Blue", box.Text.Trim());
        Assert.Equal(new[] { "Red", "Blue" }, box.Paragraphs.SelectMany(static paragraph => paragraph.Runs).Where(static run => run.Underline).Select(static run => run.Text));
        PowerPointTextBox barred = Assert.Single(slide.TextBoxes, static box => box.Text == "Barred words");
        Assert.All(barred.Paragraphs.SelectMany(static paragraph => paragraph.Runs), static run => Assert.False(run.Underline));
        Assert.Single(slide.Shapes.OfType<PowerPointAutoShape>());
    }

    [Fact]
    public void WordsKeepTheirSizeWhenOnlyTextThatIsCutOffWouldNeedMoreRoom() {
        string font = "<< /Type /Font /Subtype /Type1 /BaseFont /Unknown /FirstChar 87 /LastChar 87 /Widths [300] /Encoding /WinAnsiEncoding >>";
        byte[] pdf = Build("0 g q 200 165 6 20 re W n BT /F3 10 Tf 200 170 Td (WWWWWWWWWWWWWWWW) Tj ET Q BT /F1 10 Tf 254 170 Td (Shown) Tj ET", string.Empty, font);
        using PowerPointDocument deck = Convert(Encoding.ASCII.GetBytes(Encoding.ASCII.GetString(pdf).Replace("/Font <<", "/Font << /F3 5 0 R")));
        using PowerPointDocument alone = Convert(Build("0 g BT /F1 10 Tf 254 170 Td (Shown) Tj ET", string.Empty));

        Assert.Equal(alone.Slides[0].TextBoxes.Single().Paragraphs[0].Runs[0].FontSize, deck.Slides[0].TextBoxes.Single().Paragraphs[0].Runs[0].FontSize);
    }

    [Theory]
    [InlineData("")]
    [InlineData(">> /UserUnit 2 /PieceInfo <<")]
    public void WordsAfterTextThatIsCutOffStayWhereTheyAre(string pageEntries) {
        using PowerPointDocument deck = Convert(Build("0 g q 20 165 6 20 re W n BT /F1 10 Tf 20 170 Td (hidden) Tj ET Q BT /F1 10 Tf 54 170 Td (Shown) Tj ET", pageEntries));

        PowerPointTextBox box = Assert.Single(Assert.Single(deck.Slides).TextBoxes);
        Assert.Equal("Shown", box.Text);
        Assert.InRange(box.Left.ToPoints() / deck.SlideSize.Width.ToPoints() * 300D, 53D, 55D);
    }

    [Fact]
    public void ALineInTheColourOfTheTextStaysWhereItShowsThroughAndMarksTheWordsOfATable() {
        using PowerPointDocument faint = Convert(Build("0 g BT /F1 10 Tf 20 170 Td (Faint words) Tj ET /Half gs 20 168.3 24 0.6 re f", "/ExtGState << /Half << /ca 0.5 >> >>"));
        PowerPointSlide slide = Assert.Single(faint.Slides);
        Assert.Single(slide.Shapes.OfType<PowerPointAutoShape>());
        Assert.All(Assert.Single(slide.TextBoxes).Paragraphs.SelectMany(static paragraph => paragraph.Runs), static run => Assert.False(run.Underline));

        var content = new StringBuilder("0 g 0 G 0.5 w ");
        foreach (int y in new[] { 60, 90, 120, 150 }) content.Append($"20 {y} m 260 {y} l S ");
        foreach (int x in new[] { 20, 140, 260 }) content.Append($"{x} 60 m {x} 150 l S ");
        for (int cell = 0; cell < 6; cell++) content.Append($"BT /F1 10 Tf {30 + cell % 2 * 120} {132 - cell / 2 * 30} Td (Cell {cell}) Tj ET ");
        using PowerPointDocument deck = Convert(Build(content + "1.9 w 30 130.3 m 55.5 130.3 l S /Half gs 30 100.3 25.5 0.6 re f", "/ExtGState << /Half << /ca 0.5 >> >>"));
        PowerPointTable table = Assert.Single(Assert.Single(deck.Slides).Tables);
        Assert.All(table.GetCell(0, 0).Runs, static run => Assert.True(run.Underline));
        Assert.All(table.GetCell(0, 1).Runs, static run => Assert.False(run.Underline));
        Assert.Equal("Cell 2", table.GetCell(1, 0).Text);
        Assert.All(table.GetCell(1, 0).Runs, static run => Assert.True(run.Underline));
    }

    [Fact]
    public void ALineThatEndsInsideACharacterOfTwoHalvesKeepsTheCharacter() {
        using PowerPointDocument deck = Convert(Build("0 g BT /F2 20 Tf 20 100 Td (ddd) Tj ET 20 97 5.5 0.8 re f", string.Empty));

        PowerPointTextBox box = Assert.Single(Assert.Single(deck.Slides).TextBoxes);
        Assert.Equal("\U0001D400\U0001D400\U0001D400", string.Concat(box.Paragraphs.SelectMany(static paragraph => paragraph.Runs).Select(static run => run.Text)));
    }

    [Fact]
    public void OnlyTheWordsOfAnOdpLinkAboveALineGetItsColor() {
        byte[] pdf = Build("0 g BT /F1 10 Tf 20 130 Td (Plain marked) Tj ET 1 0 0 rg 46 127 36 1.4 re f", ">> /Annots [5 0 R] /PieceInfo <<",
            "<< /Type /Annot /Subtype /Link /Border [0 0 0] /A << /S /URI /URI (https://example.org/) >> /Rect [20 127 82 140] >>");
        using PowerPointDocument back = PdfDocument.Load(pdf).ConvertToOdpWithEvidence(null, default).Value.ToPowerPoint();

        XElement slide = XElement.Parse(PackageEntries.ReadText(back.ToBytes(), "ppt/slides/slide1.xml"));
        Assert.Equal(new[] { ("Plain", false), ("marked", true) }, slide.Descendants(XName.Get("r", Drawing)).Where(static run => run.Value.Trim().Length > 0)
            .Select(static run => (run.Value.Trim(), run.ToString().Contains("FF0000", StringComparison.Ordinal))));
    }

    [Fact]
    public void AnOdpLinkHasTheUnderlineOfThePageAndKeepsItInPowerPoint() {
        OdpDocument odp = PdfDocument.Load(BuildLinks()).ConvertToOdpWithEvidence(null, default).Value;
        XElement content = XElement.Parse(PackageEntries.ReadText(odp.ToBytes(), "content.xml"));
        XElement[] links = content.Descendants().Where(static element => element.Name.LocalName == "a").ToArray();
        // PowerPoint loses the link of text in a span inside it.
        Assert.All(links, static link => Assert.DoesNotContain(link.Descendants(), static child => child.Name.LocalName == "span"));
        Assert.Equal(("solid", "#FF0000"), Read("Thin words"));
        Assert.Equal(("solid", "#FF0000"), Read("Thick words"));
        // PowerPoint shows this line all the same, so it gets the colour of the words.
        Assert.Equal(("none", "#000000"), Read("Bare words"));
        Assert.Equal(("solid", null), Read("page words"));

        using PowerPointDocument back = odp.ToPowerPoint();
        XElement slide = XElement.Parse(PackageEntries.ReadText(back.ToBytes(), "ppt/slides/slide1.xml"));
        Assert.Contains("FF0000", ReadFill("Thin words"), StringComparison.Ordinal);
        Assert.Contains("noFill", ReadFill("Bare words"), StringComparison.Ordinal);

        (string? Style, string? Color) Read(string text) {
            XElement link = Assert.Single(links, link => Words(link) == text);
            string name = link.Attributes().Single(static attribute => attribute.Name.LocalName == "style-name").Value;
            XElement properties = content.Descendants().Single(element => element.Name.LocalName == "style" &&
                element.Attributes().Any(attribute => attribute.Name.LocalName == "name" && attribute.Value == name))
                .Elements().Single(static element => element.Name.LocalName == "text-properties");
            return (Value("text-underline-style"), Value("text-underline-color")?.ToUpperInvariant());
            string? Value(string attribute) => properties.Attributes().SingleOrDefault(item => item.Name.LocalName == attribute)?.Value;
        }

        // ODF may write a space as an element.
        static string Words(XElement link) => string.Concat(link.DescendantNodes().Select(static node => node is XText text ? text.Value : " ")).Trim();

        string ReadFill(string text) => Assert.Single(slide.Descendants(XName.Get("r", Drawing)), run => run.Value.Trim() == text)
            .Descendants(XName.Get("uFill", Drawing)).Single().ToString();
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ASlideShowsTheUnderlineColorOfALinkAndHidesOneWithoutAFill(bool table) {
        using PowerPointDocument source = PowerPointDocument.Create();
        PowerPointSlide slide = source.AddSlide();
        PowerPointTextRun run;
        if (table) {
            PowerPointTableCell cell = slide.AddTable(1, 1, new PowerPointTableOptions { Width = OfficeLength.Points(300), Height = OfficeLength.Points(80) }).GetCell(0, 0);
            cell.Text = "Linked words";
            run = cell.Runs.Single();
        } else run = slide.AddTextBox("Linked words").Paragraphs.Single().Runs.Single();
        run.Color = OfficeColor.Black;
        run.FontSize = OfficeLength.Points(40);
        run.Underline = true;
        run.Hyperlink("https://example.org/");
        byte[] deck = source.ToBytes();

        foreach ((string fill, bool shown) in new[] { ("<a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill>", true), ("<a:noFill/>", false) }) {
            using PowerPointDocument read = PowerPointDocument.Load(new MemoryStream(PackageEntries.Rewrite(deck, "ppt/slides/slide1.xml",
                xml => xml.Replace("<a:hlinkClick", "<a:uFill>" + fill + "</a:uFill><a:hlinkClick"))));
            Assert.True(OfficePngReader.TryDecode(read.Slides[0].ToImage().Bytes, out OfficeRasterImage? image));
            Assert.Equal(shown, HasRed(image!));
            string svg = Encoding.UTF8.GetString(read.Slides[0].ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);
            Assert.Equal(shown, svg.IndexOf("#FF0000", StringComparison.OrdinalIgnoreCase) >= 0);
            Assert.Equal(shown, svg.IndexOf("underline", StringComparison.OrdinalIgnoreCase) >= 0);
            Assert.Equal(shown, HasRed(OfficeDrawingRasterRenderer.Render(PdfDocument.Load(read.ToPdf().ToBytes()).Render.Drawing(1), 3D, OfficeColor.White)));
        }

        static bool HasRed(OfficeRasterImage image) => Enumerable.Range(0, image.Width * image.Height)
            .Any(index => image.GetPixel(index % image.Width, index / image.Width) is { R: > 200, G: < 90, B: < 90 });
    }

    [Theory]
    [InlineData("0 0 1 RG 1 w 18 143 28 13 re S", true)]
    [InlineData("0 0 1 RG 1 w 10 135 200 55 re S", false)]
    public void ShrunkTextBreaksOnlyBeforeALineWithAMarkOnSomeOfItsWords(string drawing, bool breaks) {
        // The font of the page is narrower than the one of the slide, so the text shrinks.
        using PowerPointDocument deck = Convert(Build("0 g BT /F1 10 Tf 70 Tz 1 0 0 1 20 170 Tm (Paragraphs that follow each other in a) Tj " +
            "1 0 0 1 20 158 Tm (column belong to one text box, so that the) Tj 1 0 0 1 20 146 Tm (second moves down with the first one.) Tj ET " + drawing, string.Empty));

        PowerPointTextBox box = Assert.Single(Assert.Single(deck.Slides).TextBoxes);
        Assert.InRange(box.TextAutoFitOptions?.FontScalePercent ?? 100D, 40D, 99D);
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XElement? line = XElement.Parse(PackageEntries.ReadText(deck.ToBytes(), "ppt/slides/slide1.xml")).Descendants(a + "br").SingleOrDefault();
        Assert.Equal(breaks ? "second moves down with the first one." : null, line?.ElementsAfterSelf(a + "r").First().Element(a + "t")!.Value);
    }

    [Fact]
    public void OnlyTheUnderlinedLineOfAParagraphIsUnderlinedAndALineOutsideItsClipIsLeftOut() {
        using PowerPointDocument deck = Convert(Build("0 g BT /F1 10 Tf 1 0 0 1 20 150 Tm (This first line of the text is underlined) Tj 1 0 0 1 20 138 Tm (and the second line of it is not marked) Tj ET " +
            "20 148 162.3 0.6 re f 20 153 162.3 0.6 re f q 100 0 100 100 re W n 0 G 1 w 0 50 m 100 50 l S Q", string.Empty));

        PowerPointSlide slide = Assert.Single(deck.Slides);
        PowerPointTextRun[] runs = slide.TextBoxes.SelectMany(static box => box.Paragraphs).SelectMany(static paragraph => paragraph.Runs).ToArray();
        Assert.Equal("This first line of the text is underlined", string.Concat(runs.Where(static run => run.Underline).Select(static run => run.Text)).Trim());
        Assert.All(runs, static run => Assert.Equal(run.Underline, run.Strikethrough));
        Assert.Contains("second line of it is not marked", string.Concat(runs.Where(static run => !run.Underline).Select(static run => run.Text)), StringComparison.Ordinal);
        Assert.All(slide.Shapes, static shape => Assert.IsType<PowerPointTextBox>(shape));
    }

    [Theory]
    [InlineData("/Fm1 Do", "/Group << /S /Transparency /I true /CS /DeviceGray >>")]
    [InlineData("/GS1 gs /Fm1 Do", "")]
    public void AnImageInsideAGroupOrABlendedPageComesOnceBelowTheTextAfterIt(string content, string group) {
        using PowerPointDocument deck = Convert(Build("q " + content + " Q 0 g BT /F1 14 Tf 60 70 Td (Caption) Tj ET",
            "/XObject << /Fm1 6 0 R >> /ExtGState << /GS1 << /Type /ExtGState /BM /Multiply >> >>",
            Image, Stream("/Type /XObject /Subtype /Form /BBox [0 0 300 200] " + group + " /Resources << /XObject << /Im1 5 0 R >> >>", "q 100 0 0 60 50 50 cm /Im1 Do Q")));

        PowerPointShape[] shapes = Assert.Single(deck.Slides).Shapes.ToArray();
        Assert.Equal(2, shapes.Length);
        Assert.IsType<PowerPointImage>(shapes[0]);
        Assert.Equal("Caption", Assert.IsType<PowerPointTextBox>(shapes[1]).Text);
    }

    [Fact]
    public void ImagesInAHalfTransparentGroupArePartOfItsPictureOnly() {
        using PowerPointDocument deck = Convert(Build("/GS1 gs /Fm1 Do", "/XObject << /Fm1 6 0 R >> /ExtGState << /GS1 << /Type /ExtGState /ca 0.5 >> >>",
            Image, Stream("/Type /XObject /Subtype /Form /BBox [0 0 300 200] /Group << /S /Transparency /I true /CS /DeviceGray >> /Resources << /XObject << /Im1 5 0 R >> >>",
                "q 100 0 0 60 50 50 cm /Im1 Do Q q 100 0 0 60 80 70 cm /Im1 Do Q")));

        Assert.IsType<PowerPointImage>(Assert.Single(Assert.Single(deck.Slides).Shapes));
    }

    [Fact]
    public void CentredCellsKeepTheirAlignmentAndLinesAndARuleBetweenColumnsPartsTheirWords() {
        // Lines around six cells, with centred text in the second column and a longer line below a short one.
        var grid = new StringBuilder("0 g 0 G 0.5 w ");
        foreach (int y in new[] { 60, 90, 120, 150 }) grid.Append($"20 {y} m 280 {y} l S ");
        foreach (int x in new[] { 20, 100, 280 }) grid.Append($"{x} 60 m {x} 150 l S ");
        string[] texts = { "22 138 (Name)", "173.5 138 (Address)", "22 108 (First)", "180.5 108 (Mail:)", "161 96 (one@example)", "22 78 (Second)", "180.5 78 (Mail:)", "161.5 66 (two@example)" };
        foreach (string text in texts) grid.Append("BT /F1 9 Tf " + text.Replace(" (", " Td (") + " Tj ET ");
        using PowerPointDocument deck = Convert(Build(grid.ToString(), string.Empty));
        PowerPointTable table = Assert.Single(Assert.Single(deck.Slides).Tables);
        Assert.Equal(OfficeAlignment.Center, table.GetCell(1, 1).HorizontalAlignment);
        Assert.NotEqual(OfficeAlignment.Center, table.GetCell(1, 0).HorizontalAlignment);
        Assert.Equal(new[] { "Mail:", "one@example" }, table.GetCell(1, 1).Text.Split(new[] { '\n', '\v' }, StringSplitOptions.RemoveEmptyEntries).Select(static line => line.Trim()));

        using PowerPointDocument parted = Convert(Build("0 g 0 G 0.5 w BT /F1 9 Tf 20 100 Td (hardware) Tj ET BT /F1 9 Tf 61 100 Td (official) Tj ET 58.5 80 m 58.5 130 l S", string.Empty));
        Assert.Equal(new[] { "hardware", "official" }, Assert.Single(parted.Slides).TextBoxes.Select(static box => box.Text.Trim()).OrderBy(static text => text, StringComparer.Ordinal));
    }

    [Fact]
    public void ALineInAWiderFontStaysOnTheSlideAndKeepsItsSizeWhereItHasRoom() {
        // The page squeezes the letters of a font that no slide has to half their width.
        string font = "<< /Type /Font /Subtype /Type1 /BaseFont /Narrowest /Encoding /WinAnsiEncoding /FirstChar 32 /LastChar 126 /Widths [" + string.Join(" ", Enumerable.Repeat("300", 95)) + "] >>";
        const string heading = "Heading beside an edge";
        PowerPointDocument ConvertWith(string drawing) => Convert(Encoding.ASCII.GetBytes(Encoding.ASCII.GetString(Build(
            "0 g BT /F3 20 Tf 150 150 Td (" + heading + ") Tj ET BT /F3 20 Tf 10 60 Td (Short text) Tj ET " + drawing, string.Empty, font)).Replace("/Font <<", "/Font << /F3 5 0 R")));
        PowerPointTextBox Find(PowerPointDocument deck, string text) => Assert.Single(Assert.Single(deck.Slides).TextBoxes, box => box.Text.Trim() == text);
        double SizeOf(PowerPointTextBox box) => box.Paragraphs[0].Runs[0].FontSize!.Value.ToPoints();
        using PowerPointDocument deck = ConvertWith(string.Empty);

        double scale = deck.SlideSize.Width.ToPoints() / 300D;
        PowerPointTextBox fitted = Find(deck, heading);
        Assert.InRange(fitted.Left.ToPoints() + PowerPointTextMeasure.Width(heading, SizeOf(fitted), fitted.Paragraphs[0].Runs[0].FontFamily!, false), 285D * scale, 300D * scale);
        Assert.Equal(20D * scale, SizeOf(Find(deck, "Short text")), 0);

        // The frame around the last word stays where it is, and so must the word.
        using PowerPointDocument framed = ConvertWith("0 0 1 RG 1 w 257 146 26 18 re S");
        Assert.Equal(20D * scale, SizeOf(Find(framed, heading)), 0);
    }

    [Fact]
    public void AWordDividedByAHyphenThatIsMarkedAsDecorationIsOneWord() {
        string content = "0 g BT /F1 10 Tf 20 170 Td (Rules for govern) Tj ET /Artifact <</Type /Page>> BDC BT /Span <</ActualText <feff00ad>>> BDC /F1 10 Tf 90 170 Td (-) Tj EMC ET EMC " +
            "BT /F1 10 Tf 20 158 Td (ment agencies) Tj ET";
        using PowerPointDocument deck = Convert(Build(content, string.Empty));

        Assert.Equal("Rules for government agencies", Assert.Single(Assert.Single(deck.Slides).TextBoxes).Text);

        // A soft hyphen before a word only keeps that word whole.
        using PowerPointDocument whole = Convert(Build("0 g BT /F1 10 Tf 20 170 Td (Members of the PDF \\255Association) Tj ET", string.Empty));
        Assert.Equal("Members of the PDF Association", Assert.Single(Assert.Single(whole.Slides).TextBoxes).Text);
    }

    [Fact]
    public void TheSignOfARootStandsBeforeItsContentOnTheSameLine() {
        string font = "<< /Type /Font /Subtype /Type1 /BaseFont /Formula /FirstChar 112 /LastChar 112 /Widths [600] /Encoding << /Differences [112 /radicalbig] >> >>";
        byte[] pdf = Build("0 g 0 G 0.4 w BT /F1 10 Tf 20 100 Td (set to 1/) Tj ET BT /F3 10 Tf 64 108 Td (p) Tj ET BT /F1 10 Tf 70 100 Td (max where) Tj ET 70 108 m 90 108 l S", string.Empty, font);
        using PowerPointDocument deck = Convert(Encoding.ASCII.GetBytes(Encoding.ASCII.GetString(pdf).Replace("/Font <<", "/Font << /F3 5 0 R")));

        PowerPointSlide slide = Assert.Single(deck.Slides);
        PowerPointTextBox sign = Assert.Single(slide.TextBoxes, static box => box.Text == "\u221A"), content = Assert.Single(slide.TextBoxes, static box => box.Text == "max where");
        Assert.Equal(content.Top.ToPoints(), sign.Top.ToPoints(), 1);
        Assert.Equal(content.Left.ToPoints(), sign.Left.ToPoints() + sign.Width.ToPoints(), 0);
    }

    [Fact]
    public void WordsThatSpacesSetApartStayInTheirColumns() {
        string font = "<< /Type /Font /Subtype /Type1 /BaseFont /Courier /Encoding /WinAnsiEncoding >>";
        byte[] pdf = Build("0 g BT /F3 10 Tf 20 150 Td (    Time    Protocol             Checksum) Tj 0 -12 Td (    +-+-+-+-+-+-+-+-+-+-+-+-+-+-+-+-+) Tj 0 -12 Td (    Next line:  two spaces) Tj ET", string.Empty, font);
        using PowerPointDocument deck = Convert(Encoding.ASCII.GetBytes(Encoding.ASCII.GetString(pdf).Replace("/Font <<", "/Font << /F3 5 0 R")));

        double scale = deck.SlideSize.Width.ToPoints() / 300D;
        foreach ((string word, int column) in new[] { ("Time", 4), ("Protocol", 12), ("Checksum", 33), ("+-+", 4), ("Next", 4), ("two", 16) }) {
            PowerPointTextBox box = Assert.Single(Assert.Single(deck.Slides).TextBoxes, box => box.Text.Contains(word));
            int before = box.Text.IndexOf(word, StringComparison.Ordinal);
            Assert.Equal((20D + column * 6D) * scale, box.Left.ToPoints() + before * 6D * scale, 0);
        }
    }

    [Fact]
    public void ALineAroundRaisedTextDoesNotMoveTheLinesBelowIt() {
        // The first line stands one point higher than the even distance of the others.
        string content = "0 g BT /F1 10 Tf 1 0 0 1 20 181 Tm (The first line of this text is higher) Tj ";
        string[] lines = { "than the others because a small raised", "sign stands in it, and all the lines that", "come after it follow each other evenly,", "so that one distance for all of them puts", "the last line of the text where it stands", "on the page and not further down." };
        for (int line = 0; line < lines.Length; line++) content += $"1 0 0 1 20 {168 - line * 12} Tm ({lines[line]}) Tj ";
        using PowerPointDocument deck = Convert(Build(content + "ET", string.Empty));

        PowerPointParagraph paragraph = Assert.Single(Assert.Single(Assert.Single(deck.Slides).TextBoxes).Paragraphs);
        Assert.Equal(73D / 6D * deck.SlideSize.Width.ToPoints() / 300D, paragraph.LineSpacing!.Value.Height!.Value.ToPoints(), 1);
    }

    [Fact]
    public void TextInTheMarginShowsOnTheSlide() {
        byte[] pdf = Build("0 g BT /F1 10 Tf 20 150 Td (Body text) Tj ET /Artifact BMC BT /F1 6 Tf 0.00004 1 -1 0.00004 12 40 Tm (Copyright note) Tj ET EMC", string.Empty);
        using PowerPointDocument deck = Convert(pdf);

        PowerPointTextBox note = Assert.Single(Assert.Single(deck.Slides).TextBoxes, static box => box.Text == "Copyright note");
        Assert.Equal(270D, note.Rotation!.Value, 3);
        Assert.Contains("Copyright note", PdfDocument.Load(deck.ToPdf().ToBytes()).Read().Text, StringComparison.Ordinal);
    }

    [Fact]
    public void ThePictureOfASlantedLineThatIsCutOffHoldsAllItsVisibleLetters() {
        // The line starts below on the left and runs upwards out of the place it would have without its matrix.
        using PowerPointDocument deck = Convert(Build("q 40 20 200 120 re W n BT /F1 14 Tf 0.7 0.7 -0.3 1 30 10 Tm (Slanted letters run upwards across the page) Tj ET Q", string.Empty));

        PowerPointImage picture = Assert.Single(Assert.Single(deck.Slides).Shapes.OfType<PowerPointImage>());
        Assert.True(picture.Height.ToPoints() > 115D, $"The picture is {picture.Height.ToPoints()} pt high.");
    }

    [Fact]
    public void LettersOfAFontThatOnlyNumbersThemArePicturesAndNoWesternLetters() {
        byte[] pdf = NumberedFont("<FACECB40>");

        using PowerPointDocument deck = Convert(pdf);
        PowerPointSlide slide = Assert.Single(deck.Slides);
        Assert.Equal("Before", Assert.Single(slide.TextBoxes).Text);
        PowerPointImage picture = Assert.Single(slide.Shapes.OfType<PowerPointImage>());
        Assert.InRange(picture.Left.ToPoints(), 70D, 91D);
        OfficeRasterImage pixels = OfficeRasterImageDecoder.Decode(picture.ToBytes());
        Assert.Contains(Enumerable.Range(0, pixels.Width * pixels.Height), index => pixels.GetPixel(index % pixels.Width, index / pixels.Width) is { A: > 200, R: < 90 });

        using var word = new MemoryStream();
        OfficeConversionReport report = PdfDocument.Load(pdf).SaveAsWord(word);
        Assert.Contains(report.Diagnostics, static diagnostic => diagnostic.Code == "pdf-text-not-reconstructed");
    }

    [Fact]
    public void LettersThatTheDocumentNamesItselfStayBesideNumberedOnes() {
        string text = PdfDocument.Load(NumberedFont("<FA40>", "/Encoding << /Differences [64 /A] >>")).Read().Text;

        Assert.Contains("A", text);
        Assert.DoesNotContain("\u00FA", text);
    }

    /// <summary>The word "Before" and codes of an old font for Arabic: its glyphs, here squares, have numbers for names, most of them at codes beyond ASCII.</summary>
    private static byte[] NumberedFont(string codes, string encoding = "") {
        int[] glyphs = { 0x40, 0xCB, 0xCE, 0xFA };
        string names = string.Concat(glyphs.Select(static code => FormattableString.Invariant($"dup {code} /char{code:x2} put\n")));
        // 0 500 hsbw, 0 0 rmoveto, 500 hlineto, 500 vlineto, -500 hlineto, closepath, endchar.
        string square = string.Concat(new[] { 139, 248, 136, 13, 139, 139, 21, 248, 136, 6, 248, 136, 7, 252, 136, 6, 9, 14 }.Select(static value => (char)value));
        string outlines = "0000/Private 2 dict dup begin /lenIV -1 def /CharStrings 4 dict dup begin\n" +
            string.Concat(glyphs.Select(code => FormattableString.Invariant($"/char{code:x2} {square.Length} RD {square} ND\n"))) + "end end ";
        ushort key = 55665;
        var encrypted = new StringBuilder();
        foreach (char value in outlines) {
            byte cipher = (byte)(value ^ (key >> 8));
            key = unchecked((ushort)((cipher + key) * 52845 + 22719));
            encrypted.Append(cipher.ToString("x2", CultureInfo.InvariantCulture));
        }
        string program = "%!PS-AdobeFont-1.0: Numbered\n/FontName /Numbered def /FontMatrix [0.001 0 0 0.001 0 0] def /FontBBox {0 0 600 600} def\n" +
            "/Encoding 256 array\n0 1 255 {1 index exch /.notdef put} for\n" + names + "readonly def\ncurrentfile eexec\n" + encrypted;
        byte[] pdf = Build("BT /F1 14 Tf 30 100 Td (Before) Tj ET BT /F3 14 Tf 90 100 Td " + codes + " Tj ET", "/XObject << /Unused 7 0 R >>",
            "<< /Type /FontDescriptor /FontName /Numbered /Flags 4 /FontBBox [0 0 600 600] /ItalicAngle 0 /Ascent 600 /Descent 0 /CapHeight 500 /StemV 50 /FontFile 6 0 R >>",
            Stream("/Length1 " + program.Length.ToString(CultureInfo.InvariantCulture), program), Image);
        return Encoding.ASCII.GetBytes(Encoding.ASCII.GetString(pdf).Replace("/Font << /F1",
            "/Font << /F3 << /Type /Font /Subtype /Type1 /BaseFont /Numbered /FirstChar 64 /LastChar 64 /Widths [500] /FontDescriptor 5 0 R " + encoding + " >> /F1"));
    }

    [Fact]
    public void AColumnThatItsHeadingFillsHasNoRoomForTheUsualPadding() {
        var content = new StringBuilder("0.5 w 0 g\n");
        foreach (int y in new[] { 170, 140, 120, 100 }) content.Append("20 ").Append(y).Append(" m 200 ").Append(y).Append(" l S\n");
        foreach (int x in new[] { 20, 80, 120, 200 }) content.Append(x).Append(" 100 m ").Append(x).Append(" 170 l S\n");
        void Write(double x, double y, string text) => content.Append(FormattableString.Invariant($"BT /F1 8 Tf {x} {y} Td ({text}) Tj ET\n"));
        Write(24, 160, "Income"); Write(81, 160, "$100,000 -"); Write(88, 150, "109,999"); Write(130, 160, "Total");
        Write(24, 128, "First"); Write(95, 128, "480"); Write(130, 128, "850");
        Write(24, 108, "Second"); Write(95, 108, "490"); Write(130, 108, "870");

        using PowerPointDocument deck = Convert(Build(content.ToString(), string.Empty));

        PowerPointTable table = Assert.Single(Assert.Single(deck.Slides).Tables);
        Assert.Equal("$100,000 - 109,999", table.GetCell(0, 1).Text.Replace('\n', ' '));
        Assert.True(table.GetCell(0, 1).PaddingLeft < table.GetCell(1, 1).PaddingLeft);
        Assert.Equal(table.GetCell(0, 0).PaddingLeft, table.GetCell(1, 1).PaddingLeft);
    }

    private static string Image => Stream("/Type /XObject /Subtype /Image /Width 2 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /ASCIIHexDecode", "40C0>");

    private static PowerPointDocument Convert(byte[] pdf) => PdfDocument.Load(pdf).ConvertToPowerPointWithEvidence(PdfPowerPointExportOptions.CreateEditableContent()).Value;

    private static string Stream(string entries, string data) =>
        "<< " + entries + " /Length " + data.Length.ToString(CultureInfo.InvariantCulture) + " >>\nstream\n" + data + "\nendstream";

    /// <summary>One page of 300 x 200 points. The given objects are numbered from 5.</summary>
    private static byte[] Build(string content, string resources, params string[] objects) {
        string[] all = new[] {
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 200] /Contents 4 0 R /Resources << " + Fonts + " " + resources + " >> >>",
            Stream(string.Empty, content)
        }.Concat(objects).ToArray();
        var pdf = new StringBuilder("%PDF-1.7\n");
        for (int index = 0; index < all.Length; index++) pdf.Append(index + 1).Append(" 0 obj\n").Append(all[index]).Append("\nendobj\n");
        return Encoding.ASCII.GetBytes(pdf.Append("trailer\n<< /Root 1 0 R /Size ").Append(all.Length + 1).Append(" >>\n%%EOF\n").ToString());
    }
}

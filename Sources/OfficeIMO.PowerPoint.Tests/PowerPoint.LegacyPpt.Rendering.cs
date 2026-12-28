using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>What a .ppt saved by PowerPoint looks like once it is drawn through the shared slide model.</summary>
public sealed class PowerPointLegacyPptRenderingTests {
    private static string Asset(params string[] path) =>
        Path.Combine(new[] { AppContext.BaseDirectory, "Documents" }.Concat(path).ToArray());

    [Fact]
    public void OutlineTextIsDrawnWithTheStyleOfItsPlaceholder() {
        using PowerPointDocument deck = PowerPointDocument.Load(
            Asset("LegacyPptCorpus", "apache-poi-testdata", "bug61881.ppt"));

        // The subtitle style only says how it differs from the body style: centered and without a bullet.
        PowerPointSlideVisualInfo first = deck.Slides[0].CreateVisualSnapshot();
        PowerPointTextSpanInfo subtitle = Find(first, "January 28");
        Assert.Equal(first.Width / 2D, subtitle.X + subtitle.Advance / 2D, 8D);
        Assert.DoesNotContain(first.TextSpans, span => span.Text.Contains('•'));

        // The second level only names what differs from the first: its dash, its margin and its size.
        PowerPointSlideVisualInfo second = deck.Slides[1].CreateVisualSnapshot();
        PowerPointTextSpanInfo bullet = Find(second, "•");
        PowerPointTextSpanInfo topic = Find(second, "Epidemiology");
        PowerPointTextSpanInfo dash = Find(second, "–");
        PowerPointTextSpanInfo detail = Find(second, "Differential");
        Assert.True(bullet.X < topic.X && topic.X < detail.X && dash.X < detail.X);
        Assert.Equal(27D, topic.X - bullet.X, 1D);
        Assert.Contains("Arial", detail.BaseFont!, StringComparison.Ordinal);
        Assert.True(detail.FontSize < topic.FontSize);
    }

    [Fact]
    public void TitleAndGroupOfCurrentPowerPointKeepTheirStyleAndPlace() {
        using PowerPointDocument deck = PowerPointDocument.Load(Asset("ExtendedDesktopLegacy", "FieldGuide.ppt"));
        PowerPointSlide slide = Assert.Single(deck.Slides);
        PowerPointSlideVisualInfo drawn = slide.CreateVisualSnapshot();
        Assert.Equal(44D, Find(drawn, "Field guide").FontSize, 0.1D);
        Assert.Equal(18D, Find(drawn, "Birch").FontSize, 0.1D);
        // The boxes are 95 points wide and start at 45 and 160 points.
        Assert.Equal(92.5D, Center(Find(drawn, "Count")), 1D);
        Assert.Equal(207.5D, Center(Find(drawn, "Verify")), 1D);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void MovedShapeOfAGroupIsStoredInTheUnitsOfTheGroup(bool emus) {
        byte[] binary = CreateGroupedBoxes(emus);
        using PowerPointDocument imported = PowerPointDocument.Load(new MemoryStream(binary));
        PowerPointShape box = GroupOf(imported).Shapes[1];
        Assert.Equal((300D, 160D), (box.Left.ToPoints(), box.Top.ToPoints()));
        box.Left = OfficeLength.Points(220D);
        byte[] saved = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
        using PowerPointDocument reopened = PowerPointDocument.Load(new MemoryStream(saved));
        PowerPointShape moved = GroupOf(reopened).Shapes[1];
        Assert.Equal((220D, 160D), (moved.Left.ToPoints(), moved.Top.ToPoints()));
        Assert.Equal((60D, 40D), (moved.Width.ToPoints(), moved.Height.ToPoints()));
    }

    [Fact]
    public void ChangedGroupInsideThatWouldMoveTheOtherShapesIsRefused() {
        using PowerPointDocument imported = PowerPointDocument.Load(new MemoryStream(CreateGroupedBoxes(emus: true)));
        OfficeXmlNode transform = GroupOf(imported).XmlElement.Child(OfficeXmlNamespaces.PresentationML, "grpSpPr")
            .Child(OfficeXmlNamespaces.DrawingML, "xfrm");
        foreach ((string element, string attribute, long value) in new[] {
                     ("chOff", "x", 0L), ("chOff", "y", 0L), ("chExt", "cx", 635000L), ("chExt", "cy", 635000L) }) {
            transform.Child(OfficeXmlNamespaces.DrawingML, element).SetInt64Attribute(attribute, value);
        }
        GroupOf(imported).OwnerPartRef.MarkEdited();
        Assert.False(imported.AnalyzeLegacyPptWrite().CanWrite);
    }

    [Fact]
    public void InheritedIndentsSurviveSavingAsPpt() {
        using PowerPointDocument created = PowerPointDocument.Create();
        PowerPointSlide slide = created.AddSlide(PowerPointSlideLayoutType.Text);
        PowerPointTextBox body = slide.AddTextBox("Inherited", OfficeLength.Points(50D), OfficeLength.Points(100D),
            OfficeLength.Points(500D), OfficeLength.Points(200D));
        body.PlaceholderType = PowerPointPlaceholderType.Body;
        body.PlaceholderIndex = 1;
        PowerPointParagraph inherited = body.Paragraphs[0];
        PowerPointParagraph stated = body.AddParagraph("Stated");
        // Both hang by 18 points, which is what the master gives its first level.
        inherited.IndentStart = OfficeLength.Points(45D);
        stated.IndentStart = OfficeLength.Points(45D);
        stated.FirstLineIndent = OfficeLength.Points(-18D);
        // A heading above a list states nothing and does not stop the save.
        slide.AddTextBox("Heading", OfficeLength.Points(50D), OfficeLength.Points(320D), OfficeLength.Points(500D),
            OfficeLength.Points(100D)).AddBullet("Item");

        byte[] saved = created.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
        using PowerPointDocument reopened = PowerPointDocument.Load(new MemoryStream(saved));
        PowerPointTextBox text = reopened.Slides[0].TextBoxes.First(box => box.Text.Contains("Stated", StringComparison.Ordinal));
        Assert.All(text.Paragraphs, paragraph => Assert.Equal((45D, -18D),
            (paragraph.IndentStart!.Value.ToPoints(), paragraph.FirstLineIndent!.Value.ToPoints())));
    }

    [Fact]
    public void DifferentIndentsOfALevelAreReportedAndSharedWhenTheLossIsAccepted() {
        using PowerPointDocument created = PowerPointDocument.Create();
        PowerPointTextBox box = created.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox("Margin", OfficeLength.Points(50D),
            OfficeLength.Points(100D), OfficeLength.Points(500D), OfficeLength.Points(200D));
        box.Paragraphs[0].FirstLineIndent = OfficeLength.Points(0D);
        box.AddParagraph("Indent").IndentStart = OfficeLength.Points(45D);
        Assert.False(created.AnalyzeLegacyPptWrite().CanWrite);

        // The inherited margin lies between two binary units.
        OfficeXmlNode body = box.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "txBody");
        OfficeXmlNode listStyle = body.Child(OfficeXmlNamespaces.DrawingML, "lstStyle");
        if (listStyle.IsNone) {
            listStyle = body.InsertBefore(body.CreateElement(OfficeXmlNamespaces.DrawingML, "lstStyle"),
                body.Child(OfficeXmlNamespaces.DrawingML, "p"));
        }
        OfficeXmlNode level = listStyle.Append(body.CreateElement(OfficeXmlNamespaces.DrawingML, "lvl1pPr"));
        level.SetInt32Attribute("marL", 412345);
        level.SetInt32Attribute("indent", -228600);
        byte[] saved = created.ToBytes(new PowerPointSaveOptions {
            Format = PowerPointFileFormat.Ppt, LossPolicy = OfficeLossPolicy.Report
        });
        using PowerPointDocument reopened = PowerPointDocument.Load(new MemoryStream(saved));
        Assert.All(Assert.Single(reopened.Slides[0].TextBoxes).Paragraphs, paragraph => {
            Assert.Equal(412345D / 12700D, paragraph.IndentStart!.Value.ToPoints(), 0.1D);
            Assert.Equal(0D, paragraph.FirstLineIndent!.Value.ToPoints(), 0.1D);
        });
    }

    [Theory]
    [InlineData(1588, 1587, 3175)]
    [InlineData(800, 800, 1588)]
    public void AcceptedLossRoundsMarginAndIndentTogether(int margin, int indent, int firstLine) {
        using PowerPointDocument created = PowerPointDocument.Create();
        PowerPointTextBox box = created.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox("First", OfficeLength.Points(50D),
            OfficeLength.Points(100D), OfficeLength.Points(500D), OfficeLength.Points(200D));
        box.AddParagraph("Second");
        foreach (PowerPointParagraph paragraph in box.Paragraphs) {
            paragraph.IndentStart = OfficeLength.Emus(margin);
            paragraph.FirstLineIndent = OfficeLength.Emus(indent);
        }
        // The format has no right margin, so only this paragraph is simplified further.
        box.Paragraphs[1].PropertiesElement.SetInt32Attribute("marR", 12700);

        byte[] saved = created.ToBytes(new PowerPointSaveOptions {
            Format = PowerPointFileFormat.Ppt, LossPolicy = OfficeLossPolicy.Report
        });
        using PowerPointDocument reopened = PowerPointDocument.Load(new MemoryStream(saved));
        Assert.All(Assert.Single(reopened.Slides[0].TextBoxes).Paragraphs, paragraph => Assert.Equal(firstLine / 12700D,
            paragraph.IndentStart!.Value.ToPoints() + paragraph.FirstLineIndent!.Value.ToPoints(), 0.001D));
    }

    [Fact]
    public void TitleAndBodyWithoutPositionsKeepTheirStyleInAnyOrder() {
        byte[] binary;
        using (PowerPointDocument created = PowerPointDocument.Create()) {
            foreach (bool titleFirst in new[] { true, false }) {
                PowerPointSlide slide = created.AddSlide(PowerPointSlideLayoutType.Text);
                foreach (bool isTitle in new[] { titleFirst, !titleFirst }) {
                    PowerPointTextBox box = slide.AddTextBox(isTitle ? "Title" : "Body", OfficeLength.Points(50D),
                        OfficeLength.Points(isTitle ? 30D : 150D), OfficeLength.Points(500D), OfficeLength.Points(100D));
                    box.PlaceholderType = isTitle ? PowerPointPlaceholderType.Title : PowerPointPlaceholderType.Body;
                    box.PlaceholderIndex = isTitle ? 0U : 1U;
                }
            }
            binary = created.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
        }
        // Current PowerPoint saves the title (13) and body (14) of a slide without their position.
        byte[] header = { 0x00, 0x00, 0xC3, 0x0B, 0x08, 0x00, 0x00, 0x00 };
        int changed = 0;
        for (int offset = 0; offset + 16 <= binary.Length; offset++) {
            if (!binary.AsSpan(offset, 8).SequenceEqual(header) || binary[offset + 12] is not (13 or 14)) continue;
            binary.AsSpan(offset + 8, 4).Fill(0xFF);
            changed++;
        }
        Assert.Equal(4, changed);

        using PowerPointDocument imported = PowerPointDocument.Load(new MemoryStream(binary));
        foreach (string text in new[] { "Title", "Body" }) {
            PowerPointTextSpanInfo[] spans = imported.Slides.Select(slide => Find(slide.CreateVisualSnapshot(), text)).ToArray();
            Assert.Equal((spans[0].X, spans[0].Y, spans[0].FontSize), (spans[1].X, spans[1].Y, spans[1].FontSize));
        }
        Assert.All(imported.Slides, slide => {
            uint index = slide.GetPlaceholder(PowerPointPlaceholderType.Title)!.PlaceholderIndex!.Value;
            Assert.NotNull(slide.GetLayoutPlaceholder(PowerPointPlaceholderType.Title, index));
        });
    }

    private static byte[] CreateGroupedBoxes(bool emus) {
        byte[] binary;
        using (PowerPointDocument created = PowerPointDocument.Create()) {
            PowerPointSlide slide = created.AddSlide(PowerPointSlideLayoutType.Blank);
            PowerPointShape left = AddBox(slide, 100D, 80D);
            PowerPointShape right = AddBox(slide, 300D, 160D);
            slide.GroupShapes(new[] { left, right });
            binary = created.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
        }
        // PowerPoint 2007 and later write the inside of a group in EMU, OfficeIMO in master units (576 per inch).
        if (emus) {
            ScaleToEmus(binary, 800, 640, 2880, 1600);
            ScaleToEmus(binary, 800, 640, 1280, 960);
            ScaleToEmus(binary, 2400, 1280, 2880, 1600);
        }
        return binary;
    }

    private static PowerPointShape AddBox(PowerPointSlide slide, double left, double top) => slide.AddShape(
        OfficePresetShapeType.Rectangle, OfficeLength.Points(left), OfficeLength.Points(top), OfficeLength.Points(60D),
        OfficeLength.Points(40D));

    private static PowerPointGroupShape GroupOf(PowerPointDocument deck) =>
        Assert.Single(Assert.Single(deck.Slides).Shapes.OfType<PowerPointGroupShape>());

    private static void ScaleToEmus(byte[] file, params int[] rectangle) {
        byte[] pattern = rectangle.SelectMany(BitConverter.GetBytes).ToArray();
        int offset = file.AsSpan().IndexOf(pattern);
        Assert.True(offset >= 0);
        rectangle.SelectMany(value => BitConverter.GetBytes((int)(value * 1587.5D))).ToArray().CopyTo(file, offset);
    }

    private static double Center(PowerPointTextSpanInfo span) => span.X + span.Advance / 2D;

    private static PowerPointTextSpanInfo Find(PowerPointSlideVisualInfo slide, string text) =>
        slide.TextSpans.First(span => span.Text.Contains(text, StringComparison.Ordinal));
}

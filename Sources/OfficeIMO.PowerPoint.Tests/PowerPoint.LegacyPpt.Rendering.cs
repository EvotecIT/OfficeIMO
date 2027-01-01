using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Drawing.Binary;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using OfficeIMO.PowerPoint.OpenXml;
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

    [Fact]
    public void PlaceholdersPicturesAndSlideNumbersKeepTheirLookWhenSavedAsPpt() {
        using PowerPointDocument deck = PowerPointDocument.Load(Path.Combine(RepositoryTestPaths.Find(), "Assets",
            "PowerPointTemplates", "PowerPointWithTablesAndCharts.pptx"));
        deck.Slides[0].TextBoxes.First(box => box.PlaceholderType == PowerPointPlaceholderType.CenteredTitle).Text = "Harbour";
        PowerPointTextBox number = deck.Slides[deck.Slides.Count - 1].AddTextBox("Page ", OfficeLength.Points(20D), OfficeLength.Points(20D),
            OfficeLength.Points(200D), OfficeLength.Points(30D));
        number.Paragraphs[0].AddField("slidenum", "0");
        PowerPointTextBox moved = deck.Slides[1].TextBoxes.First(box => box.PlaceholderType == PowerPointPlaceholderType.Title);
        moved.Left = OfficeLength.Points(100D);
        using PowerPointDocument binary = SaveAsPpt(deck);

        // A placeholder that only states its position takes its size from the layout.
        PowerPointShape movedCopy = binary.Slides[1].Shapes.First(shape => shape.ShapePlaceholderType == PowerPointPlaceholderType.Title);
        Assert.Equal(100D, movedCopy.Left.ToPoints(), 0.5D);
        Assert.True(movedCopy.Width.ToPoints() > 400D);
        // The title takes its place, size, alignment and anchor from the layout.
        AssertSameSpan(deck.Slides[3], binary.Slides[3], "This is a slide");
        PowerPointTextSpanInfo title = AssertSameSpan(deck.Slides[0], binary.Slides[0], "Harbour");
        Assert.Equal(60D, title.FontSize, 0.1D);
        // PowerPoint adds a note about the resolution to the pictures it inserts.
        Assert.Single(binary.Slides[3].Shapes.OfType<PowerPointImage>());
        Assert.Contains(binary.Slides[binary.Slides.Count - 1].CreateVisualSnapshot().TextSpans,
            span => span.Text.Contains(deck.Slides.Count.ToString(System.Globalization.CultureInfo.InvariantCulture)));
    }

    [Fact]
    public void FillsOutlinesAndTextOfStyledShapesKeepTheirLookWhenSavedAsPpt() {
        using PowerPointDocument deck = PowerPointDocument.Load(Asset("SlideAppearance", "slide-appearance.pptx"));
        PowerPointShape joined = deck.Slides[17].Shapes[1];
        OfficeXmlNode outline = joined.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "spPr")
            .AppendNew(OfficeXmlNamespaces.DrawingML, "ln");
        outline.AppendNew(OfficeXmlNamespaces.DrawingML, "miter").SetInt32Attribute("lim", 800000);
        joined.OwnerPartRef.MarkEdited();
        using PowerPointDocument binary = SaveAsPpt(deck);
        Assert.True(binary.Slides[17].Shapes[1].XmlElement.Child(OfficeXmlNamespaces.PresentationML, "spPr")
            .Child(OfficeXmlNamespaces.DrawingML, "ln").Child(OfficeXmlNamespaces.DrawingML, "miter").Exists);
        // Every shape on this slide takes its fill, line and text color from its style.
        PowerPointShape source = deck.Slides[17].Shapes[1], saved = binary.Slides[17].Shapes[1];
        Assert.NotNull(source.ResolveFillColorForExport());
        Assert.Equal(source.ResolveFillColorForExport(), saved.ResolveFillColorForExport());
        Assert.Equal(source.ResolveOutlineColorForExport(), saved.ResolveOutlineColorForExport());
        Assert.Equal(source.GeometryPropertiesForExport().Child(OfficeXmlNamespaces.DrawingML, "prstGeom").Attribute("prst"),
            saved.GeometryPropertiesForExport().Child(OfficeXmlNamespaces.DrawingML, "prstGeom").Attribute("prst"));
        Assert.Equal("#FFFFFF", AssertSameSpan(deck.Slides[17], binary.Slides[17], "Style").Color?.ToString());
    }

    [Fact]
    public void GradientsPicturesFreeformsAndShadowsKeepTheirLookWhenSavedAsPpt() {
        using PowerPointDocument deck = PowerPointDocument.Load(Asset("SlideAppearance", "slide-appearance.pptx"));
        using PowerPointDocument binary = SaveAsPpt(deck);
        // Gradients with one in a line, picture fills, theme shadows, recolored pictures, groups with soft edges, placeholders, connectors, freeforms
        // and preset shapes with their lighter and darker parts.
        foreach (int slide in new[] { 8, 10, 11, 14, 18, 22, 23, 24, 25, 27, 28, 29, 30, 31, 32, 33 }) {
            Assert.True(ShareOfChangedBlocks(deck.Slides[slide - 1].ToImage().Bytes, binary.Slides[slide - 1].ToImage().Bytes) < 0.01D, $"Slide {slide} looks different.");
        }
    }

    [Fact]
    public void TextOfAnAdjustedShapeStaysInItsTextAreaWhenSavedAsPpt() {
        using PowerPointDocument deck = PowerPointDocument.Create();
        PowerPointSlide slide = deck.AddSlide(PowerPointSlideLayoutType.Blank);
        PowerPointTextBox box = slide.AddTextBox("Inside", OfficeLength.Points(50D), OfficeLength.Points(50D), OfficeLength.Points(400D), OfficeLength.Points(100D));
        OfficeXmlNode geometry = box.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "spPr").Child(OfficeXmlNamespaces.DrawingML, "prstGeom");
        geometry.SetAttribute("prst", "snip2SameRect");
        geometry.RemoveChildren(OfficeXmlNamespaces.DrawingML, "avLst");
        OfficeXmlNode adjustment = geometry.AppendNew(OfficeXmlNamespaces.DrawingML, "avLst").AppendNew(OfficeXmlNamespaces.DrawingML, "gd");
        adjustment.SetAttribute("name", "adj1");
        adjustment.SetAttribute("fmla", "val 40000");
        box.OwnerPartRef.MarkEdited();
        Assert.True(Find(slide.CreateVisualSnapshot(), "Inside").X > 75D);
        using PowerPointDocument binary = SaveAsPpt(deck);
        AssertSameSpan(slide, binary.Slides[0], "Inside");

        // The text area keeps its proportion when the opened freeform is resized.
        PowerPointShape opened = Assert.Single(binary.Slides[0].Shapes);
        Assert.True(opened.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "spPr").Child(OfficeXmlNamespaces.DrawingML, "custGeom").Exists);
        double before = Find(binary.Slides[0].CreateVisualSnapshot(), "Inside").X - 50D;
        opened.Width = OfficeLength.Points(800D);
        Assert.True(Find(binary.Slides[0].CreateVisualSnapshot(), "Inside").X - 50D > before * 1.5D);
    }

    [Theory]
    // The defaults of the two formats differ for a shape that isn't square.
    [InlineData("hexagon", null, 0L, 9, 2700)]
    [InlineData("can", "adj", 40000L, 22, 8640)]
    [InlineData("rightArrow", "adj2", 30000L, 13, 18360)]
    [InlineData("borderCallout3", null, 0L, 49, -1800)]
    public void AdjustedPresetsStayPresetsInASavedPpt(string preset, string? name, long value, int shapeType, int stored) {
        using PowerPointDocument deck = PowerPointDocument.Create();
        PowerPointAutoShape shape = deck.AddSlide(PowerPointSlideLayoutType.Blank).AddShape(PowerPointOpenXmlValueTypeExtensions.TryParseOpenXmlValue(preset, out OfficePresetShapeType type)
            ? type : throw new ArgumentException(preset), OfficeLength.Points(50D), OfficeLength.Points(50D), OfficeLength.Points(200D), OfficeLength.Points(100D));
        shape.FillColor = OfficeColor.Blue;
        if (name != null) shape.SetAdjustmentValue(name, value);
        byte[] bytes = deck.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt, LossPolicy = OfficeLossPolicy.Report });
        LegacyPptShape saved = Assert.Single(Assert.Single(LegacyPptDocument.Load(new MemoryStream(bytes)).Slides).Shapes);
        Assert.Equal(((ushort)shapeType, (int?)stored), (saved.OfficeArtShapeType, saved.Geometry.AdjustmentValues[0]));
        using PowerPointDocument opened = PowerPointDocument.Load(new MemoryStream(bytes));
        Assert.Equal(type, Assert.IsType<PowerPointAutoShape>(Assert.Single(opened.Slides[0].Shapes)).ShapeType);
        Assert.True(ShareOfChangedBlocks(deck.Slides[0].ToImage().Bytes, opened.Slides[0].ToImage().Bytes) < 0.001D);
    }

    [Theory]
    [InlineData(OfficeLossPolicy.Fail)]
    [InlineData(OfficeLossPolicy.Report)]
    public void TrapezoidIsNotUpsideDownInASavedPpt(OfficeLossPolicy policy) {
        using PowerPointDocument deck = PowerPointDocument.Create();
        PowerPointShape shape = deck.AddSlide(PowerPointSlideLayoutType.Blank).AddShape(OfficePresetShapeType.Trapezoid, OfficeLength.Points(50D), OfficeLength.Points(50D),
            OfficeLength.Points(200D), OfficeLength.Points(100D));
        shape.FillColor = OfficeColor.Blue;
        using PowerPointDocument opened = PowerPointDocument.Load(new MemoryStream(deck.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt, LossPolicy = policy })));
        Assert.True(ShareOfChangedBlocks(deck.Slides[0].ToImage().Bytes, opened.Slides[0].ToImage().Bytes) < 0.001D);
    }

    [Theory]
    [InlineData(false, false, false)]
    [InlineData(true, false, true)]
    [InlineData(false, true, true)]
    public void AGroupWithSoftEdgesStaysAGroupWhenAPictureWouldLoseALinkOrAShape(bool link, bool outside, bool stays) {
        const int a = OfficeXmlNamespaces.DrawingML;
        using PowerPointDocument deck = PowerPointDocument.Create();
        PowerPointSlide slide = deck.AddSlide(PowerPointSlideLayoutType.Blank);
        PowerPointShape first = slide.AddShape(OfficePresetShapeType.Rectangle, OfficeLength.Points(50D), OfficeLength.Points(50D), OfficeLength.Points(100D), OfficeLength.Points(100D));
        PowerPointShape second = slide.AddShape(OfficePresetShapeType.Ellipse, OfficeLength.Points(200D), OfficeLength.Points(50D), OfficeLength.Points(100D), OfficeLength.Points(100D));
        first.FillColor = second.FillColor = OfficeColor.Blue;
        PowerPointGroupShape group = slide.GroupShapes(new[] { first, second });
        group.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "grpSpPr").AppendNew(a, "effectLst").AppendNew(a, "softEdge").SetAttribute("rad", "63500");
        group.OwnerPartRef.MarkEdited();
        PowerPointShape child = slide.GetGroupChildren(group)[1];
        if (link) child.Hyperlink = new Uri("https://example.com/");
        if (outside) child.Left = OfficeLength.Points(400D);
        byte[] bytes = deck.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt, LossPolicy = OfficeLossPolicy.Report });
        using PowerPointDocument opened = PowerPointDocument.Load(new MemoryStream(bytes));
        Assert.Equal(stays, Assert.Single(opened.Slides[0].Shapes) is PowerPointGroupShape);
    }

    [Fact]
    public void AShapeThatTakesItsAdjustedOutlineFromTheLayoutIsSavedAsPpt() {
        const int p = OfficeXmlNamespaces.PresentationML;
        using PowerPointDocument deck = PowerPointDocument.Create();
        PowerPointSlide slide = deck.AddSlide(PowerPointSlideLayoutType.Blank);
        OfficeLength at = OfficeLength.Points(50D), size = OfficeLength.Points(200D);
        PowerPointAutoShape prompt = slide.Layout!.AddShape(OfficePresetShapeType.RoundRectangle, at, at, size, size);
        prompt.SetAdjustmentValue("adj", 25000L);
        PowerPointAutoShape shape = slide.AddShape(OfficePresetShapeType.RoundRectangle, at, at, size, size);
        foreach (PowerPointShape placeholder in new PowerPointShape[] { prompt, shape }) {
            OfficeXmlNode mark = placeholder.XmlElement.Child(p, "nvSpPr").Child(p, "nvPr").AppendNew(p, "ph");
            mark.SetAttribute("type", "body");
            mark.SetAttribute("idx", "42");
            placeholder.OwnerPartRef.MarkEdited();
        }
        shape.XmlElement.RemoveChildren(p, "txBody");
        shape.XmlElement.Child(p, "spPr").RemoveChildren(OfficeXmlNamespaces.DrawingML, "prstGeom");
        using PowerPointDocument source = PowerPointDocument.Load(new MemoryStream(deck.ToBytes()));
        Assert.Null(Assert.IsType<PowerPointAutoShape>(Assert.Single(source.Slides[0].Shapes)).ShapeType);
        byte[] bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt, LossPolicy = OfficeLossPolicy.Report });
        LegacyPptShape saved = Assert.Single(Assert.Single(LegacyPptDocument.Load(new MemoryStream(bytes)).Slides).Shapes);
        Assert.Equal(((ushort)2, (int?)5400), (saved.OfficeArtShapeType, saved.Geometry.AdjustmentValues[0]));
    }

    [Theory]
    [InlineData(60D, false, false, true)]
    [InlineData(30D, false, false, false)]
    [InlineData(300D, false, true, true)]
    [InlineData(30D, false, true, false)]
    [InlineData(90D, true, true, true)]
    public void TurnedShapesKeepTheirPlaceAndHaveAnAnchorOnItsSideInAPpt(double rotation, bool flipH, bool flipV, bool exchanged) {
        using PowerPointDocument deck = PowerPointDocument.Create();
        PowerPointAutoShape shape = deck.AddSlide(PowerPointSlideLayoutType.Blank).AddShape(OfficePresetShapeType.RightArrow,
            OfficeLength.Points(200D), OfficeLength.Points(100D), OfficeLength.Points(160D), OfficeLength.Points(40D));
        shape.Rotation = rotation;
        shape.HorizontalFlip = flipH;
        shape.VerticalFlip = flipV;
        Check(deck);

        // Turning a shape that has been loaded also turns its anchor.
        using PowerPointDocument loaded = PowerPointDocument.Load(new MemoryStream(Ppt(deck)));
        loaded.Slides[0].Shapes[0].Rotation = 0D;
        Assert.Equal((1600, 800, 2880, 1120), Anchor(Ppt(loaded)));
        loaded.Slides[0].Shapes[0].Rotation = rotation;
        Check(loaded);

        void Check(PowerPointDocument document) {
            byte[] bytes = Ppt(document);
            // The sides are exchanged around the same middle.
            Assert.Equal(exchanged ? (2080, 320, 2400, 1600) : (1600, 800, 2880, 1120), Anchor(bytes));
            using PowerPointDocument saved = PowerPointDocument.Load(new MemoryStream(bytes));
            PowerPointShape copy = Assert.Single(saved.Slides[0].Shapes);
            Assert.Equal((200D, 100D, 160D, 40D), (copy.Left.ToPoints(), copy.Top.ToPoints(), copy.Width.ToPoints(), copy.Height.ToPoints()));
            Assert.Equal((rotation, flipH, flipV), (copy.Rotation ?? 0D, copy.HorizontalFlip == true, copy.VerticalFlip == true));
        }

        static byte[] Ppt(PowerPointDocument document) => document.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });

        static (int Left, int Top, int Right, int Bottom) Anchor(byte[] bytes) {
            LegacyPptDocument document = LegacyPptDocument.Load(bytes);
            LegacyPptRecord anchor = LegacyPptRecordReader.ReadSingle(document.Package.PersistObjects[Assert.Single(document.Slides).PersistId].RecordBytes, 0, new LegacyPptImportOptions())
                .DescendantsAndSelf().First(static record => record.Type == 0xF010);
            return (anchor.ReadInt16(2), anchor.ReadInt16(0), anchor.ReadInt16(4), anchor.ReadInt16(6));
        }
    }

    [Fact]
    public void AShapeWithoutALineStatesThatInASavedPpt() {
        using PowerPointDocument deck = PowerPointDocument.Create();
        deck.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox("Label", OfficeLength.Points(50D), OfficeLength.Points(50D), OfficeLength.Points(300D), OfficeLength.Points(60D));
        byte[] bytes = deck.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
        LegacyPptShape saved = Assert.Single(Assert.Single(LegacyPptDocument.Load(new MemoryStream(bytes)).Slides).Shapes);
        Assert.Equal((false, false), (saved.Style.FillEnabled, saved.Style.LineEnabled));
    }

    [Theory]
    [InlineData(null, false, true)]
    [InlineData("body", true, true)]
    [InlineData("pic", false, false)]
    public void PlaceholdersUseTheirMasterStyleInASavedPpt(string? type, bool customPrompt, bool body) {
        using PowerPointDocument deck = PowerPointDocument.Load(Path.Combine(RepositoryTestPaths.Find(), "Assets",
            "PowerPointTemplates", "PowerPointWithTablesAndCharts.pptx"));
        // A content placeholder names its place in the layout and no type.
        PowerPointSlide slide = deck.Slides[1];
        PowerPointTextBox content = slide.TextBoxes.First(box => box.PlaceholderType == PowerPointPlaceholderType.Title);
        OfficeXmlNode placeholder = content.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "nvSpPr").Child(OfficeXmlNamespaces.PresentationML, "nvPr").Child(OfficeXmlNamespaces.PresentationML, "ph");
        placeholder.RemoveAttribute("type");
        if (type != null) placeholder.SetAttribute("type", type);
        if (customPrompt) placeholder.SetAttribute("hasCustomPrompt", "1");
        placeholder.SetAttribute("idx", "1");
        content.Text = "Content";
        byte[] bytes = deck.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt, LossPolicy = OfficeLossPolicy.Report });
        LegacyPptShape saved = LegacyPptDocument.Load(new MemoryStream(bytes)).Slides[1].Shapes.First(shape => shape.Text == "Content");
        Assert.Equal(body ? LegacyPptTextType.Body : LegacyPptTextType.Other, saved.TextBody.TextType);
    }

    [Fact]
    public void ThePictureOfAGradientLineDoesNotShowTheTextInASavedPpt() {
        Assert.Equal(Picture("Words"), Picture(string.Empty));

        static byte[] Picture(string text) {
            const int a = OfficeXmlNamespaces.DrawingML;
            using PowerPointDocument deck = PowerPointDocument.Create();
            PowerPointTextBox box = deck.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox(text, OfficeLength.Points(50D), OfficeLength.Points(50D), OfficeLength.Points(300D), OfficeLength.Points(60D));
            OfficeXmlNode line = box.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "spPr").AppendNew(a, "ln");
            line.SetAttribute("w", "76200");
            OfficeXmlNode stops = line.AppendNew(a, "gradFill").AppendNew(a, "gsLst");
            foreach ((string position, string color) in new[] { ("0", "FF0000"), ("100000", "0000FF") }) {
                OfficeXmlNode stop = stops.AppendNew(a, "gs");
                stop.SetAttribute("pos", position);
                stop.AppendNew(a, "srgbClr").SetAttribute("val", color);
            }
            box.OwnerPartRef.MarkEdited();
            using PowerPointDocument saved = SaveAsPpt(deck);
            return Assert.Single(saved.Slides[0].Shapes.OfType<PowerPointImage>()).ToBytes();
        }
    }

    [Fact]
    public void ADoubleLineInAGroupStaysDoubleInASavedPpt() {
        using PowerPointDocument deck = PowerPointDocument.Create();
        PowerPointSlide slide = deck.AddSlide(PowerPointSlideLayoutType.Blank);
        PowerPointShape box = AddBox(slide, 100D, 80D);
        box.StrokeColor = OfficeColor.Blue;
        box.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "spPr").Child(OfficeXmlNamespaces.DrawingML, "ln").SetAttribute("cmpd", "dbl");
        slide.GroupShapes(new[] { box, AddBox(slide, 300D, 80D) });
        LegacyPptShape group = Assert.Single(Assert.Single(LegacyPptDocument.Load(
            deck.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt, LossPolicy = OfficeLossPolicy.Report })).Slides).Shapes);
        Assert.Equal(1U, Assert.Single(group.Children[0].Style.Properties, static property => property.PropertyId == 0x01CD).Value);
    }

    [Fact]
    public void OutlinedLettersLieInFrontOfTheirTextInASavedPpt() {
        const int a = OfficeXmlNamespaces.DrawingML;
        using PowerPointDocument deck = PowerPointDocument.Create();
        PowerPointTextBox box = deck.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox("Letters", OfficeLength.Points(50D), OfficeLength.Points(50D),
            OfficeLength.Points(300D), OfficeLength.Points(60D));
        OfficeXmlNode run = box.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "txBody").Child(a, "p").Child(a, "r");
        run.RemoveChildren(a, "rPr");
        OfficeXmlNode properties = run.InsertBefore(run.CreateElement(a, "rPr"), run.FirstChild);
        OfficeXmlNode line = properties.AppendNew(a, "ln");
        line.SetAttribute("w", "25400");
        line.AppendNew(a, "solidFill").AppendNew(a, "srgbClr").SetAttribute("val", "FF0000");
        // A color that lets half of the white slide through.
        OfficeXmlNode color = properties.AppendNew(a, "solidFill").AppendNew(a, "srgbClr");
        color.SetAttribute("val", "000000");
        color.AppendNew(a, "alpha").SetAttribute("val", "50000");
        EmbedFont(deck, properties);
        deck.Slides[0].BackgroundColor = OfficeColor.White;
        using PowerPointDocument saved = SaveAsPpt(deck);
        Assert.Equal(new[] { typeof(PowerPointTextBox), typeof(PowerPointImage) }, saved.Slides[0].Shapes.Select(shape => shape.GetType()));
        Assert.Equal("#7F7F7F", Find(saved.Slides[0].CreateVisualSnapshot(), "Letters").Color?.ToString());

        // A background that shows something else itself is not the color behind the letters.
        deck.Slides[0].BackgroundColor = OfficeColor.FromRgba(255, 0, 0, 0);
        using PowerPointDocument clear = SaveAsPpt(deck);
        Assert.Equal("#000000", Find(clear.Slides[0].CreateVisualSnapshot(), "Letters").Color?.ToString());
    }

    [Fact]
    public void ThePictureOfGlowingLettersLeavesOutTheLineOfTheirBoxInASavedPpt() {
        const int a = OfficeXmlNamespaces.DrawingML;
        using PowerPointDocument deck = PowerPointDocument.Create();
        PowerPointTextBox box = deck.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox("Letters", OfficeLength.Points(50D), OfficeLength.Points(50D),
            OfficeLength.Points(300D), OfficeLength.Points(60D));
        box.StrokeColor = OfficeColor.Blue;
        box.StrokeWidth = OfficeLength.Points(4D);
        OfficeXmlNode run = box.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "txBody").Child(a, "p").Child(a, "r");
        run.RemoveChildren(a, "rPr");
        OfficeXmlNode properties = run.InsertBefore(run.CreateElement(a, "rPr"), run.FirstChild);
        OfficeXmlNode glow = properties.AppendNew(a, "effectLst").AppendNew(a, "glow");
        glow.SetAttribute("rad", "63500");
        glow.AppendNew(a, "srgbClr").SetAttribute("val", "FF0000");
        EmbedFont(deck, properties);

        using PowerPointDocument saved = SaveAsPpt(deck);

        OfficeRasterImage image = OfficeRasterImage.Load(Assert.Single(saved.Slides[0].Shapes.OfType<PowerPointImage>()).ToBytes())!;
        bool glows = false;
        for (int y = 0; y < image.Height; y++) {
            for (int x = 0; x < image.Width; x++) {
                OfficeColor pixel = image.GetPixel(x, y);
                Assert.False(pixel.A > 0 && pixel.B > pixel.R, $"The line is in the picture at {x}, {y}.");
                glows |= pixel is { A: > 0, R: > 200, G: < 100 };
            }
        }
        Assert.True(glows);
    }

    // The letters of the run get a font that is in the presentation, so their pictures do not depend on installed ones.
    private static void EmbedFont(PowerPointDocument deck, OfficeXmlNode properties) {
        string typeface = deck.EmbedFont(File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Fonts", "OfficeIMOBaselineSans-Regular.ttf"))).Typeface;
        properties.AppendNew(OfficeXmlNamespaces.DrawingML, "latin").SetAttribute("typeface", typeface);
        deck.Slides[0].PartRef.MarkEdited();
    }

    [Theory]
    [InlineData(true, "#800080")]
    [InlineData(false, "#00AA00")]
    public void LettersWithAGradientOrOnlyAnOutlineGetOneColorInASavedPpt(bool gradient, string expected) {
        const int a = OfficeXmlNamespaces.DrawingML;
        using PowerPointDocument deck = PowerPointDocument.Create();
        PowerPointTextBox box = deck.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox("Letters", OfficeLength.Points(50D), OfficeLength.Points(50D),
            OfficeLength.Points(300D), OfficeLength.Points(60D));
        OfficeXmlNode run = box.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "txBody").Child(a, "p").Child(a, "r");
        run.RemoveChildren(a, "rPr");
        OfficeXmlNode properties = run.InsertBefore(run.CreateElement(a, "rPr"), run.FirstChild);
        if (gradient) {
            OfficeXmlNode stops = properties.AppendNew(a, "gradFill").AppendNew(a, "gsLst");
            foreach ((string position, string color) in new[] { ("0", "FF0000"), ("100000", "0000FF") }) {
                OfficeXmlNode stop = stops.AppendNew(a, "gs");
                stop.SetAttribute("pos", position);
                stop.AppendNew(a, "srgbClr").SetAttribute("val", color);
            }
        } else {
            properties.AppendNew(a, "ln").AppendNew(a, "solidFill").AppendNew(a, "srgbClr").SetAttribute("val", "00AA00");
            properties.AppendNew(a, "noFill");
        }
        box.OwnerPartRef.MarkEdited();
        using PowerPointDocument saved = SaveAsPpt(deck);
        Assert.Equal(expected, Find(saved.Slides[0].CreateVisualSnapshot(), "Letters").Color?.ToString());
    }

    [Fact]
    public void PictureOfAGroupThatCannotBeReadIsLeftOutWhenSavedAsPpt() {
        using PowerPointDocument deck = PowerPointDocument.Create();
        PowerPointSlide slide = deck.AddSlide(PowerPointSlideLayoutType.Blank);
        PowerPointShape box = AddBox(slide, 100D, 80D);
        PowerPointImage picture = slide.AddImage(new OfficeRasterImage(4, 4, OfficeColor.Red).ToBytes(OfficeImageExportFormat.Png),
            OfficeLength.Points(200D), OfficeLength.Points(80D), OfficeLength.Points(50D), OfficeLength.Points(50D));
        picture.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "blipFill").Child(OfficeXmlNamespaces.DrawingML, "blip")
            .SetAttribute(OfficeXmlNamespaces.Relationships, "embed", "missing");
        slide.GroupShapes(new[] { box, picture });
        using PowerPointDocument binary = SaveAsPpt(deck);
        Assert.IsNotType<PowerPointImage>(Assert.Single(GroupOf(binary).Shapes));
    }

    [Theory]
    [InlineData("100000", 0D, 10D)]
    [InlineData("90%", 0D, 0D)]
    public void PictureStoredAsAFillKeepsItsLocksAndTurnedShadowWhenSavedAsPpt(string scale, double x, double y) {
        bool scaled = scale != "100000";
        using PowerPointDocument deck = PowerPointDocument.Create();
        PowerPointImage picture = deck.AddSlide(PowerPointSlideLayoutType.Blank).AddImage(new OfficeRasterImage(4, 4, OfficeColor.Red).ToBytes(OfficeImageExportFormat.Png),
            OfficeLength.Points(200D), OfficeLength.Points(80D), OfficeLength.Points(100D), OfficeLength.Points(100D));
        picture.Rotation = 90D;
        OfficeXmlNode properties = picture.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "spPr");
        properties.Child(OfficeXmlNamespaces.DrawingML, "prstGeom").SetAttribute("prst", "roundRect");
        // Ten points to the right before the picture is turned.
        OfficeXmlNode shadow = properties.AppendNew(OfficeXmlNamespaces.DrawingML, "effectLst").AppendNew(OfficeXmlNamespaces.DrawingML, "outerShdw");
        shadow.SetAttribute("dist", "127000");
        shadow.SetAttribute("sy", scale);
        shadow.SetAttribute("algn", "b");
        shadow.AppendNew(OfficeXmlNamespaces.DrawingML, "srgbClr").SetAttribute("val", "000000");
        OfficeXmlNode details = picture.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "nvPicPr").Child(OfficeXmlNamespaces.PresentationML, "cNvPicPr");
        details.RemoveChildren(OfficeXmlNamespaces.DrawingML, "picLocks");
        details.AppendNew(OfficeXmlNamespaces.DrawingML, "picLocks").SetAttribute("noMove", "1");
        picture.OwnerPartRef.MarkEdited();

        // A scaled shadow is a picture of its own below the shape.
        IReadOnlyList<LegacyPptShape> shapes = Assert.Single(LegacyPptDocument.Load(
            deck.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt, LossPolicy = OfficeLossPolicy.Report })).Slides).Shapes;
        Assert.Equal(scaled ? 2 : 1, shapes.Count);
        LegacyPptShape saved = shapes[shapes.Count - 1];
        Assert.NotNull(saved.FillPicture);
        Assert.True(OfficeArtShapeProtection.Decode(saved.Style.Properties).LockPosition);
        Assert.Equal(x, Points(0x0205), 0.1D);
        Assert.Equal(y, Points(0x0206), 0.1D);

        double Points(ushort id) => saved.Style.Properties.Where(property => property.PropertyId == id).Select(property => unchecked((int)property.Value) / 12700D).FirstOrDefault();
    }

    [Fact]
    public void GradientStopsWrittenAsPercentagesKeepTheirPlaceWhenSavedAsPpt() {
        using PowerPointDocument deck = PowerPointDocument.Create();
        PowerPointShape box = AddBox(deck.AddSlide(PowerPointSlideLayoutType.Blank), 0D, 0D);
        // Over the whole slide, so that the images compare the gradient.
        box.Width = OfficeLength.Points(960D);
        box.Height = OfficeLength.Points(540D);
        OfficeXmlNode properties = box.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "spPr");
        properties.RemoveChildren(OfficeXmlNamespaces.DrawingML, "solidFill");
        OfficeXmlNode gradient = properties.CreateElement(OfficeXmlNamespaces.DrawingML, "gradFill");
        properties.Child(OfficeXmlNamespaces.DrawingML, "prstGeom").InsertAfterSelf(gradient);
        OfficeXmlNode stops = gradient.AppendNew(OfficeXmlNamespaces.DrawingML, "gsLst");
        foreach ((string position, string color) in new[] { ("0%", "FF0000"), ("75%", "00FF00"), ("100%", "0000FF") }) {
            OfficeXmlNode stop = stops.AppendNew(OfficeXmlNamespaces.DrawingML, "gs");
            stop.SetAttribute("pos", position);
            stop.AppendNew(OfficeXmlNamespaces.DrawingML, "srgbClr").SetAttribute("val", color);
        }
        gradient.AppendNew(OfficeXmlNamespaces.DrawingML, "lin").SetAttribute("ang", "0");
        box.OwnerPartRef.MarkEdited();
        using PowerPointDocument binary = SaveAsPpt(deck);
        Assert.Equal(new[] { "0", "75000", "100000" }, Assert.Single(binary.Slides[0].Shapes).XmlElement
            .Child(OfficeXmlNamespaces.PresentationML, "spPr").Child(OfficeXmlNamespaces.DrawingML, "gradFill")
            .Child(OfficeXmlNamespaces.DrawingML, "gsLst").Children().ToList().Select(stop => stop.Attribute("pos")));
        Assert.True(ShareOfChangedBlocks(deck.ToImages(new PowerPointImageExportOptions())[0].Bytes, binary.ToImages(new PowerPointImageExportOptions())[0].Bytes) < 0.01D);
    }

    // The share of blocks of 4 by 4 pixels whose average color differs clearly, so that moved edges count little.
    private static double ShareOfChangedBlocks(byte[] expected, byte[] actual) {
        OfficeRasterImage first = OfficeRasterImage.Load(expected)!, second = OfficeRasterImage.Load(actual)!;
        Assert.Equal((first.Width, first.Height), (second.Width, second.Height));
        int changed = 0, total = 0;
        for (int top = 0; top + 4 <= first.Height; top += 4) {
            for (int left = 0; left + 4 <= first.Width; left += 4) {
                int red = 0, green = 0, blue = 0;
                for (int index = 0; index < 16; index++) {
                    OfficeColor a = first.GetPixel(left + index % 4, top + index / 4), b = second.GetPixel(left + index % 4, top + index / 4);
                    red += a.R - b.R;
                    green += a.G - b.G;
                    blue += a.B - b.B;
                }
                total++;
                if (Math.Max(Math.Abs(red), Math.Max(Math.Abs(green), Math.Abs(blue))) > 16 * 24) changed++;
            }
        }
        return changed / (double)total;
    }

    [Fact]
    public void TranslucentStyleTextColorIsWrittenOpaqueWhenLossIsAccepted() {
        using PowerPointDocument deck = PowerPointDocument.Load(Asset("SlideAppearance", "slide-appearance.pptx"));
        PowerPointShape shape = deck.Slides[17].Shapes[1];
        OfficeXmlNode color = shape.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "style")
            .Child(OfficeXmlNamespaces.DrawingML, "fontRef").FirstChild;
        color.AppendNew(OfficeXmlNamespaces.DrawingML, "alpha").SetInt32Attribute("val", 50000);
        shape.OwnerPartRef.MarkEdited();
        using PowerPointDocument binary = SaveAsPpt(deck);
        Assert.Equal("#FFFFFF", Find(binary.Slides[17].CreateVisualSnapshot(), "Style").Color?.ToString());
    }

    [Fact]
    public void DarkBackgroundsAndNewerChartsKeepTheirLookWhenSavedAsPpt() {
        using PowerPointDocument dark = PowerPointDocument.Load(Asset("Charts", "DarkMaster", "dark-master.pptx"));
        using PowerPointDocument binary = SaveAsPpt(dark);
        // The master maps its background to the dark color of the theme.
        Assert.Equal("203864", binary.MasterPartRef(0).Root.Child(OfficeXmlNamespaces.PresentationML, "cSld")
            .Child(OfficeXmlNamespaces.PresentationML, "bg").Child(OfficeXmlNamespaces.PresentationML, "bgPr")
            .Child(OfficeXmlNamespaces.DrawingML, "solidFill").Child(OfficeXmlNamespaces.DrawingML, "srgbClr").Attribute("val"));
        AssertSameSpan(dark.Slides[5], binary.Slides[5], "Line");

        using PowerPointDocument waterfall = PowerPointDocument.Load(Asset("Charts", "Waterfall", "waterfall.pptx"));
        using PowerPointDocument pictures = SaveAsPpt(waterfall);
        Assert.All(pictures.Slides, slide => Assert.Single(slide.Shapes.OfType<PowerPointImage>()));
    }

    [Fact]
    public void TextWithoutASizeIsDrawnInTheDefaultSizeAndNotInThatOfItsNeighbour() {
        using PowerPointDocument deck = PowerPointDocument.Create();
        PowerPointTextBox box = deck.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox("Large ", OfficeLength.Points(20D),
            OfficeLength.Points(20D), OfficeLength.Points(400D), OfficeLength.Points(60D));
        box.Paragraphs[0].Runs[0].FontSize = OfficeLength.Points(30D);
        box.Paragraphs[0].Runs[0].Bold = true;
        box.Paragraphs[0].AddText("plain");
        PowerPointTextSpanInfo plain = Find(deck.Slides[0].CreateVisualSnapshot(), "plain");
        Assert.Equal((18D, false), (plain.FontSize, plain.Bold));
    }

    [Fact]
    public void TitleWithoutAPlaceInTheLayoutKeepsTheTitleStyleWhenSavedAsPpt() {
        using PowerPointDocument deck = PowerPointDocument.Load(
            Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "IWorkCorpus",
                "native-exports", "keynote-simple-v15.4.pptx"));
        using PowerPointDocument binary = SaveAsPpt(deck);
        // The titles are left aligned and other text of the master is centered.
        AssertSameSpan(deck.Slides[1], binary.Slides[1], "second slide");
    }

    private static PowerPointDocument SaveAsPpt(PowerPointDocument deck) => PowerPointDocument.Load(new MemoryStream(
        deck.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt, LossPolicy = OfficeLossPolicy.Report })));

    private static PowerPointTextSpanInfo AssertSameSpan(PowerPointSlide expected, PowerPointSlide actual, string text) {
        PowerPointTextSpanInfo source = Find(expected.CreateVisualSnapshot(), text), saved = Find(actual.CreateVisualSnapshot(), text);
        Assert.Equal(source.X, saved.X, 1D);
        Assert.Equal(source.Y, saved.Y, 1D);
        Assert.Equal((source.FontSize, source.BaseFont, source.Color), (saved.FontSize, saved.BaseFont, saved.Color));
        return saved;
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
        AddListLevel(box.XmlElement, 412345, -228600);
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
    [InlineData(800, -6, 1588)]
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

    [Fact]
    public void MasterLevelsKeepTheirOwnFormattingWhenSavedAsPpt() {
        const int a = OfficeXmlNamespaces.DrawingML;
        using PowerPointDocument created = PowerPointDocument.Create();
        PowerPointTextBox body = AddBody(created.AddSlide(PowerPointSlideLayoutType.Text), "Level1");
        body.AddParagraph("Level2").Level = 1;
        body.AddParagraph("Level3").Level = 2;
        // Level two does not exist and level three leaves out what level one sets.
        PowerPointPartRef master = created.PresentationPartRef.RelatedPart(PowerPointPartRef.SlideMasterRelationshipType);
        OfficeXmlNode style = master.Root.Child(OfficeXmlNamespaces.PresentationML, "txStyles")
            .Child(OfficeXmlNamespaces.PresentationML, "bodyStyle");
        foreach (OfficeXmlNode level in style.Children().ToList()) level.Remove();
        OfficeXmlNode first = style.Append(style.CreateElement(a, "lvl1pPr"));
        first.SetInt32Attribute("marL", 342900);
        first.SetInt32Attribute("indent", -342900);
        first.Append(first.CreateElement(a, "buChar")).SetAttribute("char", "*");
        OfficeXmlNode run = first.Append(first.CreateElement(a, "defRPr"));
        run.SetInt32Attribute("sz", 3200);
        run.SetInt32Attribute("b", 1);
        run.Append(run.CreateElement(a, "solidFill")).Append(run.CreateElement(a, "srgbClr")).SetAttribute("val", "C00000");
        run = style.Append(style.CreateElement(a, "lvl3pPr")).Append(style.CreateElement(a, "defRPr"));
        run.SetInt32Attribute("i", 1);
        master.MarkEdited();
        // The color and size of level three come from the defaults that the presentation gives to all levels.
        OfficeXmlNode defaults = created.PresentationPartRef.Root.Child(OfficeXmlNamespaces.PresentationML, "defaultTextStyle");
        foreach (OfficeXmlNode level in defaults.Children().ToList()) level.Remove();
        run = defaults.Append(defaults.CreateElement(a, "defPPr")).Append(defaults.CreateElement(a, "defRPr"));
        run.SetInt32Attribute("sz", 2400);
        run.Append(defaults.CreateElement(a, "solidFill")).Append(defaults.CreateElement(a, "srgbClr")).SetAttribute("val", "0000C0");
        created.PresentationPartRef.MarkEdited();

        (string, double, double, bool, bool, OfficeColor?)[] before = Describe(created);
        Assert.Equal(new[] { true, false, false }, before.Where(span => span.Item1.StartsWith("Level", StringComparison.Ordinal))
            .Select(span => span.Item4));
        (_, _, double size, _, _, OfficeColor? color) = before.Single(span => span.Item1 == "Level3");
        Assert.Equal((24D, OfficeColor.Parse("#0000C0")), (size, color));
        using PowerPointDocument reopened = PowerPointDocument.Load(new MemoryStream(
            created.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt })));
        Assert.Equal(before, Describe(reopened));

        static (string, double, double, bool, bool, OfficeColor?)[] Describe(PowerPointDocument deck) =>
            deck.Slides[0].CreateVisualSnapshot().TextSpans.Select(span => (span.Text, Math.Round(span.X, 1),
                Math.Round(span.FontSize, 1), span.Bold, span.Italic, span.Color)).ToArray();
    }

    [Fact]
    public void MarginOfTheLayoutSurvivesWhenOnlyTheFirstLineIsSet() {
        using PowerPointDocument created = PowerPointDocument.Create();
        PowerPointSlide slide = created.AddSlide(PowerPointSlideLayoutType.Text);
        PowerPointTextBox body = AddBody(slide, "Text");
        body.Paragraphs[0].FirstLineIndent = OfficeLength.Points(0D);
        PowerPointPartRef layout = slide.PartRef.RelatedPart(PowerPointPartRef.SlideLayoutRelationshipType);
        const int p = OfficeXmlNamespaces.PresentationML;
        OfficeXmlNode placeholder = layout.Root.Child(p, "cSld").Child(p, "spTree").Children(p, "sp").ToList()
            .Single(shape => shape.Child(p, "nvSpPr").Child(p, "nvPr").Child(p, "ph").Attribute("idx") == "1");
        AddListLevel(placeholder, 45 * 12700, 0);
        layout.MarkEdited();

        using PowerPointDocument reopened = PowerPointDocument.Load(new MemoryStream(
            created.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt })));
        PowerPointParagraph paragraph = Assert.Single(reopened.Slides[0].TextBoxes.Single(box => box.Text == "Text").Paragraphs);
        Assert.Equal((45D, 0D), (paragraph.IndentStart!.Value.ToPoints(), paragraph.FirstLineIndent!.Value.ToPoints()));
    }

    [Fact]
    public void SmartArtMadeByPowerPointIsAPictureInASavedPpt() {
        using PowerPointDocument deck = PowerPointDocument.Load(Path.Combine(RepositoryTestPaths.Find(), "Assets", "PowerPointTemplates",
            "PowerPointAdvancedRoadmap.pptx"));
        int index = deck.Slides.ToList().FindIndex(slide => slide.Shapes.OfType<PowerPointSmartArt>().Any());
        PowerPointSmartArt diagram = deck.Slides[index].Shapes.OfType<PowerPointSmartArt>().Single();

        using PowerPointDocument saved = SaveAsPpt(deck);
        PowerPointImage picture = saved.Slides[index].Shapes.OfType<PowerPointImage>().Single(image =>
            Math.Abs(image.Left.ToPoints() - diagram.Left.ToPoints()) < 0.2D && Math.Abs(image.Width.ToPoints() - diagram.Width.ToPoints()) < 0.2D);
        OfficeRasterImage image = OfficeRasterImage.Load(picture.GetImageBytes(part => part.ReadBytes(int.MaxValue)))!;
        OfficeColor box = OfficeColor.Parse("156082");
        Assert.Contains(Enumerable.Range(0, image.Width), x => image.GetPixel(x, image.Height / 2) == box);
    }

    [Fact]
    public void TurnedSmartArtIsTurnedOnceInASavedPpt() {
        string path = Path.Combine(RepositoryTestPaths.Find(), "Assets", "PowerPointTemplates", "PowerPointAdvancedRoadmap.pptx");
        using PowerPointDocument deck = PowerPointDocument.Load(path);
        int index = deck.Slides.ToList().FindIndex(slide => slide.Shapes.OfType<PowerPointSmartArt>().Any());
        using PowerPointDocument upright = SaveAsPpt(deck);
        PowerPointSmartArt diagram = deck.Slides[index].Shapes.OfType<PowerPointSmartArt>().Single();
        OfficeXmlNode frame = diagram.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "xfrm");
        frame.SetInt32Attribute("rot", 30 * 60000);
        frame.SetInt32Attribute("flipH", 1);
        diagram.OwnerPartRef.MarkEdited();

        using PowerPointDocument turned = SaveAsPpt(deck);
        PowerPointImage expected = DiagramOf(upright), actual = DiagramOf(turned);
        Assert.Equal(expected.GetImageBytes(part => part.ReadBytes(int.MaxValue)), actual.GetImageBytes(part => part.ReadBytes(int.MaxValue)));
        Assert.Equal((30D, true), (actual.Rotation, actual.HorizontalFlip == true));

        // It is the widest picture of the slide.
        PowerPointImage DiagramOf(PowerPointDocument saved) => saved.Slides[index].Shapes.OfType<PowerPointImage>()
            .Single(image => Math.Abs(image.Width.ToPoints() - diagram.Width.ToPoints()) < 0.2D);
    }

    [Fact]
    public void PictureWithAGlowAndAShadowCastsOneShadowInASavedPpt() {
        using PowerPointDocument deck = PowerPointDocument.Create();
        PowerPointImage picture = deck.AddSlide(PowerPointSlideLayoutType.Blank).AddImage(new OfficeRasterImage(4, 4, OfficeColor.Red).ToBytes(OfficeImageExportFormat.Png),
            OfficeLength.Points(200D), OfficeLength.Points(80D), OfficeLength.Points(100D), OfficeLength.Points(100D));
        picture.Glow(OfficeColor.Blue, OfficeLength.Points(5D), 1D);
        OfficeXmlNode shadow = picture.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "spPr").Child(OfficeXmlNamespaces.DrawingML, "effectLst")
            .AppendNew(OfficeXmlNamespaces.DrawingML, "outerShdw");
        shadow.SetAttribute("dist", "127000");
        shadow.AppendNew(OfficeXmlNamespaces.DrawingML, "srgbClr").SetAttribute("val", "000000");
        picture.OwnerPartRef.MarkEdited();

        using PowerPointDocument saved = SaveAsPpt(deck);
        PowerPointShape[] shapes = saved.Slides[0].Shapes.ToArray();
        Assert.Equal(2, shapes.Length);
        Assert.All(shapes, shape => Assert.Empty(shape.XmlElement.Descendants(OfficeXmlNamespaces.DrawingML, "outerShdw")));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ShrunkTextKeepsItsSizeInASavedPpt(bool storedInLayout) {
        using PowerPointDocument deck = PowerPointDocument.Create();
        PowerPointSlide slide = deck.AddSlide(PowerPointSlideLayoutType.Text);
        PowerPointTextBox body = storedInLayout ? AddBody(slide, "First line") : slide.AddTextBox("First line",
            OfficeLength.Points(50D), OfficeLength.Points(100D), OfficeLength.Points(500D), OfficeLength.Points(300D));
        for (int line = 0; line < 19; line++) body.AddParagraph("Another line");
        if (storedInLayout) {
            const int p = OfficeXmlNamespaces.PresentationML, a = OfficeXmlNamespaces.DrawingML;
            PowerPointPartRef layout = slide.PartRef.RelatedPart(PowerPointPartRef.SlideLayoutRelationshipType);
            OfficeXmlNode settings = layout.Root.Child(p, "cSld").Child(p, "spTree").Children(p, "sp").ToList()
                .Single(shape => shape.Child(p, "nvSpPr").Child(p, "nvPr").Child(p, "ph").Attribute("idx") == "1").Child(p, "txBody").Child(a, "bodyPr");
            foreach (OfficeXmlNode child in settings.Children().ToList()) child.Remove();
            settings.Append(settings.CreateElement(a, "normAutofit")).SetInt32Attribute("fontScale", 50000);
            layout.MarkEdited();
            foreach (OfficeXmlNode child in body.XmlElement.Child(p, "txBody").Child(a, "bodyPr").Children().ToList()) child.Remove();
        } else {
            body.TextAutoFit = PowerPointTextAutoFit.Normal;
        }

        double shown = Find(deck.Slides[0].CreateVisualSnapshot(), "First line").FontSize;
        Assert.InRange(shown, 5D, 20D);
        using PowerPointDocument saved = SaveAsPpt(deck);
        Assert.Equal(shown, Find(saved.Slides[0].CreateVisualSnapshot(), "First line").FontSize, 0.51D);
    }

    [Fact]
    public void TextThatNoSizeMakesFitKeepsItsSizeInASavedPpt() {
        using PowerPointDocument deck = PowerPointDocument.Create();
        // The lines of this layout are a fixed number of points apart.
        PowerPointTextBox body = AddBody(deck.AddSlide(PowerPointSlideLayoutType.Text), "First line");
        for (int line = 0; line < 19; line++) body.AddParagraph("Another line");
        body.TextAutoFit = PowerPointTextAutoFit.Normal;

        using PowerPointDocument saved = SaveAsPpt(deck);
        Assert.Equal(18D, Find(saved.Slides[0].CreateVisualSnapshot(), "First line").FontSize);
    }

    [Theory]
    [InlineData(1L)]
    [InlineData(2L)]
    public void GlowIsAPictureBelowItsShapeInASavedPpt(long shrink) {
        using PowerPointDocument deck = PowerPointDocument.Create();
        PowerPointSlide slide = deck.AddSlide(PowerPointSlideLayoutType.Blank);
        PowerPointShape glowing = AddBox(slide, 100D, 80D);
        glowing.FillColor = OfficeColor.Blue;
        glowing.Glow(OfficeColor.Red, OfficeLength.Points(12D), 1D);
        PowerPointGroupShape group = slide.GroupShapes(new[] { glowing, AddBox(slide, 300D, 160D) });
        // A group can show its shapes and their glow smaller than they were drawn.
        const int a = OfficeXmlNamespaces.DrawingML;
        OfficeXmlNode transform = group.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "grpSpPr").Child(a, "xfrm");
        foreach (string name in new[] { "off", "ext" })
            foreach (string part in name == "off" ? new[] { "x", "y" } : new[] { "cx", "cy" })
                transform.Child(a, name).SetAttribute(part, (long.Parse(transform.Child(a, name).Attribute(part)!) / shrink).ToString());

        using PowerPointDocument saved = SaveAsPpt(deck);
        OfficeRasterImage before = Draw(deck), after = Draw(saved);
        double scale = before.Width / deck.Slides[0].CreateVisualSnapshot().Width;
        int left = (int)(100D / shrink * scale), middle = (int)(100D / shrink * scale);
        Assert.True(before.GetPixel(left - 4, middle).G < 200);
        for (int x = Math.Max(0, left - 30); x < left + 20; x++) {
            OfficeColor expected = before.GetPixel(x, middle), actual = after.GetPixel(x, middle);
            Assert.InRange(actual.G - expected.G, -40, 40);
        }

        static OfficeRasterImage Draw(PowerPointDocument document) =>
            OfficeRasterImage.Load(document.Slides[0].ToImage().Bytes)!;
    }

    [Fact]
    public void GlowOfAGroupWithAnAnimatedShapeIsLeftOutOfASavedPpt() {
        using PowerPointDocument deck = PowerPointDocument.Create();
        PowerPointSlide slide = deck.AddSlide(PowerPointSlideLayoutType.Blank);
        PowerPointShape animated = AddBox(slide, 100D, 80D);
        animated.FillColor = OfficeColor.Blue;
        PowerPointGroupShape group = slide.GroupShapes(new[] { animated, AddBox(slide, 300D, 160D) });
        OfficeXmlNode glow = group.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "grpSpPr").AppendNew(OfficeXmlNamespaces.DrawingML, "effectLst")
            .AppendNew(OfficeXmlNamespaces.DrawingML, "glow");
        glow.SetAttribute("rad", "152400");
        glow.AppendNew(OfficeXmlNamespaces.DrawingML, "srgbClr").SetAttribute("val", "FF0000");
        group.OwnerPartRef.MarkEdited();
        using (PowerPointDocument still = SaveAsPpt(deck)) Assert.Single(still.Slides[0].Shapes.OfType<PowerPointImage>());

        slide.AddRotationAnimation(slide.GetGroupChildren(group)[0], 90D);
        using PowerPointDocument saved = SaveAsPpt(deck);
        Assert.Empty(saved.Slides[0].Shapes.OfType<PowerPointImage>());
    }

    [Fact]
    public void GlowOfAnAnimatedShapeIsLeftOutOfASavedPpt() {
        using PowerPointDocument deck = PowerPointDocument.Create();
        PowerPointSlide slide = deck.AddSlide(PowerPointSlideLayoutType.Blank);
        PowerPointShape glowing = AddBox(slide, 100D, 80D);
        glowing.FillColor = OfficeColor.Blue;
        glowing.Glow(OfficeColor.Red, OfficeLength.Points(12D), 1D);
        using (PowerPointDocument still = SaveAsPpt(deck)) Assert.Single(still.Slides[0].Shapes.OfType<PowerPointImage>());
        slide.AddRotationAnimation(glowing, 90D);

        using PowerPointDocument saved = SaveAsPpt(deck);
        Assert.Empty(saved.Slides[0].Shapes.OfType<PowerPointImage>());
    }

    [Fact]
    public void SoftEdgesAndInnerShadowsFillTheShapeInASavedPpt() {
        using PowerPointDocument deck = PowerPointDocument.Create();
        PowerPointShape soft = AddBox(deck.AddSlide(PowerPointSlideLayoutType.Blank), 100D, 80D);
        soft.FillColor = OfficeColor.Blue;
        soft.SoftEdges(OfficeLength.Points(8D));

        using PowerPointDocument saved = SaveAsPpt(deck);
        PowerPointShape shape = Assert.Single(saved.Slides[0].Shapes);
        OfficeXmlNode properties = shape.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "spPr");
        Assert.False(properties.Child(OfficeXmlNamespaces.DrawingML, "blipFill").IsNone);
        Assert.False(properties.Child(OfficeXmlNamespaces.DrawingML, "ln").Child(OfficeXmlNamespaces.DrawingML, "noFill").IsNone);

        // With an inner shadow alone the shape draws its own line, so a see-through line is not in the picture as well.
        soft.ClearSoftEdges();
        const int a = OfficeXmlNamespaces.DrawingML;
        properties = soft.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "spPr");
        if (properties.Child(a, "ln") is { IsNone: false } old) old.Remove();
        if (properties.Child(a, "effectLst") is { IsNone: false } effects) effects.Remove();
        OfficeXmlNode line = properties.AppendNew(a, "ln");
        line.SetAttribute("w", "152400");
        OfficeXmlNode color = line.AppendNew(a, "solidFill").AppendNew(a, "srgbClr");
        color.SetAttribute("val", "FF0000");
        color.AppendNew(a, "alpha").SetAttribute("val", "50000");
        OfficeXmlNode shadow = properties.AppendNew(a, "effectLst").AppendNew(a, "innerShdw");
        shadow.SetAttribute("blurRad", "12700");
        shadow.AppendNew(a, "srgbClr").SetAttribute("val", "000000");
        soft.OwnerPartRef.MarkEdited();
        using PowerPointDocument lined = SaveAsPpt(deck);
        Assert.False(Assert.Single(lined.Slides[0].Shapes).XmlElement.Child(OfficeXmlNamespaces.PresentationML, "spPr").Child(a, "blipFill").IsNone);
        // The inner half of the line, three points inside the left edge of the shape, a third of the way down.
        OfficeRasterImage before = Draw(deck), after = Draw(lined);
        double scale = before.Width / deck.SlideSize.Width.ToPoints();
        int x = (int)((soft.Left.ToPoints() + 3D) * scale), y = (int)((soft.Top.ToPoints() + soft.Height.ToPoints() / 3D) * scale);
        Assert.InRange(before.GetPixel(x, y).B, 90, 160);
        Assert.InRange(after.GetPixel(x, y).B - before.GetPixel(x, y).B, -12, 12);

        // The shadow of a filled shape starts at the outer side of its line as well.
        shadow.SetAttribute("blurRad", "0");
        shadow.SetAttribute("dist", "254000");
        color.Child(a, "alpha").Remove();
        soft.OwnerPartRef.MarkEdited();
        using (PowerPointDocument sharp = SaveAsPpt(deck)) {
            (before, after) = (Draw(deck), Draw(sharp));
            int inside = (int)((soft.Left.ToPoints() + 43D) * scale);
            Assert.InRange(before.GetPixel(inside, y).B, 250, 255);
            Assert.InRange(after.GetPixel(inside, y).B, 240, 255);
        }

        // Without a fill only the line throws the shadow. It is kept below the line the shape draws itself.
        OfficeXmlNode fill = properties.Child(a, "solidFill");
        properties.InsertBefore(properties.CreateElement(a, "noFill"), fill);
        fill.Remove();
        soft.OwnerPartRef.MarkEdited();
        using PowerPointDocument empty = SaveAsPpt(deck);
        Assert.False(Assert.Single(empty.Slides[0].Shapes).XmlElement.Child(OfficeXmlNamespaces.PresentationML, "spPr").Child(a, "blipFill").IsNone);

        static OfficeRasterImage Draw(PowerPointDocument document) => OfficeRasterImage.Load(document.Slides[0].ToImage().Bytes)!;
    }

    private static PowerPointTextBox AddBody(PowerPointSlide slide, string text) {
        PowerPointTextBox body = slide.AddTextBox(text, OfficeLength.Points(50D), OfficeLength.Points(100D),
            OfficeLength.Points(500D), OfficeLength.Points(300D));
        body.PlaceholderType = PowerPointPlaceholderType.Body;
        body.PlaceholderIndex = 1;
        return body;
    }

    private static void AddListLevel(OfficeXmlNode shape, int margin, int indent) {
        const int a = OfficeXmlNamespaces.DrawingML;
        OfficeXmlNode body = shape.Child(OfficeXmlNamespaces.PresentationML, "txBody");
        OfficeXmlNode listStyle = body.Child(a, "lstStyle");
        if (listStyle.IsNone) listStyle = body.InsertBefore(body.CreateElement(a, "lstStyle"), body.Child(a, "p"));
        OfficeXmlNode level = listStyle.Child(a, "lvl1pPr");
        if (level.IsNone) level = listStyle.Append(body.CreateElement(a, "lvl1pPr"));
        level.SetInt32Attribute("marL", margin);
        level.SetInt32Attribute("indent", indent);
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

using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Pins SmartArt rendering from the drawing PowerPoint caches with each diagram.</summary>
public sealed class PowerPointSmartArtCachedDrawingTests {
    private static string RoadmapPath => System.IO.Path.Combine(RepositoryTestPaths.Find(), "Assets", "PowerPointTemplates",
        "PowerPointAdvancedRoadmap.pptx");

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CopyingASlidePreservesItsCachedSmartArtDrawing(bool samePresentation) {
        using var original = PowerPointDocument.Load(RoadmapPath);
        int index = original.Slides.ToList().FindIndex(slide => slide.Shapes.OfType<PowerPointSmartArt>().Any());
        using var destination = PowerPointDocument.Create();
        PowerPointDocument target = samePresentation ? original : destination;

        PowerPointSlide copied = samePresentation ? target.DuplicateSlide(index) : target.ImportSlide(original, index);
        int copiedIndex = target.Slides.ToList().IndexOf(copied);

        using var reopened = PowerPointDocument.Load(new MemoryStream(target.ToBytes(), writable: false));
        PowerPointSlide slide = reopened.Slides[copiedIndex];
        var originalDrawing = original.Slides[index].PartRef.RelatedPart(PowerPointSmartArt.DiagramDrawingRelationshipType);
        var copiedDrawing = slide.PartRef.RelatedPart(PowerPointSmartArt.DiagramDrawingRelationshipType);
        Assert.NotEqual(originalDrawing.Name, copiedDrawing.Name);
        Assert.Equal(samePresentation ? "/ppt/diagrams/drawing2.xml" : "/ppt/diagrams/drawing.xml", copiedDrawing.Name);
        PowerPointSmartArt diagram = Assert.Single(slide.Shapes.OfType<PowerPointSmartArt>());
        Assert.True(diagram.TryCreateCachedDrawing(out PowerPointGroupShape drawing, out string? reason), reason);
        Assert.Equal(new[] { "Discover", "Represent", "Round-trip", "Validate" },
            slide.GetGroupChildren(drawing).OfType<PowerPointTextBox>()
                .Select(text => text.Text.Trim()).Where(text => text.Length > 0));
    }

    [Fact]
    public void SmartArtDrawsTheShapesOfficeCached() {
        using PowerPointDocument presentation = PowerPointDocument.Load(RoadmapPath);
        int slideIndex = presentation.Slides.ToList().FindIndex(item => item.Shapes.OfType<PowerPointSmartArt>().Any());
        PowerPointSlide slide = presentation.Slides[slideIndex];
        PowerPointSmartArt smartArt = slide.Shapes.OfType<PowerPointSmartArt>().Single();

        Assert.True(smartArt.TryCreateCachedDrawing(out PowerPointGroupShape group, out string? reason), reason);
        PowerPointShape[] shapes = slide.GetGroupChildren(group).ToArray();
        OfficeColor[] fills = shapes.Select(shape => shape.FillColor).Where(color => color.HasValue).Select(color => color!.Value).ToArray();
        Assert.Equal(4, fills.Count(color => color == OfficeColor.Parse("156082")));
        Assert.Equal(3, shapes.Count(shape => shape is PowerPointAutoShape { ShapeType: OfficePresetShapeType.RightArrow }));
        Assert.Equal(new[] { "Discover", "Represent", "Round-trip", "Validate" },
            shapes.OfType<PowerPointTextBox>().Select(text => text.Text.Trim()).Where(text => text.Length > 0).ToArray());
        Assert.Equal(smartArt.Left.ToPoints(), group.Left.ToPoints(), 3);
        Assert.Equal(smartArt.Width.ToPoints(), group.Width.ToPoints(), 3);

        PdfDocumentConversionResult result = presentation.ConvertToPdfWithEvidence();
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "unsupported-smartart");
        Assert.Contains("Validate", PdfDocument.Load(new System.IO.MemoryStream(result.ToBytes())).Pages[slideIndex].ExtractText(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CachedSmartArtRejectsExpandedCacheBeforeMaterialization(bool oversizedXml) {
        using PowerPointDocument presentation = PowerPointDocument.Load(RoadmapPath);
        PowerPointSlide slide = presentation.Slides.Single(item => item.Shapes.OfType<PowerPointSmartArt>().Any());
        PowerPointSmartArt smartArt = slide.Shapes.OfType<PowerPointSmartArt>().Single();
        var part = slide.PartRef.RelatedPart(PowerPointSmartArt.DiagramDrawingRelationshipType);
        Assert.False(part.IsNone);
        using var buffer = new MemoryStream();
        using (var writer = new StreamWriter(buffer, System.Text.Encoding.UTF8, bufferSize: 1024, leaveOpen: true)) {
            writer.Write("<drawing><spTree>");
            if (oversizedXml) writer.Write(new string('A', checked((int)PowerPointSmartArt.MaximumCachedDrawingCharacters + 1)));
            else for (int index = 0; index <= 4096; index++) writer.Write("<sp/>");
            writer.Write("</spTree></drawing>");
        }
        part.ReplaceBytes(buffer.ToArray());
        Assert.True(smartArt.TryCreateCachedDrawing(out _, out string? layoutReason), layoutReason);

        UseUnknownAlgorithm(smartArt);
        Assert.False(smartArt.TryCreateCachedDrawing(out _, out string? reason));
        Assert.Contains("'later'", reason, StringComparison.Ordinal);
        Assert.Contains(oversizedXml ? "XML admission limits" : "supported shape count", reason, StringComparison.Ordinal);
    }

    [Fact]
    public void EditedSmartArtRefreshesItsProducerDrawing() {
        using PowerPointDocument presentation = PowerPointDocument.Load(RoadmapPath);
        PowerPointSmartArt smartArt = presentation.Slides.SelectMany(slide => slide.Shapes).OfType<PowerPointSmartArt>().Single();
        Assert.True(smartArt.TryCreateCachedDrawing(out _, out string? current), current);

        smartArt.NodeTexts[0] = "Explore";
        Assert.True(smartArt.TryCreateCachedDrawing(out _, out string? reason), reason);
        PdfDocumentConversionResult result = presentation.ConvertToPdfWithEvidence();
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "unsupported-smartart");
        Assert.Contains("Explore", PdfDocument.Load(new System.IO.MemoryStream(result.ToBytes())).ExtractText(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void EditedSmartArtKeepsWhitespaceAndNodePositionsAfterReopen(bool swap, bool embeddedFont) {
        using var original = PowerPointDocument.Load(RoadmapPath);
        PowerPointSlide originalSlide = original.Slides.Single(item => item.Shapes.OfType<PowerPointSmartArt>().Any());
        PowerPointSmartArt smartArt = originalSlide.Shapes.OfType<PowerPointSmartArt>().Single();
        Assert.True(smartArt.TryCreateCachedDrawing(out PowerPointGroupShape originalGroup, out string? current), current);
        var originalLabels = originalSlide.GetGroupChildren(originalGroup).OfType<PowerPointTextBox>()
            .Where(item => !string.IsNullOrWhiteSpace(item.Text)).OrderBy(item => item.Left.ToPoints()).ToArray();
        string[] modelIds = [];
        PowerPointPackageFixture.InspectSlide(originalSlide, part => modelIds = ReadSmartArtModelIds(part));
        string[] expected = { swap ? "Represent" : "Dis cover", swap ? "Discover" : "Represent", "Round-trip", "Validate" };
        smartArt.NodeTexts[0] = expected[0];
        if (swap) smartArt.NodeTexts[1] = expected[1];
        using var stream = new MemoryStream();
        original.Save(stream);
        stream.Position = 0;
        using var reopened = PowerPointDocument.Load(stream);
        PowerPointSlide slide = reopened.Slides.Single(item => item.Shapes.OfType<PowerPointSmartArt>().Any());
        PowerPointSmartArt edited = slide.Shapes.OfType<PowerPointSmartArt>().Single();
        PowerPointPackageFixture.InspectSlide(slide, savedPart =>
            Assert.Equal(modelIds, ReadSmartArtModelIds(savedPart)));
        Assert.Equal(expected, edited.NodeTexts);
        Assert.True(edited.TryCreateCachedDrawing(out PowerPointGroupShape group, out string? reason), reason);
        var labels = slide.GetGroupChildren(group).OfType<PowerPointTextBox>()
            .Where(item => !string.IsNullOrWhiteSpace(item.Text)).OrderBy(item => item.Left.ToPoints()).ToArray();
        Assert.Equal(expected, labels.Select(item => item.Text));
        Assert.Equal((originalGroup.Left.ToPoints(), originalGroup.Top.ToPoints(), originalGroup.Width.ToPoints(), originalGroup.Height.ToPoints()),
            (group.Left.ToPoints(), group.Top.ToPoints(), group.Width.ToPoints(), group.Height.ToPoints()));
        // The layout definition puts the items where PowerPoint had them.
        Assert.All(originalLabels.Zip(labels, (before, after) => (before, after)), pair => {
            Assert.InRange(pair.after.Left.ToPoints() - pair.before.Left.ToPoints(), -0.5D, 0.5D);
            Assert.InRange(pair.after.Top.ToPoints() - pair.before.Top.ToPoints(), -0.5D, 0.5D);
            Assert.InRange(pair.after.Width.ToPoints() - pair.before.Width.ToPoints(), -0.5D, 0.5D);
            Assert.InRange(pair.after.Height.ToPoints() - pair.before.Height.ToPoints(), -0.5D, 0.5D);
        });

        // Resolve fonts explicitly: neither case depends on fonts installed on the test host.
        var pdfOptions = new PdfCreateOptions { DefaultFont = PdfStandardFont.Helvetica };
        if (embeddedFont) pdfOptions.FontFamily(new PdfEmbeddedFontFamily("SmartArtFixture",
            OfficeIMO.TestAssets.PdfTestFontAssets.LoadBundledOpenTypeCffFont()));
        PdfDocumentConversionResult result = reopened.ConvertToPdfWithEvidence(new PowerPointPdfExportOptions {
            PdfOptions = (pdfOptions).With(configured => { configured.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(); })
        });
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "unsupported-smartart");
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(result.ToBytes());
        var page = pdf.GetPage(reopened.Slides.ToList().IndexOf(slide) + 1);
        for (int index = 0; index < labels.Length; index++) {
            PowerPointTextBox label = labels[index];
            double left = group.Left.ToPoints() + label.Left.ToPoints();
            double top = (double)page.Height - group.Top.ToPoints() - label.Top.ToPoints();
            // The cached group has unscaled child coordinates. Read each label's glyphs in
            // content order: font metrics may wrap a word across lines, and page-wide text
            // extraction interleaves adjacent nodes. Preserve actual spaces without normalization.
            var letters = page.Letters.Where(letter => letter.StartBaseLine.X >= left
                && letter.StartBaseLine.X <= left + label.Width.ToPoints()
                && letter.StartBaseLine.Y <= top
                && letter.StartBaseLine.Y >= top - label.Height.ToPoints()).ToArray();
            Assert.Equal(expected[index], string.Concat(letters.Select(letter => letter.Value)));
            Assert.All(letters, letter => Assert.Contains(embeddedFont ? "SmartArtFixture" : "Helvetica", letter.FontName,
                StringComparison.Ordinal));
        }
    }

    private static string[] ReadSmartArtModelIds(SlidePart slide) => slide.DiagramDataParts.Cast<OpenXmlPart>()
        .Concat(slide.Parts.Select(item => item.OpenXmlPart).OfType<DiagramPersistLayoutPart>())
        .SelectMany(part => {
            using Stream stream = part.GetStream(FileMode.Open, FileAccess.Read);
            return XDocument.Load(stream).Descendants().Attributes("modelId").Select(item => item.Value).ToArray();
        }).ToArray();

    [Theory]
    [InlineData(1D, 1.5D)]
    [InlineData(0.5D, 1D)]
    public void ResizedSmartArtIsLaidOutForItsNewSize(double wider, double higher) {
        using var presentation = PowerPointDocument.Load(RoadmapPath);
        PowerPointSlide slide = presentation.Slides.Single(item => item.Shapes.OfType<PowerPointSmartArt>().Any());
        PowerPointSmartArt smartArt = slide.Shapes.OfType<PowerPointSmartArt>().Single();
        (double width, double height) = (smartArt.Width.ToPoints() * wider, smartArt.Height.ToPoints() * higher);
        smartArt.Width = OfficeLength.Points(width);
        smartArt.Height = OfficeLength.Points(height);

        Assert.True(smartArt.TryCreateCachedDrawing(out PowerPointGroupShape group, out string? reason), reason);
        var boxes = slide.GetGroupChildren(group).OfType<PowerPointTextBox>().Where(item => !string.IsNullOrWhiteSpace(item.Text)).ToArray();
        Assert.Equal(4, boxes.Length);
        // The boxes of this process keep their proportions, so a taller frame only moves them down.
        Assert.All(boxes, box => {
            Assert.InRange(box.Width.ToPoints() / box.Height.ToPoints(), 1.6D, 1.8D);
            Assert.InRange(box.Top.ToPoints() + box.Height.ToPoints() / 2D, height / 2D - 1D, height / 2D + 1D);
            Assert.InRange(box.Left.ToPoints() + box.Width.ToPoints(), 1D, width);
        });
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ALinkInALabelKeepsItsTargetWhenTheDrawingIsWrittenAgain(bool resize) {
        const string RelationshipNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        using var presentation = PowerPointDocument.Load(RoadmapPath);
        PowerPointSmartArt smartArt = presentation.Slides.SelectMany(slide => slide.Shapes).OfType<PowerPointSmartArt>().Single();
        var data = smartArt.OwnerPartRef.RelatedPart(PowerPointSmartArt.DiagramDataRelationshipType);
        var drawing = smartArt.OwnerPartRef.RelatedPart(PowerPointSmartArt.DiagramDrawingRelationshipType);
        // The same id stands for another target in the drawing.
        string id = data.AddExternalHyperlink(new Uri("https://example.org/label"));
        Assert.Equal(id, drawing.AddExternalHyperlink(new Uri("https://example.org/other")));
        XDocument xml = XDocument.Load(new MemoryStream(data.ReadBytes()));
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XElement run = xml.Descendants(a + "t").Single(item => item.Value == "Validate").Parent!;
        if (run.Element(a + "rPr") == null) run.AddFirst(new XElement(a + "rPr"));
        run.Element(a + "rPr")!.Add(new XElement(a + "hlinkClick", new XAttribute(XName.Get("id", RelationshipNamespace), id)));
        using (var saved = new MemoryStream()) {
            xml.Save(saved);
            data.ReplaceBytes(saved.ToArray());
        }

        if (resize) smartArt.Width = OfficeLength.Points(smartArt.Width.ToPoints() * 0.8D);
        else smartArt.NodeTexts[0] = "Explore";

        using var reopened = PowerPointDocument.Load(new MemoryStream(presentation.ToBytes()));
        PowerPointSmartArt read = reopened.Slides.SelectMany(slide => slide.Shapes).OfType<PowerPointSmartArt>().Single();
        var written = read.OwnerPartRef.RelatedPart(PowerPointSmartArt.DiagramDrawingRelationshipType);
        XElement link = Assert.Single(XDocument.Load(new MemoryStream(written.ReadBytes())).Descendants(a + "hlinkClick"));
        Assert.True(written.TryGetRelationship(link.Attribute(XName.Get("id", RelationshipNamespace))!.Value, out var relationship));
        Assert.Equal("https://example.org/label", relationship.Target);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void APictureInADiagramStaysWhenTheDiagramIsLaidOutAgain(bool unstored) {
        using var file = new MemoryStream();
        byte[] source = System.IO.File.ReadAllBytes(RoadmapPath);
        file.Write(source, 0, source.Length);
        using (var package = PresentationDocument.Open(file, true)) {
            SlidePart slide = package.PresentationPart!.SlideParts.Single(part => part.DiagramDataParts.Any());
            DiagramPicture.AddToFirstBox(slide.DiagramDataParts.Single());
            if (unstored) slide.DeletePart(slide.Parts.Single(part => part.OpenXmlPart.RelationshipType == PowerPointSmartArt.DiagramDrawingRelationshipType).OpenXmlPart);
        }
        using var presentation = PowerPointDocument.Load(new MemoryStream(file.ToArray()));
        presentation.Slides.SelectMany(slide => slide.Shapes).OfType<PowerPointSmartArt>().Single().NodeTexts[0] = "Explore";

        using var reopened = PowerPointDocument.Load(new MemoryStream(presentation.ToBytes()));
        PowerPointSlide shown = reopened.Slides.Single(item => item.Shapes.OfType<PowerPointSmartArt>().Any());
        PowerPointSmartArt smartArt = shown.Shapes.OfType<PowerPointSmartArt>().Single();
        Assert.True(smartArt.TryCreateCachedDrawing(out PowerPointGroupShape group, out string? reason), reason);
        PowerPointShape box = shown.GetGroupChildren(group).First();
        Assert.True(OfficeRasterImageDecoder.TryDecode(shown.ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Png, Scale = 1D }).Bytes, out OfficeRasterImage? image));
        double scale = image!.Width / reopened.SlideSize.Width.ToPoints();
        Assert.Equal(DiagramPicture.Color, image.GetPixel((int)((smartArt.Left.ToPoints() + box.Left.ToPoints() + box.Width.ToPoints() / 2D) * scale), (int)((smartArt.Top.ToPoints() + box.Top.ToPoints() + 6D) * scale)));
    }

    [Theory]
    [InlineData(PowerPointSmartArt.DiagramLayoutRelationshipType, false)]
    [InlineData(PowerPointSmartArt.DiagramColorsRelationshipType, true)]
    [InlineData(PowerPointSmartArt.DiagramColorsRelationshipType, false)]
    [InlineData(PowerPointSmartArt.DiagramQuickStyleRelationshipType, false)]
    public void ALabelIsEditedAlsoWhenAnotherPartOfTheDiagramCannotBeRead(string type, bool oversized) {
        using var presentation = PowerPointDocument.Load(RoadmapPath);
        PowerPointSmartArt smartArt = presentation.Slides.SelectMany(slide => slide.Shapes).OfType<PowerPointSmartArt>().Single();
        smartArt.OwnerPartRef.RelatedPart(type).ReplaceBytes(oversized ? new byte[4 * PowerPointSmartArt.MaximumCachedDrawingCharacters + 5] : System.Text.Encoding.UTF8.GetBytes("<dgm:layoutDef"));
        string StoredStyles() => string.Concat(XDocument.Load(new MemoryStream(smartArt.OwnerPartRef.RelatedPart(PowerPointSmartArt.DiagramDrawingRelationshipType).ReadBytes()))
            .Descendants().Where(element => element.Name.LocalName is "spPr" or "style"));
        string styles = StoredStyles();

        smartArt.NodeTexts[0] = "Explore";

        Assert.Equal(styles, StoredStyles());
        Assert.Equal("Explore", smartArt.NodeTexts[0]);
        Assert.True(smartArt.TryCreateCachedDrawing(out PowerPointGroupShape group, out string? reason), reason);
        PowerPointSlide slide = presentation.Slides.Single(item => item.Shapes.OfType<PowerPointSmartArt>().Any());
        Assert.Contains("Explore", slide.GetGroupChildren(group).OfType<PowerPointTextBox>().Select(text => text.Text));
    }

    // The frame of a shape on its side starts higher than the shape that shows, here above the slide.
    [Fact]
    public void ADiagramWithATurnedShapeAtTheTopOfTheSlideIsExportedToPdf() {
        using var presentation = PowerPointDocument.Load(RoadmapPath);
        PowerPointSmartArt smartArt = presentation.Slides.SelectMany(slide => slide.Shapes).OfType<PowerPointSmartArt>().Single();
        smartArt.Top = OfficeLength.Points(0D);
        var part = smartArt.OwnerPartRef.RelatedPart(PowerPointSmartArt.DiagramDrawingRelationshipType);
        XDocument drawing = XDocument.Load(new MemoryStream(part.ReadBytes()));
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XElement transform = drawing.Descendants(a + "xfrm").First();
        transform.SetAttributeValue("rot", 5400000);
        transform.Element(a + "off")!.SetAttributeValue("y", -635000);
        using (var saved = new MemoryStream()) {
            drawing.Save(saved);
            part.ReplaceBytes(saved.ToArray());
        }

        PdfDocumentConversionResult result = presentation.ConvertToPdfWithEvidence();
        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "unsupported-smartart");
        Assert.Contains("Validate", PdfDocument.Load(new MemoryStream(result.ToBytes())).ExtractText(), StringComparison.Ordinal);
    }

    private static void UseUnknownAlgorithm(PowerPointSmartArt smartArt) {
        var layout = smartArt.OwnerPartRef.RelatedPart(PowerPointSmartArt.DiagramLayoutRelationshipType);
        layout.ReplaceBytes(System.Text.Encoding.UTF8.GetBytes("<dgm:layoutDef xmlns:dgm=\"http://schemas.openxmlformats.org/drawingml/2006/diagram\"><dgm:layoutNode><dgm:alg type=\"later\"/></dgm:layoutNode></dgm:layoutDef>"));
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void OutdatedCachedSmartArtIsLaidOutAgainOrReported(bool swap, bool unknown) {
        using PowerPointDocument presentation = PowerPointDocument.Load(RoadmapPath);
        PowerPointSmartArt smartArt = presentation.Slides.SelectMany(slide => slide.Shapes).OfType<PowerPointSmartArt>().Single();
        Assert.True(smartArt.TryCreateCachedDrawing(out _, out string? current), current);

        // Simulate an externally edited package whose producer cache was not refreshed.
        var part = smartArt.OwnerPartRef.RelatedPart(PowerPointSmartArt.DiagramDataRelationshipType);
        using var input = new MemoryStream(part.ReadBytes(), writable: false);
        XDocument data = XDocument.Load(input);
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XElement first = data.Descendants(a + "t").Single(item => item.Value == "Discover");
        XElement second = data.Descendants(a + "t").Single(item => item.Value == "Represent");
        first.Value = swap ? "Represent" : "Dis cover";
        if (swap) second.Value = "Discover";
        using var resultBytes = new MemoryStream();
        data.Save(resultBytes);
        part.ReplaceBytes(resultBytes.ToArray());

        if (unknown) UseUnknownAlgorithm(smartArt);
        PdfDocumentConversionResult result = presentation.ConvertToPdfWithEvidence();
        Assert.Equal(unknown, result.Warnings.Any(warning => warning.Code == "unsupported-smartart"));
        if (unknown) return;
        Assert.True(smartArt.TryCreateCachedDrawing(out PowerPointGroupShape group, out string? reason), reason);
        PowerPointSlide slide = presentation.Slides.Single(item => item.Shapes.OfType<PowerPointSmartArt>().Any());
        Assert.Equal(new[] { first.Value, second.Value }, slide.GetGroupChildren(group).OfType<PowerPointTextBox>()
            .Where(item => !string.IsNullOrWhiteSpace(item.Text)).OrderBy(item => item.Left.ToPoints()).Select(item => item.Text).Take(2));
    }

    [Fact]
    public void CachedSmartArtReadsTextSplitAcrossCdataSections() {
        using PowerPointDocument presentation = PowerPointDocument.Load(RoadmapPath);
        PowerPointSlide slide = presentation.Slides.Single(item => item.Shapes.OfType<PowerPointSmartArt>().Any());
        PowerPointSmartArt smartArt = slide.Shapes.OfType<PowerPointSmartArt>().Single();
        var part = slide.PartRef.RelatedPart(PowerPointSmartArt.DiagramDrawingRelationshipType);
        Assert.False(part.IsNone);
        string xml = System.Text.Encoding.UTF8.GetString(part.ReadBytes());
        Assert.Contains(">Discover<", xml, StringComparison.Ordinal);
        part.ReplaceBytes(System.Text.Encoding.UTF8.GetBytes(xml.Replace(">Discover<", ">Dis<![CDATA[co]]>ver<")));

        Assert.True(smartArt.TryCreateCachedDrawing(out PowerPointGroupShape group, out string? reason), reason);
        Assert.Contains("Discover", slide.GetGroupChildren(group).OfType<PowerPointTextBox>().Select(text => text.Text.Trim()));
    }

    [Fact]
    public void CachedSmartArtLeavesOutFormattingWhitespaceBesideACdataSection() {
        using PowerPointDocument presentation = PowerPointDocument.Load(RoadmapPath);
        PowerPointSlide slide = presentation.Slides.Single(item => item.Shapes.OfType<PowerPointSmartArt>().Any());
        PowerPointSmartArt smartArt = slide.Shapes.OfType<PowerPointSmartArt>().Single();
        var part = slide.PartRef.RelatedPart(PowerPointSmartArt.DiagramDrawingRelationshipType);
        Assert.False(part.IsNone);
        string xml = System.Text.Encoding.UTF8.GetString(part.ReadBytes());
        part.ReplaceBytes(System.Text.Encoding.UTF8.GetBytes(xml.Replace(">Discover<", "><![CDATA[Discover]]> <")));

        Assert.True(smartArt.TryCreateCachedDrawing(out PowerPointGroupShape group, out string? reason), reason);
        Assert.Contains("Discover", slide.GetGroupChildren(group).OfType<PowerPointTextBox>().Select(text => text.Text));
    }
}

using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.OpenDocument.Tests;

public class OpenDocumentOdpTests {
    [Theory]
    [InlineData("libreoffice-impress-basic.odp")]
    [InlineData("microsoft-powerpoint-basic.odp")]
    public void PreservesAuthoredPresentationFixtureOutsideEditedContent(string fixtureName) {
        string path = Path.Combine(AppContext.BaseDirectory, "Fixtures", fixtureName);
        OdpDocument presentation = OdpDocument.Load(path);
        var untouched = presentation.Package.Entries
            .Where(entry => entry.Name != "content.xml" && entry.Name != "META-INF/manifest.xml")
            .ToDictionary(entry => entry.Name, entry => entry.GetOriginalBytes());

        presentation.Slides[0].AddTextBox(OdfTestGeometry.Cm(1, 1, 8, 2), "OfficeIMO fixture edit", "OfficeIMOProof");
        byte[] output = presentation.ToBytes(new OdfSaveOptions { CompatibilityProfile = OdfCompatibilityProfile.PreserveSource });

        OdpDocument reopened = OdpDocument.Load(new MemoryStream(output));
        Assert.Contains(reopened.Slides[0].Shapes.OfType<OdpTextBox>(), textBox =>
            textBox.Paragraphs.Any(paragraph => paragraph.Text == "OfficeIMO fixture edit"));
        foreach (var pair in untouched) Assert.Equal(pair.Value, reopened.Package.GetRequiredEntry(pair.Key).GetOriginalBytes());
    }

    [Fact]
    public void SlideBackgroundsWriteThemeRolesAndTranslucentColorsAsOdfColors() {
        OdpDocument document = OdpDocument.Create();
        OdpSlide slide = document.AddSlide("One");
        slide.BackgroundColor = OfficeColor.Accent1;
        document.AddSlide("Two").BackgroundColor = OfficeColor.FromRgba(17, 34, 51, 128);
        document.MasterPages.First().BackgroundColor = OfficeColor.Success;

        OdpDocument reloaded = OdpDocument.Load(new MemoryStream(document.ToBytes()));

        Assert.Equal(OfficeTheme.Default.Palette.Accent1, reloaded.Slides[0].BackgroundColor);
        Assert.Equal(OfficeColor.FromRgb(17, 34, 51), reloaded.Slides[1].BackgroundColor);
        Assert.Equal(OfficeTheme.Default.Palette.Success, reloaded.MasterPages.First().BackgroundColor);
    }

    [Fact]
    public void WritesAndReopensSlidesShapesTextImagesTablesAndNotes() {
        byte[] png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");
        OdpDocument presentation = OdpDocument.Create();
        presentation.PageWidth = OfficeLength.Centimeters(33.867);
        presentation.PageHeight = OfficeLength.Centimeters(19.05);
        OdpMasterPage master = presentation.AddMasterPage("Brand");
        master.BackgroundColor = OfficeColor.Parse("#F7F9FC");
        OdpPresentationLayout layout = presentation.AddLayout("TitleAndContent");
        layout.AddPlaceholder("title", OdfTestGeometry.Cm(2, 1, 29, 2));

        OdpSlide slide = presentation.AddSlide("Overview");
        slide.MasterPageName = master.Name;
        slide.LayoutName = layout.Name;
        slide.BackgroundColor = OfficeColor.Parse("#FFFFFF");
        slide.TransitionType = "automatic";
        slide.TransitionStyle = "fade-from-center";
        OdpTextBox title = slide.AddTextBox(OdfTestGeometry.Cm(2, 1, 29, 2), "Native ODP", "Title");
        title.Paragraphs.Single().FontSize = OfficeLength.Points(28);
        OdpTextBox content = slide.AddTextBox(OdfTestGeometry.Cm(2, 4, 14, 8), name: "Content");
        OdpParagraph paragraph = content.AddParagraph("Dependency-free ");
        OdpRun run = paragraph.AddRun("presentation");
        run.Bold = true;
        run.Color = OfficeColor.Parse("#175CD3");
        OdpList list = content.AddList();
        list.AddItem("Text and lists");
        list.AddItem("Shapes and images");

        OdpRectangle rectangle = slide.AddRectangle(OdfTestGeometry.Cm(18, 4, 5, 3));
        rectangle.FillColor = OfficeColor.Parse("#D1E9FF");
        rectangle.StrokeColor = OfficeColor.Parse("#175CD3");
        slide.AddEllipse(OdfTestGeometry.Cm(24, 4, 3, 3)).FillColor = OfficeColor.Parse("#DCFAE6");
        slide.AddLine(OfficeLength.Centimeters(18), OfficeLength.Centimeters(8), OfficeLength.Centimeters(28), OfficeLength.Centimeters(8));
        OdpGroup group = slide.AddGroup("Grouped");
        group.NativeTransform = "translate(1cm 1cm)";
        group.AddRectangle(OdfTestGeometry.Cm(18, 9, 2, 1));
        group.AddEllipse(OdfTestGeometry.Cm(21, 9, 1, 1));
        OdpImage image = slide.AddImage(png, OdfTestGeometry.Cm(28, 4, 2, 2), new OdfImageOptions { FileName = "pixel.png" });
        image.Crop = new OfficeInsets(OfficeLength.Centimeters(0), OfficeLength.Centimeters(0), OfficeLength.Centimeters(0), OfficeLength.Centimeters(0));
        OdpTable table = slide.AddTable(OdfTestGeometry.Cm(18, 11, 12, 4), 2, 2, "Metrics");
        table.Cell(0, 0).Text = "Metric";
        table.Cell(0, 1).Text = "Value";
        table.MergeCells(1, 0, 1, 2).Text = "42";
        slide.GetOrCreateSpeakerNotes().AddParagraph("Explain the native package boundary.");

        OdpSlide hidden = presentation.AddSlide("Appendix");
        hidden.Hidden = true;
        hidden.AddTextBox(OdfTestGeometry.Cm(2, 2, 20, 3), "Hidden appendix");
        presentation.MoveSlide(1, 0);

        byte[] bytes = presentation.ToBytes();
        Assert.True(presentation.Validate().IsValid);
        OdpDocument reopened = OdpDocument.Load(new MemoryStream(bytes));

        Assert.Equal(2, reopened.Slides.Count);
        Assert.Equal("Appendix", reopened.Slides[0].Name);
        Assert.True(reopened.Slides[0].Hidden);
        OdpSlide actual = reopened.Slides[1];
        Assert.Equal("Overview", actual.Name);
        Assert.Equal("Brand", actual.MasterPageName);
        Assert.Equal("fade-from-center", actual.TransitionStyle);
        Assert.Equal(2, actual.Shapes.OfType<OdpTextBox>().Count());
        Assert.Single(actual.Shapes.OfType<OdpImage>());
        Assert.Single(actual.Shapes.OfType<OdpTable>());
        Assert.Equal("42", actual.Shapes.OfType<OdpTable>().Single().Cell(1, 0).Text);
        Assert.True(actual.Shapes.OfType<OdpTable>().Single().Cell(1, 1).IsCovered);
        Assert.Equal("Explain the native package boundary.", actual.SpeakerNotes!.Paragraphs.Single().Text);
        Assert.Contains("presentation-transitions", reopened.InspectFeatures().Findings.Select(finding => finding.Name));
    }

    [Fact]
    public void RepeatedPresentationTableCellsAreLogicalCellsAndSplitWhenEdited() {
        OdpDocument presentation = OdpDocument.Create();
        OdpTable table = presentation.AddSlide("Repeated").AddTable(
            OdfTestGeometry.Cm(1, 1, 10, 3), 1, 1, "Repeated");
        table.Cell(0, 0).Text = "Same";
        XElement cell = table.Element.Descendants(OdfNamespaces.Table + "table-cell").Single();
        cell.SetAttributeValue(OdfNamespaces.Table + "number-columns-repeated", 3);
        XElement row = table.Element.Descendants(OdfNamespaces.Table + "table-row").Single();
        row.SetAttributeValue(OdfNamespaces.Table + "number-rows-repeated", 2);
        presentation.MarkPartDirty("content.xml");

        OdpDocument reopened = OdpDocument.Load(new MemoryStream(presentation.ToBytes()));
        OdpTable actual = reopened.Slides.Single().Shapes.OfType<OdpTable>().Single();

        Assert.Equal(2, actual.Rows.Count);
        Assert.All(actual.Rows, item => Assert.Equal(3, item.Cells.Count));
        Assert.All(actual.Rows, item => Assert.Equal(new[] { "Same", "Same", "Same" }, item.Cells.Select(cell => cell.Text)));
        actual.Cell(1, 1).Paragraphs.Single().Text = "Changed";
        Assert.Equal(new[] { "Same", "Same", "Same" }, actual.Rows[0].Cells.Select(item => item.Text));
        Assert.Equal(new[] { "Same", "Changed", "Same" }, actual.Rows[1].Cells.Select(item => item.Text));
        Assert.True(reopened.Validate().IsValid);

        OdpDocument roundTrip = OdpDocument.Load(new MemoryStream(reopened.ToBytes()));
        OdpTable persisted = roundTrip.Slides.Single().Shapes.OfType<OdpTable>().Single();
        Assert.Equal(new[] { "Same", "Same", "Same" }, persisted.Rows[0].Cells.Select(item => item.Text));
        Assert.Equal(new[] { "Same", "Changed", "Same" }, persisted.Rows[1].Cells.Select(item => item.Text));
    }
}

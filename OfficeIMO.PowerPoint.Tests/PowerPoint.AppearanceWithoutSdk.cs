using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

public class PowerPointAppearanceWithoutSdkTests {
    [Fact]
    public void AppearanceEditsPersistInTheSlideMarkup() {
        using var presentation = PowerPointDocument.Load(new MemoryStream(CreateDeck()));
        Edit(presentation);
        using var package = PowerPointPackageFixture.Open(presentation.ToBytes());
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
        foreach (var part in package.PresentationPart!.SlideParts) {
            var properties = XElement.Parse(part.Slide.OuterXml).Descendants(p + "spPr").First();
            var transform = properties.Element(a + "xfrm")!;
            Assert.Equal(900000, (int?)transform.Attribute("rot"));
            Assert.Contains((string?)transform.Attribute("flipH"), new[] { "1", "true" });
            var color = properties.Element(a + "solidFill")!.Element(a + "srgbClr")!;
            Assert.Equal("1F4E79", (string?)color.Attribute("val"));
            Assert.Equal(75000, (int?)color.Element(a + "alpha")!.Attribute("val"));
            var outline = properties.Element(a + "ln")!;
            Assert.Equal(25400, (int?)outline.Attribute("w"));
            Assert.Equal("dash", (string?)outline.Element(a + "prstDash")!.Attribute("val"));
            Assert.Equal("accent2", (string?)outline.Element(a + "solidFill")!.Element(a + "schemeClr")!.Attribute("val"));
            var effects = properties.Element(a + "effectLst")!;
            Assert.NotNull(effects.Element(a + "outerShdw"));
            Assert.NotNull(effects.Element(a + "softEdge"));
            Assert.NotNull(effects.Element(a + "blur"));
            Assert.NotNull(effects.Element(a + "reflection"));
            Assert.Null(effects.Element(a + "glow"));
        }
    }

    [Fact]
    public void ResolvedAppearanceSurvivesSavingAndReopening() {
        using var presentation = PowerPointDocument.Load(new MemoryStream(CreateDeck()));
        Edit(presentation);
        string[] expected = presentation.Slides.SelectMany(slide => slide.Shapes).Select(Describe).ToArray();
        using var reopened = PowerPointDocument.Load(new MemoryStream(presentation.ToBytes()));
        Assert.Equal(expected, reopened.Slides.SelectMany(slide => slide.Shapes).Select(Describe));
    }

    [Fact]
    public void PercentFormColorValuesReadAsTheirIntegerForm() {
        byte[] source;
        using (var presentation = PowerPointDocument.Create()) {
            presentation.AddSlide().AddShape(OfficePresetShapeType.Rectangle).FillColor = OfficeColor.FromRgb(0x12, 0x34, 0x56);
            source = presentation.ToBytes();
        }
        // Strict documents write percentages with a trailing %; hue stays an angle.
        source = RewriteSlide(source, "<a:srgbClr val=\"123456\"/>", "<a:hslClr hue=\"0\" sat=\"100%\" lum=\"50%\"><a:alpha val=\"50%\" /></a:hslClr>");

        using var loaded = PowerPointDocument.Load(new MemoryStream(source));
        PowerPointShape shape = loaded.Slides[0].Shapes.Single();

        Assert.Equal(50, shape.FillTransparency);
        OfficeColor exported = shape.ResolveFillColorForExport()!.Value;
        Assert.Equal((255, 0, 0, 128), (exported.R, exported.G, exported.B, exported.A));
    }

    private static void Edit(PowerPointDocument presentation) {
        foreach (PowerPointSlide slide in presentation.Slides) {
            PowerPointShape[] shapes = slide.Shapes.ToArray();
            PowerPointShape first = shapes[0], second = shapes[1];
            first.FillColor = OfficeColor.FromRgb(0x1F, 0x4E, 0x79);
            first.FillTransparency = 25;
            first.OutlineColor = OfficeColor.Accent2;
            first.OutlineWidth = OfficeLength.Points(2);
            first.OutlineDash = PowerPointLineDashStyle.Dash;
            first.SetLineEnds(OfficeLineMarkerKind.Triangle, OfficeLineMarkerKind.Oval, PowerPointLineEndWidth.Large);
            first.Rotation = 15;
            first.HorizontalFlip = true;
            first.SetShadow(OfficeColor.FromRgb(0, 0, 0));
            first.SetGlow(OfficeColor.Success, OfficeLength.Points(5));
            first.SetSoftEdges(OfficeLength.Points(2));
            first.SetBlur(OfficeLength.Points(1), grow: true);
            first.SetReflection();
            first.ClearGlow();
            second.FillTransparency = 40;
            second.OutlineTransparency = 30;
            second.VerticalFlip = true;
        }
    }

    private static string Describe(PowerPointShape shape) => string.Join(";",
        shape.FillColor, shape.FillTransparency, shape.OutlineColor, shape.OutlineTransparency, shape.OutlineWidth?.ToEmus(), shape.OutlineDash,
        shape.Rotation, shape.HorizontalFlip, shape.VerticalFlip, shape.ResolveFillColorForExport(), shape.ResolveOutlineColorForExport(), shape.UnsupportedFillKindForExport);

    private static byte[] CreateDeck() {
        using var presentation = PowerPointDocument.Create();
        for (int index = 0; index < 3; index++) {
            PowerPointSlide slide = presentation.AddSlide();
            slide.AddShape(OfficePresetShapeType.Rectangle);
            slide.AddShape(OfficePresetShapeType.Ellipse);
        }
        return presentation.ToBytes();
    }

    private static byte[] RewriteSlide(byte[] package, string from, string to) {
        var output = new MemoryStream();
        output.Write(package, 0, package.Length);
        using (var archive = new ZipArchive(output, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = archive.GetEntry("ppt/slides/slide1.xml")!;
            string text;
            using (var reader = new StreamReader(entry.Open(), Encoding.UTF8)) text = reader.ReadToEnd();
            Assert.Contains(from, text);
            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry("ppt/slides/slide1.xml").Open(), new UTF8Encoding(false));
            writer.Write(text.Replace(from, to));
        }
        return output.ToArray();
    }
}

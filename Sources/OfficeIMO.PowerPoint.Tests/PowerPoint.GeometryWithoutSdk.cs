using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

public class PowerPointGeometryWithoutSdkTests {
    [Fact]
    public void MovingAndResizingShapesWritesTransformsToTheSlide() {
        byte[] source;
        using (var presentation = PowerPointDocument.Create()) {
            PowerPointSlide slide = presentation.AddSlide();
            slide.AddShape(OfficePresetShapeType.Rectangle);
            slide.AddTextBox("Text");
            source = presentation.ToBytes();
        }

        using var subject = PowerPointDocument.Load(new MemoryStream(source));
        Edit(subject);
        using var package = PowerPointPackageFixture.Open(subject.ToBytes());
        using Stream markup = package.PresentationPart!.SlideParts.Single().GetStream();
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
        XElement[] shapes = XDocument.Load(markup).Descendants(p + "spPr").ToArray();
        Assert.Equal(2, shapes.Length);
        Assert.All(shapes, shape => {
            XElement transform = shape.Element(a + "xfrm")!;
            Assert.Equal(OfficeLength.Points(40).ToEmus(), (long?)transform.Element(a + "off")!.Attribute("x"));
            Assert.Equal(OfficeLength.Points(60).ToEmus(), (long?)transform.Element(a + "off")!.Attribute("y"));
            Assert.Equal(OfficeLength.Points(200).ToEmus(), (long?)transform.Element(a + "ext")!.Attribute("cx"));
            Assert.Equal(OfficeLength.Points(80).ToEmus(), (long?)transform.Element(a + "ext")!.Attribute("cy"));
        });
    }

    [Fact]
    public void AGluedConnectorFollowsAShapeMovedAfterLoading() {
        byte[] source;
        using (var presentation = PowerPointDocument.Create()) {
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointShape from = slide.AddShape(OfficePresetShapeType.Rectangle, OfficeLength.Points(20), OfficeLength.Points(20), OfficeLength.Points(80), OfficeLength.Points(40));
            PowerPointShape to = slide.AddShape(OfficePresetShapeType.Rectangle, OfficeLength.Points(300), OfficeLength.Points(20), OfficeLength.Points(80), OfficeLength.Points(40));
            slide.AddConnector(from, to, new PowerPointConnectorOptions { Kind = OfficeConnectorKind.Straight });
            source = presentation.ToBytes();
        }

        using var loaded = PowerPointDocument.Load(new MemoryStream(source));
        PowerPointConnector connector = loaded.Slides[0].Shapes.OfType<PowerPointConnector>().Single();
        OfficeLength before = connector.Height;
        loaded.Slides[0].Shapes.OfType<PowerPointAutoShape>().Last().Top = OfficeLength.Points(200);

        Assert.NotEqual(before, connector.Height);
    }

    [Fact]
    public void UngroupedConnectorsResumeFollowingTheirEndpoints() {
        using var original = PowerPointDocument.Create();
        PowerPointSlide slide = original.AddSlide();
        PowerPointAutoShape from = slide.AddRectangle(OfficeLength.Points(30), OfficeLength.Points(35),
            OfficeLength.Points(80), OfficeLength.Points(40), "From");
        PowerPointAutoShape to = slide.AddRectangle(OfficeLength.Points(280), OfficeLength.Points(35),
            OfficeLength.Points(80), OfficeLength.Points(40), "To");
        PowerPointConnector connector = slide.AddConnector(from, to, new PowerPointConnectorOptions { Kind = OfficeConnectorKind.Straight });
        slide.GroupShapes(new PowerPointShape[] { from, to, connector });
        slide.AddShape(OfficePresetShapeType.Ellipse, name: "Unrelated");

        using var reopened = PowerPointDocument.Load(new MemoryStream(original.ToBytes()));
        PowerPointSlide loaded = reopened.Slides.Single();
        loaded.GetShapeByName("Unrelated")!.Top = OfficeLength.Points(90);
        loaded.Shapes.OfType<PowerPointGroupShape>().Single().Ungroup();
        PowerPointConnector ungrouped = loaded.Shapes.OfType<PowerPointConnector>().Single();
        OfficeLength before = ungrouped.Height;

        loaded.GetShapeByName("To")!.Top = OfficeLength.Points(200);

        Assert.NotEqual(before, ungrouped.Height);
    }

    [Fact]
    public void ConnectorEndpointsIgnoreMatchingElementsInExtensions() {
        using var source = PowerPointDocument.Create();
        PowerPointSlide slide = source.AddSlide();
        PowerPointAutoShape target = slide.AddShape(OfficePresetShapeType.Rectangle);
        slide.AddConnector(OfficeLength.Points(20), OfficeLength.Points(20), OfficeLength.Points(80), OfficeLength.Points(60),
            new PowerPointConnectorOptions { Kind = OfficeConnectorKind.Straight });
        using var original = new ZipArchive(new MemoryStream(source.ToBytes()), ZipArchiveMode.Read);
        using var output = new MemoryStream();
        XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        using (var fixture = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true)) {
            foreach (ZipArchiveEntry entry in original.Entries) {
                using Stream input = entry.Open();
                using Stream result = fixture.CreateEntry(entry.FullName).Open();
                if (entry.FullName != "ppt/slides/slide1.xml") {
                    input.CopyTo(result);
                    continue;
                }
                XDocument markup = XDocument.Load(input);
                markup.Descendants(p + "cNvCxnSpPr").Single().Add(
                    new XElement(a + "extLst", new XElement(a + "ext", new XAttribute("uri", "{AC22EBDA-C2BB-4607-B18D-AD8AA0088DB5}"),
                        new XElement(a + "stCxn", new XAttribute("id", target.Id!.Value), new XAttribute("idx", 0)))));
                markup.Save(result);
            }
        }

        output.Position = 0;
        using var loaded = PowerPointDocument.Load(output);
        PowerPointConnector connector = loaded.Slides.Single().Shapes.OfType<PowerPointConnector>().Single();

        Assert.Null(connector.StartShape);
        Assert.Null(connector.StartSite);
    }

    private static void Edit(PowerPointDocument presentation) {
        foreach (PowerPointShape shape in presentation.Slides[0].Shapes) {
            shape.Left = OfficeLength.Points(40);
            shape.Top = OfficeLength.Points(60);
            shape.Width = OfficeLength.Points(200);
            shape.Height = OfficeLength.Points(80);
        }
    }
}

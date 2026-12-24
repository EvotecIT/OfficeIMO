using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class PowerPointCustomGeometryLengthTests {
    [Fact]
    public void CustomGeometryRetainsMixedUnitsAndWholeEmuBoundsAfterReload() {
        var path = OfficeShape.Path(OfficePathCommand.MoveTo(0, 0),
            OfficePathCommand.LineTo(100, 100));
        using var bytes = new MemoryStream();
        using (var document = PowerPointDocument.Create()) {
            document.AddSlide().AddCustomGeometry(path, OfficeLength.Emus(-1), OfficeLength.Points(12.5),
                OfficeLength.Emus(914401), OfficeLength.Centimeters(2.54));
            document.Save(bytes);
        }
        bytes.Position = 0;
        using var loaded = PowerPointDocument.Load(bytes);
        var shape = Assert.IsType<PowerPointAutoShape>(Assert.Single(loaded.Slides[0].Shapes));
        Assert.True(shape.ContainsCustomGeometry);
        Assert.Equal(-1L, shape.Left.ToEmus());
        Assert.Equal(158750L, shape.Top.ToEmus());
        Assert.Equal(914401L, shape.Width.ToEmus());
        Assert.Equal(914400L, shape.Height.ToEmus());
    }

    [Fact]
    public void CustomGeometryLookupIgnoresAnExtensionDecoy() {
        const int drawing = OfficeXmlNamespaces.DrawingML;
        using var document = PowerPointDocument.Create();
        PowerPointAutoShape rectangle = document.AddSlide().AddRectangle(OfficeLength.Points(10), OfficeLength.Points(10),
            OfficeLength.Points(20), OfficeLength.Points(20));
        OfficeXmlNode properties = rectangle.ShapePropertiesElement(create: false);
        OfficeXmlNode list = properties.Append(properties.CreateElement(drawing, "extLst"));
        OfficeXmlNode extension = list.Append(list.CreateElement(drawing, "ext"));
        extension.SetAttribute("uri", "urn:officeimo:custom-shape");
        extension.Append(extension.CreateElement(drawing, "custGeom"));
        rectangle.OwnerPartRef.MarkEdited();

        using var saved = PowerPointDocument.Load(new MemoryStream(document.ToBytes(), writable: false));
        PowerPointAutoShape restored = Assert.IsType<PowerPointAutoShape>(Assert.Single(saved.Slides[0].Shapes));
        Assert.False(restored.ContainsCustomGeometry);
        Assert.True(restored.ShapePropertiesElement(create: false).Child(drawing, "extLst").Child(drawing, "ext").Child(drawing, "custGeom").Exists);
    }

    [Fact]
    public void CustomGeometryOutsideItsFrameExportsToPdf() {
        using var document = PowerPointDocument.Create();
        document.AddSlide().AddCustomGeometry(OfficeShape.Path(100, 100, OfficePathCommand.MoveTo(-20, 0),
                OfficePathCommand.LineTo(130, 0), OfficePathCommand.LineTo(50, 140), OfficePathCommand.Close()),
            OfficeLength.Points(100), OfficeLength.Points(100), OfficeLength.Points(100), OfficeLength.Points(100));

        using var pdf = new MemoryStream();
        OfficeConversionReport report = document.SaveAsPdf(pdf);

        Assert.DoesNotContain(report.Diagnostics, diagnostic => diagnostic.Code == "unsupported-custom-geometry");
    }

    [Theory]
    [InlineData(PowerPointPdfPageLayout.Slides)]
    [InlineData(PowerPointPdfPageLayout.NotesPages)]
    [InlineData(PowerPointPdfPageLayout.Handouts)]
    public void ZeroSlideWidthIsRefusedInEveryPageLayout(PowerPointPdfPageLayout layout) {
        using var document = PowerPointDocument.Create();
        document.AddSlide().AddRectangle(OfficeLength.Points(10), OfficeLength.Points(10),
            OfficeLength.Points(20), OfficeLength.Points(20));
        using var package = new MemoryStream();
        byte[] bytes = document.ToBytes();
        package.Write(bytes, 0, bytes.Length);
        using (var archive = new System.IO.Compression.ZipArchive(package, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true)) {
            System.IO.Compression.ZipArchiveEntry entry = archive.GetEntry("ppt/presentation.xml")!;
            System.Xml.Linq.XDocument xml;
            using (Stream input = entry.Open()) xml = System.Xml.Linq.XDocument.Load(input);
            xml.Descendants().Single(element => element.Name.LocalName == "sldSz").SetAttributeValue("cx", 0);
            entry.Delete();
            using Stream output = archive.CreateEntry("ppt/presentation.xml").Open();
            xml.Save(output);
        }
        package.Position = 0;
        using var damaged = PowerPointDocument.Load(package);

        Assert.Throws<InvalidDataException>(() =>
            damaged.SaveAsPdf(new MemoryStream(), new PowerPointPdfExportOptions { PageLayout = layout }));
    }
}

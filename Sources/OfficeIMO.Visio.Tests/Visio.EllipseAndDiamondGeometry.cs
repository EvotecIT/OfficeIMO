using System.IO.Packaging;
using System.Xml.Linq;
using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Tests {
    public class VisioEllipseAndDiamondGeometryTests {
        [Fact]
        public void EllipseShapeEmitsANativeEllipseRow() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            var doc = VisioDocument.Create(filePath);
            doc.AddPageWith("Page-1", p => p.AddEllipseAtPin("E1", pinX:OfficeLength.Inches( 2), pinY:OfficeLength.Inches( 2), width:OfficeLength.Inches( 2), height:OfficeLength.Inches( 1)));
            doc.Save();

            using Package package = Package.Open(filePath, FileMode.Open, FileAccess.Read);
            var pagePart = package.GetPart(new Uri("/visio/pages/page1.xml", UriKind.Relative));
            XDocument pageDoc = XDocument.Load(pagePart.GetStream());
            XNamespace ns = "http://schemas.microsoft.com/office/visio/2012/main";
            XElement shape = pageDoc.Root!.Element(ns + "Shapes")!.Elements(ns + "Shape")
                .First(e => e.Attribute("NameU")?.Value == "Ellipse");
            var geom = shape.Elements(ns + "Section").FirstOrDefault(s => s.Attribute("N")?.Value == "Geometry");
            Assert.NotNull(geom);
            var rows = geom!.Elements(ns + "Row").ToArray();
            XElement ellipse = Assert.Single(rows);
            Assert.Equal("Ellipse", (string?)ellipse.Attribute("T"));
            string Cell(string name) => (string)ellipse.Elements(ns + "Cell").Single(c => (string?)c.Attribute("N") == name).Attribute("V")!;
            Assert.Equal(new[] { "1", "0.5", "2", "0.5", "1", "1" }, new[] { "X", "Y", "A", "B", "C", "D" }.Select(Cell));
        }

        [Fact]
        public void DiamondShapeEmitsLineGeometry() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            var doc = VisioDocument.Create(filePath);
            doc.AddPageWith("Page-1", p => p.AddDiamondAtPin("D1", pinX:OfficeLength.Inches( 4), pinY:OfficeLength.Inches( 4), width:OfficeLength.Inches( 2), height:OfficeLength.Inches( 2)));
            doc.Save();

            using Package package = Package.Open(filePath, FileMode.Open, FileAccess.Read);
            var pagePart = package.GetPart(new Uri("/visio/pages/page1.xml", UriKind.Relative));
            XDocument pageDoc = XDocument.Load(pagePart.GetStream());
            XNamespace ns = "http://schemas.microsoft.com/office/visio/2012/main";
            XElement shape = pageDoc.Root!.Element(ns + "Shapes")!.Elements(ns + "Shape")
                .First(e => e.Attribute("NameU")?.Value == "Diamond");
            var geom = shape.Elements(ns + "Section").FirstOrDefault(s => s.Attribute("N")?.Value == "Geometry");
            Assert.NotNull(geom);
            var rows = geom!.Elements(ns + "Row").ToArray();
            Assert.True(rows.Count(r => (string?)r.Attribute("T") == "LineTo") >= 4);
        }
    }
}


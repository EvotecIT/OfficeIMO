using System.IO.Packaging;
using System.Xml.Linq;
using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Tests {
    public class VisioCircleAndTriangleGeometryTests {
        [Fact]
        public void CircleAndTriangleEmitExpectedGeometry() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            var doc = VisioDocument.Create(filePath);
            doc.AddPageWith("Page-1", p => {
                p.AddCircleAtPin("C1", pinX:OfficeLength.Inches( 2), pinY:OfficeLength.Inches( 2), diameter:OfficeLength.Inches( 1));
                p.AddTriangleAtPin("T1", pinX:OfficeLength.Inches( 4), pinY:OfficeLength.Inches( 4), width:OfficeLength.Inches( 2), height:OfficeLength.Inches( 1));
            });
            doc.Save();

            using Package package = Package.Open(filePath, FileMode.Open, FileAccess.Read);
            var pagePart = package.GetPart(new Uri("/visio/pages/page1.xml", UriKind.Relative));
            XDocument pageDoc = XDocument.Load(pagePart.GetStream());
            XNamespace ns = "http://schemas.microsoft.com/office/visio/2012/main";
            var shapes = pageDoc.Root!.Element(ns + "Shapes")!.Elements(ns + "Shape").ToArray();
            Assert.Equal(2, shapes.Length);
            var circleGeom = shapes.First(s => (string?)s.Attribute("NameU") == "Circle").Elements(ns + "Section").FirstOrDefault(e => (string?)e.Attribute("N") == "Geometry");
            Assert.NotNull(circleGeom);
            Assert.Equal("Ellipse", (string?)Assert.Single(circleGeom!.Elements(ns + "Row")).Attribute("T"));
            var triGeom = shapes.First(s => (string?)s.Attribute("NameU") == "Triangle").Elements(ns + "Section").FirstOrDefault(e => (string?)e.Attribute("N") == "Geometry");
            Assert.NotNull(triGeom);
            Assert.True(triGeom!.Elements(ns + "Row").Count(r => (string?)r.Attribute("T") == "LineTo") >= 3);
        }
    }
}


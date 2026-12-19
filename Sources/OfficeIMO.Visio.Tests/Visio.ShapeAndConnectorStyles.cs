using System.IO.Packaging;
using System.Xml.Linq;
using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Tests {
    public class VisioShapeAndConnectorStyles {
        [Fact]
        public void ShapesAndConnectorsHaveDefaultStyles() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Page-1");
            VisioShape start = new("1", OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(2), OfficeLength.Inches(1), "Start");
            VisioShape end = new("2", OfficeLength.Inches(4), OfficeLength.Inches(1), OfficeLength.Inches(2), OfficeLength.Inches(1), "End");
            page.ShapeList.Add(start);
            page.ShapeList.Add(end);
            VisioConnector connector = new(start, end) { EndArrow = OfficeLineMarkerKind.Triangle };
            page.ConnectorList.Add(connector);
            document.Save();

            using Package package = Package.Open(filePath, FileMode.Open, FileAccess.Read);
            XNamespace ns = "http://schemas.microsoft.com/office/visio/2012/main";
            PackagePart pagePart = package.GetPart(new Uri("/visio/pages/page1.xml", UriKind.Relative));
            XDocument pageXml = XDocument.Load(pagePart.GetStream());
            XElement shapesRoot = pageXml.Root!.Element(ns + "Shapes")!;

            XElement shapeXml = shapesRoot.Elements(ns + "Shape").First(e => e.Attribute("ID")?.Value == "1");
            Assert.Equal("1", shapeXml.Elements(ns + "Cell").First(c => c.Attribute("N")?.Value == "LinePattern").Attribute("V")?.Value);
            Assert.Equal("#000000", shapeXml.Elements(ns + "Cell").First(c => c.Attribute("N")?.Value == "LineColor").Attribute("V")?.Value);
            Assert.Equal("1", shapeXml.Elements(ns + "Cell").First(c => c.Attribute("N")?.Value == "FillPattern").Attribute("V")?.Value);
            Assert.Equal("#FFFFFF", shapeXml.Elements(ns + "Cell").First(c => c.Attribute("N")?.Value == "FillForegnd").Attribute("V")?.Value);

            XElement connectorXml = shapesRoot.Elements(ns + "Shape").First(e => e.Attribute("ID")?.Value == connector.Id);
            Assert.Equal("1", connectorXml.Elements(ns + "Cell").First(c => c.Attribute("N")?.Value == "LinePattern").Attribute("V")?.Value);
            Assert.Equal("#000000", connectorXml.Elements(ns + "Cell").First(c => c.Attribute("N")?.Value == "LineColor").Attribute("V")?.Value);
            Assert.Equal("0", connectorXml.Elements(ns + "Cell").First(c => c.Attribute("N")?.Value == "FillPattern").Attribute("V")?.Value);
            Assert.Equal("#000000", connectorXml.Elements(ns + "Cell").First(c => c.Attribute("N")?.Value == "FillForegnd").Attribute("V")?.Value);
            Assert.DoesNotContain(connectorXml.Elements(ns + "Cell"),
                cell => cell.Attribute("N")?.Value == "OneD");
            Assert.Equal("13", connectorXml.Elements(ns + "Cell").First(c => c.Attribute("N")?.Value == "EndArrow").Attribute("V")?.Value);
            Assert.Equal("2", connectorXml.Elements(ns + "Cell").First(c => c.Attribute("N")?.Value == "BeginX").Attribute("V")?.Value);
            Assert.Equal("1", connectorXml.Elements(ns + "Cell").First(c => c.Attribute("N")?.Value == "BeginY").Attribute("V")?.Value);
            Assert.Equal("3", connectorXml.Elements(ns + "Cell").First(c => c.Attribute("N")?.Value == "EndX").Attribute("V")?.Value);
            Assert.Equal("1", connectorXml.Elements(ns + "Cell").First(c => c.Attribute("N")?.Value == "EndY").Attribute("V")?.Value);

            var badCells = pageXml.Descendants(ns + "Cell")
                .Where(c => c.Attribute("N")?.Value == "NoLine" && c.Attribute("V")?.Value == "1");
            Assert.Empty(badCells);
        }

        [Fact]
        public void ThemeRolesAreStoredAsTheDefaultThemeColors() {
            VisioDocument document = VisioDocument.Create();
            document.AddPage("Page-1").ShapeList.Add(new VisioShape("1", OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(2), OfficeLength.Inches(1), "Start") {
                FillColor = OfficeColor.Accent1,
                TextStyle = new VisioTextStyle { Color = OfficeColor.Danger }
            });

            VisioShape loaded = Assert.Single(VisioDocument.Load(new MemoryStream(document.ToBytes())).Pages[0].Shapes);
            Assert.Equal(OfficeTheme.Default.Palette.Accent1, loaded.FillColor);
            Assert.Equal(OfficeTheme.Default.Palette.Danger, loaded.TextStyle!.Color);
        }
    }
}

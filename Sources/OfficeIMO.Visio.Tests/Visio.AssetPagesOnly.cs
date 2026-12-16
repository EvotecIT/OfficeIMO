using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Tests {
    public class VisioAssetPagesOnly {
        private static string AssetsPath => Path.Combine(RepositoryTestPaths.Find(), "Assets");

        [Fact]
        public void PagesXmlMatches_DrawingWithShapes() {
            string target = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            VisioDocument document = VisioDocument.Create(target);
            VisioPage page = document.AddPage("Page-1", OfficeLength.Centimeters(29.7), OfficeLength.Centimeters(21)).WithUnit(VisioMeasurementUnit.Centimeters);
            page.ViewCenterX = OfficeLength.Inches(5.8424184863857);
            page.ViewCenterY = OfficeLength.Inches(4.133858091015);
            document.Save();

            using FileStream actualStream = File.OpenRead(target);
            using ZipArchive actual = new(actualStream, ZipArchiveMode.Read);
            var act = PackageEntries.ReadXml(actual, "visio/pages/pages.xml");
            XNamespace v = "http://schemas.microsoft.com/office/visio/2012/main";
            var aPage = act.Root!.Element(v + "Page")!;
            string? actualViewScaleAttr = aPage.Attribute("ViewScale")?.Value;
            double actualViewScale = actualViewScaleAttr != null ? XmlConvert.ToDouble(actualViewScaleAttr) : 1;
            Assert.Equal(1, actualViewScale);
            Assert.Equal(5.8424184863857, XmlConvert.ToDouble(aPage.Attribute("ViewCenterX")!.Value), 6);
            Assert.Equal(4.133858091015, XmlConvert.ToDouble(aPage.Attribute("ViewCenterY")!.Value), 6);
            var aCells = aPage.Element(v + "PageSheet")!.Elements(v + "Cell").ToDictionary(c => (string)c.Attribute("N")!, c => (val: (string?)c.Attribute("V"), unit: (string?)c.Attribute("U")));
            Assert.Equal("CM", aCells["PageWidth"].unit);
            Assert.Equal(29.7d.ToInches(VisioMeasurementUnit.Centimeters), XmlConvert.ToDouble(aCells["PageWidth"].val!), 12);
            Assert.Equal("CM", aCells["PageHeight"].unit);
            Assert.Equal(21d.ToInches(VisioMeasurementUnit.Centimeters), XmlConvert.ToDouble(aCells["PageHeight"].val!), 12);
            Assert.Equal(("0.1181102362204724", "MM"), aCells["ShdwOffsetX"]);
            Assert.Equal(("-0.1181102362204724", "MM"), aCells["ShdwOffsetY"]);
            Assert.Equal(("60", null), aCells["ColorSchemeIndex"]);
            Assert.Equal(("60", null), aCells["EffectSchemeIndex"]);
            Assert.Equal(("60", null), aCells["ConnectorSchemeIndex"]);
            Assert.Equal(("60", null), aCells["FontSchemeIndex"]);
            Assert.Equal(("60", null), aCells["ThemeIndex"]);

            string expectedMetricScale = "0.39370078740157477";
            Assert.Equal(expectedMetricScale, aCells["PageScale"].val);
            Assert.Equal("CM", aCells["PageScale"].unit);
            Assert.Equal(expectedMetricScale, aCells["DrawingScale"].val);
            Assert.Equal("CM", aCells["DrawingScale"].unit);
        }

        [Fact]
        public void ShapeAndViewNumbersWriteTheSameTextOnEveryFramework() {
            string target = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            try {
                VisioDocument document = VisioDocument.Create(target);
                VisioPage page = document.AddPage("Page-1", OfficeLength.Centimeters(29.7), OfficeLength.Centimeters(21)).WithUnit(VisioMeasurementUnit.Centimeters);
                page.ViewCenterX = OfficeLength.Inches(5.846456692913386);
                page.AddRectangleAtPin(OfficeLength.Millimeters(50), OfficeLength.Millimeters(50), OfficeLength.Millimeters(40), OfficeLength.Millimeters(10));
                document.Save();

                using FileStream stream = File.OpenRead(target);
                using ZipArchive zip = new(stream, ZipArchiveMode.Read);
                XNamespace v = "http://schemas.microsoft.com/office/visio/2012/main";
                XElement pageElement = PackageEntries.ReadXml(zip, "visio/pages/pages.xml").Root!.Element(v + "Page")!;
                Assert.Equal(5.846456692913386, XmlConvert.ToDouble(pageElement.Attribute("ViewCenterX")!.Value), 6);
                XElement shape = PackageEntries.ReadXml(zip, "visio/pages/page1.xml").Descendants(v + "Shape").Single();
                // 40 mm is 1.574803149606299 inches; .NET Framework's "F15" printed it as 1.5748031496063.
                Assert.Equal("1.574803149606299", (string?)shape.Elements(v + "Cell").Single(cell => (string?)cell.Attribute("N") == "Width").Attribute("V"));
            } finally {
                File.Delete(target);
            }
        }

        [Fact]
        public void PagesXmlMatches_DrawingWithInfoAndShapes() {
            string target = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            VisioDocument document = VisioDocument.Create(target);
            VisioPage page = document.AddPage("Page-1"); // default A4 portrait in inches
            page.ViewScale = 0.98777777777778;
            page.ViewCenterX = OfficeLength.Inches(4.1233127451916);
            page.ViewCenterY = OfficeLength.Inches(5.3993251292534);
            document.Save();

            using FileStream expectedStream = File.OpenRead(Path.Combine(AssetsPath, "VisioTemplates", "DrawingWithInfoAndShapes.vsdx"));
            using ZipArchive expected = new(expectedStream, ZipArchiveMode.Read);
            using FileStream actualStream = File.OpenRead(target);
            using ZipArchive actual = new(actualStream, ZipArchiveMode.Read);
            var exp = PackageEntries.ReadXml(expected, "visio/pages/pages.xml");
            var act = PackageEntries.ReadXml(actual, "visio/pages/pages.xml");
            XNamespace v = "http://schemas.microsoft.com/office/visio/2012/main";
            var ePage = exp.Root!.Element(v + "Page")!;
            var aPage = act.Root!.Element(v + "Page")!;
            string? expectedViewScaleAttr = ePage.Attribute("ViewScale")?.Value;
            string? actualViewScaleAttr = aPage.Attribute("ViewScale")?.Value;
            Assert.NotNull(expectedViewScaleAttr);
            Assert.NotNull(actualViewScaleAttr);
            Assert.Equal(XmlConvert.ToDouble(expectedViewScaleAttr), XmlConvert.ToDouble(actualViewScaleAttr));
            Assert.Equal(XmlConvert.ToDouble(ePage.Attribute("ViewCenterX")!.Value), XmlConvert.ToDouble(aPage.Attribute("ViewCenterX")!.Value), 6);
            Assert.Equal(XmlConvert.ToDouble(ePage.Attribute("ViewCenterY")!.Value), XmlConvert.ToDouble(aPage.Attribute("ViewCenterY")!.Value), 6);
            var eCells = ePage.Element(v + "PageSheet")!.Elements(v + "Cell").ToDictionary(c => (string)c.Attribute("N")!, c => (val: (string?)c.Attribute("V"), unit: (string?)c.Attribute("U")));
            var aCells = aPage.Element(v + "PageSheet")!.Elements(v + "Cell").ToDictionary(c => (string)c.Attribute("N")!, c => (val: (string?)c.Attribute("V"), unit: (string?)c.Attribute("U")));
            // Check a key subset only for portrait defaults
            void Eq(string n) { Assert.Equal(eCells[n], aCells[n]); }
            Eq("PageWidth"); Eq("PageHeight");

            string expectedImperialScale = XmlConvert.ToString(1d.ToInches(VisioMeasurementUnit.Inches));
            Assert.Equal(expectedImperialScale, aCells["PageScale"].val);
            Assert.Equal("IN", aCells["PageScale"].unit);
            Assert.Equal(expectedImperialScale, aCells["DrawingScale"].val);
            Assert.Equal("IN", aCells["DrawingScale"].unit);
        }
    }
}

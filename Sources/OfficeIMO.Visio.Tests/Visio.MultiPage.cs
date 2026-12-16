using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Tests {
    public class VisioMultiPage {
        [Fact]
        public void CanRoundTripMultiplePages() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            try {
                VisioDocument document = VisioDocument.Create(filePath);

                VisioPage firstPage = document.AddPage("Page1");
                firstPage.ViewScale = 1.25;
                firstPage.ViewCenterX = OfficeLength.Inches(4);
                firstPage.ViewCenterY = OfficeLength.Inches(5);

                VisioShape firstShape = new("1", OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(2), OfficeLength.Inches(1), "First");
                firstShape.Name = "FirstShape";
                VisioShape secondShape = new("2", OfficeLength.Inches(4), OfficeLength.Inches(3), OfficeLength.Inches(1.5), OfficeLength.Inches(1), "Second");
                secondShape.Name = "SecondShape";
                firstPage.ShapeList.Add(firstShape);
                firstPage.ShapeList.Add(secondShape);

                VisioConnector connector = new("C1", firstShape, secondShape) {
                    RoutingKind = ConnectorKind.RightAngle,
                    Label = "Connector 1"
                };
                firstPage.ConnectorList.Add(connector);

                VisioPage secondPage = document.AddPage("Page2");
                secondPage.ViewScale = 0.75;
                secondPage.ViewCenterX = OfficeLength.Inches(3);
                secondPage.ViewCenterY = OfficeLength.Inches(2.5);

                VisioShape thirdShape = new("3", OfficeLength.Inches(2), OfficeLength.Inches(2), OfficeLength.Inches(1), OfficeLength.Inches(1), "Third");
                VisioShape fourthShape = new("4", OfficeLength.Inches(5), OfficeLength.Inches(1.5), OfficeLength.Inches(1.25), OfficeLength.Inches(1.25), "Fourth");
                secondPage.ShapeList.Add(thirdShape);
                secondPage.ShapeList.Add(fourthShape);

                document.Save();

                VisioDocument reloaded = VisioDocument.Load(filePath);

                Assert.Equal(2, reloaded.Pages.Count);
                Assert.Equal(new[] { "Page1", "Page2" }, reloaded.Pages.Select(p => p.Name));

                VisioPage reloadedFirstPage = reloaded.Pages[0];
                Assert.Equal(1.25, reloadedFirstPage.ViewScale, 5);
                Assert.Equal(4, reloadedFirstPage.ViewCenterX.ToInches(), 5);
                Assert.Equal(5, reloadedFirstPage.ViewCenterY.ToInches(), 5);
                Assert.Equal(new[] { "1", "2" }, reloadedFirstPage.Shapes.Select(s => s.Id));
                Assert.Single(reloadedFirstPage.Connectors);
                VisioConnector reloadedConnector = reloadedFirstPage.Connectors.Single();
                Assert.Equal("C1", reloadedConnector.Id);
                Assert.Equal(ConnectorKind.RightAngle, reloadedConnector.RoutingKind);
                Assert.Equal("Connector 1", reloadedConnector.Label);
                Assert.Equal("1", reloadedConnector.From?.Id);
                Assert.Equal("2", reloadedConnector.To?.Id);

                VisioPage reloadedSecondPage = reloaded.Pages[1];
                Assert.Equal(0.75, reloadedSecondPage.ViewScale, 5);
                Assert.Equal(3, reloadedSecondPage.ViewCenterX.ToInches(), 5);
                Assert.Equal(2.5, reloadedSecondPage.ViewCenterY.ToInches(), 5);
                Assert.Equal(new[] { "3", "4" }, reloadedSecondPage.Shapes.Select(s => s.Id));
                Assert.Empty(reloadedSecondPage.Connectors);
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void ContentTypesIncludesAllPageOverrides() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            try {
                VisioDocument document = VisioDocument.Create(filePath);
                document.AddPage("Alpha");
                document.AddPage("Beta");
                document.AddPage("Gamma");

                document.Save();

                using FileStream stream = File.OpenRead(filePath);
                using ZipArchive archive = new(stream, ZipArchiveMode.Read);
                ZipArchiveEntry? contentTypesEntry = archive.GetEntry("[Content_Types].xml");
                Assert.NotNull(contentTypesEntry);

                List<string> pagePartNames = archive.Entries
                    .Where(entry => entry.FullName.StartsWith("visio/pages/", StringComparison.OrdinalIgnoreCase)
                        && entry.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)
                        && !string.Equals(entry.FullName, "visio/pages/pages.xml", StringComparison.OrdinalIgnoreCase))
                    .Select(entry => "/" + entry.FullName.TrimStart('/'))
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .ToList();

                Assert.Equal(3, pagePartNames.Count);

                using Stream contentStream = contentTypesEntry!.Open();
                XDocument documentXml = XDocument.Load(contentStream);
                XNamespace ct = "http://schemas.openxmlformats.org/package/2006/content-types";
                List<XElement> overrideElements = documentXml.Root?
                    .Elements(ct + "Override")
                    .ToList() ?? new List<XElement>();

                foreach (string partName in pagePartNames) {
                    List<XElement> matches = overrideElements
                        .Where(element => string.Equals((string?)element.Attribute("PartName"), partName, StringComparison.OrdinalIgnoreCase))
                        .ToList();

                    Assert.Single(matches);
                    Assert.Equal("application/vnd.ms-visio.page+xml", (string?)matches[0].Attribute("ContentType"));
                }

                int uniquePageOverrideCount = overrideElements
                    .Where(element => string.Equals((string?)element.Attribute("ContentType"), "application/vnd.ms-visio.page+xml", StringComparison.OrdinalIgnoreCase))
                    .Select(element => (string?)element.Attribute("PartName"))
                    .Where(name => !string.IsNullOrEmpty(name))
                    .Select(name => name!)
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .Count();

                Assert.Equal(pagePartNames.Count, uniquePageOverrideCount);
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void AutoPageIdsSkipExplicitlyReservedIds() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            try {
                VisioDocument document = VisioDocument.Create(filePath);
                VisioPage first = document.AddPage("Explicit", id: 1);
                VisioPage second = document.AddPage("Auto");
                VisioPage third = document.AddPage("Auto-2");

                Assert.Equal(1, first.Id);
                Assert.Equal(0, second.Id);
                Assert.Equal(2, third.Id);

                document.Save();

                VisioDocument loaded = VisioDocument.Load(filePath);
                Assert.Equal(new[] { 1, 0, 2 }, loaded.Pages.Select(page => page.Id));
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void AddPageRejectsNegativeExplicitIds() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));

            Assert.Throws<ArgumentOutOfRangeException>(() => document.AddPage("Invalid", id: -1));
        }
    }
}

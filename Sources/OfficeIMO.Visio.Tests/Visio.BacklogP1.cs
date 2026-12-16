using System.IO.Packaging;
using System.Xml.Linq;
using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Tests {
    public class VisioBacklogP1 {
        [Fact]
        public void DefaultConnectorKindIsDynamicAcrossApis() {
            VisioPage page = new("Page-1");
            VisioShape left = new("1", OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), "Left");
            VisioShape right = new("2", OfficeLength.Inches(3), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), "Right");
            page.ShapeList.Add(left);
            page.ShapeList.Add(right);

            VisioConnector constructorConnector = new(left, right);
            VisioConnector pageConnector = page.AddConnector(left, right);

            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            document
                .AddPageWith("Page1", p => {
                    p.AddRectangleAtPin("left", OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), "Left");
                    p.AddRectangleAtPin("right", OfficeLength.Inches(3), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), "Right");
                    p.ConnectIds("left", "right");
                });

            VisioConnector fluentConnector = Assert.Single(document.Pages[0].Connectors);

            Assert.Equal(ConnectorKind.Dynamic, constructorConnector.RoutingKind);
            Assert.Equal(ConnectorKind.Dynamic, pageConnector.RoutingKind);
            Assert.Equal(ConnectorKind.Dynamic, fluentConnector.RoutingKind);
        }

        [Fact]
        public void SaveDoesNotMutateAutoMasteredShapeState() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioDocument document = VisioDocument.Create(filePath);
            document.UseMastersByDefault = true;

            VisioPage page = document.AddPage("Page-1");
            VisioShape shape = new("shape") {
                NameU = "Rectangle",
                PinX = OfficeLength.Inches(2),
                PinY = OfficeLength.Inches(3
            )};
            page.ShapeList.Add(shape);

            document.Save();

            Assert.Null(shape.Master);
            Assert.Equal(0, shape.Width.ToInches());
            Assert.Equal(0, shape.Height.ToInches());
            Assert.Equal(0, shape.LocPinX.ToInches());
            Assert.Equal(0, shape.LocPinY.ToInches());
        }

        [Fact]
        public void NativeDuplicateShapeIdsThrowHelpfulError() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                document
                    .AddPageWith("Page1", p => {
                        p.AddRectangleAtPin("dup", OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), "Left");
                        p.AddCircleAtPin("dup", OfficeLength.Inches(3), OfficeLength.Inches(1), OfficeLength.Inches(1), "Right");
                    })
                    );

            Assert.Contains("dup", exception.Message);
            Assert.Single(document.GetPage(0).Shapes);
        }

        [Fact]
        public void SaveRejectsDuplicateIdsAcrossPageObjects() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Page-1");

            page.ShapeList.Add(new VisioShape("dup", OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), "First"));
            AddRawShape(page, new VisioShape("dup", OfficeLength.Inches(3), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), "Second"));

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() => document.Save());
            Assert.Contains("dup", exception.Message);
        }

        [Fact]
        public void PageRejectsDuplicateIdsBeforeSaveAcrossShapesAndConnectors() {
            VisioPage page = new("Page-1");
            VisioShape left = new("1", OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), "Left");
            VisioShape right = new("2", OfficeLength.Inches(3), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), "Right");
            page.ShapeList.Add(left);
            page.ShapeList.Add(right);

            InvalidOperationException connectorCollision = Assert.Throws<InvalidOperationException>(() =>
                page.AddConnector("1", left, right, ConnectorKind.Dynamic));

            Assert.Contains("already used", connectorCollision.Message);

            page.AddConnector("3", left, right, ConnectorKind.Dynamic);

            InvalidOperationException shapeCollision = Assert.Throws<InvalidOperationException>(() =>
                page.ShapeList.Add(new VisioShape("3", OfficeLength.Inches(5), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), "Duplicate")));

            Assert.Contains("already used", shapeCollision.Message);
        }

        [Fact]
        public void PageRejectsShapeAlreadyOwnedByAnotherPage() {
            VisioPage firstPage = new("First");
            VisioPage secondPage = new("Second");
            firstPage.ShapeList.Add(new VisioShape("existing", OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), "Existing"));
            VisioShape shared = new("shared", OfficeLength.Inches(3), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), "Shared");
            firstPage.ShapeList.Add(shared);

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                secondPage.ShapeList.Add(shared));

            Assert.Contains("another page", exception.Message);
            Assert.Contains(shared, firstPage.Shapes);
            Assert.Empty(secondPage.Shapes);
            Assert.Throws<InvalidOperationException>(() =>
                shared.ChildList.Add(new VisioShape("existing", OfficeLength.Inches(0), OfficeLength.Inches(0), OfficeLength.Inches(1), OfficeLength.Inches(1), "Collision")));

            VisioShape nestedCandidate = new("nested", OfficeLength.Inches(5), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), "Nested");
            firstPage.ShapeList.Add(nestedCandidate);
            VisioShape destinationParent = new("destination", OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), "Destination");
            secondPage.ShapeList.Add(destinationParent);

            InvalidOperationException nestedException = Assert.Throws<InvalidOperationException>(() =>
                destinationParent.ChildList.Add(nestedCandidate));

            Assert.Contains("another page", nestedException.Message);
            Assert.Contains(nestedCandidate, firstPage.Shapes);
            Assert.Empty(destinationParent.Children);
        }

        [Fact]
        public void GeneratedConnectorIdsSkipExistingShapeAndConnectorIds() {
            VisioPage page = new("Page-1");
            VisioShape left = new("1", OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), "Left");
            VisioShape right = new("2", OfficeLength.Inches(3), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), "Right");
            page.ShapeList.Add(left);
            page.ShapeList.Add(right);
            page.AddConnector("3", left, right, ConnectorKind.Dynamic);

            VisioConnector generated = page.AddConnector(left, right);

            Assert.Equal("4", generated.Id);
        }

        private static void AddRawShape(VisioPage page, VisioShape shape) {
            var shapes = Assert.IsType<System.Collections.Generic.List<VisioShape>>(typeof(VisioPage)
                .GetField("_shapes", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)!
                .GetValue(page));
            shapes.Add(shape);
        }

        [Fact]
        public void MastersWithCollidingIdsAreRemappedAndRoundTrip() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Page-1");

            VisioMaster rectangleMaster = new("2", "Rectangle", new VisioShape("1", OfficeLength.Inches(0), OfficeLength.Inches(0), OfficeLength.Inches(2), OfficeLength.Inches(1), string.Empty) { NameU = "Rectangle" });
            VisioMaster ellipseMaster = new("2", "Ellipse", new VisioShape("1", OfficeLength.Inches(0), OfficeLength.Inches(0), OfficeLength.Inches(2), OfficeLength.Inches(1), string.Empty) { NameU = "Ellipse" });

            VisioShape rectangle = new("1", OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(2), OfficeLength.Inches(1), "Rectangle") { NameU = "Rectangle", Master = rectangleMaster };
            VisioShape ellipse = new("2", OfficeLength.Inches(4), OfficeLength.Inches(1), OfficeLength.Inches(2), OfficeLength.Inches(1), "Ellipse") { NameU = "Ellipse", Master = ellipseMaster };
            page.ShapeList.Add(rectangle);
            page.ShapeList.Add(ellipse);

            document.Save();

            using (Package package = Package.Open(filePath, FileMode.Open, FileAccess.Read)) {
                XNamespace ns = "http://schemas.microsoft.com/office/visio/2012/main";
                XDocument pageDoc = XDocument.Load(package.GetPart(new Uri("/visio/pages/page1.xml", UriKind.Relative)).GetStream());
                XElement[] shapes = pageDoc.Root?.Element(ns + "Shapes")?.Elements(ns + "Shape").ToArray() ?? Array.Empty<XElement>();
                string? firstMasterId = shapes[0].Attribute("Master")?.Value;
                string? secondMasterId = shapes[1].Attribute("Master")?.Value;

                Assert.False(string.IsNullOrWhiteSpace(firstMasterId));
                Assert.False(string.IsNullOrWhiteSpace(secondMasterId));
                Assert.NotEqual(firstMasterId, secondMasterId);

                XDocument mastersDoc = XDocument.Load(package.GetPart(new Uri("/visio/masters/masters.xml", UriKind.Relative)).GetStream());
                string[] masterIds = mastersDoc.Root?.Elements(ns + "Master").Select(m => m.Attribute("ID")?.Value ?? string.Empty).ToArray() ?? Array.Empty<string>();
                Assert.Equal(2, masterIds.Length);
                Assert.Equal(2, masterIds.Distinct(StringComparer.Ordinal).Count());
            }

            VisioDocument loaded = VisioDocument.Load(filePath);
            Assert.Equal("Rectangle", loaded.Pages[0].Shapes[0].Master?.NameU);
            Assert.Equal("Ellipse", loaded.Pages[0].Shapes[1].Master?.NameU);
        }
    }
}

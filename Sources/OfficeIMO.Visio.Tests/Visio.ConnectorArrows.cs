using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Tests {
    public class VisioConnectorArrows {
        [Fact]
        public void ConnectorRoundTripsKindArrowsAndLabel() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Page-1");
            VisioShape start = new("1", OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), "Start");
            VisioShape end = new("2", OfficeLength.Inches(3), OfficeLength.Inches(2), OfficeLength.Inches(1), OfficeLength.Inches(1), "End");
            page.ShapeList.Add(start);
            page.ShapeList.Add(end);

            VisioConnector connector = new VisioConnector(start, end) {
                RoutingKind = ConnectorKind.RightAngle,
                StartArrow = OfficeLineMarkerKind.Arrow,
                EndArrow = OfficeLineMarkerKind.Triangle,
                Label = "A to B"
            };
            page.ConnectorList.Add(connector);
            document.Save();

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioConnector loadedConnector = loaded.Pages[0].Connectors[0];

            Assert.Equal(ConnectorKind.RightAngle, loadedConnector.RoutingKind);
            Assert.Equal(OfficeLineMarkerKind.Arrow, loadedConnector.StartArrow);
            Assert.Equal(OfficeLineMarkerKind.Triangle, loadedConnector.EndArrow);
            Assert.Equal("A to B", loadedConnector.Label);
        }
    }
}

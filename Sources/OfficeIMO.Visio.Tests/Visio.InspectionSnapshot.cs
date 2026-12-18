using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Tests {
    public class VisioInspectionSnapshotTests {
        [Fact]
        public void InspectionSnapshotCapturesStableStructureAndSemanticData() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioDocument document = VisioDocument.Create(filePath);
            document.Properties.Title = "Inspection sample";
            document.Properties.Author = "OfficeIMO";
            document.PackageTheme = new VisioPackageTheme { Name = "Premium Blue" };
            document.UseMastersByDefault = true;
            VisioPage page = document.AddPage("Topology", OfficeLength.Inches(8), OfficeLength.Inches(5));
            VisioShape gateway = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.7, page.DefaultUnit)), "Gateway");
            gateway.NameU = "Rectangle";
            gateway.SetShapeData("Owner", "Platform", "Owner", VisioShapeDataType.String);
            gateway.SetUserCell(VisioSemanticUserCells.Kind, "Gateway", "STR", prompt: "semantic kind");
            gateway.SetShapeData("Tier", "Edge");
            VisioShape service = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.7, page.DefaultUnit)), "Service");
            VisioConnector connector = page.AddConnector(gateway, service, ConnectorKind.Dynamic, VisioSide.Right, VisioSide.Left)
                .RouteOrthogonal()
                .PlaceLabel(0.5);
            connector.Label = "HTTPS";
            connector.SetShapeData("Protocol", "TLS", "Protocol", VisioShapeDataType.String);
            page.AddCallout(service, "service-note", "SLO: 99.9%", VisioSide.Bottom);

            VisioInspectionSnapshot snapshot = document.Inspect();
            string text = snapshot.ToText();

            Assert.Equal("Inspection sample", snapshot.Title);
            Assert.Equal("Premium Blue", snapshot.ThemeType);
            VisioInspectionPageSnapshot pageSnapshot = Assert.Single(snapshot.Pages);
            Assert.True(snapshot.ShapeCount >= 3);
            VisioInspectionConnectorSnapshot connectorSnapshot = Assert.Single(pageSnapshot.Connectors, item => item.Label == "HTTPS");
            Assert.True(connectorSnapshot.HasLabelPlacement);
            Assert.Equal(0.5, connectorSnapshot.LabelPosition);
            Assert.Equal(0, connectorSnapshot.LabelOffsetX?.ToInches());
            Assert.Equal(0, connectorSnapshot.LabelOffsetY?.ToInches());
            Assert.Equal(1.25, connectorSnapshot.LabelWidth?.ToInches());
            Assert.Equal(0.3, connectorSnapshot.LabelHeight?.ToInches());
            Assert.Equal(3.5, connectorSnapshot.LabelResolvedPinX?.ToInches());
            Assert.Equal(3.5, connectorSnapshot.LabelResolvedPinY?.ToInches());
            Assert.Equal(0.625, connectorSnapshot.LabelLocPinX?.ToInches());
            Assert.Equal(0.15, connectorSnapshot.LabelLocPinY?.ToInches());
            VisioInspectionShapeSnapshot gatewaySnapshot = Assert.Single(pageSnapshot.Shapes, shape => shape.Id == gateway.Id);
            Assert.Equal("Gateway", gatewaySnapshot.UserCells.Single(cell => cell.Name == VisioSemanticUserCells.Kind).Value);
            Assert.Equal("Platform", gatewaySnapshot.ShapeData.Single(row => row.Name == "Owner").Value);
            Assert.Equal("Edge", gatewaySnapshot.Data["Tier"]);
            Assert.Single(gatewaySnapshot.ConnectionPoints);
            Assert.Equal(1.4, gatewaySnapshot.ConnectionPoints[0].X.ToInches(), 6);
            Assert.Equal(0.35, gatewaySnapshot.ConnectionPoints[0].Y.ToInches(), 6);
            Assert.Contains("document.title=Inspection sample", text, StringComparison.Ordinal);
            Assert.Contains("document.theme=Premium Blue", text, StringComparison.Ordinal);
            Assert.Contains("page[" + page.Id + ":Topology].shape[" + gateway.Id + "].connectionPointCount=1", text, StringComparison.Ordinal);
            Assert.Contains("page[" + page.Id + ":Topology].shape[" + gateway.Id + "].connectionPoint[0].dirX=-1", text, StringComparison.Ordinal);
            Assert.Contains("page[" + page.Id + ":Topology].shape[" + gateway.Id + "].shapeData[Owner].value=Platform", text, StringComparison.Ordinal);
            Assert.Contains("page[" + page.Id + ":Topology].connector[" + connector.Id + "].label=HTTPS", text, StringComparison.Ordinal);
            Assert.Contains("page[" + page.Id + ":Topology].connector[" + connector.Id + "].labelPosition=0.5", text, StringComparison.Ordinal);
            Assert.Contains("page[" + page.Id + ":Topology].connector[" + connector.Id + "].labelResolvedPinX=3.5", text, StringComparison.Ordinal);
            Assert.Contains("page[" + page.Id + ":Topology].connector[" + connector.Id + "].labelWidth=1.25", text, StringComparison.Ordinal);
            Assert.Contains("isCallout=true", text, StringComparison.Ordinal);
        }

        [Fact]
        public void InspectionDiffReportsChangedAndAddedPaths() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Diff", OfficeLength.Inches(6), OfficeLength.Inches(4));
            VisioShape start = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Start");

            VisioInspectionSnapshot before = document.Inspect();

            start.Text = "Renamed";
            page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Added");
            VisioInspectionSnapshot after = document.Inspect();

            VisioInspectionDiff diff = before.Diff(after);

            Assert.True(diff.HasDifferences);
            Assert.Contains(diff.Differences, difference =>
                difference.Kind == VisioInspectionDifferenceKind.Changed &&
                difference.Path == "page[" + page.Id + ":Diff].shape[" + start.Id + "].text" &&
                difference.Expected == "Start" &&
                difference.Actual == "Renamed");
            Assert.Contains(diff.Differences, difference =>
                difference.Kind == VisioInspectionDifferenceKind.Added &&
                difference.Path.EndsWith(".text", StringComparison.Ordinal) &&
                difference.Actual == "Added");
        }

        [Fact]
        public void InspectionSnapshotRoundTripsLoadedShapeData() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("RoundTrip", OfficeLength.Inches(6), OfficeLength.Inches(4));
            VisioShape node = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Node");
            node.SetShapeData("Criticality", "Tier 0", "Criticality", VisioShapeDataType.String);
            document.Save();

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioInspectionSnapshot snapshot = loaded.Inspect();

            VisioInspectionShapeSnapshot loadedNode = Assert.Single(snapshot.Pages[0].Shapes, shape => shape.Text == "Node");
            Assert.Equal("Tier 0", loadedNode.ShapeData.Single(row => row.Name == "Criticality").Value);
        }

        [Fact]
        public void InspectionSnapshotEscapesLineValuesAndDelimiterKeys() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Escapes", OfficeLength.Inches(6), OfficeLength.Inches(4));
            VisioShape node = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Line 1\nLine 2");
            node.SetShapeData("owner=team\nprimary", "value=one\nvalue two");

            VisioInspectionSnapshot before = document.Inspect();
            string text = before.ToText();
            string normalized = text.Replace("\r\n", "\n");

            Assert.Contains(@"Line 1\nLine 2", text, StringComparison.Ordinal);
            Assert.Contains(@"data[owner\=team\nprimary]=value=one\nvalue two", text, StringComparison.Ordinal);
            Assert.DoesNotContain("Line 1\nLine 2", normalized, StringComparison.Ordinal);

            node.Text = "Line 1\nChanged";
            VisioInspectionDiff diff = before.Diff(document.Inspect());

            Assert.Contains(diff.Differences, difference =>
                difference.Kind == VisioInspectionDifferenceKind.Changed &&
                difference.Path == "page[" + page.Id + ":Escapes].shape[" + node.Id + "].text" &&
                difference.Expected == "Line 1\nLine 2" &&
                difference.Actual == "Line 1\nChanged");
            Assert.Contains(@"expected=Line 1\nLine 2 actual=Line 1\nChanged", diff.ToText(), StringComparison.Ordinal);
        }

        [Fact]
        public void InspectionSnapshotPagePathsIncludePageIdForDuplicateNames() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage first = document.AddPage("Same", OfficeLength.Inches(6), OfficeLength.Inches(4));
            VisioPage second = document.AddPage("Same", OfficeLength.Inches(6), OfficeLength.Inches(4));
            VisioShape firstShape = first.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, first.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, first.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, first.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, first.DefaultUnit)), "First");
            VisioShape secondShape = second.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, second.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, second.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, second.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, second.DefaultUnit)), "Second");

            string text = document.Inspect().ToText();

            Assert.Contains("page[" + first.Id + ":Same].shape[" + firstShape.Id + "].text=First", text, StringComparison.Ordinal);
            Assert.Contains("page[" + second.Id + ":Same].shape[" + secondShape.Id + "].text=Second", text, StringComparison.Ordinal);
        }

        [Fact]
        public void InspectionDiffReportsConnectorLabelCoordinateMovement() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Labels", OfficeLength.Inches(6), OfficeLength.Inches(4));
            VisioShape start = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Start");
            VisioShape end = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "End");
            VisioConnector connector = page.AddConnector(start, end, ConnectorKind.RightAngle, VisioSide.Right, VisioSide.Left)
                .PlaceLabel(0.5);
            connector.Label = "Moved";

            VisioInspectionSnapshot before = document.Inspect();

            connector.LabelPlacement = VisioConnectorLabelPlacement.Along(0.5, offsetY: OfficeLength.Inches(0.25));
            VisioInspectionDiff diff = before.Diff(document.Inspect());

            Assert.Contains(diff.Differences, difference =>
                difference.Kind == VisioInspectionDifferenceKind.Changed &&
                difference.Path == "page[" + page.Id + ":Labels].connector[" + connector.Id + "].labelResolvedPinY" &&
                difference.Expected == "2" &&
                difference.Actual == "2.25");
        }

        [Fact]
        public void InspectionSnapshotResolvesGroupedConnectorEndpointLabelsInPageCoordinates() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("Grouped labels", OfficeLength.Inches(8), OfficeLength.Inches(5));
            VisioShape source = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Source");
            VisioShape group = new("group") {
                Type = "Group",
                PinX = OfficeLength.Inches(5),
                PinY = OfficeLength.Inches(10),
                Width = OfficeLength.Inches(1),
                Height = OfficeLength.Inches(1),
                LocPinX = OfficeLength.Inches(0.5),
                LocPinY = OfficeLength.Inches(0.5
            )};
            VisioShape child = new("child", OfficeLength.Inches(0.5), OfficeLength.Inches(-6), OfficeLength.Inches(1), OfficeLength.Inches(1), "Child");
            group.ChildList.Add(child);
            page.ShapeList.Add(group);
            VisioConnector connector = page.AddConnector(source, child, ConnectorKind.Dynamic, VisioSide.Right, VisioSide.Left)
                .PlaceLabel(0.5);

            VisioInspectionConnectorSnapshot snapshot = Assert.Single(document.Inspect().Pages[0].Connectors);

            Assert.Equal(connector.Id, snapshot.Id);
            Assert.Equal(2.95, snapshot.LabelResolvedPinX?.ToInches());
            Assert.Equal(3.5, snapshot.LabelResolvedPinY?.ToInches());
        }
    }
}

using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Tests {
    public class VisioQualityTests {
        [Fact]
        public void VisualQualityAnalyzerReportsObviousLayoutProblems() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("Quality", OfficeLength.Inches(6), OfficeLength.Inches(4));
            VisioShape first = new VisioShape("first", OfficeLength.Inches(1.5), OfficeLength.Inches(1), OfficeLength.Inches(2), OfficeLength.Inches(1), "First");
            VisioShape second = new VisioShape("second", OfficeLength.Inches(2.1), OfficeLength.Inches(1), OfficeLength.Inches(2), OfficeLength.Inches(1), "Second");
            page.ShapeList.Add(first);
            page.ShapeList.Add(second);
            page.ShapeList.Add(new VisioShape("outside", OfficeLength.Inches(6.4), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), "Outside"));

            VisioShape source = new VisioShape("source", OfficeLength.Inches(0.7), OfficeLength.Inches(3), OfficeLength.Inches(0.8), OfficeLength.Inches(0.5), "Source");
            VisioShape obstacle = new VisioShape("obstacle", OfficeLength.Inches(3), OfficeLength.Inches(3), OfficeLength.Inches(0.9), OfficeLength.Inches(0.9), "Obstacle");
            VisioShape target = new VisioShape("target", OfficeLength.Inches(5.3), OfficeLength.Inches(3), OfficeLength.Inches(0.8), OfficeLength.Inches(0.5), "Target");
            page.ShapeList.Add(source);
            page.ShapeList.Add(obstacle);
            page.ShapeList.Add(target);
            VisioConnector connector = page.AddConnector(source, target, ConnectorKind.Straight, VisioSide.Right, VisioSide.Left)
                .PlaceLabelAt(OfficeLength.Inches(6.4), OfficeLength.Inches(4.2), width: OfficeLength.Inches(1.2), height: OfficeLength.Inches(0.3));
            connector.Label = "outside label";

            var issues = page.AnalyzeVisualQuality(new VisioDiagramQualityOptions {
                RequireConnectorLabels = true
            });

            Assert.Contains(issues, issue => issue.Kind == "ShapeOverlap" && issue.ShapeId == first.Id && issue.OtherShapeId == second.Id);
            Assert.Contains(issues, issue => issue.Kind == "ShapeOutsidePage" && issue.ShapeId == "outside");
            Assert.Contains(issues, issue => issue.Kind == "ConnectorCrossesShape" && issue.ShapeId == obstacle.Id && issue.ConnectorId == connector.Id);
            Assert.Contains(issues, issue => issue.Kind == "ConnectorLabelOutsidePage" && issue.ConnectorId == connector.Id);
        }

        [Fact]
        public void VisualQualityReportWritesDeterministicProofText() {
            VisioDiagramQualityIssue[] issues = {
                new(
                    OfficeDiagnosticSeverity.Warning,
                    "ShapeOverlap",
                    "Shapes overlap",
                    pageName: "Main",
                    shapeId: "a",
                    otherShapeId: "b"),
                new(
                    OfficeDiagnosticSeverity.Information,
                    "ConnectorMissingLabel",
                    "Connector has no label",
                    pageName: "Main",
                    connectorId: "c1")
            };

            string proof = new VisioDiagramQualityReport(issues).ToText();

            Assert.Contains("quality.isClean=false", proof);
            Assert.Contains("quality.issueCount=2", proof);
            Assert.Contains("quality.warningCount=1", proof);
            Assert.Contains("quality.informationCount=1", proof);
            Assert.Contains("quality.issueKinds=ConnectorMissingLabel,ShapeOverlap", proof);
            Assert.Contains("quality.issue[0].severity=Information", proof);
            Assert.Contains("quality.issue[0].connector=c1", proof);
            Assert.Contains("quality.issue[1].severity=Warning", proof);
            Assert.Contains("quality.issue[1].shape=a", proof);
            Assert.Contains("quality.issue[1].otherShape=b", proof);
        }

        [Fact]
        public void VisualQualityAnalyzerReportsConnectorLabelShapeOverlaps() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("LabelShapes", OfficeLength.Inches(7), OfficeLength.Inches(5));
            VisioShape source = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Source");
            VisioShape obstacle = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), "Obstacle");
            VisioShape target = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Target");
            VisioConnector connector = page.AddConnector(source, target, ConnectorKind.Straight, VisioSide.Right, VisioSide.Left)
                .PlaceLabelAt(OfficeLength.Inches(3), OfficeLength.Inches(2), width: OfficeLength.Inches(1.2), height: OfficeLength.Inches(0.4));
            connector.Label = "covers node";

            IReadOnlyList<VisioDiagramQualityIssue> issues = page.AnalyzeVisualQuality(new VisioDiagramQualityOptions {
                CheckShapeOverlaps = false,
                CheckConnectorShapeIntersections = false
            });

            Assert.Contains(issues, issue =>
                issue.Kind == "ConnectorLabelOverlapsShape" &&
                issue.ShapeId == obstacle.Id &&
                issue.ConnectorId == connector.Id);
        }

        [Fact]
        public void VisualQualityAnalyzerIgnoresBackgroundSurfaceLabelOverlaps() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("BackgroundLabel", OfficeLength.Inches(7), OfficeLength.Inches(5));
            VisioShape background = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), "Region");
            background.SetUserCell("OfficeIMO.Kind", "BackgroundSurface", "STR");
            VisioShape source = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Source");
            VisioShape target = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Target");
            VisioConnector connector = page.AddConnector(source, target, ConnectorKind.Straight, VisioSide.Right, VisioSide.Left)
                .PlaceLabelAt(OfficeLength.Inches(3), OfficeLength.Inches(2), width: OfficeLength.Inches(1.2), height: OfficeLength.Inches(0.4));
            connector.Label = "inside region";

            IReadOnlyList<VisioDiagramQualityIssue> issues = page.AnalyzeVisualQuality(new VisioDiagramQualityOptions {
                CheckShapeOverlaps = false,
                CheckConnectorShapeIntersections = false
            });

            Assert.DoesNotContain(issues, issue =>
                issue.Kind == "ConnectorLabelOverlapsShape" &&
                issue.ShapeId == background.Id &&
                issue.ConnectorId == connector.Id);
        }

        [Fact]
        public void VisualQualityAnalyzerIgnoresGeneratedBackgroundCaptionAdornments() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("BackgroundCaption", OfficeLength.Inches(7), OfficeLength.Inches(5));
            VisioShape background = new("zone", OfficeLength.Inches(3), OfficeLength.Inches(2), OfficeLength.Inches(4), OfficeLength.Inches(2), string.Empty) { NameU = "Rectangle" };
            page.ShapeList.Add(background);
            background.SetUserCell("OfficeIMO.Kind", "BackgroundSurface", "STR");
            VisioShape caption = page.AddTextBoxAtPin("zone-label", OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.85, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3.6, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.3, page.DefaultUnit)), "Zone");
            VisioSemanticUserCells.MarkGeneratedAdornment(caption);
            VisioShape source = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.45, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.85, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.6, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.4, page.DefaultUnit)), "Source");
            VisioShape target = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5.55, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.85, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.6, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.4, page.DefaultUnit)), "Target");
            VisioConnector connector = page.AddConnector(source, target, ConnectorKind.Straight, VisioSide.Right, VisioSide.Left);

            IReadOnlyList<VisioDiagramQualityIssue> issues = page.AnalyzeVisualQuality();

            Assert.True(caption.IsDiagramAdornment);
            Assert.DoesNotContain(issues, issue => issue.Kind == "ShapeOverlap" && (issue.ShapeId == background.Id || issue.OtherShapeId == background.Id));
            Assert.DoesNotContain(issues, issue => issue.Kind == "ConnectorCrossesShape" && issue.ShapeId == caption.Id && issue.ConnectorId == connector.Id);
        }

        [Fact]
        public void SemanticShapeMarkersExposeBackgroundAndGeneratedAdornmentRoles() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("SemanticMarkers", OfficeLength.Inches(7), OfficeLength.Inches(5));
            VisioShape background = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), "Region").MarkAsBackgroundSurface();
            VisioShape caption = page.AddTextBoxAtPin("generated-caption", OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.85, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3.6, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.3, page.DefaultUnit)), "Region").MarkAsGeneratedDiagramAdornment();
            VisioShape source = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.45, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.85, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.6, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.4, page.DefaultUnit)), "Source");
            VisioShape target = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5.55, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.85, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.6, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.4, page.DefaultUnit)), "Target");
            VisioConnector connector = page.AddConnector(source, target, ConnectorKind.Straight, VisioSide.Right, VisioSide.Left);

            IReadOnlyList<VisioDiagramQualityIssue> issues = page.AnalyzeVisualQuality();

            Assert.True(background.IsBackgroundSurface);
            Assert.True(caption.IsDiagramAdornment);
            Assert.True(VisioSemanticUserCells.IsGeneratedDiagramAdornment(caption));
            Assert.DoesNotContain(issues, issue => issue.Kind == "ShapeOverlap" && (issue.ShapeId == background.Id || issue.OtherShapeId == background.Id));
            Assert.DoesNotContain(issues, issue => issue.Kind == "ConnectorCrossesShape" && issue.ShapeId == caption.Id && issue.ConnectorId == connector.Id);
        }

        [Fact]
        public void VisualQualityAnalyzerReportsConnectorCrossingUserTextBoxes() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("UserTextCrossing", OfficeLength.Inches(7), OfficeLength.Inches(5));
            VisioShape source = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Source");
            VisioShape note = page.AddTextBoxAtPin("user-note", OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.4, page.DefaultUnit)), "User note");
            VisioShape target = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Target");
            VisioConnector connector = page.AddConnector(source, target, ConnectorKind.Straight, VisioSide.Right, VisioSide.Left);

            IReadOnlyList<VisioDiagramQualityIssue> issues = page.AnalyzeVisualQuality(new VisioDiagramQualityOptions {
                CheckShapeOverlaps = false,
                CheckConnectorLabels = false
            });

            Assert.True(note.IsDiagramAdornment);
            Assert.False(VisioSemanticUserCells.IsGeneratedDiagramAdornment(note));
            Assert.Contains(issues, issue => issue.Kind == "ConnectorCrossesShape" && issue.ShapeId == note.Id && issue.ConnectorId == connector.Id);
        }

        [Fact]
        public void VisualQualityAnalyzerReportsConnectorCrossingNonContainingContainers() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("ContainerCrossing", OfficeLength.Inches(7), OfficeLength.Inches(5));
            VisioShape source = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Source");
            VisioShape container = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.7, page.DefaultUnit)), "Container");
            container.SetUserCell("msvStructureType", "Container", "STR");
            VisioShape target = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Target");
            VisioConnector connector = page.AddConnector(source, target, ConnectorKind.Straight, VisioSide.Right, VisioSide.Left);

            IReadOnlyList<VisioDiagramQualityIssue> issues = page.AnalyzeVisualQuality(new VisioDiagramQualityOptions {
                CheckShapeOverlaps = false,
                CheckConnectorLabels = false
            });

            Assert.True(container.IsContainer);
            Assert.Contains(issues, issue => issue.Kind == "ConnectorCrossesShape" && issue.ShapeId == container.Id && issue.ConnectorId == connector.Id);
        }

        [Fact]
        public void VisualQualityAnalyzerSkipsUnmaterializedCurvedRoutes() {
            VisioDocument document = VisioDocument.Create(
                Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("CurvedRoute", OfficeLength.Inches(7), OfficeLength.Inches(5));
            VisioShape source = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Source");
            VisioShape obstacle = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), "Obstacle");
            VisioShape target = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Target");
            VisioConnector curved = page.AddConnector(source, target,
                ConnectorKind.Curved, VisioSide.Right, VisioSide.Left);
            VisioShape labelSource = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.6, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Label source");
            VisioShape labelTarget = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.6, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Label target");
            VisioConnector labeled = page.AddConnector(labelSource,
                    labelTarget, ConnectorKind.Straight, VisioSide.Right,
                    VisioSide.Left)
                .PlaceLabelAt(OfficeLength.Inches(3), OfficeLength.Inches(2), width: OfficeLength.Inches(1.2), height: OfficeLength.Inches(0.4));
            labeled.Label = "Preserved curve";

            IReadOnlyList<VisioDiagramQualityIssue> issues =
                page.AnalyzeVisualQuality(new VisioDiagramQualityOptions {
                    CheckShapeOverlaps = false,
                    CheckConnectorLabelShapeOverlaps = false
                });

            Assert.Empty(curved.Waypoints);
            Assert.DoesNotContain(issues, issue =>
                issue.Kind == "ConnectorCrossesShape"
                && issue.ShapeId == obstacle.Id
                && issue.ConnectorId == curved.Id);
            Assert.DoesNotContain(issues, issue =>
                issue.Kind == "ConnectorLabelCrossesConnector"
                && issue.ConnectorId == labeled.Id
                && issue.OtherConnectorId == curved.Id);
        }

        [Fact]
        public void VisualQualityAnalyzerReportsConnectorLabelOverlappingUserTextBoxes() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("UserTextLabel", OfficeLength.Inches(7), OfficeLength.Inches(5));
            VisioShape source = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Source");
            VisioShape note = page.AddTextBoxAtPin("approval-note", OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.4, page.DefaultUnit)), "User note");
            VisioShape target = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Target");
            VisioConnector connector = page.AddConnector(source, target, ConnectorKind.Straight, VisioSide.Right, VisioSide.Left)
                .PlaceLabelAt(OfficeLength.Inches(3), OfficeLength.Inches(2), width: OfficeLength.Inches(1.4), height: OfficeLength.Inches(0.45));
            connector.Label = "approval";

            IReadOnlyList<VisioDiagramQualityIssue> issues = page.AnalyzeVisualQuality(new VisioDiagramQualityOptions {
                CheckShapeOverlaps = false,
                CheckConnectorShapeIntersections = false
            });

            Assert.Contains(issues, issue => issue.Kind == "ConnectorLabelOverlapsShape" && issue.ShapeId == note.Id && issue.ConnectorId == connector.Id);
        }

        [Fact]
        public void VisualQualityAnalyzerIgnoresCalloutsPlacedOnBackgroundSurfaces() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("BackgroundCallout", OfficeLength.Inches(7), OfficeLength.Inches(5));
            VisioShape background = new("lane", OfficeLength.Inches(3), OfficeLength.Inches(2.5), OfficeLength.Inches(5), OfficeLength.Inches(2.5), string.Empty) { NameU = "Rectangle" };
            page.ShapeList.Add(background);
            background.SetUserCell("OfficeIMO.Kind", "BackgroundSurface", "STR");
            VisioShape target = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Target");
            VisioShape callout = page.AddCallout(target, "target-note", "Evidence note", VisioSide.Bottom);

            IReadOnlyList<VisioDiagramQualityIssue> issues = page.AnalyzeVisualQuality();

            Assert.True(callout.IsCallout);
            Assert.DoesNotContain(issues, issue => issue.Kind == "ShapeOverlap" && (issue.ShapeId == background.Id || issue.OtherShapeId == background.Id));
        }

        [Fact]
        public void VisualQualityAnalyzerReportsConnectorLabelOverlaps() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("LabelLabels", OfficeLength.Inches(7), OfficeLength.Inches(5));
            VisioShape left = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Left");
            VisioShape middle = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Middle");
            VisioShape right = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Right");
            VisioConnector first = page.AddConnector(left, middle, ConnectorKind.Straight, VisioSide.Right, VisioSide.Left)
                .PlaceLabelAt(OfficeLength.Inches(3), OfficeLength.Inches(3.4), width: OfficeLength.Inches(1.2), height: OfficeLength.Inches(0.4));
            first.Label = "first";
            VisioConnector second = page.AddConnector(middle, right, ConnectorKind.Straight, VisioSide.Right, VisioSide.Left)
                .PlaceLabelAt(OfficeLength.Inches(3.2), OfficeLength.Inches(3.4), width: OfficeLength.Inches(1.2), height: OfficeLength.Inches(0.4));
            second.Label = "second";

            IReadOnlyList<VisioDiagramQualityIssue> issues = page.AnalyzeVisualQuality(new VisioDiagramQualityOptions {
                CheckShapeOverlaps = false,
                CheckConnectorShapeIntersections = false,
                CheckConnectorLabelShapeOverlaps = false
            });

            Assert.Contains(issues, issue =>
                issue.Kind == "ConnectorLabelOverlap" &&
                issue.ConnectorId == first.Id &&
                issue.OtherConnectorId == second.Id);
        }

        [Fact]
        public void VisualQualityAnalyzerIgnoresContainerLikeOverlapsByDefault() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("Containers", OfficeLength.Inches(7), OfficeLength.Inches(5));
            page.ShapeList.Add(new VisioShape("container", OfficeLength.Inches(3.5), OfficeLength.Inches(2.5), OfficeLength.Inches(5), OfficeLength.Inches(3), "Container"));
            page.ShapeList.Add(new VisioShape("child", OfficeLength.Inches(3.5), OfficeLength.Inches(2.5), OfficeLength.Inches(1), OfficeLength.Inches(0.7), "Child"));

            var issues = page.AnalyzeVisualQuality();

            Assert.DoesNotContain(issues, issue => issue.Kind == "ShapeOverlap");
        }

        [Fact]
        public void VisualQualityReportSummarizesIssuesAndQualityGateThrowsAtRequestedSeverity() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("Gate", OfficeLength.Inches(6), OfficeLength.Inches(4));
            page.ShapeList.Add(new VisioShape("first", OfficeLength.Inches(1.5), OfficeLength.Inches(1), OfficeLength.Inches(2), OfficeLength.Inches(1), "First"));
            page.ShapeList.Add(new VisioShape("second", OfficeLength.Inches(2.1), OfficeLength.Inches(1), OfficeLength.Inches(2), OfficeLength.Inches(1), "Second"));
            page.ShapeList.Add(new VisioShape("outside", OfficeLength.Inches(6.4), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), "Outside"));

            VisioShape source = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Source");
            VisioShape target = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Target");
            page.AddConnector(source, target, ConnectorKind.Straight, VisioSide.Right, VisioSide.Left);

            VisioDiagramQualityReport report = document.GetVisualQualityReport(new VisioDiagramQualityOptions {
                RequireConnectorLabels = true
            });

            Assert.Equal(1, report.ErrorCount);
            Assert.True(report.WarningCount >= 1);
            Assert.Equal(1, report.InformationCount);
            Assert.False(report.IsClean);
            Assert.Contains("ShapeOutsidePage", report.ToString());

            VisioDiagramQualityException exception = Assert.Throws<VisioDiagramQualityException>(() =>
                document.EnsureVisualQuality(new VisioDiagramQualityOptions {
                    RequireConnectorLabels = true
                }));

            Assert.Equal(OfficeDiagnosticSeverity.Warning, exception.MinimumSeverity);
            Assert.DoesNotContain(exception.Issues, issue => issue.Severity == OfficeDiagnosticSeverity.Information);
            Assert.Contains("quality gate failed", exception.Message, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void VisualQualityGateCanTreatInformationAsOptionalOrBlocking() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("InfoOnly", OfficeLength.Inches(6), OfficeLength.Inches(4));
            VisioShape source = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Source");
            VisioShape target = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Target");
            page.AddConnector(source, target, ConnectorKind.Straight, VisioSide.Right, VisioSide.Left);

            VisioDiagramQualityOptions options = new VisioDiagramQualityOptions {
                RequireConnectorLabels = true,
                CheckConnectorShapeIntersections = false
            };

            VisioDiagramQualityReport report = page.GetVisualQualityReport(options);

            Assert.Equal(1, report.InformationCount);
            Assert.True(report.IsClean);
            Assert.Same(page, page.EnsureVisualQuality(options));

            VisioDiagramQualityException exception = Assert.Throws<VisioDiagramQualityException>(() =>
                page.EnsureVisualQuality(options, OfficeDiagnosticSeverity.Information));

            Assert.Single(exception.Issues);
            Assert.Equal("ConnectorMissingLabel", exception.Issues[0].Kind);
        }

        [Fact]
        public void GallerySamplesGenerateValidAndVisuallyCleanDocuments() {
            string folderPath = Path.Combine(Path.GetTempPath(), "OfficeIMO-Visio-Gallery-" + Guid.NewGuid());

            IReadOnlyList<VisioGalleryResult> results = VisioGallery.Create(folderPath);

            Assert.Equal(18, results.Count);
            Assert.All(results, result => Assert.True(File.Exists(result.FilePath), result.FilePath));
            Assert.All(results, result => Assert.Empty(result.PackageIssues));
            Assert.All(results, result => Assert.Empty(result.QualityIssues.Select(issue => issue.ToString())));

            VisioGalleryResult inventory = results.Single(result => result.Name == "CI/CD Inventory Graph");
            VisioDocument loaded = VisioDocument.Load(inventory.FilePath);
            VisioPage page = Assert.Single(loaded.Pages);
            Assert.Contains(page.Shapes, shape => shape.Id == "delivery-cluster" && shape.GetShapeDataValue("Owner") == "DevEx");
            Assert.Contains(page.Shapes, shape => shape.Id == "runtime-cluster" && shape.GetShapeDataValue("Owner") == "SRE");
            Assert.Contains(page.Shapes, shape => shape.Id == "legend-title" && shape.Text == "Legend");
            Assert.Contains(page.Connectors, connector => connector.Id == "agent-data-registry" && connector.GetShapeDataValue("Protocol") == "OCI");
            VisioStencilProfile profile = loaded.CreateStencilProfile();
            Assert.Contains("Containers and Kubernetes", profile.StencilCatalogs);
            Assert.Contains("Cloud", profile.StencilCatalogs);
            Assert.Contains("Infrastructure", profile.StencilCatalogs);

            VisioGalleryResult identity = results.Single(result => result.Name == "Identity Authentication Graph");
            VisioDocument loadedIdentity = VisioDocument.Load(identity.FilePath);
            VisioPage identityPage = Assert.Single(loadedIdentity.Pages);
            Assert.Contains(identityPage.Shapes, shape => shape.Id == "trust-boundary" && shape.GetShapeDataValue("Owner") == "Identity Security");
            Assert.Contains(identityPage.Shapes, shape => shape.Id == "legend-title" && shape.Text == "Legend");
            Assert.Contains(identityPage.Connectors, connector => connector.Id == "idp-data-app" && connector.GetShapeDataValue("Lifetime") == "60 minutes");
            VisioStencilProfile identityProfile = loadedIdentity.CreateStencilProfile();
            Assert.Contains("Security and Identity", identityProfile.StencilCatalogs);
            Assert.Contains("Collaboration and Business Process", identityProfile.StencilCatalogs);

            VisioGalleryResult accessReview = results.Single(result => result.Name == "Privileged Access Review Graph");
            VisioDocument loadedAccessReview = VisioDocument.Load(accessReview.FilePath);
            VisioPage accessReviewPage = Assert.Single(loadedAccessReview.Pages);
            Assert.Contains(accessReviewPage.Shapes, shape => shape.Id == "access-control-cluster" && shape.GetShapeDataValue("Owner") == "Identity Security");
            Assert.Contains(accessReviewPage.Shapes, shape => shape.Id == "evidence-cluster" && shape.GetShapeDataValue("Retention") == "7 years");
            Assert.Contains(accessReviewPage.Shapes, shape => shape.Id == "legend-title" && shape.Text == "Legend");
            Assert.Contains(accessReviewPage.Connectors, connector => connector.Id == "pam-data-vault" && connector.GetShapeDataValue("SecretType") == "ephemeral credential");
            Assert.Contains(accessReviewPage.Connectors, connector => connector.Id == "policy-control-pam" && connector.GetShapeDataValue("Duration") == "60 minutes");
            VisioStencilProfile accessReviewProfile = loadedAccessReview.CreateStencilProfile();
            Assert.Contains("Security and Identity", accessReviewProfile.StencilCatalogs);
            Assert.Contains("Cloud", accessReviewProfile.StencilCatalogs);
            Assert.Contains("Infrastructure", accessReviewProfile.StencilCatalogs);

            VisioGalleryResult kubernetes = results.Single(result => result.Name == "Kubernetes Service Mesh Graph");
            VisioDocument loadedKubernetes = VisioDocument.Load(kubernetes.FilePath);
            VisioPage kubernetesPage = Assert.Single(loadedKubernetes.Pages);
            Assert.Contains(kubernetesPage.Shapes, shape => shape.Id == "mesh-cluster" && shape.GetShapeDataValue("Owner") == "Platform Mesh");
            Assert.Contains(kubernetesPage.Shapes, shape => shape.Id == "legend-title" && shape.Text == "Legend");
            Assert.Contains(kubernetesPage.Connectors, connector => connector.Id == "api-data-stream" && connector.GetShapeDataValue("Format") == "CloudEvents");
            VisioStencilProfile kubernetesProfile = loadedKubernetes.CreateStencilProfile();
            Assert.Contains("Containers and Kubernetes", kubernetesProfile.StencilCatalogs);
            Assert.Contains("Data and Platform", kubernetesProfile.StencilCatalogs);

            VisioGalleryResult application = results.Single(result => result.Name == "Application Dependency Graph");
            VisioDocument loadedApplication = VisioDocument.Load(application.FilePath);
            VisioPage applicationPage = Assert.Single(loadedApplication.Pages);
            Assert.Contains(applicationPage.Shapes, shape => shape.Id == "runtime-cluster" && shape.GetShapeDataValue("Owner") == "Digital Platform");
            Assert.Contains(applicationPage.Shapes, shape => shape.Id == "legend-title" && shape.Text == "Legend");
            Assert.Contains(applicationPage.Connectors, connector => connector.Id == "api-data-sql" && connector.GetShapeDataValue("Protocol") == "SQL");
            VisioStencilProfile applicationProfile = loadedApplication.CreateStencilProfile();
            Assert.Contains("Cloud", applicationProfile.StencilCatalogs);
            Assert.Contains("Data and Platform", applicationProfile.StencilCatalogs);
            Assert.Contains("Security and Identity", applicationProfile.StencilCatalogs);

            VisioGalleryResult dataPlatform = results.Single(result => result.Name == "Data Platform Lineage Graph");
            VisioDocument loadedDataPlatform = VisioDocument.Load(dataPlatform.FilePath);
            VisioPage dataPlatformPage = Assert.Single(loadedDataPlatform.Pages);
            Assert.Contains(dataPlatformPage.Shapes, shape => shape.Id == "ingestion-cluster" && shape.GetShapeDataValue("Owner") == "Data Engineering");
            Assert.Contains(dataPlatformPage.Shapes, shape => shape.Id == "serving-cluster" && shape.GetShapeDataValue("Owner") == "Data Platform");
            Assert.Contains(dataPlatformPage.Shapes, shape => shape.Id == "catalog" && shape.GetShapeDataValue("Owner") == "Data Governance");
            Assert.Contains(dataPlatformPage.Shapes, shape => shape.Id == "legend-title" && shape.Text == "Legend");
            Assert.Contains(dataPlatformPage.Connectors, connector => connector.Id == "source-system-data-event-stream" && connector.GetShapeDataValue("Format") == "CloudEvents");
            Assert.Contains(dataPlatformPage.Connectors, connector => connector.Id == "query-api-data-analytics" && connector.GetShapeDataValue("Refresh") == "15 minutes");
            VisioStencilProfile dataPlatformProfile = loadedDataPlatform.CreateStencilProfile();
            Assert.Contains("Data and Platform", dataPlatformProfile.StencilCatalogs);
            Assert.Contains("Cloud", dataPlatformProfile.StencilCatalogs);
            Assert.Contains("Collaboration and Business Process", dataPlatformProfile.StencilCatalogs);

            VisioGalleryResult hybridNetwork = results.Single(result => result.Name == "Hybrid Network Operations Graph");
            VisioDocument loadedHybridNetwork = VisioDocument.Load(hybridNetwork.FilePath);
            VisioPage hybridNetworkPage = Assert.Single(loadedHybridNetwork.Pages);
            Assert.Contains(hybridNetworkPage.Shapes, shape => shape.Id == "edge-cluster" && shape.GetShapeDataValue("Owner") == "Network Security");
            Assert.Contains(hybridNetworkPage.Shapes, shape => shape.Id == "datacenter-cluster" && shape.GetShapeDataValue("Owner") == "Infrastructure");
            Assert.Contains(hybridNetworkPage.Shapes, shape => shape.Id == "operations-cluster" && shape.GetShapeDataValue("Owner") == "SRE");
            Assert.Contains(hybridNetworkPage.Shapes, shape => shape.Id == "rack-a" && shape.GetShapeDataValue("Power") == "A feed");
            Assert.Contains(hybridNetworkPage.Shapes, shape => shape.Id == "storage-array" && shape.GetShapeDataValue("Tier") == "Replication target");
            Assert.Contains(hybridNetworkPage.Shapes, shape => shape.Id == "legend-title" && shape.Text == "Legend");
            Assert.Contains(hybridNetworkPage.Connectors, connector => connector.Id == "wan-router-data-core-switch" && connector.GetShapeDataValue("Protocol") == "802.1Q");
            Assert.Contains(hybridNetworkPage.Connectors, connector => connector.Id == "app-tier-data-database" && connector.GetShapeDataValue("Port") == "1433");
            VisioStencilProfile hybridNetworkProfile = loadedHybridNetwork.CreateStencilProfile();
            Assert.Contains("Network", hybridNetworkProfile.StencilCatalogs);
            Assert.Contains("Infrastructure", hybridNetworkProfile.StencilCatalogs);
            Assert.Contains("Cloud", hybridNetworkProfile.StencilCatalogs);
            Assert.Contains("Data and Platform", hybridNetworkProfile.StencilCatalogs);
            Assert.Contains("Collaboration and Business Process", hybridNetworkProfile.StencilCatalogs);
            Assert.Contains(hybridNetworkProfile.Usages, usage => usage.StencilId == "infra.rack" && usage.Count == 2);
            Assert.Contains(hybridNetworkProfile.Usages, usage => usage.StencilId == "infra.storage-array" && usage.Count == 1);

            VisioGalleryResult processGovernance = results.Single(result => result.Name == "Process Governance Review Graph");
            VisioDocument loadedProcessGovernance = VisioDocument.Load(processGovernance.FilePath);
            VisioPage processGovernancePage = Assert.Single(loadedProcessGovernance.Pages);
            Assert.Contains(processGovernancePage.Shapes, shape => shape.Id == "intake-cluster" && shape.GetShapeDataValue("Owner") == "Process Office");
            Assert.Contains(processGovernancePage.Shapes, shape => shape.Id == "governance-cluster" && shape.GetShapeDataValue("Owner") == "Change Advisory Board");
            Assert.Contains(processGovernancePage.Shapes, shape => shape.Id == "process-evidence-cluster" && shape.GetShapeDataValue("Retention") == "7 years");
            Assert.Contains(processGovernancePage.Shapes, shape => shape.Id == "approval" && shape.GetShapeDataValue("Sla") == "2 business days");
            Assert.Contains(processGovernancePage.Shapes, shape => shape.Id == "audit" && shape.GetShapeDataValue("Retention") == "7 years");
            Assert.Contains(processGovernancePage.Shapes, shape => shape.Id == "legend-title" && shape.Text == "Legend");
            Assert.Contains(processGovernancePage.Connectors, connector => connector.Id == "approval-implementation-authorize" && connector.GetShapeDataValue("Control") == "CAB minutes");
            Assert.Contains(processGovernancePage.Connectors, connector => connector.Id == "implementation-evidence-pack" && connector.GetShapeDataValue("Artifacts") == "test log, backout proof");
            Assert.Contains(processGovernancePage.Connectors, connector => connector.Id == "risk-exception-no" && connector.GetShapeDataValue("Decision") == "exception required");
            VisioStencilProfile processGovernanceProfile = loadedProcessGovernance.CreateStencilProfile();
            Assert.Contains("Collaboration and Business Process", processGovernanceProfile.StencilCatalogs);
            Assert.Contains("Security and Identity", processGovernanceProfile.StencilCatalogs);
            Assert.Contains("Flowchart", processGovernanceProfile.StencilCatalogs);
            Assert.Contains(processGovernanceProfile.Usages, usage => usage.StencilId == "collab.approval" && usage.Count == 1);
            Assert.Contains(processGovernanceProfile.Usages, usage => usage.StencilId == "sec.audit" && usage.Count == 1);

            VisioGalleryResult incident = results.Single(result => result.Name == "Incident Runbook Sequence");
            VisioDocument loadedIncident = VisioDocument.Load(incident.FilePath);
            VisioPage incidentPage = Assert.Single(loadedIncident.Pages);
            Assert.Contains(incidentPage.Shapes, shape => shape.Id == "recovery-fragment" && shape.GetUserCellValue("OfficeIMO.Kind") == "SequenceFragment");
            Assert.Contains(incidentPage.Shapes, shape => shape.Id == "runbook-note" && shape.GetUserCellValue("OfficeIMO.SequenceParticipantId") == "runbook");
            Assert.Contains(incidentPage.Shapes, shape => shape.Id == "api-active" && shape.GetUserCellValue("OfficeIMO.SequenceParticipantId") == "api");
            Assert.Contains(incidentPage.Connectors, connector => connector.Id == "record" && connector.Waypoints.Count == 2);
            VisioStencilProfile incidentProfile = loadedIncident.CreateStencilProfile();
            Assert.Contains("Sequence Diagram", incidentProfile.StencilCatalogs);
            Assert.Contains("SequenceActivation", incidentProfile.SemanticKinds);
            Assert.Contains("SequenceFragment", incidentProfile.SemanticKinds);

            VisioGalleryResult networkSegmentation = results.Single(result => result.Name == "Network Segmentation Diagram");
            VisioDocument loadedNetworkSegmentation = VisioDocument.Load(networkSegmentation.FilePath);
            VisioPage networkSegmentationPage = Assert.Single(loadedNetworkSegmentation.Pages);
            Assert.Contains(networkSegmentationPage.Shapes, shape => shape.Id == "perimeter" && shape.GetShapeDataValue("Owner") == "Network Security");
            Assert.Contains(networkSegmentationPage.Shapes, shape => shape.Id == "db" && shape.GetShapeDataValue("Classification") == "Confidential");
            Assert.Contains(networkSegmentationPage.Connectors, connector => connector.Id == "app-db" && connector.GetShapeDataValue("Port") == "1433");
            VisioStencilProfile networkSegmentationProfile = loadedNetworkSegmentation.CreateStencilProfile();
            Assert.Contains("Network", networkSegmentationProfile.StencilCatalogs);
            Assert.Contains(networkSegmentationProfile.Usages, usage => usage.StencilId == "net.firewall" && usage.Count == 1);
        }
    }
}

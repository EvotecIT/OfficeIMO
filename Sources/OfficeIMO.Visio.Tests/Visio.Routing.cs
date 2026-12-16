using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Visio;
using OfficeIMO.Visio.Stencils;
using Xunit;
using VisioBounds = OfficeIMO.Visio.VisioShapeBounds;

namespace OfficeIMO.Tests {
    public class VisioRoutingTests {
        [Fact]
        public void ExplicitConnectorWaypointsAreWrittenToVsdxGeometry() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Routes");
            VisioShape source = page.AddStencilShapeAtPin(VisioStencils.BasicShapes.Get("rectangle"), "source", OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), "Source");
            VisioShape target = page.AddStencilShapeAtPin(VisioStencils.BasicShapes.Get("rectangle"), "target", OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(7, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3, page.DefaultUnit)), "Target");
            VisioConnector connector = page.AddConnector(source, target, ConnectorKind.Dynamic, VisioSide.Right, VisioSide.Left)
                .RouteThrough(
                    VisioConnectorWaypoint.At(OfficeLength.Inches(4.5), OfficeLength.Inches(5)),
                    VisioConnectorWaypoint.At(OfficeLength.Inches(4.5), OfficeLength.Inches(3)));
            connector.EndArrow = OfficeLineMarkerKind.Triangle;
            connector.Label = "manual route";

            Assert.Equal(ConnectorKind.RightAngle, connector.RoutingKind);
            Assert.Equal(2, connector.Waypoints.Count);

            document.Save();

            Assert.Empty(VisioValidator.Validate(filePath));

            XDocument pageXml = ReadPageXml(filePath);
            XNamespace ns = "http://schemas.microsoft.com/office/visio/2012/main";
            XElement connectorShape = pageXml
                .Descendants(ns + "Shape")
                .Single(shape =>
                    string.Equals((string?)shape.Attribute("NameU"), "Connector", StringComparison.Ordinal) ||
                    string.Equals((string?)shape.Attribute("NameU"), "Dynamic connector", StringComparison.Ordinal));
            XElement geometry = connectorShape
                .Elements(ns + "Section")
                .Single(section => string.Equals((string?)section.Attribute("N"), "Geometry", StringComparison.Ordinal));
            var lineToRows = geometry
                .Elements(ns + "Row")
                .Where(row => string.Equals((string?)row.Attribute("T"), "LineTo", StringComparison.Ordinal))
                .ToArray();

            Assert.Equal(3, lineToRows.Length);
            // Native geometry is local to the connector; transform it to page inches.
            double Read(XElement element, string name) => double.Parse(Assert.IsType<string>(CellValue(element, ns, name)), System.Globalization.CultureInfo.InvariantCulture);
            var frame = new VisioShape("frame") {
                PinXInches = Read(connectorShape, "PinX"), PinYInches = Read(connectorShape, "PinY"),
                LocPinXInches = Read(connectorShape, "LocPinX"), LocPinYInches = Read(connectorShape, "LocPinY"), Angle = Read(connectorShape, "Angle")
            };
            var first = frame.GetAbsolutePointInches(Read(lineToRows[0], "X"), Read(lineToRows[0], "Y"));
            var second = frame.GetAbsolutePointInches(Read(lineToRows[1], "X"), Read(lineToRows[1], "Y"));
            Assert.Equal(4.5, first.X, 8); Assert.Equal(5, first.Y, 8);
            Assert.Equal(4.5, second.X, 8); Assert.Equal(3, second.Y, 8);

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioConnector loadedConnector = loaded.Pages[0].Connectors.Single();
            Assert.Equal(ConnectorKind.RightAngle, loadedConnector.RoutingKind);
            Assert.Equal(2, loadedConnector.Waypoints.Count);
            Assert.Equal(4.5, loadedConnector.Waypoints[0].X.ToInches(), 6);
            Assert.Equal(5, loadedConnector.Waypoints[0].Y.ToInches(), 6);
            Assert.Equal(4.5, loadedConnector.Waypoints[1].X.ToInches(), 6);
            Assert.Equal(3, loadedConnector.Waypoints[1].Y.ToInches(), 6);

            loaded.Save();
            Assert.Empty(VisioValidator.Validate(filePath));
            VisioConnector roundTrippedConnector = VisioDocument.Load(filePath).Pages[0].Connectors.Single();
            Assert.Equal(2, roundTrippedConnector.Waypoints.Count);
        }

        [Fact]
        public void OrthogonalRoutingWorksFromModelSelectionAndFluentApi() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("Route editing");
            VisioShape intake = page.AddStencilShapeAtPin(VisioStencils.Flowchart.Get("process"), "intake", OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), "Intake");
            VisioShape review = page.AddStencilShapeAtPin(VisioStencils.Flowchart.Get("process"), "review", OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(6, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), "Review");
            VisioShape archive = page.AddStencilShapeAtPin(VisioStencils.Flowchart.Get("data"), "archive", OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(6, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), "Archive");
            VisioConnector first = page.AddConnector(intake, review, ConnectorKind.Dynamic, VisioSide.Right, VisioSide.Left);
            VisioConnector second = page.AddConnector(review, archive, ConnectorKind.Dynamic, VisioSide.Bottom, VisioSide.Top);

            first.RouteOrthogonal(VisioConnectorRouteStyle.HorizontalThenVertical, OfficeLength.Inches(0.25));
            page.SelectOutgoingConnectors(review)
                .RouteOrthogonal(VisioConnectorRouteStyle.VerticalThenHorizontal, OfficeLength.Inches(-0.2))
                .Arrows(null, OfficeLineMarkerKind.Triangle);

            Assert.Equal(2, first.Waypoints.Count);
            Assert.Equal(2, second.Waypoints.Count);
            Assert.Equal(ConnectorKind.RightAngle, first.RoutingKind);
            Assert.Equal(ConnectorKind.RightAngle, second.RoutingKind);
            Assert.Equal(OfficeLineMarkerKind.Triangle, second.EndArrow);

            first.ClearRoute();

            Assert.Empty(first.Waypoints);
            Assert.Equal(ConnectorKind.Dynamic, first.RoutingKind);

            VisioDocument fluentDocument = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            fluentDocument
                .AddPageWith("Fluent routes", pageBuilder => {
                    pageBuilder.AddRectangleAtPin("a", OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1.5), OfficeLength.Inches(0.8), "A");
                    pageBuilder.AddRectangleAtPin("b", OfficeLength.Inches(5), OfficeLength.Inches(4), OfficeLength.Inches(1.5), OfficeLength.Inches(0.8), "B");
                    pageBuilder.ConnectIds("a", "b", fromSide: VisioSide.Right, toSide: VisioSide.Left, configure: connector => {
                        connector.RouteThrough(VisioConnectorWaypoint.At(OfficeLength.Inches(3), OfficeLength.Inches(1)), VisioConnectorWaypoint.At(OfficeLength.Inches(3), OfficeLength.Inches(4)));
                        connector.EndArrow(OfficeLineMarkerKind.Triangle);
                        connector.Label("routed");
                    });
                });

            VisioConnector fluentConnector = fluentDocument.Pages[0].Connectors.Single();
            Assert.Equal(2, fluentConnector.Waypoints.Count);
            Assert.Equal("routed", fluentConnector.Label);
        }

        [Fact]
        public void ObstacleAwareOrthogonalRoutingAvoidsUnrelatedShapes() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Obstacle routes", OfficeLength.Inches(8), OfficeLength.Inches(5));
            VisioShape source = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Source");
            VisioShape obstacle = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.0, page.DefaultUnit)), "Obstacle");
            VisioShape target = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(7, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Target");
            VisioConnector connector = page.AddConnector(source, target, ConnectorKind.Straight, VisioSide.Right, VisioSide.Left);

            Assert.Contains(page.AnalyzeVisualQuality(new VisioDiagramQualityOptions {
                CheckShapeOverlaps = false,
                CheckConnectorLabels = false
            }), issue => issue.Kind == "ConnectorCrossesShape" && issue.ShapeId == obstacle.Id && issue.ConnectorId == connector.Id);

            page.RouteConnectorsOrthogonalAroundShapes(padding: OfficeLength.Inches(0.12D), maxLanes: 16);

            Assert.Equal(ConnectorKind.RightAngle, connector.RoutingKind);
            Assert.Equal(2, connector.Waypoints.Count);
            Assert.DoesNotContain(page.AnalyzeVisualQuality(new VisioDiagramQualityOptions {
                CheckShapeOverlaps = false,
                CheckConnectorLabels = false
            }), issue => issue.Kind == "ConnectorCrossesShape" && issue.ShapeId == obstacle.Id && issue.ConnectorId == connector.Id);

            document.Save();
            Assert.Empty(VisioValidator.Validate(filePath));
        }

        [Fact]
        public void ObstacleAwareRoutingScoresImplicitRightAngleBends() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("Implicit right angle", OfficeLength.Inches(7), OfficeLength.Inches(5));
            VisioShape source = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Source");
            VisioShape obstacle = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Obstacle");
            VisioShape target = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Target");
            VisioConnector connector = page.AddConnector(source, target, ConnectorKind.RightAngle, VisioSide.Right, VisioSide.Left);

            connector.RouteOrthogonalAroundShapes(page.Shapes, new VisioConnectorRoutingOptions {
                Padding = OfficeLength.Inches(0.05D),
                MaxLanes = 16
            });

            Assert.Equal(ConnectorKind.RightAngle, connector.RoutingKind);
            Assert.NotEmpty(connector.Waypoints);
            Assert.DoesNotContain(GetRouteSegments(connector), segment => SegmentIntersectsBounds(segment.Start, segment.End, Inflate(obstacle.GetShapeBounds(), 0.05D)));
        }

        [Fact]
        public void ObstacleAwareRoutingAvoidsUserTextBoxesByDefault() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("Text obstacle routes", OfficeLength.Inches(7), OfficeLength.Inches(5));
            VisioShape source = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Source");
            VisioShape note = page.AddTextBoxAtPin("user-note", OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.4, page.DefaultUnit)), "User note");
            VisioShape target = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Target");
            VisioConnector connector = page.AddConnector(source, target, ConnectorKind.Straight, VisioSide.Right, VisioSide.Left);

            connector.RouteOrthogonalAroundShapes(page.Shapes, new VisioConnectorRoutingOptions {
                Padding = OfficeLength.Inches(0.08D),
                MaxLanes = 16
            });

            Assert.True(note.IsDiagramAdornment);
            Assert.False(VisioSemanticUserCells.IsGeneratedDiagramAdornment(note));
            Assert.Equal(ConnectorKind.RightAngle, connector.RoutingKind);
            Assert.NotEmpty(connector.Waypoints);
            Assert.DoesNotContain(GetRouteSegments(connector), segment => SegmentIntersectsBounds(segment.Start, segment.End, Inflate(note.GetShapeBounds(), 0.08D)));
        }

        [Fact]
        public void ObstacleAwareRoutingCanAvoidUnrelatedBackgroundZones() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("Zone routes", OfficeLength.Inches(8), OfficeLength.Inches(5));
            VisioShape source = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Source");
            VisioShape zone = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.0, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.0, page.DefaultUnit)), "Restricted zone");
            zone.SetUserCell(VisioSemanticUserCells.Kind, VisioSemanticUserCells.BackgroundSurfaceKind, "STR");
            VisioShape target = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(7, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Target");
            VisioConnector connector = page.AddConnector(source, target, ConnectorKind.Straight, VisioSide.Right, VisioSide.Left);

            connector.RouteOrthogonalAroundShapes(page.Shapes);

            Assert.Empty(connector.Waypoints);
            Assert.Equal(ConnectorKind.Straight, connector.RoutingKind);

            connector.RouteOrthogonalAroundShapes(page.Shapes, new VisioConnectorRoutingOptions {
                IncludeBackgroundSurfaces = true,
                Padding = OfficeLength.Inches(0.15D),
                MaxLanes = 16
            });

            Assert.Equal(ConnectorKind.RightAngle, connector.RoutingKind);
            Assert.Equal(2, connector.Waypoints.Count);
            VisioBounds paddedZone = Inflate(zone.GetShapeBounds(), 0.15D);
            Assert.DoesNotContain(connector.Waypoints, waypoint =>
                waypoint.X.ToInches() > paddedZone.Left.ToInches() &&
                waypoint.X.ToInches() < paddedZone.Right.ToInches() &&
                waypoint.Y.ToInches() > paddedZone.Bottom.ToInches() &&
                waypoint.Y.ToInches() < paddedZone.Top.ToInches());
            Assert.DoesNotContain(GetRouteSegments(connector), segment => SegmentIntersectsBounds(segment.Start, segment.End, paddedZone));
        }

        [Fact]
        public void PolishDiagramCanRouteConnectorsAroundBackgroundZonesWhenRequested() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("Zone polish", OfficeLength.Inches(8), OfficeLength.Inches(5));
            VisioShape source = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Source");
            VisioShape zone = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.0, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.0, page.DefaultUnit)), "Restricted zone");
            zone.SetUserCell(VisioSemanticUserCells.Kind, VisioSemanticUserCells.BackgroundSurfaceKind, "STR");
            VisioShape target = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(7, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Target");
            VisioConnector connector = page.AddConnector(source, target, ConnectorKind.Straight, VisioSide.Right, VisioSide.Left);

            page.PolishDiagram(new VisioDiagramPolishOptions {
                ResolveConnectorShapeIntersections = true,
                ConnectorRoutingAvoidBackgroundSurfaces = true,
                ConnectorRoutingMaxLanes = 16,
                FitToContent = false
            });

            Assert.Equal(ConnectorKind.RightAngle, connector.RoutingKind);
            Assert.Equal(2, connector.Waypoints.Count);
            Assert.DoesNotContain(GetRouteSegments(connector), segment => SegmentIntersectsBounds(segment.Start, segment.End, Inflate(zone.GetShapeBounds(), 0.15D)));
        }

        [Fact]
        public void ObstacleAwareRoutingCanAvoidSiblingShapesInsideEndpointGroup() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Group routes", OfficeLength.Inches(9), OfficeLength.Inches(5));
            VisioShape source = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Source");
            VisioShape group = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5.1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4.4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.2, page.DefaultUnit)), "Service group");
            VisioShape blocker = new("member-blocker", OfficeLength.Inches(2.2), OfficeLength.Inches(1.1), OfficeLength.Inches(1.0), OfficeLength.Inches(0.9), "Blocker");
            VisioShape target = new("member-target", OfficeLength.Inches(4.2), OfficeLength.Inches(1.1), OfficeLength.Inches(0.8), OfficeLength.Inches(0.5), "Target");
            group.ChildList.Add(blocker);
            group.ChildList.Add(target);
            VisioConnector connector = page.AddConnector(source, target, ConnectorKind.Straight, VisioSide.Right, VisioSide.Left);

            connector.RouteOrthogonalAroundShapes(page.Shapes, new VisioConnectorRoutingOptions {
                Padding = OfficeLength.Inches(0.12D),
                MaxLanes = 16
            });

            Assert.Empty(connector.Waypoints);
            Assert.Equal(ConnectorKind.Straight, connector.RoutingKind);

            connector.RouteOrthogonalAroundShapes(page.Shapes, new VisioConnectorRoutingOptions {
                IncludeGroupChildren = true,
                Padding = OfficeLength.Inches(0.12D),
                MaxLanes = 16
            });

            Assert.Equal(ConnectorKind.RightAngle, connector.RoutingKind);
            Assert.Equal(2, connector.Waypoints.Count);
            Assert.DoesNotContain(GetRouteSegments(connector), segment => SegmentIntersectsBounds(segment.Start, segment.End, Inflate(new VisioBounds(OfficeLength.Inches(4.6), OfficeLength.Inches(2.05), OfficeLength.Inches(5.6), OfficeLength.Inches(2.95)), 0.12D)));

            document.Save();
            Assert.Empty(VisioValidator.Validate(filePath));
        }

        [Fact]
        public void ObstacleAwareRoutingUsesPageBoundsForGroupedChildObstacles() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("Offset group routes", OfficeLength.Inches(9), OfficeLength.Inches(5));
            VisioShape source = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Source");
            VisioShape target = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Target");
            VisioShape group = new("group") {
                Type = "Group",
                PinX = OfficeLength.Inches(5),
                PinY = OfficeLength.Inches(10),
                Width = OfficeLength.Inches(1),
                Height = OfficeLength.Inches(1),
                LocPinX = OfficeLength.Inches(0.5),
                LocPinY = OfficeLength.Inches(0.5
            )};
            VisioShape child = new("group-child", OfficeLength.Inches(0.5), OfficeLength.Inches(-6), OfficeLength.Inches(1), OfficeLength.Inches(1), "Child obstacle");
            group.ChildList.Add(child);
            page.ShapeList.Add(group);
            VisioConnector connector = page.AddConnector(source, target, ConnectorKind.Straight, VisioSide.Right, VisioSide.Left);

            connector.RouteOrthogonalAroundShapes(page.Shapes, new VisioConnectorRoutingOptions {
                IncludeGroupChildren = true,
                Padding = OfficeLength.Inches(0.12D),
                MaxLanes = 16
            });

            Assert.Equal(ConnectorKind.RightAngle, connector.RoutingKind);
            Assert.Equal(2, connector.Waypoints.Count);
            Assert.DoesNotContain(GetRouteSegments(connector), segment =>
                SegmentIntersectsBounds(segment.Start, segment.End, Inflate(new VisioBounds(OfficeLength.Inches(4.5), OfficeLength.Inches(3.0), OfficeLength.Inches(5.5), OfficeLength.Inches(4.0)), 0.12D)));
        }

        [Fact]
        public void PolishDiagramCanRouteAroundGroupChildrenWhenRequested() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("Group polish", OfficeLength.Inches(9), OfficeLength.Inches(5));
            VisioShape source = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Source");
            VisioShape group = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5.1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4.4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.2, page.DefaultUnit)), "Service group");
            VisioShape blocker = new("member-blocker", OfficeLength.Inches(2.2), OfficeLength.Inches(1.1), OfficeLength.Inches(1.0), OfficeLength.Inches(0.9), "Blocker");
            VisioShape target = new("member-target", OfficeLength.Inches(4.2), OfficeLength.Inches(1.1), OfficeLength.Inches(0.8), OfficeLength.Inches(0.5), "Target");
            group.ChildList.Add(blocker);
            group.ChildList.Add(target);
            VisioConnector connector = page.AddConnector(source, target, ConnectorKind.Straight, VisioSide.Right, VisioSide.Left);

            page.PolishDiagram(new VisioDiagramPolishOptions {
                ResolveConnectorShapeIntersections = true,
                ConnectorRoutingAvoidGroupChildren = true,
                ConnectorRoutingMaxLanes = 16,
                FitToContent = false
            });

            Assert.Equal(ConnectorKind.RightAngle, connector.RoutingKind);
            Assert.Equal(2, connector.Waypoints.Count);
            Assert.DoesNotContain(GetRouteSegments(connector), segment => SegmentIntersectsBounds(segment.Start, segment.End, Inflate(new VisioBounds(OfficeLength.Inches(4.6), OfficeLength.Inches(2.05), OfficeLength.Inches(5.6), OfficeLength.Inches(2.95)), 0.15D)));
        }

        [Fact]
        public void ObstacleAwareRoutingCanReduceConnectorCrossingsWhenRequested() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("Crossing routes", OfficeLength.Inches(8), OfficeLength.Inches(6));
            VisioShape left = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Left");
            VisioShape right = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(7, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Right");
            VisioShape top = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Top");
            VisioShape bottom = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Bottom");
            VisioConnector horizontal = page.AddConnector(left, right, ConnectorKind.Straight, VisioSide.Right, VisioSide.Left);
            VisioConnector vertical = page.AddConnector(top, bottom, ConnectorKind.Straight, VisioSide.Bottom, VisioSide.Top);

            Assert.True(CountRouteCrossings(vertical, horizontal) > 0);

            vertical.RouteOrthogonalAroundShapes(page.Shapes, new VisioConnectorRoutingOptions {
                AvoidConnectorCrossings = true,
                ConnectorCrossingReferences = page.Connectors,
                PageOptimizationPasses = 3,
                Padding = OfficeLength.Inches(0.15D),
                MaxLanes = 24
            });

            Assert.Equal(ConnectorKind.RightAngle, vertical.RoutingKind);
            Assert.Equal(2, vertical.Waypoints.Count);
            Assert.Equal(0, CountRouteCrossings(vertical, horizontal));
        }

        [Fact]
        public void PolishDiagramCanReduceConnectorCrossingsWhenRequested() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("Crossing polish", OfficeLength.Inches(8), OfficeLength.Inches(6));
            VisioShape left = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Left");
            VisioShape right = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(7, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Right");
            VisioShape top = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Top");
            VisioShape bottom = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Bottom");
            VisioConnector horizontal = page.AddConnector(left, right, ConnectorKind.Straight, VisioSide.Right, VisioSide.Left);
            VisioConnector vertical = page.AddConnector(top, bottom, ConnectorKind.Straight, VisioSide.Bottom, VisioSide.Top);

            Assert.True(CountRouteCrossings(vertical, horizontal) > 0);

            page.PolishDiagram(new VisioDiagramPolishOptions {
                ResolveConnectorShapeIntersections = true,
                ConnectorRoutingAvoidConnectorCrossings = true,
                ConnectorRoutingPageOptimizationPasses = 3,
                ConnectorRoutingMaxLanes = 24,
                FitToContent = false
            });

            Assert.Equal(0, CountRouteCrossings(vertical, horizontal));
        }

        [Fact]
        public void PageRoutingCanUseDoglegCandidatesForDenseCrossingReduction() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Dense crossing polish", OfficeLength.Inches(10), OfficeLength.Inches(7));
            VisioShape left = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Left");
            VisioShape right = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(9, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Right");
            VisioShape top = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(6, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Top");
            VisioShape bottom = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Bottom");
            VisioShape upperLeft = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Upper left");
            VisioShape lowerRight = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(8.6, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Lower right");
            VisioShape lowerLeft = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Lower left");
            VisioShape upperRight = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(8.6, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, page.DefaultUnit)), "Upper right");
            page.AddConnector(left, right, ConnectorKind.Straight, VisioSide.Right, VisioSide.Left);
            page.AddConnector(top, bottom, ConnectorKind.Straight, VisioSide.Bottom, VisioSide.Top);
            page.AddConnector(upperLeft, lowerRight, ConnectorKind.Straight, VisioSide.Right, VisioSide.Left);
            page.AddConnector(lowerLeft, upperRight, ConnectorKind.Straight, VisioSide.Right, VisioSide.Left);

            int before = CountPageRouteCrossings(page);

            page.RouteConnectorsOrthogonalAroundShapes(new VisioConnectorRoutingOptions {
                AvoidConnectorCrossings = true,
                PageOptimizationPasses = 4,
                Padding = OfficeLength.Inches(0.18D),
                MaxLanes = 28
            });

            int after = CountPageRouteCrossings(page);
            Assert.True(after < before, $"Expected page routing to reduce crossings from {before}, but found {after}.");
            Assert.Contains(page.Connectors, connector => connector.RoutingKind == ConnectorKind.RightAngle && connector.Waypoints.Count > 2);

            document.Save();
            Assert.Empty(VisioValidator.Validate(filePath));
        }

        [Fact]
        public void PolishDiagramValidatesConnectorRoutingOptimizationPasses() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("Invalid polish");

            Assert.Throws<ArgumentOutOfRangeException>(() => page.PolishDiagram(new VisioDiagramPolishOptions {
                ResolveConnectorShapeIntersections = true,
                ConnectorRoutingPageOptimizationPasses = 0
            }));
        }

        [Fact]
        public void ConnectorLabelPlacementIsWrittenLoadedAndAvailableThroughSelectionsAndFluentApi() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Labels");
            VisioShape source = page.AddStencilShapeAtPin(VisioStencils.Flowchart.Get("process"), "source", OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), "Source");
            VisioShape decision = page.AddStencilShapeAtPin(VisioStencils.Flowchart.Get("decision"), "decision", OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(6, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), "Decision");
            VisioConnector connector = page.AddConnector(source, decision, ConnectorKind.Dynamic, VisioSide.Right, VisioSide.Left)
                .RouteOrthogonal()
                .PlaceLabelAt(OfficeLength.Inches(4.25), OfficeLength.Inches(5.35), width: OfficeLength.Inches(1.4), height: OfficeLength.Inches(0.35));
            connector.Label = "approved";

            page.SelectConnectedConnectors(source)
                .LabelPosition(0.6, offsetY: OfficeLength.Inches(0.2), width: OfficeLength.Inches(1.5), height: OfficeLength.Inches(0.4));
            connector.PlaceLabelAt(OfficeLength.Inches(4.25), OfficeLength.Inches(5.35), width: OfficeLength.Inches(1.4), height: OfficeLength.Inches(0.35));

            document.Save();

            Assert.Empty(VisioValidator.Validate(filePath));

            XDocument pageXml = ReadPageXml(filePath);
            XNamespace ns = "http://schemas.microsoft.com/office/visio/2012/main";
            XElement connectorShape = pageXml
                .Descendants(ns + "Shape")
                .Single(shape =>
                    string.Equals((string?)shape.Attribute("NameU"), "Connector", StringComparison.Ordinal) ||
                    string.Equals((string?)shape.Attribute("NameU"), "Dynamic connector", StringComparison.Ordinal));

            double ReadCell(string name) => double.Parse(Assert.IsType<string>(ShapeCellValue(connectorShape, ns, name)), System.Globalization.CultureInfo.InvariantCulture);
            var labelFrame = new VisioShape("frame") { PinX = OfficeLength.Inches(ReadCell("PinX")), PinY = OfficeLength.Inches(ReadCell("PinY")), LocPinX = OfficeLength.Inches(ReadCell("LocPinX")), LocPinY = OfficeLength.Inches(ReadCell("LocPinY")), Angle = ReadCell("Angle") };
            var labelPoint = labelFrame.GetAbsolutePointInches(ReadCell("TxtPinX"), ReadCell("TxtPinY"));
            Assert.Equal(4.25, labelPoint.X, 8); Assert.Equal(5.35, labelPoint.Y, 8);
            Assert.Equal("1.4", ShapeCellValue(connectorShape, ns, "TxtWidth"));
            Assert.Equal("0.35", ShapeCellValue(connectorShape, ns, "TxtHeight"));
            Assert.Equal("0.7", ShapeCellValue(connectorShape, ns, "TxtLocPinX"));
            Assert.Equal("0.175", ShapeCellValue(connectorShape, ns, "TxtLocPinY"));

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioConnector loadedConnector = loaded.Pages[0].Connectors.Single();
            Assert.Equal("approved", loadedConnector.Label);
            Assert.NotNull(loadedConnector.LabelPlacement);
            Assert.Equal(4.25, loadedConnector.LabelPlacement!.AbsolutePinX);
            Assert.Equal(5.35, loadedConnector.LabelPlacement.AbsolutePinY);
            Assert.Equal(1.4, loadedConnector.LabelPlacement.Width.ToInches());
            Assert.Equal(0.35, loadedConnector.LabelPlacement.Height.ToInches());

            VisioDocument fluentDocument = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            fluentDocument
                .AddPageWith("Fluent labels", pageBuilder => {
                    pageBuilder.AddRectangleAtPin("a", OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1.5), OfficeLength.Inches(0.8), "A");
                    pageBuilder.AddRectangleAtPin("b", OfficeLength.Inches(5), OfficeLength.Inches(1), OfficeLength.Inches(1.5), OfficeLength.Inches(0.8), "B");
                    pageBuilder.ConnectIds("a", "b", fromSide: VisioSide.Right, toSide: VisioSide.Left, configure: route => {
                        route.RouteOrthogonal();
                        route.Label("yes", 0.7, offsetY: OfficeLength.Inches(0.15));
                    });
                });

            VisioConnector fluentConnector = fluentDocument.Pages[0].Connectors.Single();
            Assert.Equal("yes", fluentConnector.Label);
            Assert.NotNull(fluentConnector.LabelPlacement);
            Assert.Equal(0.7, fluentConnector.LabelPlacement!.Position);
            Assert.Equal(0.15, fluentConnector.LabelPlacement.OffsetY.ToInches());
        }

        private static XDocument ReadPageXml(string filePath) => PackageEntries.ReadXml(filePath, "visio/pages/page1.xml");

        private static string? CellValue(XElement row, XNamespace ns, string name) {
            return row
                .Elements(ns + "Cell")
                .Single(cell => string.Equals((string?)cell.Attribute("N"), name, StringComparison.Ordinal))
                .Attribute("V")
                ?.Value;
        }

        private static string? ShapeCellValue(XElement shape, XNamespace ns, string name) {
            return shape
                .Elements(ns + "Cell")
                .Single(cell => string.Equals((string?)cell.Attribute("N"), name, StringComparison.Ordinal))
                .Attribute("V")
                ?.Value;
        }

        private static RouteSegment[] GetRouteSegments(VisioConnector connector) {
            Assert.NotNull(connector.From);
            Assert.NotNull(connector.To);
            ResolveEndpoint(connector.From, connector.To, connector.FromConnectionPoint, out RoutePoint start);
            ResolveEndpoint(connector.To, connector.From, connector.ToConnectionPoint, out RoutePoint end);
            List<(double X, double Y)> waypoints = connector.Waypoints
                .Select(waypoint => (X: waypoint.X.ToInches(), Y: waypoint.Y.ToInches()))
                .ToList();
            List<RoutePoint> points = OfficeGeometry.BuildConnectorPolyline(
                    (start.X, start.Y),
                    (end.X, end.Y),
                    waypoints,
                    connector.RoutingKind == ConnectorKind.RightAngle)
                .Select(point => new RoutePoint(point.X, point.Y))
                .ToList();
            return points.Zip(points.Skip(1), (from, to) => new RouteSegment(from, to)).ToArray();
        }

        private static void ResolveEndpoint(VisioShape shape, VisioShape other, VisioConnectionPoint? connectionPoint, out RoutePoint point) {
            if (connectionPoint != null) {
                (double x, double y) = GetPagePoint(shape, connectionPoint.X.ToInches(), connectionPoint.Y.ToInches());
                point = new RoutePoint(x, y);
                return;
            }

            VisioBounds shapeBounds = GetPageShapeBounds(shape);
            VisioBounds otherBounds = GetPageShapeBounds(other);
            double dx = otherBounds.CenterX.ToInches() - shapeBounds.CenterX.ToInches();
            double dy = otherBounds.CenterY.ToInches() - shapeBounds.CenterY.ToInches();
            if (Math.Abs(dx) >= Math.Abs(dy)) {
                point = new RoutePoint(dx >= 0 ? shapeBounds.Right.ToInches() : shapeBounds.Left.ToInches(), shapeBounds.CenterY.ToInches());
            } else {
                point = new RoutePoint(shapeBounds.CenterX.ToInches(), dy >= 0 ? shapeBounds.Top.ToInches() : shapeBounds.Bottom.ToInches());
            }
        }

        private static VisioBounds GetPageShapeBounds(VisioShape shape) {
            (double x1, double y1) = GetPagePoint(shape, 0, 0);
            (double x2, double y2) = GetPagePoint(shape, shape.Width.ToInches(), 0);
            (double x3, double y3) = GetPagePoint(shape, 0, shape.Height.ToInches());
            (double x4, double y4) = GetPagePoint(shape, shape.Width.ToInches(), shape.Height.ToInches());
            double left = Math.Min(Math.Min(x1, x2), Math.Min(x3, x4));
            double right = Math.Max(Math.Max(x1, x2), Math.Max(x3, x4));
            double bottom = Math.Min(Math.Min(y1, y2), Math.Min(y3, y4));
            double top = Math.Max(Math.Max(y1, y2), Math.Max(y3, y4));
            return new VisioBounds(OfficeLength.Inches(left), OfficeLength.Inches(bottom), OfficeLength.Inches(right), OfficeLength.Inches(top));
        }

        private static (double X, double Y) GetPagePoint(VisioShape shape, double x, double y) {
            return shape.GetAbsolutePointInches(x, y);
        }

        private static bool SegmentIntersectsBounds(RoutePoint a, RoutePoint b, VisioBounds bounds) {
            return OfficeGeometry.SegmentIntersectsRectangle(
                (a.X, a.Y),
                (b.X, b.Y),
                bounds.Left.ToInches(),
                bounds.Bottom.ToInches(),
                bounds.Right.ToInches(),
                bounds.Top.ToInches());
        }

        private static int CountRouteCrossings(VisioConnector connector, params VisioConnector[] references) {
            RouteSegment[] segments = GetRouteSegments(connector);
            int crossings = 0;
            foreach (RouteSegment segment in segments) {
                foreach (VisioConnector reference in references) {
                    foreach (RouteSegment referenceSegment in GetRouteSegments(reference)) {
                        if (SegmentsIntersectAwayFromSharedEndpoints(segment, referenceSegment)) {
                            crossings++;
                        }
                    }
                }
            }

            return crossings;
        }

        private static int CountPageRouteCrossings(VisioPage page) {
            int crossings = 0;
            VisioConnector[] connectors = page.Connectors.ToArray();
            for (int i = 0; i < connectors.Length; i++) {
                for (int j = i + 1; j < connectors.Length; j++) {
                    crossings += CountRouteCrossings(connectors[i], connectors[j]);
                }
            }

            return crossings;
        }

        private static bool SegmentsIntersectAwayFromSharedEndpoints(RouteSegment segment, RouteSegment referenceSegment) {
            return OfficeGeometry.SegmentsIntersect(
                       (segment.Start.X, segment.Start.Y),
                       (segment.End.X, segment.End.Y),
                       (referenceSegment.Start.X, referenceSegment.Start.Y),
                       (referenceSegment.End.X, referenceSegment.End.Y)) &&
                   !PointsEqual(segment.Start, referenceSegment.Start) &&
                   !PointsEqual(segment.Start, referenceSegment.End) &&
                   !PointsEqual(segment.End, referenceSegment.Start) &&
                   !PointsEqual(segment.End, referenceSegment.End);
        }

        private static bool PointsEqual(RoutePoint a, RoutePoint b) {
            return Math.Abs(a.X - b.X) < 1e-9 &&
                   Math.Abs(a.Y - b.Y) < 1e-9;
        }

        private static VisioBounds Inflate(VisioBounds bounds, double padding) {
            return new VisioBounds(
                OfficeLength.Inches(bounds.Left.ToInches() - padding),
                OfficeLength.Inches(bounds.Bottom.ToInches() - padding),
                OfficeLength.Inches(bounds.Right.ToInches() + padding),
                OfficeLength.Inches(bounds.Top.ToInches() + padding));
        }

        private readonly struct RoutePoint {
            public RoutePoint(double x, double y) {
                X = x;
                Y = y;
            }

            public double X { get; }

            public double Y { get; }
        }

        private readonly struct RouteSegment {
            public RouteSegment(RoutePoint start, RoutePoint end) {
                Start = start;
                End = end;
            }

            public RoutePoint Start { get; }

            public RoutePoint End { get; }
        }
    }
}

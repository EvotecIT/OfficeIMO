using OfficeIMO.Visio;
using OfficeIMO.Visio.Diagrams;
using Xunit;

namespace OfficeIMO.Tests;

public class VisioGraphDiagramDensityTests {
    [Fact]
    public void PreservedParallelRoutesReuseNearEndpointsWithoutLosingDistinctRoutes() {
        var nodes = new[] {
            new VisioGraphNodeRecord("a", "A") { Placement = new VisioGraphPlacement(OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1)) },
            new VisioGraphNodeRecord("b", "B") { Placement = new VisioGraphPlacement(OfficeLength.Inches(3), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1)) }
        };
        VisioGraphEdgeRecord[] edges = Enumerable.Range(0, 256).Select(index =>
            new VisioGraphEdgeRecord("route" + index, "a", "b") {
                Route = new VisioGraphRoute(new[] {
                    new VisioConnectorWaypoint(1.5, 1 + (index + 1) / 1000D),
                    new VisioConnectorWaypoint(2, 1 + (index + 1) / 1000D),
                    new VisioConnectorWaypoint(2.5, 1 + (index + 1) / 1000D)
                })
            }).Concat(new[] { new VisioGraphEdgeRecord("near-duplicate", "a", "b") {
                Route = new VisioGraphRoute(new[] {
                    new VisioConnectorWaypoint(1.5, 1.0010000005D),
                    new VisioConnectorWaypoint(2, 1.0010000005D),
                    new VisioConnectorWaypoint(2.5, 1.0010000005D)
                })
            } }).ToArray();
        var document = VisioDocument.Create().GraphDiagram("Parallel", graph =>
            graph.PageSize(OfficeLength.Inches(5), OfficeLength.Inches(5)).PreserveLayout().Import(nodes, edges));
        var connectors = document.Pages[0].Connectors;

        Assert.Equal(257, connectors.Count);
        Assert.Equal(256, connectors.Select(connector => connector.FromConnectionPoint).Distinct().Count());
        Assert.Equal(256, connectors.Select(connector => connector.ToConnectionPoint).Distinct().Count());
        Assert.Same(connectors[0].FromConnectionPoint, connectors[256].FromConnectionPoint);
    }

    [Fact]
    public void PreservedRouteReusesSidePointAddedAfterShapeWasIndexed() {
        var nodes = new[] {
            new VisioGraphNodeRecord("a", "A") { Placement = new VisioGraphPlacement(OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1)) },
            new VisioGraphNodeRecord("b", "B") { Placement = new VisioGraphPlacement(OfficeLength.Inches(3), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1)) },
            new VisioGraphNodeRecord("c", "C") { Placement = new VisioGraphPlacement(OfficeLength.Inches(1), OfficeLength.Inches(3), OfficeLength.Inches(1), OfficeLength.Inches(1)) }
        };
        var edges = new[] {
            new VisioGraphEdgeRecord("ab", "a", "b") { Route = new VisioGraphRoute(new[] {
                new VisioConnectorWaypoint(1.5, 1), new VisioConnectorWaypoint(2.5, 1)
            }) },
            new VisioGraphEdgeRecord("ca", "c", "a") { Route = new VisioGraphRoute(new[] {
                new VisioConnectorWaypoint(1, 2.5), new VisioConnectorWaypoint(1, 1.5)
            }) }
        };

        var document = VisioDocument.Create().GraphDiagram("Side points", graph =>
            graph.PageSize(OfficeLength.Inches(5), OfficeLength.Inches(5)).PreserveLayout().Import(nodes, edges));
        var page = document.Pages[0];
        var a = page.Shapes.Single(shape => shape.Id == "a");
        var connector = page.Connectors.Single(edge => edge.Id == "ca");
        Assert.Equal(2, a.ConnectionPoints.Count);
        Assert.Same(a.ConnectionPoints[1], connector.ToConnectionPoint);
    }

    [Theory]
    [InlineData(VisioMeasurementUnit.Centimeters)]
    [InlineData(VisioMeasurementUnit.Millimeters)]
    public void ExistingBlockCaptionRetainsPageUnitCoordinates(VisioMeasurementUnit unit) {
        var document = VisioDocument.Create().BlockDiagram("Units", graph =>
            graph.PageSize(OfficeLength.Inches(20D.ToInches(unit)), OfficeLength.Inches(20D.ToInches(unit))).Region("zone", "Zone caption", 0, 0, 2, 2).Block("a", "A", 0, 0));
        var page = document.Pages[0];
        var body = page.Shapes.Single(shape => shape.Id == "zone");
        var caption = page.Shapes.Single(shape => shape.Text == "Zone caption");
        Assert.Equal(body.PinX.ToInches(), caption.PinX.ToInches(), 6);
        Assert.InRange(caption.Width.ToInches(), 0, body.Width.ToInches());
    }

    [Theory]
    [InlineData(VisioMeasurementUnit.Centimeters)]
    [InlineData(VisioMeasurementUnit.Millimeters)]
    public void PreservedGroupCaptionUsesPageUnitsOnce(VisioMeasurementUnit unit) {
        var document = VisioDocument.Create().GraphDiagram("Units", graph =>
            graph.PageSize(OfficeLength.Inches(20D.ToInches(unit)), OfficeLength.Inches(20D.ToInches(unit))).PreserveLayout().Import(new[] {
                new VisioGraphNodeRecord("a", "A") { Placement = new VisioGraphPlacement(OfficeLength.Inches(10), OfficeLength.Inches(10), OfficeLength.Inches(1), OfficeLength.Inches(1)) }
            }, Array.Empty<VisioGraphEdgeRecord>(), new[] {
                new VisioGraphClusterRecord("zone", "Zone caption", new[] { "a" }) { Placement = new VisioGraphPlacement(OfficeLength.Inches(10), OfficeLength.Inches(10), OfficeLength.Inches(8), OfficeLength.Inches(8)) }
            }));
        var page = document.Pages[0];
        var body = page.Shapes.Single(shape => shape.Id == "zone");
        var caption = page.Shapes.Single(shape => shape.Text == "Zone caption");
        Assert.Equal(body.PinX.ToInches(), caption.PinX.ToInches(), 6);
        Assert.InRange(caption.Width.ToInches(), 0, body.Width.ToInches());
    }

    [Theory]
    [InlineData(VisioMeasurementUnit.Inches)]
    public void PreservedPageFitTranslatesNegativeShapesAndRoutesTogether(VisioMeasurementUnit unit) {
        var document = VisioDocument.Create().GraphDiagram("Negative bounds", graph =>
            graph.PageSize(OfficeLength.Inches(4D.ToInches(unit)), OfficeLength.Inches(4D.ToInches(unit))).PreserveLayout().Import(new[] {
                new VisioGraphNodeRecord("a", "A") { Placement = new VisioGraphPlacement(OfficeLength.Inches(0), OfficeLength.Inches(0), OfficeLength.Inches(1), OfficeLength.Inches(1)) },
                new VisioGraphNodeRecord("b", "B") { Placement = new VisioGraphPlacement(OfficeLength.Inches(3), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1)) }
            }, new[] { new VisioGraphEdgeRecord("ab", "a", "b") {
                Label = "Negative bend", Route = new VisioGraphRoute(new[] {
                    new VisioConnectorWaypoint(.5, 0), new VisioConnectorWaypoint(-2, -2),
                    new VisioConnectorWaypoint(2.5, 1)
                })
            } }));
        var page = document.Pages[0];
        var bounds = page.GetContentBounds();
        Assert.True(bounds.Left.ToInches() >= 0 && bounds.Bottom.ToInches() >= 0);
        Assert.True(bounds.Right.ToInches() <= page.Width.ToInches() && bounds.Top.ToInches() <= page.Height.ToInches());
        var a = page.Shapes.Single(shape => shape.Id == "a");
        var b = page.Shapes.Single(shape => shape.Id == "b");
        double scale = unit == VisioMeasurementUnit.Inches ? 1 : 1 / 2.54;
        Assert.Equal(3 * scale, b.PinX.ToInches() - a.PinX.ToInches(), 6);
        Assert.Equal(scale, b.PinY.ToInches() - a.PinY.ToInches(), 6);
        Assert.Contains(Assert.Single(page.Connectors).Waypoints, point =>
            Math.Abs(point.X.ToInches() - (a.PinX.ToInches() - 2 * scale)) < 1e-6 && Math.Abs(point.Y.ToInches() - (a.PinY.ToInches() - 2 * scale)) < 1e-6);
    }

    [Fact]
    public void PreservedPageFitReservesLegendAboveContent() {
        var document = VisioDocument.Create().GraphDiagram("Legend", graph =>
            graph.PageSize(OfficeLength.Inches(4), OfficeLength.Inches(4)).PreserveLayout().Legend().Import(new[] {
                new VisioGraphNodeRecord("a", "A") { Placement = new VisioGraphPlacement(OfficeLength.Inches(1), OfficeLength.Inches(12), OfficeLength.Inches(1), OfficeLength.Inches(1)) }
            }, Array.Empty<VisioGraphEdgeRecord>()));
        var page = document.Pages[0];
        var node = page.Shapes.Single(shape => shape.Id == "a");
        Assert.All(page.Shapes.Where(shape => shape.Id != "a"), shape =>
            Assert.True(shape.PinY.ToInches() - shape.Height.ToInches() / 2 >= node.PinY.ToInches() + node.Height.ToInches() / 2));
    }

    [Theory]
    [InlineData(VisioMeasurementUnit.Inches)]
    [InlineData(VisioMeasurementUnit.Centimeters)]
    public void PreservedPageFitIncludesRouteBendsAndLabels(VisioMeasurementUnit unit) {
        var nodes = new[] {
            new VisioGraphNodeRecord("a", "A") { Placement = new VisioGraphPlacement(OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1)) },
            new VisioGraphNodeRecord("b", "B") { Placement = new VisioGraphPlacement(OfficeLength.Inches(3), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1)) }
        };
        var edges = new[] { new VisioGraphEdgeRecord("ab", "a", "b") {
            Label = "An extended route label",
            Route = new VisioGraphRoute(new[] {
                new VisioConnectorWaypoint(1.5, 1), new VisioConnectorWaypoint(12, 1),
                new VisioConnectorWaypoint(12, 12), new VisioConnectorWaypoint(2.5, 1)
            })
        } };
        var document = VisioDocument.Create().GraphDiagram("Preserved", graph =>
            graph.PageSize(OfficeLength.Inches(4D.ToInches(unit)), OfficeLength.Inches(4D.ToInches(unit))).PreserveLayout().Import(nodes, edges));
        var page = document.Pages[0];
        var bounds = Assert.Single(page.Connectors).GetConnectorContentBounds();
        Assert.True(page.Width.ToInches() >= bounds.Right.ToInches());
        Assert.True(page.Height.ToInches() >= bounds.Top.ToInches());
        Assert.True(page.Width.ToInches() > (unit == VisioMeasurementUnit.Inches ? 12 : 12 / 2.54));
    }

    [Theory]
    [InlineData(100)]
    [InlineData(500)]
    [InlineData(1000)]
    public void RadialRingsReserveEnoughSpaceForTheirOccupancy(int count) {
        var document = VisioDocument.Create().GraphDiagram("Star", graph => {
            graph.Layout(VisioGraphLayout.Radial).Root("root", "Root");
            for (int i = 0; i < count; i++) graph.Node("n" + i, "Node " + i).Edge("root", "n" + i);
        });
        var page = document.Pages[0];
        var nodes = page.Shapes.Where(shape => shape.Id == "root" || shape.Id.StartsWith("n", StringComparison.Ordinal)).ToArray();
        Assert.Equal(count + 1, nodes.Length);
        for (int i = 0; i < nodes.Length; i++) {
            var a = nodes[i];
            Assert.InRange(a.PinX.ToInches() - a.Width.ToInches() / 2, 0, page.Width.ToInches());
            Assert.InRange(a.PinY.ToInches() - a.Height.ToInches() / 2, 0, page.Height.ToInches());
            Assert.InRange(a.PinX.ToInches() + a.Width.ToInches() / 2, 0, page.Width.ToInches());
            Assert.InRange(a.PinY.ToInches() + a.Height.ToInches() / 2, 0, page.Height.ToInches());
            for (int j = i + 1; j < nodes.Length; j++) {
                var b = nodes[j];
                Assert.True(Math.Abs(a.PinX.ToInches() - b.PinX.ToInches()) >= (a.Width.ToInches() + b.Width.ToInches()) / 2 ||
                    Math.Abs(a.PinY.ToInches() - b.PinY.ToInches()) >= (a.Height.ToInches() + b.Height.ToInches()) / 2, $"{a.Id} overlaps {b.Id}");
            }
        }
    }
}

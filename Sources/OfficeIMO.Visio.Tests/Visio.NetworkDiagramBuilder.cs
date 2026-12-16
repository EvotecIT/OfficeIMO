using OfficeIMO.Visio;
using OfficeIMO.Visio.Diagrams;
using OfficeIMO.Visio.Stencils;
using Xunit;

namespace OfficeIMO.Tests {
    public class VisioNetworkDiagramBuilderTests {
        [Fact]
        public void NetworkDiagramBuilderCreatesStyledNetworkPage() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            VisioDocument document = VisioDocument.Create(filePath)
                .NetworkDiagram("Branch Network", network => network
                    .Theme(VisioStyleTheme.Technical())
                    .Zone("perimeter", "Perimeter", 0, 0, 3, 1)
                    .Zone("servers", "Server Zone", 3, 0, 3, 1)
                    .Zone("clients", "Client LAN", 1, 2, 5, 1)
                    .Internet("internet", "Internet", 0, 0)
                    .Firewall("firewall", "Firewall", 1, 0)
                    .Switch("core", "Core Switch", 2, 0)
                    .Server("app", "App Server", 3, 0)
                    .Database("db", "Database", 4, 0)
                    .Storage("backup", "Backup NAS", 5, 0)
                    .Workstation("pc1", "Finance PC", 1, 2)
                    .Workstation("pc2", "Support PC", 2, 2)
                    .Printer("printer", "Printer", 3, 2)
                    .Wireless("wifi", "Wi-Fi", 4, 2)
                    .Legend("legend", "solid: data\ndashed: mgmt", 5, 2)
                    .Ethernet("internet", "firewall", "WAN")
                    .Trunk("firewall", "core", "uplink")
                    .Trunk("core", "app", "10Gb")
                    .Ethernet("app", "db")
                    .Ethernet("db", "backup")
                    .Ethernet("core", "pc2")
                    .Ethernet("pc1", "pc2")
                    .Ethernet("pc2", "printer")
                    .WirelessLink("printer", "wifi", "wireless"));

            VisioPage page = Assert.Single(document.Pages);
            Assert.Equal("Branch Network", page.Name);
            Assert.Equal(17, page.Shapes.Count);
            Assert.Equal(9, page.Connectors.Count);
            VisioShape perimeter = Assert.Single(page.Shapes, shape => shape.Id == "perimeter" && shape.IsBackgroundSurface);
            VisioShape perimeterLabel = Assert.Single(page.Shapes, shape => shape.Id == "perimeter-label" && shape.Text == "Perimeter");
            Assert.Equal(string.Empty, perimeter.Text);
            Assert.Equal("Text Box", perimeterLabel.NameU);
            Assert.True(perimeterLabel.PinY.ToInches() > perimeter.PinY.ToInches() + perimeter.Height.ToInches() / 2D);
            Assert.Contains(page.Shapes, shape => shape.Id == "firewall" && shape.NameU == "Decision");
            Assert.Contains(page.Shapes, shape => shape.Id == "core" && shape.NameU == "Rectangle");
            Assert.Contains(page.Shapes, shape => shape.Id == "db" && shape.NameU == "Data");
            Assert.Contains(page.Shapes, shape => shape.Id == "wifi" && shape.NameU == "Circle");
            VisioStencilProfile profile = document.CreateStencilProfile();
            Assert.Equal(11, profile.StencilBackedShapeCount);
            Assert.Equal(new[] { "Network" }, profile.StencilCatalogs);
            Assert.Contains(profile.Usages, usage => usage.StencilId == "net.firewall" && usage.Count == 1);
            Assert.Contains(profile.Usages, usage => usage.StencilId == "net.switch" && usage.Count == 1);
            Assert.Contains(profile.Usages, usage => usage.StencilId == "net.note" && usage.Count == 1);
            Assert.All(page.Connectors, connector => Assert.NotEmpty(connector.Waypoints));
            string[] qualityIssues = page.AnalyzeVisualQuality().Select(issue => issue.ToString()).ToArray();
            Assert.True(qualityIssues.Length == 0, string.Join(Environment.NewLine, qualityIssues));

            document.Save();
            Assert.Empty(VisioValidator.Validate(filePath));

            VisioDocument loaded = VisioDocument.Load(filePath);
            Assert.Equal(17, loaded.Pages[0].Shapes.Count);
            Assert.Equal(9, loaded.Pages[0].Connectors.Count);
        }

        [Fact]
        public void NetworkStencilCatalogExposesCommonNetworkShapes() {
            Assert.Equal("Network", VisioStencils.Network.Name);
            Assert.Equal("Switch", VisioStencils.Network.Get("lan").Name);
            Assert.Equal("Firewall", VisioStencils.Network.Get("security").Name);
            Assert.Equal("Wireless AP", VisioStencils.All.Get("net.wireless").Name);
            Assert.Equal("Network Note", VisioStencils.Network.Get("legend").Name);
        }

        [Fact]
        public void NetworkDiagramBuilderCanAddTitleWithoutOverlappingZones() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            VisioDocument document = VisioDocument.Create(filePath)
                .NetworkDiagram("Branch Network", network => network
                    .Title()
                    .Zone("perimeter", "Perimeter", 0, 0, 3, 1)
                    .Internet("internet", "Internet", 0, 0)
                    .Firewall("firewall", "Firewall", 1, 0)
                    .Switch("core", "Core Switch", 2, 0)
                    .Ethernet("internet", "firewall", "WAN")
                    .Trunk("firewall", "core", "uplink"));

            VisioPage page = Assert.Single(document.Pages);
            VisioShape title = Assert.Single(page.Shapes, shape => shape.Id == "title");
            VisioShape zone = Assert.Single(page.Shapes, shape => shape.Id == "perimeter");
            Assert.Equal("Text Box", title.NameU);
            Assert.Equal("Branch Network", title.Text);
            Assert.True(title.PinY.ToInches() > zone.PinY.ToInches());
            string[] qualityIssues = page.AnalyzeVisualQuality(new VisioDiagramQualityOptions {
                CheckConnectorShapeIntersections = false
            }).Select(issue => issue.ToString()).ToArray();
            Assert.True(qualityIssues.Length == 0, string.Join(Environment.NewLine, qualityIssues));

            document.Save();
            Assert.Empty(VisioValidator.Validate(filePath));
        }

        [Fact]
        public void NetworkDiagramBuilderRejectsUnknownLinkEndpoints() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));

            ArgumentException exception = Assert.Throws<ArgumentException>(() =>
                document.NetworkDiagram("Invalid", network => network
                    .Switch("core", "Core", 0, 0)
                    .Ethernet("core", "missing")));

            Assert.Contains("Unknown network node id", exception.Message);
        }

        [Fact]
        public void NetworkDiagramBuilderNormalizesLinkEndpointIds() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"))
                .NetworkDiagram("Trimmed", network => network
                    .Switch("core", "Core", 0, 0)
                    .Server("app", "App", 1, 0)
                    .Ethernet(" core ", " app ", "LAN"));

            VisioPage page = Assert.Single(document.Pages);
            VisioConnector connector = Assert.Single(page.Connectors);
            Assert.Equal("core", connector.From?.Id);
            Assert.Equal("app", connector.To?.Id);
            Assert.Equal("LAN", connector.Label);
        }

        [Fact]
        public void NetworkDiagramBuilderCanAddSemanticCallouts() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            VisioDocument document = VisioDocument.Create(filePath)
                .NetworkDiagram("Annotated Network", network => network
                    .Title()
                    .Zone("edge", "Edge", 0, 0, 3, 1)
                    .Internet("internet", "Internet", 0, 0)
                    .Firewall("firewall", "Firewall", 1, 0)
                    .Switch("core", "Core", 2, 0)
                    .Ethernet("internet", "firewall", "WAN")
                    .Trunk("firewall", "core", "uplink")
                    .Callout(" firewall ", "firewall-note", "Inbound traffic inspection", OfficeLength.Inches(5.6), OfficeLength.Inches(6.2), options => {
                        options.Width = OfficeLength.Inches(2.55);
                        options.Height = OfficeLength.Inches(0.72);
                        options.RouteOffset = OfficeLength.Inches(0.1);
                    }));

            VisioPage page = Assert.Single(document.Pages);
            VisioShape callout = Assert.Single(page.Callouts());
            VisioShape target = Assert.Single(page.Shapes, shape => shape.Id == "firewall");
            Assert.Equal("firewall-note", callout.Id);
            Assert.Equal("Inbound traffic inspection", callout.Text);
            Assert.Equal(target.Id, callout.CalloutTargetId);
            Assert.Contains("Annotations", callout.LayerNames);
            Assert.Equal(2.55, callout.Width.ToInches());
            Assert.Equal(0.72, callout.Height.ToInches());

            VisioConnector leader = Assert.Single(page.Connectors, connector => ReferenceEquals(connector.From, callout));
            Assert.Same(target, leader.To);
            Assert.Equal(OfficeLineMarkerKind.None, leader.EndArrow);
            Assert.Contains("Annotations", leader.LayerNames);
            Assert.Equal(leader.Id, callout.GetUserCellValue("OfficeIMO.CalloutLeaderId"));

            document.Save();
            Assert.Empty(VisioValidator.Validate(filePath));
        }

        [Fact]
        public void NetworkDiagramBuilderCanAutoPlaceSemanticCalloutsBesideNodes() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            VisioDocument document = VisioDocument.Create(filePath)
                .NetworkDiagram("Auto Annotated Network", network => network
                    .Title()
                    .Zone("edge", "Edge", 0, 0, 3, 1)
                    .Internet("internet", "Internet", 0, 0)
                    .Firewall("firewall", "Firewall", 1, 0)
                    .Switch("core", "Core", 2, 0)
                    .Ethernet("internet", "firewall", "WAN")
                    .Trunk("firewall", "core", "uplink")
                    .Callout("firewall", "firewall-note", "Inspect and log inbound traffic", VisioSide.Top, OfficeLength.Inches(0.4), options => {
                        options.Width = OfficeLength.Inches(2.55);
                        options.Height = OfficeLength.Inches(0.72);
                    })
                    .Callout("core", "Redundant uplink target", VisioSide.Right, OfficeLength.Inches(0.3)));

            VisioPage page = Assert.Single(document.Pages);
            VisioShape firewall = Assert.Single(page.Shapes, shape => shape.Id == "firewall");
            VisioShape core = Assert.Single(page.Shapes, shape => shape.Id == "core");
            VisioShape explicitCallout = Assert.Single(page.Callouts(), shape => shape.Id == "firewall-note");
            VisioShape generatedCallout = Assert.Single(page.Callouts(), shape => shape.Id == "core-callout");

            Assert.True(explicitCallout.PinY.ToInches() > firewall.PinY.ToInches());
            Assert.Equal(firewall.PinX.ToInches(), explicitCallout.PinX.ToInches(), 6);
            Assert.Equal(firewall.Id, explicitCallout.CalloutTargetId);
            Assert.Equal(2.55, explicitCallout.Width.ToInches());
            Assert.True(generatedCallout.PinX.ToInches() > core.PinX.ToInches());
            Assert.Equal(core.Id, generatedCallout.CalloutTargetId);

            VisioConnector leader = Assert.Single(page.Connectors, connector => ReferenceEquals(connector.From, explicitCallout));
            Assert.Same(firewall, leader.To);
            Assert.Equal(OfficeLineMarkerKind.None, leader.EndArrow);

            document.Save();
            Assert.Empty(VisioValidator.Validate(filePath));
        }

        [Fact]
        public void NetworkDiagramBuilderGeneratesUniqueCalloutIds() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"))
                .NetworkDiagram("Generated", network => network
                    .Switch("core", "Core", 0, 0)
                    .Callout("core", "First note", OfficeLength.Inches(3.5), OfficeLength.Inches(4.5))
                    .Callout("core", "Second note", OfficeLength.Inches(3.5), OfficeLength.Inches(3.6)));

            VisioPage page = Assert.Single(document.Pages);
            Assert.Equal(new[] { "core-callout", "core-callout-2" }, page.Callouts().Select(shape => shape.Id).ToArray());
        }

        [Fact]
        public void NetworkDiagramBuilderImportsRecordSetsWithMetadata() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            VisioNetworkZoneRecord zone = new("perimeter", "Perimeter", 0, 0, 3, 1);
            zone.ShapeData.Add("Owner", "Network Security");
            VisioNetworkNodeRecord internet = new("internet", "Internet", 0, 0, VisioNetworkNodeKind.Internet);
            VisioNetworkNodeRecord firewall = new("firewall", "Firewall", 1, 0, VisioNetworkNodeKind.Firewall);
            firewall.ShapeData.Add("Policy", "Deny inbound");
            firewall.HyperlinkAddress = "https://example.org/firewall";
            VisioNetworkNodeRecord core = new("core", "Core", 2, 0, VisioNetworkNodeKind.Switch);
            VisioNetworkLinkRecord wan = new("internet-firewall", "internet", "firewall", VisioNetworkLinkKind.Ethernet, "WAN");
            wan.ShapeData.Add("Policy", "filtered");
            VisioNetworkLinkRecord uplink = new("firewall-core", "firewall", "core", VisioNetworkLinkKind.Trunk, "uplink");
            VisioNetworkCalloutRecord callout = new("core-note", "core", "Segmented trunk", VisioSide.Top) {
                Width = OfficeLength.Inches(2.2),
                Height = OfficeLength.Inches(0.62)
            };

            VisioDocument document = VisioDocument.Create(filePath)
                .NetworkDiagram("Imported Network", network => network
                    .PageSize(OfficeLength.Inches(8), OfficeLength.Inches(5))
                    .Import(
                        new[] { zone },
                        new[] { internet, firewall, core },
                        new[] { wan, uplink },
                        new[] { callout }));

            VisioPage page = Assert.Single(document.Pages);
            Assert.Contains(page.Shapes, shape => shape.Id == "perimeter" && shape.GetShapeDataValue("Owner") == "Network Security");
            VisioShape firewallShape = Assert.Single(page.Shapes, shape => shape.Id == "firewall");
            Assert.Equal("Deny inbound", firewallShape.GetShapeDataValue("Policy"));
            Assert.Contains(firewallShape.Hyperlinks, hyperlink => hyperlink.Address == "https://example.org/firewall");
            Assert.Contains(page.Connectors, connector => connector.Id == "internet-firewall" && connector.GetShapeDataValue("Policy") == "filtered");
            VisioShape coreNote = Assert.Single(page.Callouts(), shape => shape.Id == "core-note");
            Assert.Equal(2.2, coreNote.Width.ToInches());

            document.Save();
            Assert.Empty(VisioValidator.Validate(filePath));
        }

        [Fact]
        public void NetworkDiagramBuilderKeepsZonesAndCalloutsAndReservesExplicitLinkIds() {
            VisioNetworkLinkRecord explicitLink = new("1", "app", "core", VisioNetworkLinkKind.Management, "explicit");

            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"))
                .NetworkDiagram("Metric Network", network => network
                    .PageSize(OfficeLength.Inches(11), OfficeLength.Inches(8.5))
                    .Zone("edge", "Edge", 0, 0, 2, 1)
                    .Switch("core", "Core", 0, 0)
                    .Server("app", "App", 1, 0)
                    .Ethernet("core", "app", "generated")
                    .Links(new[] { explicitLink })
                    .Callout("core", "core-note", "Metric note", OfficeLength.Inches(9), OfficeLength.Inches(7), options => {
                        options.Width = OfficeLength.Inches(3);
                        options.Height = OfficeLength.Inches(1);
                    }));

            VisioPage page = Assert.Single(document.Pages);
            VisioShape zone = Assert.Single(page.Shapes, shape => shape.Id == "edge");
            VisioShape core = Assert.Single(page.Shapes, shape => shape.Id == "core");
            VisioShape app = Assert.Single(page.Shapes, shape => shape.Id == "app");
            VisioShape callout = Assert.Single(page.Callouts());

            Assert.True(Contains(zone, core));
            Assert.True(Contains(zone, app));
            Assert.Equal(9D, callout.PinX.ToInches(), 6);
            Assert.Equal(7D, callout.PinY.ToInches(), 6);
            Assert.Equal(page.Connectors.Count, page.Connectors.Select(connector => connector.Id).Distinct().Count());
            Assert.Contains(page.Connectors, connector => connector.Id == "1" && connector.Label == "explicit");
            Assert.Contains(page.Connectors, connector => connector.Id == "2" && connector.Label == "generated");
        }

        [Fact]
        public void NetworkDiagramBuilderRejectsImportedLinkIdCollisions() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioNetworkNodeRecord firewall = new("firewall", "Firewall", 0, 0, VisioNetworkNodeKind.Firewall);
            VisioNetworkNodeRecord core = new("core", "Core", 1, 0, VisioNetworkNodeKind.Switch);
            VisioNetworkLinkRecord first = new("uplink", "firewall", "core", VisioNetworkLinkKind.Trunk);
            VisioNetworkLinkRecord duplicate = new("uplink", "firewall", "core", VisioNetworkLinkKind.Ethernet);

            ArgumentException exception = Assert.Throws<ArgumentException>(() =>
                document.NetworkDiagram("Invalid", network => network
                    .Import(
                        Array.Empty<VisioNetworkZoneRecord>(),
                        new[] { firewall, core },
                        new[] { first, duplicate })));

            Assert.Contains("already exists", exception.Message);
        }

        [Fact]
        public void NetworkDiagramBuilderRejectsTitleIdCollisions() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));

            ArgumentException exception = Assert.Throws<ArgumentException>(() =>
                document.NetworkDiagram("Invalid", network => network
                    .Switch("title", "Core", 0, 0)
                    .Title()));

            Assert.Contains("already exists", exception.Message);
        }

        [Fact]
        public void NetworkDiagramBuilderRejectsCalloutIdCollisionsAndUnknownTargets() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));

            ArgumentException unknownTarget = Assert.Throws<ArgumentException>(() =>
                document.NetworkDiagram("Invalid", network => network
                    .Switch("core", "Core", 0, 0)
                    .Callout("missing", "note", "No target", OfficeLength.Inches(4), OfficeLength.Inches(4))));
            ArgumentException nodeCollision = Assert.Throws<ArgumentException>(() =>
                document.NetworkDiagram("Invalid", network => network
                    .Switch("core", "Core", 0, 0)
                    .Callout("core", "core", "Duplicate id", OfficeLength.Inches(4), OfficeLength.Inches(4))));
            ArgumentException zoneCollision = Assert.Throws<ArgumentException>(() =>
                document.NetworkDiagram("Invalid", network => network
                    .Zone("edge", "Edge", 0, 0, 1, 1)
                    .Switch("core", "Core", 0, 0)
                    .Callout("core", "edge", "Duplicate id", OfficeLength.Inches(4), OfficeLength.Inches(4))));

            Assert.Contains("Unknown network node id", unknownTarget.Message);
            Assert.Contains("already exists", nodeCollision.Message);
            Assert.Contains("already exists", zoneCollision.Message);
        }

        [Fact]
        public void NetworkDiagramBuilderRejectsAutoCalloutPlacementIssues() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));

            ArgumentOutOfRangeException autoPlacement = Assert.Throws<ArgumentOutOfRangeException>(() =>
                document.NetworkDiagram("Invalid", network => network
                    .Switch("core", "Core", 0, 0)
                    .Callout("core", "Invalid", VisioSide.Auto)));
            ArgumentOutOfRangeException badGap = Assert.Throws<ArgumentOutOfRangeException>(() =>
                document.NetworkDiagram("Invalid", network => network
                    .Switch("core", "Core", 0, 0)
                    .Callout("core", "Invalid", VisioSide.Right, OfficeLength.Inches(-1))));

            Assert.Contains("Placement must be", autoPlacement.Message);
            Assert.Contains("finite non-negative", badGap.Message);
        }

        private static bool Contains(VisioShape outer, VisioShape inner) =>
            inner.PinX.ToInches() - inner.Width.ToInches() / 2D >= outer.PinX.ToInches() - outer.Width.ToInches() / 2D &&
            inner.PinX.ToInches() + inner.Width.ToInches() / 2D <= outer.PinX.ToInches() + outer.Width.ToInches() / 2D &&
            inner.PinY.ToInches() - inner.Height.ToInches() / 2D >= outer.PinY.ToInches() - outer.Height.ToInches() / 2D &&
            inner.PinY.ToInches() + inner.Height.ToInches() / 2D <= outer.PinY.ToInches() + outer.Height.ToInches() / 2D;
    }
}

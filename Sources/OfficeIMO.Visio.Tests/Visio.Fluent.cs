using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Visio;
using OfficeIMO.Visio.Stencils;
using Color = OfficeIMO.OfficeColor;
using Xunit;

namespace OfficeIMO.Tests {
    public class VisioDocumentTests {
        [Fact]
        public void NativePageCreationReturnsTheCreatedPage() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioDocument document = VisioDocument.Create(filePath);

            VisioPage result = document.AddPage("Page1", OfficeLength.Inches(8.5), OfficeLength.Inches(11));

            Assert.Same(document.Pages[0], result);
            Assert.Single(document.Pages);
            Assert.Equal("Page1", document.Pages[0].Name);
            document.Save();
        }

        [Fact]
        public void NativeShapesUsePageUnitsAndPersistNumericShapeIds() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioDocument document = VisioDocument.Create(filePath);

            document.AddPage("Metric", OfficeLength.Centimeters(10), OfficeLength.Centimeters(10)).WithUnit(VisioMeasurementUnit.Centimeters)
                .AddRectangleAtPin("box", OfficeLength.Centimeters(2.54), OfficeLength.Centimeters(2.54), OfficeLength.Centimeters(2.54), OfficeLength.Centimeters(2.54), "Box");
            Assert.Equal("box", document.Pages[0].Shapes[0].Id);
            document.Save();

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioShape shape = Assert.Single(loaded.Pages[0].Shapes);
            Assert.Equal(2.54, shape.Width.ToInches().FromInches(VisioMeasurementUnit.Centimeters), 5);

            using ZipArchive archive = ZipFile.OpenRead(filePath);
            using Stream pageStream = archive.GetEntry("visio/pages/page1.xml")!.Open();
            XDocument pageXml = XDocument.Load(pageStream);
            XNamespace v = "http://schemas.microsoft.com/office/visio/2012/main";
            string? savedId = pageXml.Root!.Element(v + "Shapes")!.Element(v + "Shape")!.Attribute("ID")?.Value;
            Assert.True(int.TryParse(savedId, out _));
        }

        [Fact]
        public void NativeConnectCanTargetSidesAndStyleLines() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioDocument document = VisioDocument.Create(filePath);

            document
                .AddPageWith("Page1", p => {
                    p.AddRectangleAtPin("left", OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(2), OfficeLength.Inches(1), "Left");
                    p.AddRectangleAtPin("right", OfficeLength.Inches(5), OfficeLength.Inches(1), OfficeLength.Inches(2), OfficeLength.Inches(1), "Right");
                    p.AddConnector(p.GetShape("left")!, p.GetShape("right")!, new VisioConnectorOptions {
                        StartSide = VisioSide.Right,
                        EndSide = VisioSide.Left,
                        Kind = OfficeConnectorKind.Elbow,
                        StrokeColor = Color.DarkBlue,
                        EndArrow = OfficeLineMarkerKind.Triangle
                    });
                });
            document.Save();

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioConnector connector = Assert.Single(loaded.Pages[0].Connectors);
            Assert.Equal(ConnectorKind.RightAngle, connector.RoutingKind);
            Assert.NotNull(connector.FromConnectionPoint);
            Assert.NotNull(connector.ToConnectionPoint);
            Assert.Equal(Color.DarkBlue, connector.StrokeColor);
            Assert.Equal(OfficeLineMarkerKind.Triangle, connector.EndArrow);
        }

        [Fact]
        public void NativeConnectUsesPageScopedConnectorIdsAcrossDocuments() {
            static VisioDocument CreateDocument(string filePath) {
                VisioDocument document = VisioDocument.Create(filePath);
                document
                    .AddPageWith("Page1", p => {
                        p.AddRectangleAtPin("1", OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(2), OfficeLength.Inches(1), "Left");
                        p.AddRectangleAtPin("2", OfficeLength.Inches(5), OfficeLength.Inches(1), OfficeLength.Inches(2), OfficeLength.Inches(1), "Right");
                        p.ConnectIds("1", "2");
                    });
                return document;
            }

            VisioDocument first = CreateDocument(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioDocument second = CreateDocument(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));

            Assert.Equal("3", Assert.Single(first.Pages[0].Connectors).Id);
            Assert.Equal("3", Assert.Single(second.Pages[0].Connectors).Id);
        }

        [Fact]
        public void NativePageCanResolveShapeOverlaps() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioDocument document = VisioDocument.Create(filePath);

            document
                .AddPageWith("Page1", p => {
                    p.AddRectangleAtPin("first", OfficeLength.Inches(2), OfficeLength.Inches(3), OfficeLength.Inches(1.2), OfficeLength.Inches(0.8), "First");
                    p.AddRectangleAtPin("second", OfficeLength.Inches(2.2), OfficeLength.Inches(3), OfficeLength.Inches(1.2), OfficeLength.Inches(0.8), "Second");
                    p.AddRectangleAtPin("third", OfficeLength.Inches(2.4), OfficeLength.Inches(3), OfficeLength.Inches(1.2), OfficeLength.Inches(0.8), "Third");
                    p.ResolveShapeOverlaps(step: OfficeLength.Inches(0.25), maxAttempts: 12);
                });

            VisioPage page = document.Pages[0];
            Assert.DoesNotContain(page.AnalyzeVisualQuality(new VisioDiagramQualityOptions {
                CheckPageBounds = false,
                CheckConnectorShapeIntersections = false,
                CheckConnectorLabels = false
            }), issue => issue.Kind == "ShapeOverlap");

            document.Save();
            Assert.Empty(VisioValidator.Validate(filePath));
        }

        [Fact]
        public void NativePageCanAddTitleAndTextBoxAdornments() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioDocument document = VisioDocument.Create(filePath);

            document
                .AddPageWith("Overview", p => {
                    p.AddTitle("System Overview");
                    p.AddTextBoxAtPin("caption", OfficeLength.Inches(4.25), OfficeLength.Inches(9.8), OfficeLength.Inches(5.5), OfficeLength.Inches(0.35), "Generated by OfficeIMO")
                        .TextColor(Color.DarkBlue)
                        .FontSize(OfficeLength.Points(11));
                });

            VisioPage page = Assert.Single(document.Pages);
            VisioShape title = Assert.Single(page.Shapes, shape => shape.Id == "title");
            VisioShape caption = Assert.Single(page.Shapes, shape => shape.Id == "caption");
            Assert.Equal("Text Box", title.NameU);
            Assert.Equal("Text Box", caption.NameU);
            Assert.True(title.PinY.ToInches() > caption.PinY.ToInches());
            Assert.Equal(0, title.LinePattern);
            Assert.Equal(0, caption.FillPattern);
            Assert.Equal(Color.DarkBlue, caption.TextStyle!.Color);

            document.Save();
            Assert.Empty(VisioValidator.Validate(filePath));

            VisioDocument loaded = VisioDocument.Load(filePath);
            Assert.Contains(loaded.Pages[0].Shapes, shape => shape.Id == "title" && shape.Text == "System Overview");
            Assert.Contains(loaded.Pages[0].Shapes, shape => shape.Id == "caption" && shape.Text == "Generated by OfficeIMO");
        }

        [Fact]
        public void SideSelectionUsesNamedSidePointEvenWhenCustomPointsExist() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioDocument document = VisioDocument.Create(filePath);

            document
                .AddPageWith("Page1", p => {
                    p.AddRectangleAtPin("left", OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(2), OfficeLength.Inches(2), "Left");
                    p.AddRectangleAtPin("right", OfficeLength.Inches(5), OfficeLength.Inches(1), OfficeLength.Inches(2), OfficeLength.Inches(2), "Right");
                });

            VisioShape left = document.Pages[0].Shapes[0];
            VisioShape right = document.Pages[0].Shapes[1];
            left.ConnectionPoints.Add(new VisioConnectionPoint(0.25, 0.25, 0, 0));
            right.ConnectionPoints.Add(new VisioConnectionPoint(1.75, 1.75, 0, 0));

            VisioConnector connector = document.Pages[0].AddConnector(left, right, ConnectorKind.Straight, VisioSide.Right, VisioSide.Left);
            Assert.Equal(left.Width.ToInches(), connector.FromConnectionPoint!.X.ToInches(), 5);
            Assert.Equal(left.Height.ToInches() / 2, connector.FromConnectionPoint.Y.ToInches(), 5);
            Assert.Equal(0, connector.ToConnectionPoint!.X.ToInches(), 5);
            Assert.Equal(right.Height.ToInches() / 2, connector.ToConnectionPoint.Y.ToInches(), 5);
        }

        [Fact]
        public void NativeCanEditLoadedExistingPageWithoutAddingDuplicatePages() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            string updatedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            VisioDocument document = VisioDocument.Create(filePath);
            document.AddPageWith("Operations", p => {
                p.AddRectangleAtPin("api", OfficeLength.Inches(2), OfficeLength.Inches(4), OfficeLength.Inches(1.4), OfficeLength.Inches(0.8), "Legacy API");
                p.AddRectangleAtPin("db", OfficeLength.Inches(5), OfficeLength.Inches(4), OfficeLength.Inches(1.4), OfficeLength.Inches(0.8), "Database");
                p.GetShapeWith("api", shape => shape.SetShapeData("Owner", "Ops"));
                p.GetShapeWith("db", shape => shape.SetShapeData("Owner", "Data"));
                p.ConnectIds("api", "db", fromSide: VisioSide.Right, toSide: VisioSide.Left, configure: connector => connector.Label("SQL"));
            });
            document.Save();

            VisioDocument loaded = VisioDocument.Load(filePath);
            loaded.GetPageWith("Operations", page => {
                page.SelectWithData("Owner", "Ops")
                    .Fill(Color.LightBlue)
                    .ShapeData("Reviewed", "Yes", "Reviewed", VisioShapeDataType.Boolean);
                page.SelectContainingText("Legacy").Text(shape => shape.Text!.Replace("Legacy", "Production"));
                page.AddRectangleAtPin("monitor", OfficeLength.Inches(7), OfficeLength.Inches(4), OfficeLength.Inches(1.4), OfficeLength.Inches(0.8), "Monitor");
                page.ConnectIds("api", "monitor", fromSide: VisioSide.Right, toSide: VisioSide.Left, configure: connector => {
                    connector.Kind(OfficeConnectorKind.Elbow);
                    connector.EndArrow(OfficeLineMarkerKind.Triangle);
                    connector.Label("metrics");
                });
                page.SelectConnectors(_ => true).Stroke(Color.DarkBlue).LabelPosition();
            });
            loaded.Save(updatedPath);

            VisioDocument updated = VisioDocument.Load(updatedPath);
            VisioPage page = Assert.Single(updated.Pages);
            Assert.Equal("Operations", page.Name);
            Assert.Contains(page.Shapes, shape => shape.Id == "monitor" && shape.Text == "Monitor");

            VisioShape api = page.GetShape("api")!;
            Assert.NotNull(api);
            Assert.Equal("Production API", api.Text);
            Assert.Equal("Yes", api.GetShapeDataValue("Reviewed"));
            Assert.Equal(Color.LightBlue, api.FillColor);
            Assert.Equal(2, page.Connectors.Count);
            Assert.All(page.Connectors, connector => Assert.Equal(Color.DarkBlue, connector.StrokeColor));
            Assert.Contains(page.Connectors, connector => connector.Label == "metrics" && connector.EndArrow == OfficeLineMarkerKind.Triangle);

            Assert.Empty(VisioValidator.Validate(updatedPath));
        }

        [Fact]
        public void NativePageOrAddIsIdempotentForCreateOrEditWorkflows() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));

            document.GetOrAddPageWith("Inventory", page => page.AddRectangleAtPin("server", OfficeLength.Inches(2), OfficeLength.Inches(4), OfficeLength.Inches(1), OfficeLength.Inches(1), "Server"));
            document.GetOrAddPageWith("Inventory", page => {
                page.GetShapeWith("server", shape => shape.SetShapeData("Owner", "Ops"));
            });

            VisioPage page = Assert.Single(document.Pages);
            VisioShape server = Assert.Single(page.Shapes);
            Assert.Equal("Inventory", page.Name);
            Assert.Equal("Ops", server.GetShapeDataValue("Owner"));
        }

        [Fact]
        public void NativeAdvancedSelectionsEditLoadedGeometryPathsAndConnectors() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            string updatedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            using var nativeDocument6 = VisioDocument.Create(filePath);
            nativeDocument6.AddPageWith("Network", page => {
                page.AddRectangleAtPin("zone", OfficeLength.Inches(5), OfficeLength.Inches(4), OfficeLength.Inches(6), OfficeLength.Inches(4), "Runtime Zone");
                page.AddRectangleAtPin("ingress", OfficeLength.Inches(2.5), OfficeLength.Inches(4), OfficeLength.Inches(1), OfficeLength.Inches(1), "Ingress");
                page.AddRectangleAtPin("api", OfficeLength.Inches(4.5), OfficeLength.Inches(4), OfficeLength.Inches(1), OfficeLength.Inches(1), "API");
                page.AddRectangleAtPin("db", OfficeLength.Inches(6.5), OfficeLength.Inches(4), OfficeLength.Inches(1), OfficeLength.Inches(1), "Database");
                page.AddRectangleAtPin("outside", OfficeLength.Inches(9.5), OfficeLength.Inches(4), OfficeLength.Inches(1), OfficeLength.Inches(1), "Outside");
                page.GetShapeWith("api", shape => {
                    shape.SetUserCell("Tier", "App");
                    shape.AddHyperlink("https://example.org/api");
                    shape.Protect(protection => protection.Position());
                });
                page.GetShapeWith("db", shape => shape.AddToLayer("Data"));
                page.ConnectIds("ingress", "api", fromSide: VisioSide.Right, toSide: VisioSide.Left, configure: connector => {
                    connector.Kind(OfficeConnectorKind.Elbow);
                    connector.AddToLayer("traffic");
                    connector.AddHyperlink("https://example.org/flow");
                    connector.Label("https");
                });
                page.ConnectIds("api", "db", fromSide: VisioSide.Right, toSide: VisioSide.Left, configure: connector => {
                    connector.Kind(OfficeConnectorKind.Elbow);
                    connector.AddToLayer("traffic");
                    connector.Protect(protection => protection.Endpoints());
                    connector.Label("sql");
                });
            });
            nativeDocument6.Save();

            using var nativeDocument5 = VisioDocument.Load(filePath);
            nativeDocument5.GetPageWith("Network", page => {
                page.SelectContainedIn(page.GetShape("zone")!)
                    .ShapeData("Zone", "Core")
                    .Fill(Color.LightGreen);
                page.SelectPathBetween(page.GetShape("ingress")!, page.GetShape("db")!)
                    .ShapeData("CriticalPath", "Yes")
                    .Stroke(Color.Red, OfficeLength.Inches(0.03));
                page.SelectConnectedComponent(page.GetShape("ingress")!).ShapeData("Component", "Runtime");
                page.SelectWithUserCell("Tier", "App").ShapeData("TierReviewed", "Yes");
                page.SelectWithHyperlink("https://example.org/api").Fill(Color.LightBlue);
                page.SelectWithProtection(protection => protection.LockMoveX == true).ShapeData("Locked", "Position");
                page.SelectConnectedConnectors(page.GetShape("api")!).Stroke(Color.DarkBlue).LabelPosition();
                page.SelectOutgoingConnectors(page.GetShape("api")!).Arrows(null, OfficeLineMarkerKind.Triangle);
                foreach (VisioConnector connector in page.SelectConnectorsInLayer("traffic")) connector.StrokeWidth = OfficeLength.Inches(0.04);
                page.SelectConnectorsWithHyperlink("https://example.org/flow").Label("observed");
                foreach (VisioConnector connector in page.SelectConnectorsWithProtection(protection => protection.LockBegin == true)) connector.NativeLinePattern = 2;
            });
            nativeDocument5.Save(updatedPath);

            VisioDocument updated = VisioDocument.Load(updatedPath);
            VisioPage page = Assert.Single(updated.Pages);
            VisioShape ingress = page.GetShape("ingress")!;
            VisioShape api = page.GetShape("api")!;
            VisioShape database = page.GetShape("db")!;
            VisioShape outside = page.GetShape("outside")!;

            Assert.Equal("Core", ingress.GetShapeDataValue("Zone"));
            Assert.Equal("Core", database.GetShapeDataValue("Zone"));
            Assert.Null(outside.GetShapeDataValue("Zone"));
            Assert.Equal("Yes", api.GetShapeDataValue("CriticalPath"));
            Assert.Equal("Runtime", database.GetShapeDataValue("Component"));
            Assert.Null(outside.GetShapeDataValue("Component"));
            Assert.Equal("Yes", api.GetShapeDataValue("TierReviewed"));
            Assert.Equal("Position", api.GetShapeDataValue("Locked"));
            Assert.Equal(Color.LightBlue, api.FillColor);

            Assert.Equal(2, page.Connectors.Count);
            Assert.All(page.Connectors, connector => {
                Assert.Equal(Color.DarkBlue, connector.LineColor);
                Assert.Equal(0.04, connector.LineWeight);
                Assert.NotNull(connector.LabelPlacement);
            });

            VisioConnector ingressToApi = page.Connectors.Single(connector => connector.From?.Id == "ingress" && connector.To?.Id == "api");
            VisioConnector apiToDatabase = page.Connectors.Single(connector => connector.From?.Id == "api" && connector.To?.Id == "db");
            Assert.Equal("observed", ingressToApi.Label);
            Assert.Equal(OfficeLineMarkerKind.Triangle, apiToDatabase.EndArrow);
            Assert.Equal(2, apiToDatabase.LinePattern);

            Assert.Empty(VisioValidator.Validate(updatedPath));
        }

        [Fact]
        public void NativeReplaceMasterStandardizesLoadedStencilShapes() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            string updatedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            using var nativeDocument4 = VisioDocument.Create(filePath);
            nativeDocument4.AddPageWith("Standardize", page => {
                page.AddStencilShapeAtPin(id: "source", stencil: VisioStencils.Flowchart.Get("process"), x: OfficeLength.Inches(2), y: OfficeLength.Inches(5), text: "Source");
                page.AddStencilShapeAtPin(id: "task", stencil: VisioStencils.Flowchart.Get("process"), x: OfficeLength.Inches(5), y: OfficeLength.Inches(5), text: "Review");
                page.AddStencilShapeAtPin(id: "archive", stencil: VisioStencils.Flowchart.Get("data"), x: OfficeLength.Inches(8), y: OfficeLength.Inches(5), text: "Archive");
                page.GetShapeWith("task", shape => {
                    shape.FillColor(Color.LightYellow);
                    shape.StrokeColor(Color.Orange).StrokeWidth(OfficeLength.Inches(0.02));
                    shape.AddToLayer("Review");
                    shape.SetShapeData("Owner", "Operations", "Owner", VisioShapeDataType.String, "Owning team");
                    shape.SetUserCell("Stage", "Review", "STR");
                    shape.AddHyperlink("https://example.org/review", "Review docs");
                });
                page.ConnectIds("source", "task", fromSide: VisioSide.Right, toSide: VisioSide.Left, configure: connector => connector.Label("submit"));
                page.ConnectIds("task", "archive", fromSide: VisioSide.Right, toSide: VisioSide.Left, configure: connector => connector.Label("store"));
            });
            nativeDocument4.Save();

            using var nativeDocument3 = VisioDocument.Load(filePath);
            nativeDocument3.GetPageWith("Standardize", page => {
                page.ReplaceMaster(page.GetShape("task")!, VisioStencils.Flowchart.Get("decision"), resizeToMaster: true);
                page.SelectByMaster("Process").ReplaceMaster(VisioStencils.Flowchart.Get("preparation"), resizeToMaster: true);
            });
            nativeDocument3.Save(updatedPath);

            VisioDocument updated = VisioDocument.Load(updatedPath);
            VisioPage page = Assert.Single(updated.Pages);
            VisioShape source = page.GetShape("source")!;
            VisioShape task = page.GetShape("task")!;
            VisioShape archive = page.GetShape("archive")!;

            Assert.Equal("Preparation", source.MasterNameU);
            Assert.Equal("flow.preparation", source.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal(2.2, source.Width.ToInches(), 6);
            Assert.Equal(1.0, source.Height.ToInches(), 6);

            Assert.Equal("Decision", task.MasterNameU);
            Assert.Equal("flow.decision", task.GetUserCellValue(VisioSemanticUserCells.StencilId));
            Assert.Equal(2.0, task.Width.ToInches(), 6);
            Assert.Equal(1.4, task.Height.ToInches(), 6);
            Assert.Equal(Color.LightYellow, task.FillColor);
            Assert.Equal(Color.Orange, task.LineColor);
            Assert.Contains("Review", task.LayerNames);
            Assert.Equal("Operations", task.GetShapeDataValue("Owner"));
            Assert.Equal("Owning team", task.FindShapeData("Owner")!.Prompt);
            Assert.Equal("Review", task.GetUserCellValue("Stage"));
            Assert.Equal("https://example.org/review", task.Hyperlinks.Single().Address);

            Assert.Equal("Data", archive.MasterNameU);
            Assert.Single(page.IncomingConnectors(task));
            Assert.Single(page.OutgoingConnectors(task));
            Assert.All(page.Connectors, connector => Assert.Contains(connector.Label, new[] { "submit", "store" }));

            Assert.Empty(VisioValidator.Validate(updatedPath));
        }

        [Fact]
        public void NativeCanRelayoutLoadedContainerMembersAndPersistRoutedConnectors() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            string updatedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            using var nativeDocument2 = VisioDocument.Create(filePath);
            nativeDocument2.AddPageWith("Operations", page => {
                page.AddRectangleAtPin("ingress", OfficeLength.Inches(7), OfficeLength.Inches(2), OfficeLength.Inches(1.2), OfficeLength.Inches(0.7), "Ingress");
                page.AddRectangleAtPin("api", OfficeLength.Inches(3), OfficeLength.Inches(6), OfficeLength.Inches(1.4), OfficeLength.Inches(0.8), "API");
                page.AddRectangleAtPin("worker", OfficeLength.Inches(8), OfficeLength.Inches(5), OfficeLength.Inches(1.4), OfficeLength.Inches(0.8), "Worker");
                page.AddRectangleAtPin("audit", OfficeLength.Inches(6), OfficeLength.Inches(1), OfficeLength.Inches(1.2), OfficeLength.Inches(0.7), "Audit");
                page.AddContainer("runtime", "Runtime", new[] { page.GetShape("ingress")!, page.GetShape("api")!, page.GetShape("worker")! },
                    new VisioContainerOptions { Margin = OfficeLength.Inches(0.2D), HeadingHeight = OfficeLength.Inches(0.3D) });
                    page.ConnectIds("ingress", "api", fromSide: VisioSide.Top, toSide: VisioSide.Bottom, configure: connector => connector.Label("https"));
                    page.ConnectIds("api", "worker", fromSide: VisioSide.Right, toSide: VisioSide.Left, configure: connector => connector.Label("queue"));
                    page.ConnectIds("worker", "audit", fromSide: VisioSide.Bottom, toSide: VisioSide.Top, configure: connector => connector.Label("events"));
                    });
            nativeDocument2.Save();

            using var nativeDocument1 = VisioDocument.Load(filePath);
            nativeDocument1.GetPageWith("Operations", page => {
                page.RelayoutContainerMembers(page.GetShape("runtime")!, new VisioSelectionLayoutOptions {
                    Columns = 1,
                    HorizontalSpacing = OfficeLength.Inches(0D),
                    VerticalSpacing = OfficeLength.Inches(0.25D),
                    Order = VisioSelectionLayoutOrder.TopLeftToBottomRight
                });
                page.SelectShapes(shape => shape.Id is "ingress" or "api" or "worker").Align(OfficeHorizontalAlignment.Center);
            });
            nativeDocument1.Save(updatedPath);

            VisioDocument updated = VisioDocument.Load(updatedPath);
            VisioPage page = Assert.Single(updated.Pages);
            VisioShape ingress = page.GetShape("ingress")!;
            VisioShape api = page.GetShape("api")!;
            VisioShape worker = page.GetShape("worker")!;
            VisioShape audit = page.GetShape("audit")!;
            VisioShape runtime = page.GetShape("runtime")!;

            Assert.Equal(api.PinX.ToInches(), ingress.PinX.ToInches(), 6);
            Assert.Equal(api.PinX.ToInches(), worker.PinX.ToInches(), 6);
            Assert.True(api.PinY.ToInches() > worker.PinY.ToInches());
            Assert.True(worker.PinY.ToInches() > ingress.PinY.ToInches());
            Assert.Equal(6, audit.PinX.ToInches(), 6);
            Assert.Equal(1, audit.PinY.ToInches(), 6);
            Assert.Equal(3, page.GetContainerMembers(runtime).Count);
            Assert.True(runtime.GetShapeBounds().Left.ToInches() < ingress.GetShapeBounds().Left.ToInches());
            Assert.True(runtime.GetShapeBounds().Right.ToInches() > worker.GetShapeBounds().Right.ToInches());
            Assert.NotEmpty(page.Connectors.Single(connector => connector.From?.Id == "ingress" && connector.To?.Id == "api").Waypoints);
            Assert.NotEmpty(page.Connectors.Single(connector => connector.From?.Id == "api" && connector.To?.Id == "worker").Waypoints);
            Assert.Empty(page.Connectors.Single(connector => connector.From?.Id == "worker" && connector.To?.Id == "audit").Waypoints);

            Assert.Empty(VisioValidator.Validate(updatedPath));
        }
    }
}

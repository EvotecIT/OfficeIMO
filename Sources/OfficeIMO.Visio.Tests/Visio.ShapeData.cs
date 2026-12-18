using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Visio;
using Xunit;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Tests {
    public class VisioShapeDataTests {
        [Fact]
        public void DocumentModelProjection_DefaultsToBoundedShapeDataRows() {
            VisioDocument document = VisioDocument.Create();
            VisioPage page = document.AddPage("Bounded", OfficeLength.Inches(8.5), OfficeLength.Inches(6));
            VisioShape shape = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), "Server");
            for (int index = 0; index < 201; index++) {
                shape.SetShapeData("Key" + index, index.ToString());
            }

            OfficeDocumentModel model = document.ToOfficeDocumentModel();
            VisioInspectionSnapshot boundedSnapshot = document.Inspect(200);

            OfficeDocumentModelTable table = Assert.Single(model.Tables);
            Assert.Equal(200, table.Rows.Count);
            Assert.Equal(201, table.TotalRowCount);
            Assert.True(table.Truncated);
            Assert.DoesNotContain("Key99=", model.Markdown, StringComparison.Ordinal);
            Assert.DoesNotContain(model.Blocks, block =>
                block.Text?.Contains("Key99=", StringComparison.Ordinal) == true);
            Assert.Empty(Assert.Single(boundedSnapshot.Pages).Shapes.Single().Data);
        }

        [Fact]
        public void BoundedInspectionOrdersShapeDataBeforeTruncation() {
            VisioDocument document = VisioDocument.Create();
            VisioShape shape = document.AddPage("Ordered", OfficeLength.Inches(8.5), OfficeLength.Inches(6))
                .AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.5, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.2, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, VisioMeasurementUnit.Inches)), "Server");
            shape.SetShapeData("Zulu", "last");
            shape.SetShapeData("Alpha", "first");

            VisioInspectionShapeSnapshot snapshot = Assert.Single(
                Assert.Single(document.Inspect(1).Pages).Shapes);

            VisioInspectionShapeDataSnapshot row = Assert.Single(snapshot.ShapeData);
            Assert.Equal("Alpha", row.Name);
            Assert.Equal("first", row.Value);
        }

        [Fact]
        public void TypedShapeDataSavesLoadsPreservesMetadataAndKeepsDictionaryCompatibility() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            string updatedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Shape Data", OfficeLength.Inches(8.5), OfficeLength.Inches(6));
            VisioShape server = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), "Server");
            server.SetShapeData("Owner", "Operations", "Owner", VisioShapeDataType.String, "Owning support team");
            VisioShapeDataRow cost = server.SetShapeData("MonthlyCost", "1250", "Monthly cost", VisioShapeDataType.Currency, "Estimated monthly cost", "$#,##0");
            cost.SortKey = "020";
            cost.Verify = true;

            page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(6, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), "Database")
                .SetShapeData("Owner", "Data", "Owner", VisioShapeDataType.String, "Owning support team");

            page.SelectWithShapeData("Owner", "Operations")
                .Fill(Color.LightBlue)
                .ShapeData("Reviewed", "Yes", "Reviewed", VisioShapeDataType.Boolean, "Architecture review complete");

            Assert.Single(page.ShapesWithShapeData("Owner", "Operations"));
            Assert.Single(page.ShapesWithData("Reviewed", "Yes"));

            document.Save();

            Assert.Empty(VisioValidator.Validate(filePath));
            AssertShapeDataXml(filePath, "Operations", "Yes");

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioShape loadedServer = loaded.Pages[0].Shapes.Single(shape => shape.Text == "Server");
            Assert.Equal("Operations", loadedServer.GetShapeDataValue("Owner"));
            Assert.Equal("Owner", loadedServer.FindShapeData("Owner")!.Label);
            Assert.Equal("Owning support team", loadedServer.FindShapeData("Owner")!.Prompt);
            Assert.Equal(VisioShapeDataType.Currency, loadedServer.FindShapeData("MonthlyCost")!.Type);
            Assert.Equal("$#,##0", loadedServer.FindShapeData("MonthlyCost")!.Format);
            Assert.True(loadedServer.FindShapeData("MonthlyCost")!.Verify);

            loadedServer.SetShapeData("Owner", "Platform");
            Assert.Equal("Platform", loadedServer.GetShapeDataValue("Owner"));
            loaded.Save(updatedPath);

            Assert.Empty(VisioValidator.Validate(updatedPath));
            AssertShapeDataXml(updatedPath, "Platform", "Yes");
        }

        [Fact]
        public void ConnectorShapeDataSetReusesExistingRowNameCasing() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            string updatedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Connector Data", OfficeLength.Inches(8.5), OfficeLength.Inches(6));
            VisioShape source = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.75, page.DefaultUnit)), "Source");
            VisioShape target = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.75, page.DefaultUnit)), "Target");
            VisioConnector connector = page.AddConnector(source, target, ConnectorKind.Dynamic);
            connector.Label = "route";
            connector.SetShapeData("Owner", "Operations", "Owner", VisioShapeDataType.String);
            document.Save();

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioConnector loadedConnector = loaded.Pages[0].Connectors.Single();
            loadedConnector.SetShapeData("owner", "Platform");
            Assert.Equal("Platform", loadedConnector.Data["Owner"]);
            Assert.False(loadedConnector.Data.ContainsKey("owner"));
            loaded.Save(updatedPath);

            Assert.Empty(VisioValidator.Validate(updatedPath));
            AssertConnectorShapeDataXml(updatedPath, "Owner", "Platform");
        }

        [Fact]
        public void ConnectorShapeDataClearOverridesPreservedLoadedValue() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            string updatedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Connector Data", OfficeLength.Inches(8.5), OfficeLength.Inches(6));
            VisioShape source = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.75, page.DefaultUnit)), "Source");
            VisioShape target = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.75, page.DefaultUnit)), "Target");
            VisioConnector connector = page.AddConnector(source, target, ConnectorKind.Dynamic);
            connector.SetShapeData("Owner", "Operations", "Owner", VisioShapeDataType.String);
            document.Save();

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioConnector loadedConnector = loaded.Pages[0].Connectors.Single();
            loadedConnector.SetShapeData("Owner", null);
            Assert.Equal(string.Empty, loadedConnector.GetShapeDataValue("Owner"));
            Assert.False(loadedConnector.Data.ContainsKey("Owner"));
            loaded.Save(updatedPath);

            Assert.Empty(VisioValidator.Validate(updatedPath));
            AssertConnectorShapeDataXml(updatedPath, "Owner", string.Empty);
        }

        [Fact]
        public void ConnectorShapeDataRowValueEditWinsOverStaleDictionaryMirror() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Connector Data", OfficeLength.Inches(8.5), OfficeLength.Inches(6));
            VisioShape source = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.75, page.DefaultUnit)), "Source");
            VisioShape target = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.75, page.DefaultUnit)), "Target");
            VisioConnector connector = page.AddConnector(source, target, ConnectorKind.Dynamic);
            VisioShapeDataRow owner = connector.SetShapeData("Owner", "Operations", "Owner", VisioShapeDataType.String);
            owner.Value = "Platform";

            Assert.Equal("Platform", connector.GetShapeDataValue("Owner"));
            document.Save();

            Assert.Empty(VisioValidator.Validate(filePath));
            AssertConnectorShapeDataXml(filePath, "Owner", "Platform");
        }

        [Fact]
        public void ShapeDataSchemaAppliesValidatesAndRoundTripsRows() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            VisioShapeDataSchema schema = VisioShapeDataSchema.Create()
                .Field("Owner", "Owner", VisioShapeDataType.String, "Unassigned", "Owning team", sortKey: "010", required: true)
                .Field("Risk", "Risk", VisioShapeDataType.FixedList, "Medium", "Operational risk", sortKey: "020", required: true, verify: true, allowedValues: new[] { "Low", "Medium", "High" })
                .Field("MonthlyCost", "Monthly cost", VisioShapeDataType.Currency, "0", "Estimated monthly run cost", "$#,##0", "030", invisible: false);

            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Schema", OfficeLength.Inches(8.5), OfficeLength.Inches(6));
            VisioShape server = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.75, page.DefaultUnit)), "Server");
            VisioShape api = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.75, page.DefaultUnit)), "API");
            server.SetShapeData("Owner", "Operations");

            schema.ApplyTo(server);
            page.SelectShapes(shape => shape.Text == "API").ShapeData(schema);
            VisioConnector connector = page.AddConnector(server, api, ConnectorKind.Dynamic);
            page.SelectConnectors(current => current == connector).ShapeData(schema, overwriteValues: true)
                .ShapeData("Port", "443", "Service port", VisioShapeDataType.Number, "TCP port", "0");

            Assert.Equal("Operations", server.GetShapeDataValue("Owner"));
            Assert.Equal("Unassigned", api.GetShapeDataValue("Owner"));
            Assert.Equal("Medium", api.GetShapeDataValue("Risk"));
            Assert.Equal("Medium", connector.GetShapeDataValue("Risk"));
            Assert.Empty(schema.Validate(server));
            Assert.Empty(schema.Validate(connector));

            api.SetShapeData("Risk", "Critical");
            VisioShapeDataSchemaIssue issue = Assert.Single(schema.Validate(api));
            Assert.Equal(VisioShapeDataSchemaIssueKind.ValueNotAllowed, issue.Kind);
            Assert.Equal("Risk", issue.FieldName);

            api.SetShapeData("Risk", "High");
            Assert.Empty(schema.Validate(api));

            document.Save();

            Assert.Empty(VisioValidator.Validate(filePath));
            AssertShapeDataSchemaXml(filePath);

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioShape loadedServer = loaded.Pages[0].Shapes.Single(shape => shape.Text == "Server");
            VisioShape loadedApi = loaded.Pages[0].Shapes.Single(shape => shape.Text == "API");
            VisioConnector loadedConnector = loaded.Pages[0].Connectors.Single();
            Assert.Equal("Operations", loadedServer.GetShapeDataValue("Owner"));
            Assert.Equal("High", loadedApi.GetShapeDataValue("Risk"));
            Assert.Equal("Medium", loadedConnector.GetShapeDataValue("Risk"));
            var port = loadedConnector.FindShapeData("Port")!;
            Assert.Equal("443", port.Value);
            Assert.Equal(VisioShapeDataType.Number, port.Type);
            Assert.Equal("TCP port", port.Prompt);
            Assert.Null(loadedServer.FindShapeData("Port"));
            Assert.Equal("Low;Medium;High", loadedServer.FindShapeData("Risk")!.Format);
            Assert.Equal("020", loadedServer.FindShapeData("Risk")!.SortKey);
            Assert.True(loadedServer.FindShapeData("Risk")!.Verify);
            Assert.False(loadedServer.FindShapeData("MonthlyCost")!.Invisible);
        }

        [Fact]
        public void ShapeDataSchemaPreservesLegacyDataValuesByDefault() {
            VisioShapeDataSchema schema = VisioShapeDataSchema.Create()
                .Field("Owner", "Owner", VisioShapeDataType.String, "Unassigned");
            VisioShape shape = new("shape", OfficeLength.Inches(0), OfficeLength.Inches(0), OfficeLength.Inches(1), OfficeLength.Inches(1), "Shape");
            shape.SetShapeData("Owner", "Ops");

            schema.ApplyTo(shape);

            Assert.Equal("Ops", shape.GetShapeDataValue("Owner"));
            Assert.Equal("Ops", shape.FindShapeData("Owner")!.Value);
        }

        [Fact]
        public void DataGraphicsCreateVisibleShapeDataAdornments() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            VisioDocument document = VisioDocument.Create(filePath);
            document.UseMastersByDefault = true;
            VisioPage page = document.AddPage("Data Graphics", OfficeLength.Inches(8.5), OfficeLength.Inches(6));
            VisioShape api = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.75, page.DefaultUnit)), "API");
            VisioShape database = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.75, page.DefaultUnit)), "Database");
            api.SetShapeData("Status", "Healthy", "Status", VisioShapeDataType.FixedList, format: "Healthy;Warning;Critical");
            api.SetShapeData("Slo", "72", "SLO", VisioShapeDataType.Number);
            database.SetShapeData("Status", "Warning", "Status", VisioShapeDataType.FixedList, format: "Healthy;Warning;Critical");
            database.SetShapeData("Slo", "41", "SLO", VisioShapeDataType.Number);

            VisioDataGraphic graphic = VisioDataGraphic.Create()
                .Badge("Status")
                .Bar("Slo", maximumValue: 100, label: "SLO");

            IReadOnlyList<VisioShape> generated = page.SelectWithShapeData("Status", value => !string.IsNullOrWhiteSpace(value))
                .AddDataGraphics(graphic);

            Assert.Equal(8, generated.Count);
            Assert.All(generated, shape => Assert.True(shape.IsDiagramAdornment));
            Assert.All(generated, shape => Assert.Equal("Data Graphics", shape.LayerNames.Single()));
            Assert.Contains(generated, shape => shape.Text == "Status: Healthy");
            Assert.Contains(generated, shape => shape.Text == "SLO: 72");

            VisioShape apiBarFill = generated.Single(shape =>
                shape.GetUserCellValue("OfficeIMO.DataGraphicTargetId") == api.Id &&
                shape.GetUserCellValue("OfficeIMO.DataGraphicField") == "Slo" &&
                shape.GetUserCellValue("OfficeIMO.DataGraphicRole") == "BarFill");
            Assert.Equal(0.792D, apiBarFill.Width.ToInches(), 3);
            Assert.Equal("0.72", apiBarFill.GetShapeDataValue("Percent"));

            document.Save();

            Assert.Empty(VisioValidator.Validate(filePath));
            using (ZipArchive archive = ZipFile.OpenRead(filePath)) {
                XDocument pageXml = PackageEntries.ReadXml(archive, "visio/pages/page1.xml");
                XNamespace ns = "http://schemas.microsoft.com/office/visio/2012/main";
                XElement[] graphicShapeElements = pageXml.Descendants(ns + "Shape")
                    .Where(shape => ((string?)shape.Attribute("NameU"))?.StartsWith("OfficeIMO Data Graphic", StringComparison.Ordinal) == true)
                    .ToArray();

                Assert.Equal(6, graphicShapeElements.Length);
                Assert.All(graphicShapeElements, shape => Assert.Null(shape.Attribute("Master")));
                Assert.All(graphicShapeElements, shape => Assert.Contains(shape.Elements(ns + "Section"), section => (string?)section.Attribute("N") == "Geometry"));
            }

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioShape loadedFill = loaded.Pages[0].Shapes.Single(shape =>
                shape.GetUserCellValue("OfficeIMO.DataGraphicTargetId") == api.Id &&
                shape.GetUserCellValue("OfficeIMO.DataGraphicField") == "Slo" &&
                shape.GetUserCellValue("OfficeIMO.DataGraphicRole") == "BarFill");
            Assert.True(loadedFill.IsDiagramAdornment);
            Assert.Equal("72", loadedFill.GetShapeDataValue("DataGraphicValue"));
            Assert.Equal("0.72", loadedFill.GetShapeDataValue("Percent"));
        }

        [Fact]
        public void DataGraphicsUsePhysicalLengthsOnMetricPages() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("Metric Data Graphics", OfficeLength.Centimeters(12), OfficeLength.Centimeters(8)).WithUnit(VisioMeasurementUnit.Centimeters);
            VisioShape service = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), "Service");
            service.SetShapeData("Status", "Watch", "Status", VisioShapeDataType.String);
            service.SetShapeData("Slo", "80", "SLO", VisioShapeDataType.Number);

            VisioDataGraphic graphic = VisioDataGraphic.Create();
            graphic.Gap = OfficeLength.Centimeters(0.5D);
            graphic.ItemSpacing = OfficeLength.Centimeters(0.8D);
            graphic.Badge("Status");
            graphic.Bar("Slo", maximumValue: 100, label: "SLO");

            VisioShape[] generated = page.AddDataGraphics(service, graphic).ToArray();
            VisioShape badge = generated.Single(shape => shape.GetUserCellValue("OfficeIMO.DataGraphicRole") == "Badge");
            VisioShape bar = generated.Single(shape => shape.GetUserCellValue("OfficeIMO.DataGraphicRole") == "BarBackground");

            Assert.Equal(1.15D, badge.Width.ToInches(), 3);
            Assert.Equal(0.28D, badge.Height.ToInches(), 3);
            Assert.Equal(1.1D, bar.Width.ToInches(), 3);
            Assert.Equal(0.12D, bar.Height.ToInches(), 3);
            Assert.Equal(0.5D / 2.54D, badge.PinX.ToInches() - service.PinX.ToInches() - (service.Width.ToInches() / 2D) - (badge.Width.ToInches() / 2D), 3);
            Assert.Equal(0.8D / 2.54D, badge.PinY.ToInches() - bar.PinY.ToInches(), 3);
        }

        [Fact]
        public void DataGraphicsUsePageCoordinatesForGroupedChildren() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("Grouped Data Graphics", OfficeLength.Inches(8.5), OfficeLength.Inches(6));
            VisioShape group = new("group") {
                Type = "Group",
                PinX = OfficeLength.Inches(5),
                PinY = OfficeLength.Inches(4),
                Width = OfficeLength.Inches(4),
                Height = OfficeLength.Inches(3),
                LocPinX = OfficeLength.Inches(2),
                LocPinY = OfficeLength.Inches(1.5
            )};
            VisioShape child = new("child", OfficeLength.Inches(1.25), OfficeLength.Inches(1.25), OfficeLength.Inches(1), OfficeLength.Inches(0.6), "Child");
            child.SetShapeData("Status", "Healthy", "Status", VisioShapeDataType.String);
            group.ChildList.Add(child);
            page.ShapeList.Add(group);

            VisioDataGraphic graphic = VisioDataGraphic.Create();
            graphic.Gap = OfficeLength.Inches(0.2D);
            VisioShape badge = Assert.Single(page.AddDataGraphics(child, graphic.Badge("Status")));

            double childPageX = group.PinX.ToInches() - group.LocPinX.ToInches() + child.PinX.ToInches();
            double childPageY = group.PinY.ToInches() - group.LocPinY.ToInches() + child.PinY.ToInches();
            Assert.Equal(childPageX + (child.Width.ToInches() / 2D) + 0.2D + (badge.Width.ToInches() / 2D), badge.PinX.ToInches(), 3);
            Assert.Equal(childPageY, badge.PinY.ToInches(), 3);
        }

        [Fact]
        public void DataGraphicsRejectInvalidDataBarRangesBeforeGeneratingGeometry() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("Invalid Data Graphic", OfficeLength.Inches(8.5), OfficeLength.Inches(6));
            VisioShape target = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.75, page.DefaultUnit)), "Service");
            target.SetShapeData("Slo", "80", "SLO", VisioShapeDataType.Number);

            Assert.Throws<ArgumentOutOfRangeException>(() =>
                page.AddDataGraphics(target, VisioDataGraphic.Create().Bar("Slo", minimumValue: 100, maximumValue: 100)));

            Assert.Throws<ArgumentOutOfRangeException>(() =>
                page.AddDataGraphics(target, VisioDataGraphic.Create().Bar("Slo", minimumValue: double.NaN, maximumValue: 100)));

            Assert.Throws<ArgumentOutOfRangeException>(() =>
                page.AddDataGraphics(target, VisioDataGraphic.Create().Bar("Slo", minimumValue: 0, maximumValue: double.PositiveInfinity)));

            Assert.Single(page.Shapes);
        }

        [Fact]
        public void PremiumGalleryPromotesDataGraphicsIntoExecutiveScenario() {
            string folderPath = Path.Combine(Path.GetTempPath(), "OfficeIMO-Visio-Premium-DataGraphics-" + Guid.NewGuid().ToString("N"));
            try {
                IReadOnlyList<VisioGalleryResult> results = VisioPremiumGallery.Create(folderPath);
                VisioGalleryResult executive = results.Single(result => result.Name == "Premium Executive Dependencies");

                Assert.True(executive.IsClean, string.Join(Environment.NewLine, executive.PackageIssues.Concat(executive.QualityIssues.Select(issue => issue.ToString()))));

                VisioDocument loaded = VisioDocument.Load(executive.FilePath);
                VisioPage page = loaded.Pages.Single();
                VisioShape target = page.GetShape("warehouse")!;
                Assert.NotNull(target);
                Assert.Equal("Watch", target.GetShapeDataValue("Status"));
                Assert.Equal("91", target.GetShapeDataValue("Slo"));

                VisioShape[] dataGraphics = page.Shapes
                    .Where(shape => shape.GetUserCellValue("OfficeIMO.DataGraphicTargetId") == target.Id)
                    .OrderBy(shape => shape.GetUserCellValue("OfficeIMO.DataGraphicRole"), StringComparer.Ordinal)
                    .ToArray();

                Assert.Equal(4, dataGraphics.Length);
                Assert.All(dataGraphics, shape => Assert.True(shape.IsDiagramAdornment));
                Assert.Contains(dataGraphics, shape => shape.Text == "Status: Watch");
                Assert.Contains(dataGraphics, shape => shape.Text == "SLO: 91");
                Assert.Contains(dataGraphics, shape => shape.GetUserCellValue("OfficeIMO.DataGraphicRole") == "BarFill" && shape.GetShapeDataValue("Percent") == "0.91");
            } finally {
                if (Directory.Exists(folderPath)) {
                    Directory.Delete(folderPath, recursive: true);
                }
            }
        }

        [Fact]
        public void ConnectorShapeDataSetClearsLoadedValueFormula() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            string updatedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Connector Data", OfficeLength.Inches(8.5), OfficeLength.Inches(6));
            VisioShape source = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.75, page.DefaultUnit)), "Source");
            VisioShape target = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.75, page.DefaultUnit)), "Target");
            VisioConnector connector = page.AddConnector(source, target, ConnectorKind.Dynamic);
            connector.SetShapeData("Owner", "Operations", "Owner", VisioShapeDataType.String);
            document.Save();
            SetConnectorValueCellToFormulaOnly(filePath, "Owner", "\"Operations\"");

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioConnector loadedConnector = loaded.Pages[0].Connectors.Single();
            loadedConnector.SetShapeData("Owner", "Platform");
            loaded.Save(updatedPath);

            Assert.Empty(VisioValidator.Validate(updatedPath));
            AssertConnectorShapeDataValueHasNoFormula(updatedPath, "Owner", "Platform");
        }

        private static void AssertShapeDataXml(string filePath, string ownerValue, string reviewedValue) {
            using ZipArchive archive = ZipFile.OpenRead(filePath);
            XNamespace ns = "http://schemas.microsoft.com/office/visio/2012/main";
            XDocument page = PackageEntries.ReadXml(archive, "visio/pages/page1.xml");
            XElement server = page.Descendants(ns + "Shape")
                .Single(shape => shape.Element(ns + "Text")?.Value == "Server");
            XElement propSection = server.Elements(ns + "Section")
                .Single(section => (string?)section.Attribute("N") == "Prop");

            XElement owner = Row(propSection, ns, "Owner");
            Assert.Equal(ownerValue, CellValue(owner, ns, "Value"));
            Assert.Equal("Owner", CellValue(owner, ns, "Label"));
            Assert.Equal("Owning support team", CellValue(owner, ns, "Prompt"));
            Assert.Equal(((int)VisioShapeDataType.String).ToString(), CellValue(owner, ns, "Type"));

            XElement cost = Row(propSection, ns, "MonthlyCost");
            Assert.Equal("1250", CellValue(cost, ns, "Value"));
            Assert.Equal(((int)VisioShapeDataType.Currency).ToString(), CellValue(cost, ns, "Type"));
            Assert.Equal("$#,##0", CellValue(cost, ns, "Format"));
            Assert.Equal("1", CellValue(cost, ns, "Verify"));

            XElement reviewed = Row(propSection, ns, "Reviewed");
            Assert.Equal(reviewedValue, CellValue(reviewed, ns, "Value"));
            Assert.Equal("Reviewed", CellValue(reviewed, ns, "Label"));
            Assert.Equal(((int)VisioShapeDataType.Boolean).ToString(), CellValue(reviewed, ns, "Type"));
        }

        private static void AssertShapeDataSchemaXml(string filePath) {
            using ZipArchive archive = ZipFile.OpenRead(filePath);
            XNamespace ns = "http://schemas.microsoft.com/office/visio/2012/main";
            XDocument page = PackageEntries.ReadXml(archive, "visio/pages/page1.xml");
            XElement server = page.Descendants(ns + "Shape")
                .Single(shape => shape.Element(ns + "Text")?.Value == "Server");
            XElement propSection = server.Elements(ns + "Section")
                .Single(section => (string?)section.Attribute("N") == "Prop");

            XElement owner = Row(propSection, ns, "Owner");
            Assert.Equal("Operations", CellValue(owner, ns, "Value"));
            Assert.Equal("Owner", CellValue(owner, ns, "Label"));
            Assert.Equal("Owning team", CellValue(owner, ns, "Prompt"));
            Assert.Equal("010", CellValue(owner, ns, "SortKey"));

            XElement risk = Row(propSection, ns, "Risk");
            Assert.Equal("Medium", CellValue(risk, ns, "Value"));
            Assert.Equal(((int)VisioShapeDataType.FixedList).ToString(), CellValue(risk, ns, "Type"));
            Assert.Equal("Low;Medium;High", CellValue(risk, ns, "Format"));
            Assert.Equal("020", CellValue(risk, ns, "SortKey"));
            Assert.Equal("1", CellValue(risk, ns, "Verify"));

            XElement cost = Row(propSection, ns, "MonthlyCost");
            Assert.Equal("0", CellValue(cost, ns, "Value"));
            Assert.Equal(((int)VisioShapeDataType.Currency).ToString(), CellValue(cost, ns, "Type"));
            Assert.Equal("$#,##0", CellValue(cost, ns, "Format"));
            Assert.Equal("030", CellValue(cost, ns, "SortKey"));
            Assert.Equal("0", CellValue(cost, ns, "Invisible"));
        }

        private static void AssertConnectorShapeDataXml(string filePath, string rowName, string ownerValue) {
            using ZipArchive archive = ZipFile.OpenRead(filePath);
            XNamespace ns = "http://schemas.microsoft.com/office/visio/2012/main";
            XDocument page = PackageEntries.ReadXml(archive, "visio/pages/page1.xml");
            XElement connector = page.Descendants(ns + "Shape")
                .Single(shape => shape.Elements(ns + "Section")
                    .Any(section => (string?)section.Attribute("N") == "Prop" &&
                        section.Elements(ns + "Row")
                            .Any(row => string.Equals((string?)row.Attribute("N"), rowName, StringComparison.Ordinal))));
            XElement propSection = connector.Elements(ns + "Section")
                .Single(section => (string?)section.Attribute("N") == "Prop");

            Assert.Single(propSection.Elements(ns + "Row"),
                row => string.Equals((string?)row.Attribute("N"), rowName, StringComparison.Ordinal));
            Assert.DoesNotContain(propSection.Elements(ns + "Row"),
                row => string.Equals((string?)row.Attribute("N"), rowName.ToLowerInvariant(), StringComparison.Ordinal));
            Assert.Equal(ownerValue, CellValue(Row(propSection, ns, rowName), ns, "Value"));
        }

        private static void AssertConnectorShapeDataValueHasNoFormula(string filePath, string rowName, string ownerValue) {
            using ZipArchive archive = ZipFile.OpenRead(filePath);
            XNamespace ns = "http://schemas.microsoft.com/office/visio/2012/main";
            XDocument page = PackageEntries.ReadXml(archive, "visio/pages/page1.xml");
            XElement propSection = page.Descendants(ns + "Section")
                .Single(section => (string?)section.Attribute("N") == "Prop" &&
                    section.Elements(ns + "Row").Any(row => (string?)row.Attribute("N") == rowName));
            XElement valueCell = Row(propSection, ns, rowName).Elements(ns + "Cell")
                .Single(cell => (string?)cell.Attribute("N") == "Value");

            Assert.Equal(ownerValue, valueCell.Attribute("V")?.Value);
            Assert.Null(valueCell.Attribute("F"));
        }

        private static XElement Row(XElement section, XNamespace ns, string name) {
            return section.Elements(ns + "Row")
                .Single(row => (string?)row.Attribute("N") == name);
        }

        private static string CellValue(XElement row, XNamespace ns, string cellName) {
            return row.Elements(ns + "Cell")
                .Single(cell => (string?)cell.Attribute("N") == cellName)
                .Attribute("V")!
                .Value;
        }

        private static void SetConnectorValueCellToFormulaOnly(string filePath, string rowName, string formula) {
            XNamespace ns = "http://schemas.microsoft.com/office/visio/2012/main";
            using ZipArchive archive = ZipFile.Open(filePath, ZipArchiveMode.Update);
            ZipArchiveEntry entry = archive.GetEntry("visio/pages/page1.xml") ?? throw new InvalidOperationException("Missing visio/pages/page1.xml");
            XDocument page;
            using (Stream stream = entry.Open()) {
                page = XDocument.Load(stream);
            }

            XElement propSection = page.Descendants(ns + "Section")
                .Single(section => (string?)section.Attribute("N") == "Prop" &&
                    section.Elements(ns + "Row").Any(row => (string?)row.Attribute("N") == rowName));
            XElement valueCell = Row(propSection, ns, rowName).Elements(ns + "Cell")
                .Single(cell => (string?)cell.Attribute("N") == "Value");
            valueCell.Attribute("V")?.Remove();
            valueCell.SetAttributeValue("F", formula);

            entry.Delete();
            ZipArchiveEntry updated = archive.CreateEntry("visio/pages/page1.xml");
            using Stream output = updated.Open();
            page.Save(output);
        }
    }
}

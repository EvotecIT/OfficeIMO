using OfficeIMO.Visio;
using OfficeIMO.Visio.Diagrams;
using OfficeIMO.Visio.Stencils;
using Xunit;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Tests {
    public class VisioStyleTests {
        [Fact]
        public void ShapeAndConnectorStylesApplyToModelsSelectionsAndFluentApi() {
            VisioStyleTheme theme = VisioStyleTheme.Minimal();
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("Styles");
            VisioShape first = page.AddStencilShapeAtPin(VisioStencils.BasicShapes.Get("rectangle"), "first", OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), "First");
            VisioShape second = page.AddStencilShapeAtPin(VisioStencils.BasicShapes.Get("rectangle"), "second", OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), "Second");
            first.SetShapeData("Style", "Primary");
            second.SetShapeData("Style", "Primary");
            VisioConnector connector = page.AddConnector(first, second, ConnectorKind.Dynamic, VisioSide.Right, VisioSide.Left);

            first.ApplyStyle(theme.Decision);
            page.SelectWithData("Style", "Primary").Style(theme.Primary);
            connector.ApplyStyle(theme.Connector);
            page.SelectConnectedConnectors(first).Style(theme.ControlConnector);

            Assert.Equal(theme.Primary.FillColor, first.FillColor);
            Assert.Equal(theme.Primary.LineColor, second.LineColor);
            Assert.Equal(theme.ControlConnector.LineColor, connector.LineColor);
            Assert.Equal(theme.ControlConnector.LinePattern, connector.LinePattern);
            Assert.Equal(theme.ControlConnector.EndArrow, connector.EndArrow);
            Assert.Equal(theme.Primary.TextStyle!.Color, first.TextStyle!.Color);
            Assert.Equal(theme.ControlConnector.TextStyle!.Color, connector.TextStyle!.Color);

            VisioDocument fluentDocument = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            fluentDocument
                .AddPageWith("Fluent", pageBuilder => {
                    pageBuilder.AddRectangleAtPin("a", OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(2), OfficeLength.Inches(1), "A");
                    pageBuilder.GetShapeWith("a", shape => shape.ApplyStyle(theme.Success));
                    pageBuilder.AddRectangleAtPin("b", OfficeLength.Inches(4), OfficeLength.Inches(1), OfficeLength.Inches(2), OfficeLength.Inches(1), "B");
                    pageBuilder.ConnectIds("a", "b", fromSide: VisioSide.Right, toSide: VisioSide.Left, configure: connection => connection.ApplyStyle(theme.DataConnector));
                });

            Assert.Equal(theme.Success.FillColor, fluentDocument.Pages[0].Shapes[0].FillColor);
            Assert.Equal(theme.DataConnector.LineColor, fluentDocument.Pages[0].Connectors[0].LineColor);
            Assert.Equal(theme.Success.TextStyle!.Color, fluentDocument.Pages[0].Shapes[0].TextStyle!.Color);
            Assert.Equal(theme.DataConnector.TextStyle!.Color, fluentDocument.Pages[0].Connectors[0].TextStyle!.Color);
        }

        [Fact]
        public void StyleThemeCloneIsDetached() {
            VisioStyleTheme original = VisioStyleTheme.Technical();
            VisioStyleTheme clone = original.Clone();

            clone.Primary.FillColor = Color.Red;
            clone.Primary.TextStyle!.Color = Color.Red;
            clone.Connector.LineColor = Color.Green;
            clone.Connector.TextStyle!.Color = Color.Green;

            Assert.NotEqual(original.Primary.FillColor, clone.Primary.FillColor);
            Assert.NotEqual(original.Primary.TextStyle!.Color, clone.Primary.TextStyle!.Color);
            Assert.NotEqual(original.Connector.LineColor, clone.Connector.LineColor);
            Assert.NotEqual(original.Connector.TextStyle!.Color, clone.Connector.TextStyle!.Color);
            Assert.Equal("OfficeIMO Technical", original.Name);
        }

        [Fact]
        public void AdditionalThemePresetsCarryReadableTextStyles() {
            VisioStyleTheme office = VisioStyleTheme.Office();
            VisioStyleTheme fluent = VisioStyleTheme.Fluent();
            VisioStyleTheme technical = VisioStyleTheme.Technical();
            VisioStyleTheme dark = VisioStyleTheme.Dark();
            VisioStyleTheme enterprise = VisioStyleTheme.Enterprise();
            VisioStyleTheme cloud = VisioStyleTheme.Cloud();
            VisioStyleTheme process = VisioStyleTheme.Process();
            VisioStyleTheme print = VisioStyleTheme.Print();
            VisioStyleTheme darkSafe = VisioStyleTheme.DarkSafe();

            Assert.Equal("OfficeIMO Office", office.Name);
            Assert.Equal("OfficeIMO Fluent", fluent.Name);
            Assert.Equal("OfficeIMO Technical", technical.Name);
            Assert.Equal("OfficeIMO Dark", dark.Name);
            Assert.Equal("OfficeIMO Enterprise", enterprise.Name);
            Assert.Equal("OfficeIMO Cloud", cloud.Name);
            Assert.Equal("OfficeIMO Process", process.Name);
            Assert.Equal("OfficeIMO Print", print.Name);
            Assert.Equal("OfficeIMO Dark Safe", darkSafe.Name);
            Assert.NotNull(office.Primary.TextStyle);
            Assert.NotNull(fluent.Decision.TextStyle);
            Assert.NotNull(technical.ControlConnector.TextStyle);
            Assert.NotNull(dark.Primary.TextStyle);
            Assert.NotNull(enterprise.Container.TextStyle);
            Assert.NotNull(cloud.DataConnector.TextStyle);
            Assert.NotNull(process.ControlConnector.TextStyle);
            Assert.NotNull(print.Decision.TextStyle);
            Assert.NotNull(darkSafe.Container.TextStyle);
            Assert.Equal(Color.White, dark.Primary.TextStyle!.Color);
            Assert.Equal(Color.White, dark.Success.TextStyle!.Color);
            Assert.NotEqual(dark.Container.FillColor, dark.Container.TextStyle!.Color);
            Assert.NotNull(dark.Connector.TextStyle);
            Assert.NotEqual(technical.Primary.FillColor, technical.Marker.FillColor);
            Assert.NotEqual(enterprise.Primary.FillColor, enterprise.Decision.FillColor);
            Assert.NotEqual(cloud.Primary.FillColor, cloud.Container.FillColor);
            Assert.NotEqual(process.Primary.FillColor, process.Emphasis.FillColor);
            Assert.Equal(Color.Black, print.Primary.TextStyle!.Color);
            Assert.Equal(2, print.Marker.LinePattern);
            Assert.Equal(2, print.ControlConnector.LinePattern);
            Assert.NotEqual(darkSafe.Container.FillColor, darkSafe.Container.TextStyle!.Color);
            Assert.True(darkSafe.Primary.LineWeight > VisioShape.DefaultLineWeight);
        }

        [Fact]
        public void DiagramBuildersUseOneStyleThemeAndLayoutOnlyOptions() {
            VisioStyleTheme enterprise = VisioStyleTheme.Enterprise();
            VisioStyleTheme technical = VisioStyleTheme.Technical();
            var flowLayout = new VisioFlowchartLayoutOptions { ProcessWidth = OfficeLength.Inches(3.1D) };
            var blockLayout = new VisioBlockDiagramLayoutOptions { ColumnGap = OfficeLength.Inches(1.4D) };

            Assert.All(typeof(VisioFlowchartLayoutOptions).GetProperties(), property => Assert.Equal(typeof(OfficeLength), property.PropertyType));
            Assert.All(typeof(VisioBlockDiagramLayoutOptions).GetProperties(), property => Assert.Equal(typeof(OfficeLength), property.PropertyType));
            Assert.Equal(OfficeLength.Inches(3.1D), flowLayout.Clone().ProcessWidth);
            Assert.Equal(OfficeLength.Inches(1.4D), blockLayout.Clone().ColumnGap);
            Assert.NotEqual(enterprise.Primary.FillColor, enterprise.Decision.FillColor);
            Assert.NotEqual(technical.DataConnector.LinePattern, technical.ControlConnector.LinePattern);
            Assert.NotNull(enterprise.TitleText);
            Assert.NotNull(technical.LegendText);
        }

        [Fact]
        public void PremiumPresetSetIncludesTechnicalPrintAndDarkSafeFamilies() {
            VisioStyleTheme[] presets = VisioStyleTheme.PremiumPresets().ToArray();

            Assert.Equal(new[] {
                "OfficeIMO Enterprise",
                "OfficeIMO Technical",
                "OfficeIMO Cloud",
                "OfficeIMO Process",
                "OfficeIMO Print",
                "OfficeIMO Dark Safe"
            }, presets.Select(theme => theme.Name).ToArray());
            Assert.All(presets, theme => Assert.NotNull(theme.Primary.TextStyle));
            Assert.All(presets, theme => Assert.NotNull(theme.Connector.TextStyle));
            Assert.All(presets, theme => Assert.True(theme.Primary.LineWeight >= 0.016));
        }

        [Fact]
        public void DiagramTitleStyleUsesConfiguredTitleText() {
            VisioStyleTheme theme = VisioStyleTheme.Technical();
            theme.TitleText.Color = Color.Red;
            theme.Emphasis.TextStyle!.Color = Color.White;

            VisioTextStyle style = VisioDiagramTitleStyles.Create(theme);

            Assert.Equal(Color.Red, style.Color);
            Assert.Equal(theme.TitleText.FontFamily, style.FontFamily);
        }

        [Fact]
        public void TechnicalAndPrintThemesGenerateValidatedDiagrams() {
            string technicalPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            string printPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");

            using var nativeDocument2 = VisioDocument.Create(technicalPath);
            nativeDocument2.BlockDiagram("Technical System", diagram => {
                diagram.Theme(VisioStyleTheme.Technical());
                diagram.Region("platform", "Platform", 0, 0, 3, 1);
                diagram.Block("api", "API", 0, 0);
                diagram.EmphasisBlock("worker", "Worker", 1, 0);
                diagram.Block("queue", "Queue", 2, 0);
                diagram.DataFlow("api", "worker", "request");
                diagram.ControlFlow("worker", "queue", "dispatch");
            });
            nativeDocument2.Save();

            using var nativeDocument1 = VisioDocument.Create(printPath);
            nativeDocument1.Flowchart("Print Safe Approval", flow => {
                flow.Theme(VisioStyleTheme.Print());
                flow.Start("start", "Request");
                flow.Step("review", "Review");
                flow.Decision("approved", "Approved?");
                flow.End("done", "Done");
            });
            nativeDocument1.Save();

            Assert.Empty(VisioValidator.Validate(technicalPath));
            Assert.Empty(VisioValidator.Validate(printPath));
        }

        [Fact]
        public void StyleThemeCanDriveFlowchartBuilder() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioStyleTheme theme = VisioStyleTheme.Minimal();

            VisioDocument document = VisioDocument.Create(filePath)
                .Flowchart("Styled Flowchart", flow => { flow.Theme(theme); flow.Start("start", "Start"); flow.Step("step", "Do work"); flow.Decision("decision", "Done?"); flow.End("end", "End"); });

            VisioPage page = document.Pages[0];

            Assert.Equal(theme.Success.FillColor, page.Shapes.Single(shape => shape.Id == "start").FillColor);
            Assert.Equal(theme.Primary.FillColor, page.Shapes.Single(shape => shape.Id == "step").FillColor);
            Assert.Equal(theme.Decision.FillColor, page.Shapes.Single(shape => shape.Id == "decision").FillColor);
            Assert.All(page.Connectors, connector => Assert.Equal(theme.Connector.LineColor, connector.LineColor));
            Assert.All(page.Shapes, shape => Assert.NotNull(shape.TextStyle));
            Assert.All(page.Connectors, connector => Assert.NotNull(connector.TextStyle));

            document.Save();
            Assert.Empty(VisioValidator.Validate(filePath));
        }

        [Fact]
        public void StyleThemeCanDriveBlockDiagramBuilder() {
            VisioStyleTheme theme = VisioStyleTheme.Dark();

            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"))
                .BlockDiagram("Styled Blocks", diagram => {
                    diagram.Theme(theme);
                    diagram.Region("region", "Zone", 0, 0, 2, 1);
                    diagram.Block("input", "Input", 0, 0);
                    diagram.EmphasisBlock("worker", "Worker", 1, 0);
                    diagram.ControlFlow("input", "worker", "control");
                });

            VisioPage page = document.Pages[0];
            VisioShape region = page.Shapes.Single(shape => shape.Id == "region");
            VisioShape input = page.Shapes.Single(shape => shape.Id == "input");
            VisioShape worker = page.Shapes.Single(shape => shape.Id == "worker");
            VisioConnector connector = page.Connectors.Single();

            Assert.Equal(theme.Container.FillColor, region.FillColor);
            Assert.Equal(theme.Primary.LineColor, input.LineColor);
            Assert.Equal(theme.Emphasis.FillColor, worker.FillColor);
            Assert.Equal(theme.ControlConnector.LineColor, connector.LineColor);
            Assert.Equal(theme.ControlConnector.LinePattern, connector.LinePattern);
            Assert.Equal(theme.Container.TextStyle!.Color, region.TextStyle!.Color);
            Assert.Equal(theme.Primary.TextStyle!.Color, input.TextStyle!.Color);
            Assert.Equal(theme.Emphasis.TextStyle!.Color, worker.TextStyle!.Color);
            Assert.Equal(theme.ControlConnector.TextStyle!.Color, connector.TextStyle!.Color);
        }
    }
}

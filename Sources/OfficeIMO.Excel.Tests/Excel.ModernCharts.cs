using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Office2016.Drawing.ChartDrawing;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using Xunit;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_ModernCharts_AuthorRoundTripMutatePreserveAndRemoveChartEx() {
            string filePath = Path.Combine(_directoryWithFiles, "Excel.ModernCharts.xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet dashboard = document.AddSheet("Dashboard");
                var data = new OfficeChartData(
                    new[] { "East", "West", "North" },
                    new[] { new OfficeSeries("Sales", new[] { 10d, 20d, 15d }) });
                ExcelChart chart = dashboard.AddChart(OfficeChartType.Funnel, data,
                    new ExcelChartOptions { Row = 2, Column = 3, Title = "Sales Funnel" });
                chart.Name = "NativeFunnel";

                Assert.True(chart.IsExcel2016Chart);
                Assert.Equal(OfficeChartType.Funnel, chart.ChartType);
                Assert.Equal("Sales Funnel", chart.Title);
                Assert.NotNull(chart.DataRange);
                Assert.Equal("NativeFunnel", Assert.Single(dashboard.Charts).Name);
                ExcelFeatureFinding charts = Assert.Single(document.InspectFeatures().FindFeatures("Charts"));
                Assert.Equal(1, charts.Count);
                ExcelSheet secondary = document.AddSheet("Secondary");
                ExcelChart secondChart = secondary.AddChart(OfficeChartType.Treemap, data);
                ExcelChartDataRange secondRange = secondChart.DataRange!;
                OfficeXmlNode chartSpace = Assert.Single(dashboard.WorksheetPart.FirstPartOfKind(ExcelPartKind.Drawings)
                    .PartsOfKind(ExcelPartKind.ExtendedChart)).Root;
                OfficeXmlNode importedExtension = chartSpace.CreateElement(
                    "http://schemas.microsoft.com/office/drawing/2014/chartex",
                    "extLst",
                    "cx");
                importedExtension.Append(importedExtension.CreateElement("urn:vendor:chart", "vendorState", "x"));
                chartSpace.Append(importedExtension);

                chart.Title("Updated Funnel")
                    .At("E4")
                    .UpdateData(new OfficeChartData(
                        new[] { "East", "West", "North", "South" },
                        new[] {
                            new OfficeSeries("Sales", new[] { 10d, 20d, 15d, 12d }),
                            new OfficeSeries("Plan", new[] { 11d, 18d, 16d, 13d })
                        }));
                Assert.Equal(OfficeChartType.Funnel, chart.ChartType);
                Assert.Equal("Updated Funnel", chart.Title);
                Assert.Equal(4, chart.DataRange!.CategoryCount);
                Assert.Equal(2, chart.DataRange.SeriesCount);
                Assert.True(chart.DataRange.StartRow > secondRange.CategoryEndRow);
                Assert.Equal(
                    "East",
                    document[secondRange.SheetName].Cell(secondRange.CategoryStartRow, secondRange.CategoryStartColumn).GetValue<string>());
                using (SdkPackageSnapshot snapshot = SdkPackageSnapshot.Open(document)) {
                    DrawingsPart drawings = snapshot.Worksheet("Dashboard").DrawingsPart!;
                    Assert.NotNull(drawings.ExtendedChartParts.Single().ChartSpace!.Descendants().FirstOrDefault(element =>
                        element.LocalName == "vendorState" && element.NamespaceUri == "urn:vendor:chart"));
                    Xdr.OneCellAnchor anchor = Assert.Single(drawings.WorksheetDrawing!.Elements<Xdr.OneCellAnchor>());
                    Assert.Equal("4", anchor.FromMarker!.ColumnId!.Text);
                    Assert.Equal("3", anchor.FromMarker.RowId!.Text);
                }

                dashboard.InsertRows(2, 2);
                Assert.Equal("5", Assert.Single(dashboard.SdkWorksheetPart().DrawingsPart!.WorksheetDrawing!
                    .Elements<Xdr.OneCellAnchor>()).FromMarker!.RowId!.Text);
                var errors = document.StructuralFindings().ToArray();
                Assert.True(errors.Length == 0, string.Join(Environment.NewLine, errors.Select(error => $"{error.Description} at {error.Path ?? error.PartUri}")));
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath)) {
                ExcelSheet dashboard = document["Dashboard"];
                ExcelChart chart = Assert.Single(dashboard.Charts);
                Assert.Equal("NativeFunnel", chart.Name);
                Assert.Equal(OfficeChartType.Funnel, chart.ChartType);
                Assert.Equal("Updated Funnel", chart.Title);
                Assert.NotNull(chart.DataRange);
                Assert.Throws<NotSupportedException>(() => chart.Legend(OfficeChartLegendPosition.Bottom));
                Assert.True(chart.TryGetOfficeSnapshot(out _));
                chart.UpdateData(new OfficeChartData(
                    new[] { "East", "West" },
                    new[] {
                        new OfficeSeries("Sales", new[] { 9d, 19d }),
                        new OfficeSeries("Plan", new[] { 10d, 20d })
                    }));
                Assert.Equal(2, chart.DataRange!.CategoryCount);
                Assert.NotNull(dashboard.SdkWorksheetPart().DrawingsPart!.ExtendedChartParts.Single()
                    .ChartSpace!.Descendants().FirstOrDefault(element => element.LocalName == "vendorState"));
                chart.Remove();
                Assert.Empty(dashboard.Charts);
                Assert.Null(dashboard.SdkWorksheetPart().DrawingsPart);
                Assert.Empty(document.StructuralFindings());
            }
        }

        [Theory]
        [InlineData(OfficeChartType.Funnel)]
        [InlineData(OfficeChartType.Waterfall)]
        [InlineData(OfficeChartType.BoxWhisker)]
        [InlineData(OfficeChartType.Treemap)]
        [InlineData(OfficeChartType.Sunburst)]
        [InlineData(OfficeChartType.Histogram)]
        [InlineData(OfficeChartType.Pareto)]
        public void Test_ModernCharts_AllSupportedLayoutsProduceNativeChartEx(OfficeChartType chartType) {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Dashboard");
            ExcelChart chart = sheet.AddChart(chartType, new OfficeChartData(
                    new[] { "A", "B" },
                    new[] { new OfficeSeries("Value", new[] { 1d, 2d }) }));

            Assert.Equal(chartType, chart.ChartType);
            AssertExcelAccepts(Assert.Single(sheet.SdkWorksheetPart().DrawingsPart!.ExtendedChartParts), chartType);
            Assert.Empty(sheet.SdkWorksheetPart().DrawingsPart.ChartParts);
            chart.UpdateData(new OfficeChartData(new[] { "A", "B", "C" }, new[] { new OfficeSeries("Value", new[] { 3d, 2d, 1d }) }));
            Assert.Equal(chartType, chart.ChartType);
            ExtendedChartPart updated = Assert.Single(sheet.SdkWorksheetPart().DrawingsPart!.ExtendedChartParts);
            AssertExcelAccepts(updated, chartType);
            OpenXmlElement values = updated.ChartSpace!.Descendants().First(element => element.LocalName == "numDim");
            Assert.Equal(new[] { "3", "2", "1" }, values.Descendants().Where(element => element.LocalName == "pt").Select(point => point.InnerText));
            var errors = document.StructuralFindings().ToArray();
            Assert.True(errors.Length == 0, string.Join(Environment.NewLine, errors.Select(error => $"{error.Description} at {error.Path ?? error.PartUri}")));
        }

        /// <summary>Excel writes hidden names of the cells into the chart and no copy of their values.</summary>
        [Theory]
        [InlineData(OfficeChartType.Waterfall, "Amount")]
        [InlineData(OfficeChartType.Waterfall, "")] // the name is only in its cell
        [InlineData(OfficeChartType.Waterfall, null)]
        [InlineData(OfficeChartType.Funnel, "Amount")]
        [InlineData(OfficeChartType.Histogram, "Amount")]
        [InlineData(OfficeChartType.Pareto, "Amount")]
        [InlineData(OfficeChartType.BoxWhisker, "Amount")]
        [InlineData(OfficeChartType.Sunburst, "Amount")]
        public void Test_ModernCharts_ChartFromExcelIsDrawnFromItsCells(OfficeChartType type, string? storedName) {
            byte[] bytes;
            using (ExcelDocument document = ExcelDocument.Create()) {
                ExcelSheet sheet = document.AddSheet("Steps");
                sheet.AddChart(type, new OfficeChartData(new[] { "Start", "Costs" }, new[] { new OfficeSeries("Amount", new[] { 90D, -40D }) { Totals = type == OfficeChartType.Waterfall ? new[] { 1 } : null } }));
                bytes = document.ToBytes();
            }
            var formulas = new System.Collections.Generic.List<string>();
            string part = Assert.Single(PackageEntries.Names(bytes), name => name.Contains("/extendedCharts/chart") && !name.Contains("_rels"));
            bytes = PackageEntries.RewriteXml(bytes, part, root => {
                foreach (var dimension in root.Descendants().Where(element => element.Name.LocalName is "strDim" or "numDim").ToList()) {
                    var formula = dimension.Elements().Single(element => element.Name.LocalName == "f");
                    foreach (var level in dimension.Elements().Where(element => element.Name.LocalName == "lvl").ToList()) level.Remove();
                    formulas.Add(formula.Value);
                    formula.Value = "_xlchart.v1." + (formulas.Count - 1);
                }
                // The name stands in the cell above the values.
                System.Text.RegularExpressions.Match first = System.Text.RegularExpressions.Regex.Match(formulas.Last(), @"^(.*!\$?[A-Z]+\$?)(\d+):");
                var name = root.Descendants().Single(element => element.Name.LocalName == "txData");
                name.ReplaceNodes(new System.Xml.Linq.XElement(name.Name.Namespace + "f", first.Groups[1].Value + (int.Parse(first.Groups[2].Value) - 1)),
                    storedName == null ? null : new System.Xml.Linq.XElement(name.Name.Namespace + "v", storedName));
            });
            bytes = PackageEntries.RewriteXml(bytes, "xl/workbook.xml", root => {
                var ns = root.Name.Namespace;
                if (root.Element(ns + "definedNames") == null) root.Element(ns + "sheets")!.AddAfterSelf(new System.Xml.Linq.XElement(ns + "definedNames"));
                root.Element(ns + "definedNames")!.Add(formulas.Select((formula, index) => new System.Xml.Linq.XElement(ns + "definedName",
                    new System.Xml.Linq.XAttribute("name", "_xlchart.v1." + index), new System.Xml.Linq.XAttribute("hidden", 1), formula)));
            });

            using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(bytes));
            ExcelChart chart = Assert.Single(reopened.Sheets.Single(sheet => sheet.Name == "Steps").Charts);

            Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
            Assert.Equal(type, snapshot.ChartType);
            if (type != OfficeChartType.Histogram) Assert.Equal(new[] { "Start", "Costs" }, snapshot.Data.Categories);
            Assert.Equal(type == OfficeChartType.Waterfall ? new[] { 1 } : null, snapshot.Data.Series.Single().Totals);
            Assert.Equal(new[] { 90D, -40D }, snapshot.Data.Series.Single().Values);
            Assert.Equal("Amount", snapshot.Data.Series.Single().Name);
            Assert.DoesNotContain(chart.ToImage(new OfficeChartImageExportOptions()).Diagnostics, diagnostic => diagnostic.Code is OfficeDiagnosticCodes.ChartApproximation or OfficeDiagnosticCodes.UnsupportedChart);
        }

        /// <summary>Excel stores nested names as one range of several columns.</summary>
        [Theory]
        [InlineData(OfficeChartType.Treemap, "Regions!$A$1:$B$3")]
        [InlineData(OfficeChartType.Treemap, "Regions!$B$3:$A$1")]
        [InlineData(OfficeChartType.Pareto, "Regions!$A$1:$B$3")]
        public void Test_ModernCharts_NestedNamesAreReadFromTheirCells(OfficeChartType type, string names) {
            byte[] bytes;
            using (ExcelDocument document = ExcelDocument.Create()) {
                ExcelSheet sheet = document.AddSheet("Regions");
                object?[][] rows = { new object?[] { "North", "Tea", 40D }, new object?[] { null, "_x0041_", 25D }, new object?[] { "_x0042_", "Rice", 22D } };
                for (int row = 0; row < rows.Length; row++)
                    for (int column = 0; column < 3; column++)
                        if (rows[row][column] is { } value) sheet.CellValue(row + 1, column + 1, value);
                sheet.AddChart(type, new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Amount", new[] { 1D }) }), new ExcelChartOptions { Row = 6 });
                bytes = document.ToBytes();
            }
            string part = Assert.Single(PackageEntries.Names(bytes), name => name.Contains("/extendedCharts/chart") && !name.Contains("_rels"));
            bytes = PackageEntries.RewriteXml(bytes, part, root => {
                foreach (var dimension in root.Descendants().Where(element => element.Name.LocalName is "strDim" or "numDim").ToList()) {
                    foreach (var level in dimension.Elements().Where(element => element.Name.LocalName == "lvl").ToList()) level.Remove();
                    dimension.Elements().Single(element => element.Name.LocalName == "f").Value = dimension.Name.LocalName == "strDim" ? names : "Regions!$C$1:$C$3";
                }
            });

            using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(bytes));
            ExcelChart chart = Assert.Single(reopened.Sheets.Single(sheet => sheet.Name == "Regions").Charts);

            Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
            Assert.Equal(new[] { "Tea", "_x0041_", "Rice" }, snapshot.Data.Categories);
            Assert.Equal(new[] { 40D, 25D, 22D }, snapshot.Data.Series.Single().Values);
            Assert.Equal(new[] { (0, "North"), (2, "_x0042_") }, snapshot.Layout.PlotDetails!.CategoryLevels!.Outer.Single().Select(group => (group.Start, group.Name)));
            if (type == OfficeChartType.Pareto) {
                // Excel adds up the outer names and does not repeat them for the empty cells below.
                string svg = System.Text.Encoding.UTF8.GetString(chart.ToImage(new OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);
                Assert.Contains(">North<", svg);
                Assert.DoesNotContain(">Tea<", svg);
            }
            Assert.DoesNotContain(chart.ToImage(new OfficeChartImageExportOptions()).Diagnostics, diagnostic => diagnostic.Code is OfficeDiagnosticCodes.ChartApproximation or OfficeDiagnosticCodes.UnsupportedChart);
        }

        [Theory]
        [InlineData(OfficeChartType.Histogram)]
        [InlineData(OfficeChartType.Pareto)]
        public void Test_ModernCharts_VisibleSeriesKeepTheirBinsWhenAnotherIsHidden(OfficeChartType type) {
            byte[] bytes;
            using (ExcelDocument document = ExcelDocument.Create()) {
                double[] values = { 1D, 2D, 3D, 4D, 5D, 6D, 7D, 8D };
                document.AddSheet("Values").AddChart(type, new OfficeChartData(values.Select(value => "Row " + value), new[] {
                    new OfficeSeries("First", values), new OfficeSeries("Second", values)
                }), new ExcelChartOptions { Row = 12 });
                bytes = document.ToBytes();
            }
            string part = Assert.Single(PackageEntries.Names(bytes), name => name.Contains("/extendedCharts/chart") && !name.Contains("_rels")), formula = string.Empty;
            bytes = PackageEntries.RewriteXml(bytes, part, root => {
                int count = 2;
                // The columns of the chart add up names until they have bins.
                foreach (var layout in root.Descendants().Where(element => element.Name.LocalName == "layoutPr").ToList()) {
                    var binning = new System.Xml.Linq.XElement(layout.Name.Namespace + "binning", new System.Xml.Linq.XAttribute("intervalClosed", "r"));
                    layout.ReplaceNodes(binning);
                    binning.Add(new System.Xml.Linq.XElement(binning.Name.Namespace + "binCount", new System.Xml.Linq.XAttribute("val", count)));
                    count += 2;
                }
                formula = root.Descendants().First(element => element.Name.LocalName == "numDim").Elements().Single(element => element.Name.LocalName == "f").Value;
            });
            using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(bytes));
            ExcelChart chart = reopened.Sheets.SelectMany(sheet => sheet.Charts).Single();
            string[] source = formula.Replace("'", string.Empty).Split('!');

            reopened.Sheets.Single(sheet => sheet.Name == source[0]).ColumnHidden(source[1].TrimStart('$')[0] - 'A' + 1, true);

            Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
            Assert.Equal("Second", snapshot.Data.Series.Single().Name);
            Assert.Equal(type == OfficeChartType.Pareto ? 1 : 0, snapshot.Layout.PlotDetails!.Calculation!.Lines?.Count ?? 0);
            // The category axis names the four bins and nothing else.
            OfficeDrawingText[] texts = OfficeChartDrawingRenderer.Render(snapshot).Elements.OfType<OfficeDrawingText>().ToArray();
            double row = texts.First(text => text.Text.Contains(", ")).Y;
            string[] names = texts.Where(text => Math.Abs(text.Y - row) < 1D).Select(text => text.Text).ToArray();
            Assert.Equal(4, names.Length);
            Assert.All(names, name => Assert.Contains(", ", name));
        }

        // The labels of a box count its eight visible values first, so its third quartile has the number 10.
        [Fact]
        public void Test_ModernCharts_HiddenBoxLabelsStayHiddenWhenARowIsHidden() {
            byte[] bytes;
            using (ExcelDocument document = ExcelDocument.Create()) {
                double[] values = { 1D, 2D, 4D, 8D, 16D, 32D, 64D, 128D, 256D };
                document.AddSheet("Values").AddChart(OfficeChartType.BoxWhisker, new OfficeChartData(values.Select(value => "A"), new[] { new OfficeSeries("Marks", values) }),
                    new ExcelChartOptions { Row = 12 });
                bytes = document.ToBytes();
            }
            string part = Assert.Single(PackageEntries.Names(bytes), name => name.Contains("/extendedCharts/chart") && !name.Contains("_rels")), formula = string.Empty;
            byte[] Label(bool hide) => PackageEntries.RewriteXml(bytes, part, root => {
                formula = root.Descendants().First(element => element.Name.LocalName == "numDim").Elements().Single(element => element.Name.LocalName == "f").Value;
                var layout = root.Descendants().Single(element => element.Name.LocalName == "layoutPr");
                var cx = layout.Name.Namespace;
                foreach (var old in layout.Parent!.Elements(cx + "dataLabels").ToList()) old.Remove();
                layout.Parent.Element(cx + "dataId")!.AddBeforeSelf(new System.Xml.Linq.XElement(cx + "dataLabels",
                    new System.Xml.Linq.XElement(cx + "visibility", new System.Xml.Linq.XAttribute("seriesName", 0), new System.Xml.Linq.XAttribute("categoryName", 0), new System.Xml.Linq.XAttribute("value", 1)),
                    hide ? new System.Xml.Linq.XElement(cx + "dataLabelHidden", new System.Xml.Linq.XAttribute("idx", 10)) : null));
            });

            string[] all = Texts(Label(false)), shown = Texts(Label(true));

            Assert.Equal("56", Assert.Single(all.Except(shown)));

            string[] Texts(byte[] content) {
                using ExcelDocument document = ExcelDocument.Load(new MemoryStream(content));
                string[] source = formula.Replace("'", string.Empty).Replace("$", string.Empty).Split('!');
                document.Sheets.Single(sheet => sheet.Name == source[0]).RowHidden(int.Parse(new string(source[1].Split(':')[1].Where(char.IsDigit).ToArray())), true);
                Assert.True(document.Sheets.SelectMany(sheet => sheet.Charts).Single().TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
                return OfficeChartDrawingRenderer.Render(snapshot).Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToArray();
            }
        }

        [Fact]
        public void Test_ModernCharts_WaterfallKeepsItsTotalsWhenItsDataChanges() {
            static OfficeChartData Steps(int count, params int[]? totals) => new(new[] { "Start", "Costs", "End" }.Take(count),
                new[] { new OfficeSeries("Amount", new[] { 90D, -40D, 50D }.Take(count)) { Totals = totals } });
            using ExcelDocument document = ExcelDocument.Create();
            ExcelChart chart = document.AddSheet("Steps").AddChart(OfficeChartType.Waterfall, Steps(3, 0, 2));

            chart.UpdateData(Steps(3, null));
            Assert.Equal(new[] { 0, 2 }, chart.WaterfallTotals.Single());
            chart.UpdateData(Steps(2, null));
            chart.UpdateData(Steps(3, null)); // the last value came back as a change
            Assert.Equal(new[] { 0 }, chart.WaterfallTotals.Single());
            chart.UpdateData(Steps(3));
            Assert.Empty(chart.WaterfallTotals.Single()!);
        }

        [Fact]
        public void Test_ModernCharts_WaterfallTotalsStayWithTheirSeriesBesideAHiddenOne() {
            static OfficeChartData Steps(int[]? first, int[]? second) => new(new[] { "Start", "Costs", "End" },
                new[] { new OfficeSeries("A", new[] { 90D, -40D, 50D }) { Totals = first }, new OfficeSeries("B", new[] { 9D, -4D, 5D }) { Totals = second } });
            byte[] bytes;
            using (ExcelDocument document = ExcelDocument.Create()) {
                document.AddSheet("Steps").AddChart(OfficeChartType.Waterfall, Steps(null, null));
                bytes = document.ToBytes();
            }
            string part = Assert.Single(PackageEntries.Names(bytes), name => name.Contains("/extendedCharts/chart") && !name.Contains("_rels"));
            bytes = PackageEntries.RewriteXml(bytes, part, root => root.Descendants().First(element => element.Name.LocalName == "series").SetAttributeValue("hidden", "1"));
            using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(bytes));
            ExcelChart chart = reopened.Sheets.Single(sheet => sheet.Name == "Steps").Charts.Single();

            chart.UpdateData(Steps(new[] { 0 }, new[] { 2 }));

            Assert.Equal(new[] { 2 }, chart.WaterfallTotals.Single()); // of the shown series
        }

        // Excel refuses the whole workbook when any of these is wrong, though the parts satisfy the schema.
        private static void AssertExcelAccepts(ExtendedChartPart part, OfficeChartType chartType) {
            Assert.Single(part.ChartStyleParts);
            Assert.Single(part.ChartColorStyleParts);
            foreach (OpenXmlElement series in part.ChartSpace!.Descendants().Where(element => element.LocalName == "series")) {
                bool derived = series.GetAttribute("layoutId", "").Value == "paretoLine";
                Assert.Equal(derived, series.GetAttributes().Any(attribute => attribute.LocalName == "ownerIdx"));
            }
            Assert.All(part.ChartSpace.Descendants().Where(element => element.LocalName == "axisId"),
                axis => Assert.NotEmpty(axis.GetAttribute("val", "").Value!));
            string dimension = chartType is OfficeChartType.Treemap or OfficeChartType.Sunburst ? "size" : "val";
            Assert.All(part.ChartSpace.Descendants().Where(element => element.LocalName == "numDim"),
                values => Assert.Equal(dimension, values.GetAttribute("type", "").Value));
        }

        [Fact]
        public void Test_ModernCharts_ImportedVisibleWorksheetDataIsInspectionOnly() {
            string filePath = Path.Combine(_directoryWithFiles, "Excel.ModernCharts.ImportedVisibleData.xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet visibleData = document.AddSheet("VisibleData");
                visibleData.Cell(1, 1).Value("Category");
                visibleData.Cell(1, 2).Value("Value");
                visibleData.Cell(2, 1).Value("Keep A");
                visibleData.Cell(2, 2).Value(10d);
                visibleData.Cell(3, 1).Value("Keep B");
                visibleData.Cell(3, 2).Value(20d);
                ExcelSheet dashboard = document.AddSheet("Dashboard");
                dashboard.AddChart(OfficeChartType.Funnel, new OfficeChartData(
                        new[] { "A", "B" },
                        new[] { new OfficeSeries("Value", new[] { 1d, 2d }) }));
                OfficeXmlNode chartSpace = Assert.Single(dashboard.WorksheetPart.FirstPartOfKind(ExcelPartKind.Drawings)
                    .PartsOfKind(ExcelPartKind.ExtendedChart)).Root;
                List<OfficeXmlNode> formulas = ElementsByLocalName(chartSpace, "f");
                Assert.Equal(2, formulas.Count);
                formulas[0].SetInnerText("VisibleData!$A$2:$A$3");
                formulas[1].SetInnerText("VisibleData!$B$2:$B$3");
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath)) {
                ExcelChart chart = Assert.Single(document["Dashboard"].Charts);
                Assert.Null(chart.DataRange);
                Assert.Throws<InvalidOperationException>(() => chart.UpdateData(
                    new OfficeChartData(
                        new[] { "Changed" },
                        new[] { new OfficeSeries("Value", new[] { 99d }) })));
                Assert.Equal("Keep A", document["VisibleData"].Cell(2, 1).GetValue<string>());
                Assert.Equal(10d, document["VisibleData"].Cell(2, 2).GetValue<double>());
            }
        }

        [Fact]
        public void Test_ModernCharts_VisibleReservedSheetNameDoesNotCaptureAuthoredData() {
            string filePath = Path.Combine(_directoryWithFiles, "Excel.ModernCharts.ReservedSheetCollision.xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet reserved = document.AddSheet("OfficeIMO_ChartData");
                reserved.Cell(1, 1).Value("user data");
                ExcelSheet dashboard = document.AddSheet("Dashboard");
                ExcelChart chart = dashboard.AddChart(OfficeChartType.Funnel, new OfficeChartData(
                        new[] { "A", "B" },
                        new[] { new OfficeSeries("Value", new[] { 1d, 2d }) }));
                Assert.False(reserved.Hidden);
                Assert.Equal("user data", reserved.Cell(1, 1).GetValue<string>());
                Assert.NotEqual(reserved.Name, chart.DataRange!.SheetName);
                Assert.True(document[chart.DataRange.SheetName].Hidden);
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath)) {
                ExcelChart chart = Assert.Single(document["Dashboard"].Charts);
                Assert.NotNull(chart.DataRange);
                chart.UpdateData(new OfficeChartData(
                    new[] { "Changed" },
                    new[] { new OfficeSeries("Value", new[] { 3d }) }));
                Assert.Equal("user data", document["OfficeIMO_ChartData"].Cell(1, 1).GetValue<string>());
                Assert.False(document["OfficeIMO_ChartData"].Hidden);
                Assert.Empty(document.StructuralFindings());
            }
        }

        [Fact]
        public void Test_ModernCharts_RepeatedTemplateSheetsKeepTheirOwnChart() {
            using var stream = new MemoryStream();
            using (ExcelDocument document = ExcelDocument.Create(stream)) {
                ExcelSheet sheet = document.AddSheet("Template");
                sheet.Cell(1, 1).Value("{{Name}}");
                sheet.AddChart(OfficeChartType.Funnel, new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Value", new[] { 2d, 1d }) }));
                document.ApplyTemplateSheets("Template", new[] {
                    new Dictionary<string, object?> { ["Name"] = "North" },
                    new Dictionary<string, object?> { ["Name"] = "South" }
                }, (values, _) => (string)values["Name"]!);
                document.Save();
            }
            using SpreadsheetDocument package = SpreadsheetDocument.Open(new MemoryStream(stream.ToArray()), false);
            var charts = package.WorkbookPart!.WorksheetParts.Where(part => part.DrawingsPart != null)
                .Select(part => Assert.Single(part.DrawingsPart!.ExtendedChartParts)).ToList();
            Assert.Equal(2, charts.Count);
            Assert.NotSame(charts[0], charts[1]);
            Assert.All(charts, chart => AssertExcelAccepts(chart, OfficeChartType.Funnel));
        }

        [Fact]
        public void Test_ModernCharts_SurfaceSeriesInAContourRequestKeepTheirOwnView() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Surface");
            sheet.AddChart(OfficeChartType.SurfaceContour, new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("One", new[] { 1d, 2d }) { ChartType = OfficeChartType.Surface },
                new OfficeSeries("Two", new[] { 2d, 3d }) { ChartType = OfficeChartType.Surface }
            }));
            var chart = Assert.Single(sheet.SdkWorksheetPart().DrawingsPart!.ChartParts).ChartSpace!;
            Assert.DoesNotContain(chart.Descendants(), element => element.LocalName == "rotX" && element.GetAttribute("val", "").Value == "90");
        }
    }
}

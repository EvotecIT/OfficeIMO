using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Drawing.Charts;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using A = DocumentFormat.OpenXml.Drawing;
using X = DocumentFormat.OpenXml.Spreadsheet;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class ExcelImageExportTests {
        /// <summary>An SDK element as the engine's element handle, for calling the engine's node-based internals.</summary>
        private static object ChartNode(DocumentFormat.OpenXml.OpenXmlElement element) => OwnedNode(element);

        [Fact]
        public void ExcelChart_ImageExportClampsUntrustedLineWidths() {
            var properties = new ChartShapeProperties(
                new A.Outline { Width = int.MaxValue });
            System.Reflection.MethodInfo method = typeof(ExcelChart).GetMethod(
                "TryGetImageExportLineWidth",
                System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static)!;
            object?[] arguments = { ChartNode(properties), 0D };

            bool resolved = (bool)method.Invoke(null, arguments)!;

            Assert.True(resolved);
            Assert.Equal(64D, Assert.IsType<double>(arguments[1]));
        }

        [Fact]
        public void ExcelChart_ImageExportClampsUntrustedMarkerOutlineWidths() {
            var marker = new Marker(
                new ChartShapeProperties(
                    new A.Outline { Width = int.MaxValue }));
            System.Reflection.MethodInfo method = typeof(ExcelChart).GetMethod(
                "ReadImageExportMarkerOutlineWidth",
                System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static)!;

            double? width = (double?)method.Invoke(null, new object?[] { ChartNode(marker) });

            Assert.Equal(64D, width);
        }

        [Fact]
        public void ExcelChart_ImageExportPreservesOnePixelTwoCellAnchors() {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("TinyAnchor");
            sheet.Cell(1, 1).Value("Category");
            sheet.Cell(1, 2).Value("Value");
            sheet.Cell(2, 1).Value("Only");
            sheet.Cell(2, 2).Value(1);
            ExcelChart chart = sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 3 });
            ReplaceChartAnchorWithTwoCell(
                document,
                new Xdr.FromMarker(new Xdr.ColumnId("0"), new Xdr.ColumnOffset("0"), new Xdr.RowId("0"), new Xdr.RowOffset("0")),
                new Xdr.ToMarker(new Xdr.ColumnId("0"), new Xdr.ColumnOffset("9525"), new Xdr.RowId("0"), new Xdr.RowOffset("9525")));
            // The anchor is rewritten as markup, so the chart is read again from the edited drawing.
            chart = Assert.Single(sheet.Charts);

            Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
            Assert.Equal(1, snapshot.Width.ToPixels());
            Assert.Equal(1, snapshot.Height.ToPixels());
        }

        [Fact]
        public void ExcelChart_ImageExportRefreshesTwoCellGeometryAfterWorksheetMutation() {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("MutableGeometry");
            sheet.Cell(1, 1).Value("Category");
            sheet.Cell(1, 2).Value("Value");
            sheet.Cell(2, 1).Value("Only");
            sheet.Cell(2, 2).Value(1);
            ExcelChart chart = sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 3 });
            ReplaceChartAnchorWithTwoCell(
                document,
                new Xdr.FromMarker(new Xdr.ColumnId("0"), new Xdr.ColumnOffset("0"), new Xdr.RowId("0"), new Xdr.RowOffset("0")),
                new Xdr.ToMarker(new Xdr.ColumnId("1"), new Xdr.ColumnOffset("0"), new Xdr.RowId("1"), new Xdr.RowOffset("0")));
            // The anchor is rewritten as markup, so the chart is read again from the edited drawing.
            chart = Assert.Single(sheet.Charts);

            Assert.True(chart.TryGetSnapshot(out ExcelChartInfo before));
            sheet.ColumnWidth(1, ExcelColumnWidth.Characters(30D));
            sheet.RowHeight(1, ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(45D)));
            Assert.True(chart.TryGetSnapshot(out ExcelChartInfo after));

            Assert.True(after.Width.ToPixels() > before.Width.ToPixels());
            Assert.True(after.Height.ToPixels() > before.Height.ToPixels());
        }

        [Fact]
        public void ExcelChart_ImageExportRoundsTwoCellAnchorExtentOnce() {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Rounding");
            sheet.Cell(1, 1).Value("Category");
            sheet.Cell(1, 2).Value("Value");
            sheet.Cell(2, 1).Value("Only");
            sheet.Cell(2, 2).Value(1);
            sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 3 });
            ReplaceChartAnchorWithTwoCell(
                document,
                new Xdr.FromMarker(new Xdr.ColumnId("0"), new Xdr.ColumnOffset("0"), new Xdr.RowId("0"), new Xdr.RowOffset("0")),
                new Xdr.ToMarker(new Xdr.ColumnId("4"), new Xdr.ColumnOffset("0"), new Xdr.RowId("10"), new Xdr.RowOffset("0")));
            for (int row = 1; row <= 10; row++) {
                sheet.RowHeight(row, ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(14D)));
            }
            ExcelChart chart = Assert.Single(sheet.Charts);

            OfficeImageExportResult result = chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Png });

            // Ten 14-point rows are 140 points, or 186.67 pixels; rounding each row first would give 190.
            Assert.Equal(187, result.Height);
        }

        [Fact]
        public void ExcelChart_ImageExportUsesCustomRowGeometryAfterInitialIndexBudget() {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("LateGeometry");
            sheet.Cell(1, 1).Value("Category");
            sheet.Cell(1, 2).Value("Value");
            sheet.Cell(2, 1).Value("Only");
            sheet.Cell(2, 2).Value(1);
            ExcelChart chart = sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 3 });
            ReplaceChartAnchorWithTwoCell(
                document,
                new Xdr.FromMarker(new Xdr.ColumnId("0"), new Xdr.ColumnOffset("0"), new Xdr.RowId("100000"), new Xdr.RowOffset("0")),
                new Xdr.ToMarker(new Xdr.ColumnId("1"), new Xdr.ColumnOffset("0"), new Xdr.RowId("100001"), new Xdr.RowOffset("0")));
            // The anchor is rewritten as markup, so the chart is read again from the edited drawing.
            chart = Assert.Single(sheet.Charts);

            ExcelWorksheetGrid grid = sheet.GetOrCreateSheetData();
            grid.ClearRows();
            for (uint index = 1; index <= 100000U; index++) {
                grid.AppendRow().RowIndex = index;
            }
            grid.Append(new ExcelGridRow { RowIndex = 100001U, Height = 60D, CustomHeight = true });
            grid.Append(new ExcelGridRow { RowIndex = 100001U, Height = 30D, CustomHeight = true });

            Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
            Assert.Equal(80, snapshot.Height.ToPixels());
        }

        [Fact]
        public void ExcelRange_ImageExportPreservesScatterSeriesCachedXYValues() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ScatterXY");
            sheet.Cell(1, 1).Value("X1");
            sheet.Cell(1, 2).Value("Y1");
            sheet.Cell(1, 3).Value("X2");
            sheet.Cell(1, 4).Value("Y2");
            sheet.Cell(2, 1).Value(1);
            sheet.Cell(3, 1).Value(2);
            sheet.Cell(2, 2).Value(10);
            sheet.Cell(3, 2).Value(20);
            sheet.Cell(2, 3).Value(100);
            sheet.Cell(3, 3).Value(200);
            sheet.Cell(2, 4).Value(30);
            sheet.Cell(3, 4).Value(40);
            sheet.AddChart(OfficeChartType.Scatter, ExcelChartDataRange.From(new[] {
                    new ExcelChartSeriesRange("First", "A2:A3", "B2:B3"),
                    new ExcelChartSeriesRange("Second", "C2:C3", "D2:D3")
                }),
                new ExcelChartOptions { Column = 6, Title = "Scatter", Width = OfficeLength.Pixels(260), Height = OfficeLength.Pixels(170) });
            SetScatterChartSeriesIndexes(document, 1U, 3U);

            ExcelRangeVisualInfo snapshot = sheet.Range("A1:J10").CreateVisualSnapshot(new ExcelImageExportOptions { Gridlines = null });
            ExcelVisualChart visualChart = Assert.Single(snapshot.Charts);

            Assert.Equal(new[] { 1D, 2D }, visualChart.Snapshot.Data.Series[0].XValues);
            Assert.Equal(new[] { 10D, 20D }, visualChart.Snapshot.Data.Series[0].Values);
            Assert.Equal(new[] { 100D, 200D }, visualChart.Snapshot.Data.Series[1].XValues);
            Assert.Equal(new[] { 30D, 40D }, visualChart.Snapshot.Data.Series[1].Values);
        }

        [Fact]
        public void ExcelRange_ImageExportPreservesVariableLengthScatterSeries() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ScatterVariable");
            sheet.Cell(1, 1).Value("X1");
            sheet.Cell(1, 2).Value("Y1");
            sheet.Cell(1, 3).Value("X2");
            sheet.Cell(1, 4).Value("Y2");
            sheet.Cell(2, 1).Value(1);
            sheet.Cell(3, 1).Value(2);
            sheet.Cell(4, 1).Value(3);
            sheet.Cell(2, 2).Value(10);
            sheet.Cell(3, 2).Value(20);
            sheet.Cell(4, 2).Value(30);
            sheet.Cell(2, 3).Value(100);
            sheet.Cell(3, 3).Value(200);
            sheet.Cell(2, 4).Value(40);
            sheet.Cell(3, 4).Value(50);
            sheet.AddChart(OfficeChartType.Scatter, ExcelChartDataRange.From(new[] {
                    new ExcelChartSeriesRange("First", "A2:A4", "B2:B4"),
                    new ExcelChartSeriesRange("Second", "C2:C3", "D2:D3")
                }),
                new ExcelChartOptions { Column = 6, Title = "Scatter", Width = OfficeLength.Pixels(260), Height = OfficeLength.Pixels(170) });

            ExcelRangeVisualInfo snapshot = sheet.Range("A1:J10").CreateVisualSnapshot(new ExcelImageExportOptions { Gridlines = null });
            ExcelVisualChart visualChart = Assert.Single(snapshot.Charts);

            Assert.Equal(new[] { 1D, 2D, 3D }, visualChart.Snapshot.Data.Series[0].XValues);
            Assert.Equal(new[] { 10D, 20D, 30D }, visualChart.Snapshot.Data.Series[0].Values);
            Assert.Equal(new[] { 100D, 200D }, visualChart.Snapshot.Data.Series[1].XValues);
            Assert.Equal(new[] { 40D, 50D }, visualChart.Snapshot.Data.Series[1].Values);
        }

        [Fact]
        public void ExcelRange_ImageExportPreservesChartLevelScatterMarkers() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ScatterMarkers");
            sheet.Cell(1, 1).Value("X");
            sheet.Cell(1, 2).Value("Y");
            sheet.Cell(2, 1).Value(1);
            sheet.Cell(3, 1).Value(2);
            sheet.Cell(2, 2).Value(10);
            sheet.Cell(3, 2).Value(20);
            sheet.AddChart(OfficeChartType.Scatter, ExcelChartDataRange.From(new[] { new ExcelChartSeriesRange("Points", "A2:A3", "B2:B3") }),
                new ExcelChartOptions { Column = 4, Title = "Markers", Width = OfficeLength.Pixels(260), Height = OfficeLength.Pixels(170) });

            ExcelVisualChart visualChart = Assert.Single(sheet.Range("A1:H10").CreateVisualSnapshot(new ExcelImageExportOptions { Gridlines = null }).Charts);

            Assert.True(visualChart.Snapshot.Data.Series[0].ShowMarkers);
            Assert.True(visualChart.Snapshot.Data.Series[0].ConnectLine);
        }

        [Fact]
        public void ExcelRange_ImageExportHonorsMarkerOnlyScatterStyle() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ScatterMarkerOnly");
            sheet.Cell(1, 1).Value("X");
            sheet.Cell(1, 2).Value("Y");
            sheet.Cell(2, 1).Value(1);
            sheet.Cell(3, 1).Value(2);
            sheet.Cell(2, 2).Value(10);
            sheet.Cell(3, 2).Value(20);
            sheet.AddChart(OfficeChartType.Scatter, ExcelChartDataRange.From(new[] { new ExcelChartSeriesRange("Points", "A2:A3", "B2:B3") }),
                new ExcelChartOptions { Column = 4, Title = "Marker Only", Width = OfficeLength.Pixels(260), Height = OfficeLength.Pixels(170) });
            SetFirstScatterStyle(document, ScatterStyleValues.Marker);

            ExcelVisualChart visualChart = Assert.Single(sheet.Range("A1:H10").CreateVisualSnapshot(new ExcelImageExportOptions { Gridlines = null }).Charts);

            Assert.True(visualChart.Snapshot.Data.Series[0].ShowMarkers);
            Assert.NotNull(visualChart.Snapshot.Layout);
            Assert.False(visualChart.Snapshot.Layout!.ConnectScatterPoints);
        }

        [Fact]
        public void ExcelRange_ImageExportRendersSupportedComboChartSeriesTypesIndependently() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Combo");
            var data = new OfficeChartData(
                new[] { "Jan", "Feb", "Mar" },
                new[] {
                    new OfficeSeries("Sales", new[] { 10D, 20D, 30D }) {
                        ChartType = OfficeChartType.ColumnClustered,
                        AxisGroup = OfficeChartAxisGroup.Primary
                    },
                    new OfficeSeries("Trend", new[] { 12D, 18D, 28D }) {
                        ChartType = OfficeChartType.Line,
                        AxisGroup = OfficeChartAxisGroup.Primary
                    }
                });
            ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(260), Height = OfficeLength.Pixels(170), Title = "Combo" });
            chart.SetSeriesLineColor(1, OfficeColor.Parse("DC2626"), width: OfficeLength.Points(2.5D));

            ExcelRange range = sheet.Range("A1:H10");
            var options = new ExcelImageExportOptions { Gridlines = null, Scale = 3D };
            ExcelVisualChart visualChart = Assert.Single(range.CreateVisualSnapshot(options).Charts);
            OfficeImageExportResult png = range.ToImage(options.WithFormat(OfficeImageExportFormat.Png));

            Assert.DoesNotContain(png.Diagnostics, diagnostic =>
                diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation &&
                diagnostic.Message.Contains("combo chart", StringComparison.OrdinalIgnoreCase));
            Assert.True(OfficePngReader.TryDecode(png.Bytes, out OfficeRasterImage? rendered));
            Assert.NotNull(rendered);
            Assert.True(
                ContainsPixelNear(
                    rendered!,
                    visualChart.X * options.Scale,
                    visualChart.Y * options.Scale,
                    (visualChart.X + visualChart.Width) * options.Scale,
                    (visualChart.Y + visualChart.Height) * options.Scale,
                    OfficeColor.FromRgb(220, 38, 38),
                    tolerance: 36),
                "Expected the supported combo chart to render the line-series color over the column series.");
        }

        [Fact]
        public void ExcelRange_ImageExportMapsComboSeriesTypesByOrderedSeriesWhenIndexesAreNonContiguous() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ComboIdx");
            var data = new OfficeChartData(
                new[] { "Jan", "Feb" },
                new[] {
                    new OfficeSeries("Sales", new[] { 10D, 20D }) {
                        ChartType = OfficeChartType.ColumnClustered,
                        AxisGroup = OfficeChartAxisGroup.Primary
                    },
                    new OfficeSeries("Trend", new[] { 12D, 22D }) {
                        ChartType = OfficeChartType.Line,
                        AxisGroup = OfficeChartAxisGroup.Primary
                    }
                });
            sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(260), Height = OfficeLength.Pixels(170), Title = "Combo Idx" });
            SetChartSeriesIndexes(document, 1U, 2U);

            ExcelVisualChart visualChart = Assert.Single(sheet.Range("A1:H10").CreateVisualSnapshot(new ExcelImageExportOptions { Gridlines = null }).Charts);

            Assert.Collection(
                visualChart.Snapshot.Data.Series,
                series => Assert.Equal(OfficeChartType.ColumnClustered, series.ChartType ?? visualChart.Snapshot.ChartType),
                series => Assert.Equal(OfficeChartType.Line, series.ChartType ?? visualChart.Snapshot.ChartType));
        }

        [Fact]
        public void ExcelRange_ImageExportMapsSeriesStylesByOrderedSeriesWhenIndexesAreNonContiguous() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("StyleIdx");
            var data = new OfficeChartData(
                new[] { "Jan", "Feb" },
                new[] {
                    new OfficeSeries("Sales", new[] { 10D, 20D }),
                    new OfficeSeries("Trend", new[] { 12D, 22D })
                });
            ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(260), Height = OfficeLength.Pixels(170), Title = "Style Idx" });
            chart.SetSeriesFillColor(0, OfficeColor.Parse("22C55E"));
            chart.SetSeriesFillColor(1, OfficeColor.Parse("F97316"));
            SetChartSeriesIndexes(document, 1U, 2U);

            ExcelVisualChart visualChart = Assert.Single(sheet.Range("A1:H10").CreateVisualSnapshot(new ExcelImageExportOptions { Gridlines = null }).Charts);

            Assert.Equal("22C55E", visualChart.Snapshot.Data.Series[0].Color?.ToRgbHex());
            Assert.Equal("F97316", visualChart.Snapshot.Data.Series[1].Color?.ToRgbHex());
        }

        [Fact]
        public void ExcelRange_ImageExportReferencedNumberReaderPreservesBlankPoints() {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("BlankPoints");
            sheet.Cell(2, 2).Value(10);
            sheet.Cell(4, 2).Value(30);
            Type utilities = typeof(ExcelDocument).Assembly.GetType("OfficeIMO.Excel.ExcelChartUtils")!;
            System.Reflection.MethodInfo method = utilities.GetMethod("TryReadReferencedNumberValues", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static)!;
            object budget = CreateChartDataPointBudget(utilities);
            object?[] args = { sheet, "BlankPoints!$B$2:$B$4", budget, null };

            bool read = (bool)method.Invoke(null, args)!;

            Assert.True(read);
            Assert.Equal(new[] { 10D, 0D, 30D }, (IReadOnlyList<double>)args[3]!);
        }

        [Fact]
        public void ExcelRange_ImageExportRejectsUnboundedChartFormulaRangesBeforeEnumeration() {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            Type utilities = typeof(ExcelDocument).Assembly.GetType("OfficeIMO.Excel.ExcelChartUtils")!;
            System.Reflection.MethodInfo method = utilities.GetMethod("TryReadReferencedNumberValues", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static)!;
            object budget = CreateChartDataPointBudget(utilities);
            object?[] args = { sheet, "Data!$A$1:$XFD$1048576", budget, null };

            bool read = (bool)method.Invoke(null, args)!;

            Assert.False(read);
            Assert.Null(args[3]);
        }

        [Fact]
        public void ExcelRange_ImageExportRejectsOversizedChartCachePointCountsBeforeAllocation() {
            Type utilities = typeof(ExcelDocument).Assembly.GetType("OfficeIMO.Excel.ExcelChartUtils")!;
            System.Reflection.MethodInfo method = utilities.GetMethod("TryReadNumberPointNodes", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static)!;
            var cache = new DocumentFormat.OpenXml.Drawing.Charts.NumberingCache(
                new DocumentFormat.OpenXml.Drawing.Charts.PointCount { Val = 1_000_001U });
            object budget = CreateChartDataPointBudget(utilities);
            object?[] args = { ChartNode(cache), budget, null };

            bool read = (bool)method.Invoke(null, args)!;

            Assert.False(read);
            Assert.Null(args[2]);
        }

        [Fact]
        public void ExcelRange_ImageExportChargesActualCachePointsWhenPointCountIsUnderstated() {
            Type utilities = typeof(ExcelDocument).Assembly.GetType("OfficeIMO.Excel.ExcelChartUtils")!;
            System.Reflection.MethodInfo method = utilities.GetMethod("TryReadNumberPointNodes", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static)!;
            var cache = new DocumentFormat.OpenXml.Drawing.Charts.NumberingCache(
                new DocumentFormat.OpenXml.Drawing.Charts.PointCount { Val = 1U },
                new NumericPoint(new NumericValue("1")) { Index = 0U },
                new NumericPoint(new NumericValue("2")) { Index = 1U });
            object budget = CreateChartDataPointBudget(utilities);
            object?[] args = { ChartNode(cache), budget, null };

            Assert.True((bool)method.Invoke(null, args)!);

            System.Reflection.FieldInfo remaining = budget.GetType().GetField("_remaining", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance)!;
            Assert.Equal(999_998L, (long)remaining.GetValue(budget)!);
        }

        [Fact]
        public void ExcelRange_ImageExportSharesOneAggregateBudgetAcrossChartReferences() {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("AggregateBudget");
            sheet.Cell(1, 1).Value(1);
            sheet.Cell(2, 1).Value(2);
            sheet.Cell(1, 2).Value(3);
            Type utilities = typeof(ExcelDocument).Assembly.GetType("OfficeIMO.Excel.ExcelChartUtils")!;
            System.Reflection.MethodInfo method = utilities.GetMethod("TryReadReferencedNumberValues", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static)!;
            object budget = CreateChartDataPointBudget(utilities);
            object?[] first = { sheet, "AggregateBudget!$A$1:$A$2", budget, null };
            object?[] second = { sheet, "AggregateBudget!$B$1", budget, null };

            Assert.True((bool)method.Invoke(null, first)!);
            Assert.True((bool)method.Invoke(null, second)!);

            System.Reflection.FieldInfo remaining = budget.GetType().GetField("_remaining", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance)!;
            Assert.Equal(999_997L, (long)remaining.GetValue(budget)!);
        }

        [Fact]
        public void ExcelRange_ImageExportDoesNotChargeUnusedSeriesCaches() {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("SourceBudget");
            sheet.Cell(1, 1).Value("Category");
            sheet.Cell(1, 2).Value("First");
            sheet.Cell(1, 3).Value("Second");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(2, 2).Value(10D);
            sheet.Cell(3, 2).Value(20D);
            sheet.Cell(2, 3).Value(30D);
            sheet.Cell(3, 3).Value(40D);
            sheet.AddChart(OfficeChartType.ColumnClustered, "A1:C3", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5, Width = OfficeLength.Pixels(260), Height = OfficeLength.Pixels(170), Title = "Source budget" });

            OfficeIMO.Excel.OpenXml.ExcelPartRef chartPart = GetFirstChartPartRef(document);
            Type utilities = typeof(ExcelDocument).Assembly.GetType("OfficeIMO.Excel.ExcelChartUtils")!;
            Type budgetType = utilities.GetNestedType("ChartDataPointBudget", System.Reflection.BindingFlags.NonPublic)!;
            object budget = Activator.CreateInstance(
                budgetType,
                System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic,
                binder: null,
                args: new object[] { 6L },
                culture: null)!;
            System.Reflection.MethodInfo method = utilities.GetMethod(
                "TryReadPartChartData",
                System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static)!;

            ExcelChartData? data = (ExcelChartData?)method.Invoke(null, new object[] { chartPart, sheet, budget });

            Assert.NotNull(data);
            Assert.Equal(new[] { "Jan", "Feb" }, data!.Categories);
            Assert.Equal(2, data.Series.Count);
            Assert.Equal(new[] { 10D, 20D }, data.Series[0].Values);
            Assert.Equal(new[] { 30D, 40D }, data.Series[1].Values);
        }

        [Fact]
        public void ExcelRange_ImageExportDoesNotChargeMissingChartSourcesBeforeCacheFallback() {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            Type utilities = typeof(ExcelDocument).Assembly.GetType("OfficeIMO.Excel.ExcelChartUtils")!;
            System.Reflection.MethodInfo readReference = utilities.GetMethod("TryReadReferencedNumberValues", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static)!;
            System.Reflection.MethodInfo readCache = utilities.GetMethod("TryReadNumberPointNodes", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static)!;
            Type budgetType = utilities.GetNestedType("ChartDataPointBudget", System.Reflection.BindingFlags.NonPublic)!;
            object budget = Activator.CreateInstance(
                budgetType,
                System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic,
                binder: null,
                args: new object[] { 2L },
                culture: null)!;
            object?[] missingReference = { sheet, "Missing!$A$1:$A$1000000", budget, null };
            var cache = new NumberingCache(
                new PointCount { Val = 2U },
                new NumericPoint(new NumericValue("10")) { Index = 0U },
                new NumericPoint(new NumericValue("20")) { Index = 1U });
            object?[] cachedValues = { ChartNode(cache), budget, null };

            Assert.False((bool)readReference.Invoke(null, missingReference)!);
            Assert.True((bool)readCache.Invoke(null, cachedValues)!);
            Assert.Equal(new[] { 10D, 20D }, (IReadOnlyList<double>)cachedValues[2]!);
        }

        [Fact]
        public void ExcelRange_ImageExportRestoresUnusedReadsAfterInvalidChartSourceFallback() {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("not-a-number");
            sheet.Cell(2, 1).Value(20D);
            sheet.Cell(3, 1).Value(30D);
            sheet.Cell(4, 1).Value(40D);
            sheet.Cell(1, 2).Value(50D);
            sheet.Cell(2, 2).Value(60D);
            Type utilities = typeof(ExcelDocument).Assembly.GetType("OfficeIMO.Excel.ExcelChartUtils")!;
            System.Reflection.MethodInfo readReference = utilities.GetMethod("TryReadReferencedNumberValues", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static)!;
            System.Reflection.MethodInfo readCache = utilities.GetMethod("TryReadNumberPointNodes", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static)!;
            Type budgetType = utilities.GetNestedType("ChartDataPointBudget", System.Reflection.BindingFlags.NonPublic)!;
            object budget = Activator.CreateInstance(
                budgetType,
                System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic,
                binder: null,
                args: new object[] { 4L },
                culture: null)!;
            object?[] invalidReference = { sheet, "Data!$A$1:$A$4", budget, null };
            var cache = new NumberingCache(
                new PointCount { Val = 1U },
                new NumericPoint(new NumericValue("10")) { Index = 0U });
            object?[] cachedValues = { ChartNode(cache), budget, null };
            object?[] validReference = { sheet, "Data!$B$1:$B$2", budget, null };

            Assert.False((bool)readReference.Invoke(null, invalidReference)!);
            Assert.True((bool)readCache.Invoke(null, cachedValues)!);
            Assert.True((bool)readReference.Invoke(null, validReference)!);
            Assert.Equal(new[] { 10D }, (IReadOnlyList<double>)cachedValues[2]!);
            Assert.Equal(new[] { 50D, 60D }, (IReadOnlyList<double>)validReference[3]!);
            System.Reflection.FieldInfo remainingSourceReads = budgetType.GetField("_remainingSourceReads", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance)!;
            Assert.Equal(1L, (long)remainingSourceReads.GetValue(budget)!);
        }

        [Fact]
        public void ExcelRange_ImageExportReusesFirstScatterXValuesWithinAggregateBudget() {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("ScatterBudget");
            sheet.Cell(1, 1).Value(1D);
            sheet.Cell(2, 1).Value(2D);
            sheet.Cell(1, 3).Value(10D);
            sheet.Cell(2, 3).Value(20D);
            sheet.AddChart(OfficeChartType.Scatter, ExcelChartDataRange.From(new[] { new ExcelChartSeriesRange("Points", "A1:A2", "C1:C2") }),
                new ExcelChartOptions { Column = 5, Title = "Budget", Width = OfficeLength.Pixels(260), Height = OfficeLength.Pixels(170) });
            OfficeIMO.Excel.OpenXml.ExcelPartRef chartPart = GetFirstChartPartRef(document);
            Type utilities = typeof(ExcelDocument).Assembly.GetType("OfficeIMO.Excel.ExcelChartUtils")!;
            Type budgetType = utilities.GetNestedType("ChartDataPointBudget", System.Reflection.BindingFlags.NonPublic)!;
            object budget = Activator.CreateInstance(
                budgetType,
                System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic,
                binder: null,
                args: new object[] { 4L },
                culture: null)!;
            System.Reflection.MethodInfo method = utilities.GetMethod(
                "TryReadPartChartData",
                System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static)!;

            ExcelChartData? data = (ExcelChartData?)method.Invoke(null, new object[] { chartPart, sheet, budget });

            Assert.NotNull(data);
            ExcelChartSeries series = Assert.Single(data!.Series);
            Assert.Equal(new[] { 1D, 2D }, series.XValues);
            Assert.Equal(new[] { 10D, 20D }, series.Values);
        }

        [Fact]
        public void ExcelRange_ImageExportDoesNotRechargeMaterializedScatterYValues() {
            const uint pointsPerSeries = 200_000U;
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("ScatterXYBudget");
            for (int column = 1; column <= 8; column++) {
                sheet.Cell(1, column).Value(column);
            }
            sheet.AddChart(OfficeChartType.Scatter, ExcelChartDataRange.From(new[] {
                    new ExcelChartSeriesRange("One", "A1:A1", "B1:B1"),
                    new ExcelChartSeriesRange("Two", "C1:C1", "D1:D1"),
                    new ExcelChartSeriesRange("Three", "E1:E1", "F1:F1"),
                    new ExcelChartSeriesRange("Four", "G1:G1", "H1:H1")
                }),
                new ExcelChartOptions { Column = 10, Title = "XY budget", Width = OfficeLength.Pixels(260), Height = OfficeLength.Pixels(170) });

            EditFirstChartPart(document, chartPart => {
                foreach (ScatterChartSeries chartSeries in chartPart.ChartSpace!.Descendants<ScatterChartSeries>()) {
                    ReplaceWithLargeNumberCache(chartSeries.GetFirstChild<XValues>()!.GetFirstChild<NumberReference>()!, pointsPerSeries);
                    ReplaceWithLargeNumberCache(chartSeries.GetFirstChild<YValues>()!.GetFirstChild<NumberReference>()!, pointsPerSeries);
                }
            });
            OfficeIMO.Excel.OpenXml.ExcelPartRef chartPart = GetFirstChartPartRef(document);

            string[] categories = new string[(int)pointsPerSeries];
            double[] values = new double[(int)pointsPerSeries];
            var input = new ExcelChartData(
                categories,
                Enumerable.Range(1, 4).Select(index => new ExcelChartSeries("Series " + index, values, OfficeChartType.Scatter)));

            ExcelChartData result = ExcelChartUtils.ApplyScatterSeriesXValues(chartPart, input, sheet);

            Assert.All(result.Series, series => {
                Assert.NotNull(series.XValues);
                Assert.Equal((int)pointsPerSeries, series.XValues!.Count);
            });
        }

        [Fact]
        public void ExcelRange_ImageExportDoesNotChargeReferencedSeriesNamesToDataPointBudget() {
            using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
            ExcelSheet sheet = document.AddSheet("CaptionBudget");
            sheet.Cell(1, 1).Value(1D);
            sheet.Cell(2, 1).Value(2D);
            sheet.Cell(1, 2).Value("Referenced caption");
            sheet.Cell(1, 3).Value(10D);
            sheet.Cell(2, 3).Value(20D);
            sheet.AddChart(OfficeChartType.Scatter, ExcelChartDataRange.From(new[] { new ExcelChartSeriesRange("Placeholder", "A1:A2", "C1:C2") }),
                new ExcelChartOptions { Column = 5, Title = "Budget", Width = OfficeLength.Pixels(260), Height = OfficeLength.Pixels(170) });
            EditFirstChartPart(document, editedPart => {
                ScatterChartSeries chartSeries = editedPart.ChartSpace!.Descendants<ScatterChartSeries>().First();
                SeriesText seriesText = chartSeries.GetFirstChild<SeriesText>()!;
                seriesText.RemoveAllChildren();
                seriesText.Append(new StringReference(new Formula("CaptionBudget!$B$1")));
            });
            OfficeIMO.Excel.OpenXml.ExcelPartRef chartPart = GetFirstChartPartRef(document);

            Type utilities = typeof(ExcelDocument).Assembly.GetType("OfficeIMO.Excel.ExcelChartUtils")!;
            Type budgetType = utilities.GetNestedType("ChartDataPointBudget", System.Reflection.BindingFlags.NonPublic)!;
            object budget = Activator.CreateInstance(
                budgetType,
                System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic,
                binder: null,
                args: new object[] { 4L },
                culture: null)!;
            System.Reflection.MethodInfo method = utilities.GetMethod(
                "TryReadPartChartData",
                System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static)!;

            ExcelChartData? data = (ExcelChartData?)method.Invoke(null, new object[] { chartPart, sheet, budget });

            Assert.NotNull(data);
            ExcelChartSeries series = Assert.Single(data!.Series);
            Assert.Equal("Referenced caption", series.Name);
            Assert.Equal(new[] { 1D, 2D }, series.XValues);
            Assert.Equal(new[] { 10D, 20D }, series.Values);
        }

        private static object CreateChartDataPointBudget(Type utilities) {
            Type budgetType = utilities.GetNestedType("ChartDataPointBudget", System.Reflection.BindingFlags.NonPublic)!;
            return Activator.CreateInstance(budgetType, nonPublic: true)!;
        }

        private static void ReplaceWithLargeNumberCache(NumberReference reference, uint pointCount) {
            reference.RemoveAllChildren();
            reference.Append(new NumberingCache(
                new PointCount { Val = pointCount },
                new NumericPoint(new NumericValue("1")) { Index = 0U }));
        }

        private static void ReplaceChartAnchorWithTwoCell(
            ExcelDocument document,
            Xdr.FromMarker fromMarker,
            Xdr.ToMarker toMarker) {
            EditFirstDrawingsPart(document, drawingsPart => {
                Xdr.OneCellAnchor oneCellAnchor = Assert.Single(drawingsPart.WorksheetDrawing!.Elements<Xdr.OneCellAnchor>(),
                    anchor => anchor.GetFirstChild<Xdr.GraphicFrame>() != null);
                Xdr.GraphicFrame frame = oneCellAnchor.GetFirstChild<Xdr.GraphicFrame>()!;
                frame.Remove();
                oneCellAnchor.Remove();
                drawingsPart.WorksheetDrawing.Append(new Xdr.TwoCellAnchor(
                    fromMarker,
                    toMarker,
                    frame,
                    new Xdr.ClientData()));
            });
        }

        [Fact]
        public void ExcelRange_ImageExportUsesReferencedValuesWhenVerticalSeriesIsNonAdjacent() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("VerticalGap");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Wrong");
            sheet.Cell(1, 3).Value("Actual");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(4, 1).Value("Mar");
            sheet.Cell(2, 2).Value(999);
            sheet.Cell(3, 2).Value(999);
            sheet.Cell(4, 2).Value(999);
            sheet.Cell(2, 3).Value(10);
            sheet.Cell(3, 3).Value(20);
            sheet.Cell(4, 3).Value(30);
            sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5, Width = OfficeLength.Pixels(260), Height = OfficeLength.Pixels(170), Title = "Vertical Gap" });
            SetFirstBarSeriesValueFormula(document, "VerticalGap!$C$2:$C$4");

            ExcelVisualChart visualChart = Assert.Single(sheet.Range("A1:H10").CreateVisualSnapshot(new ExcelImageExportOptions { Gridlines = null }).Charts);

            OfficeSeries series = Assert.Single(visualChart.Snapshot.Data.Series);
            Assert.Equal(new[] { 10D, 20D, 30D }, series.Values);
        }

        [Fact]
        public void ExcelRange_ImageExportPreservesScatterCacheOrderInMixedCharts() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ComboScatter");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Sales");
            sheet.Cell(1, 3).Value("Trend");
            sheet.Cell(1, 4).Value("Trend X");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(2, 2).Value(10);
            sheet.Cell(3, 2).Value(20);
            sheet.Cell(2, 3).Value(30);
            sheet.Cell(3, 3).Value(40);
            sheet.Cell(2, 4).Value(100);
            sheet.Cell(3, 4).Value(200);
            sheet.AddChart(OfficeChartType.ColumnClustered, "A1:C3", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 6, Width = OfficeLength.Pixels(260), Height = OfficeLength.Pixels(170), Title = "Combo Scatter" });
            ConvertSecondBarSeriesToScatter(document);

            ExcelVisualChart visualChart = Assert.Single(sheet.Range("A1:J10").CreateVisualSnapshot(new ExcelImageExportOptions { Gridlines = null }).Charts);

            Assert.Equal(new[] { 10D, 20D }, visualChart.Snapshot.Data.Series[0].Values);
            Assert.Null(visualChart.Snapshot.Data.Series[0].XValues);
            Assert.Equal(new[] { 30D, 40D }, visualChart.Snapshot.Data.Series[1].Values);
            Assert.Equal(new[] { 100D, 200D }, visualChart.Snapshot.Data.Series[1].XValues);
        }

        [Fact]
        public void ExcelRange_ImageExportReportsUnsupportedMixedCategoryAndScatterAxes() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ComboScatter");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Sales");
            sheet.Cell(1, 3).Value("Trend");
            sheet.Cell(1, 4).Value("Trend X");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(2, 2).Value(10);
            sheet.Cell(3, 2).Value(20);
            sheet.Cell(2, 3).Value(30);
            sheet.Cell(3, 3).Value(40);
            sheet.Cell(2, 4).Value(100);
            sheet.Cell(3, 4).Value(200);
            sheet.AddChart(OfficeChartType.ColumnClustered, "A1:C3", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 6, Width = OfficeLength.Pixels(260), Height = OfficeLength.Pixels(170), Title = "Combo Scatter" });
            ConvertSecondBarSeriesToScatter(document);

            OfficeImageExportResult result = sheet.Range("A1:J10").ToImage(
                new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png, Gridlines = null });

            Assert.Contains(result.Diagnostics, diagnostic =>
                diagnostic.Code == OfficeDiagnosticCodes.UnsupportedChart
                && diagnostic.Message.Contains("incompatible category and scatter axis models", StringComparison.Ordinal));
        }

        [Fact]
        public void ExcelRange_ImageExportReadsNumericCategoryReferences() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("NumericCats");
            sheet.Cell(1, 1).Value("Week");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value(1);
            sheet.Cell(3, 1).Value(2);
            sheet.Cell(4, 1).Value(3);
            sheet.Cell(2, 2).Value(10);
            sheet.Cell(3, 2).Value(20);
            sheet.Cell(4, 2).Value(30);
            sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(260), Height = OfficeLength.Pixels(170), Title = "Numeric Cats" });
            ReplaceFirstChartCategoryWithNumberReference(document, "NumericCats!$A$2:$A$4", 1D, 2D, 3D);

            ExcelVisualChart visualChart = Assert.Single(sheet.Range("A1:H10").CreateVisualSnapshot(new ExcelImageExportOptions { Gridlines = null }).Charts);

            Assert.Equal(new[] { "1", "2", "3" }, visualChart.Snapshot.Data.Categories);
            OfficeSeries series = Assert.Single(visualChart.Snapshot.Data.Series);
            Assert.Equal("Actual", series.Name);
            Assert.Equal(new[] { 10D, 20D, 30D }, series.Values);
        }

        [Fact]
        public void ExcelRange_ImageExportReadsRowOrientedChartReferences() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("RowChart");
            sheet.Cell(1, 2).Value("Jan");
            sheet.Cell(1, 3).Value("Feb");
            sheet.Cell(1, 4).Value("Mar");
            sheet.Cell(2, 1).Value("Actual");
            sheet.Cell(2, 2).Value(10);
            sheet.Cell(2, 3).Value(20);
            sheet.Cell(2, 4).Value(30);
            sheet.Cell(5, 1).Value("Month");
            sheet.Cell(5, 2).Value("Placeholder");
            sheet.Cell(6, 1).Value("Jan");
            sheet.Cell(6, 2).Value(1);
            sheet.Cell(7, 1).Value("Feb");
            sheet.Cell(7, 2).Value(2);
            sheet.Cell(8, 1).Value("Mar");
            sheet.Cell(8, 2).Value(3);
            sheet.AddChart(OfficeChartType.ColumnClustered, "A5:B8", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 6, Width = OfficeLength.Pixels(260), Height = OfficeLength.Pixels(170), Title = "Row Chart" });
            PointFirstChartAtHorizontalData(document);

            ExcelVisualChart visualChart = Assert.Single(sheet.Range("A1:J10").CreateVisualSnapshot(new ExcelImageExportOptions { Gridlines = null }).Charts);

            Assert.Equal(new[] { "Jan", "Feb", "Mar" }, visualChart.Snapshot.Data.Categories);
            OfficeSeries series = Assert.Single(visualChart.Snapshot.Data.Series);
            Assert.Equal("Actual", series.Name);
            Assert.Equal(new[] { 10D, 20D, 30D }, series.Values);

            ExcelChart chart = Assert.Single(sheet.Charts);
            chart.UpdateData(new OfficeChartData(
                new[] { "Apr", "May", "Jun" },
                new[] { new OfficeSeries("Forecast", new[] { 40D, 50D, 60D }) }));

            Assert.True(sheet.TryGetCellText(1, 2, out string? firstCategory));
            Assert.Equal("Apr", firstCategory);
            Assert.True(sheet.TryGetCellText(2, 1, out string? seriesName));
            Assert.Equal("Forecast", seriesName);
            Assert.True(sheet.TryGetCellText(2, 4, out string? lastValue));
            Assert.Equal("60", lastValue);
        }

        private static void ReplaceFirstChartCategoryWithNumberReference(ExcelDocument document, string formula, params double[] values) {
            EditFirstChartPart(document, chartPart => {
                CategoryAxisData categoryAxisData = chartPart.ChartSpace!.Descendants<BarChartSeries>().First().GetFirstChild<CategoryAxisData>()!;
                categoryAxisData.RemoveAllChildren<StringReference>();
                categoryAxisData.RemoveAllChildren<NumberReference>();
                categoryAxisData.Append(new NumberReference(new Formula(formula), CreateNumberingCache(values)));
            });
        }

        private static void PointFirstChartAtHorizontalData(ExcelDocument document) {
            EditFirstChartPart(document, chartPart => {
                BarChartSeries series = chartPart.ChartSpace!.Descendants<BarChartSeries>().First();

                SeriesText seriesText = series.GetFirstChild<SeriesText>()!;
                seriesText.RemoveAllChildren<StringReference>();
                seriesText.Append(new StringReference(new Formula("RowChart!$A$2")));

                CategoryAxisData categoryAxisData = series.GetFirstChild<CategoryAxisData>()!;
                StringReference categoryReference = categoryAxisData.GetFirstChild<StringReference>()!;
                categoryReference.Formula = new Formula("RowChart!$B$1:$D$1");

                NumberReference valueReference = series.GetFirstChild<Values>()!.GetFirstChild<NumberReference>()!;
                valueReference.Formula = new Formula("RowChart!$B$2:$D$2");
            });
        }

        private static void SetScatterChartSeriesIndexes(ExcelDocument document, params uint[] indexes) {
            EditFirstChartPart(document, chartPart => {
                ScatterChartSeries[] series = chartPart.ChartSpace!.Descendants<ScatterChartSeries>().ToArray();
                for (int i = 0; i < series.Length && i < indexes.Length; i++) {
                    DocumentFormat.OpenXml.Drawing.Charts.Index index = series[i].GetFirstChild<DocumentFormat.OpenXml.Drawing.Charts.Index>() ?? new DocumentFormat.OpenXml.Drawing.Charts.Index();
                    index.Val = indexes[i];
                    if (index.Parent == null) {
                        series[i].InsertAt(index, 0);
                    }

                    Order order = series[i].GetFirstChild<Order>() ?? new Order();
                    order.Val = indexes[i];
                    if (order.Parent == null) {
                        series[i].InsertAfter(order, index);
                    }
                }

            });
        }

        private static void SetChartSeriesIndexes(ExcelDocument document, params uint[] indexes) {
            EditFirstChartPart(document, chartPart => {
                OpenXmlCompositeElement[] series = chartPart.ChartSpace!
                    .Descendants<OpenXmlCompositeElement>()
                    .Where(element => element is BarChartSeries || element is LineChartSeries || element is ScatterChartSeries || element is AreaChartSeries)
                    .ToArray();
                for (int i = 0; i < series.Length && i < indexes.Length; i++) {
                    DocumentFormat.OpenXml.Drawing.Charts.Index index = series[i].GetFirstChild<DocumentFormat.OpenXml.Drawing.Charts.Index>() ?? new DocumentFormat.OpenXml.Drawing.Charts.Index();
                    index.Val = indexes[i];
                    if (index.Parent == null) {
                        series[i].InsertAt(index, 0);
                    }

                    Order order = series[i].GetFirstChild<Order>() ?? new Order();
                    order.Val = indexes[i];
                    if (order.Parent == null) {
                        series[i].InsertAfter(order, index);
                    }
                }

            });
        }

        private static void SetFirstBarSeriesValueFormula(ExcelDocument document, string formula) {
            EditFirstChartPart(document, chartPart => {
                BarChartSeries series = chartPart.ChartSpace!.Descendants<BarChartSeries>().First();
                NumberReference reference = series.GetFirstChild<Values>()?.GetFirstChild<NumberReference>() ?? new NumberReference();
                reference.Formula = new Formula(formula);
                Values values = series.GetFirstChild<Values>() ?? new Values();
                if (reference.Parent == null) {
                    values.Append(reference);
                }

                if (values.Parent == null) {
                    series.Append(values);
                }

            });
        }

        private static void SetFirstScatterStyle(ExcelDocument document, ScatterStyleValues styleValue) {
            EditFirstChartPart(document, chartPart => {
                ScatterChart scatterChart = chartPart.ChartSpace!.Descendants<ScatterChart>().First();
                ScatterStyle style = scatterChart.GetFirstChild<ScatterStyle>() ?? new ScatterStyle();
                style.Val = styleValue;
                if (style.Parent == null) {
                    scatterChart.InsertAt(style, 0);
                }

            });
        }

        private static void SetFirstChartAnchorOffset(ExcelDocument document, int offsetXPixels, int offsetYPixels) {
            EditFirstDrawingsPart(document, drawingsPart => {
                Xdr.OneCellAnchor anchor = drawingsPart.WorksheetDrawing!.Descendants<Xdr.OneCellAnchor>().First(item => item.GetFirstChild<Xdr.GraphicFrame>() != null);
                anchor.FromMarker!.ColumnOffset = new Xdr.ColumnOffset((offsetXPixels * 9525L).ToString(System.Globalization.CultureInfo.InvariantCulture));
                anchor.FromMarker.RowOffset = new Xdr.RowOffset((offsetYPixels * 9525L).ToString(System.Globalization.CultureInfo.InvariantCulture));
            });
        }

        private static void ConvertSecondBarSeriesToScatter(ExcelDocument document) {
            EditFirstChartPart(document, chartPart => {
                PlotArea plotArea = chartPart.ChartSpace!.Descendants<PlotArea>().First();
                BarChart barChart = plotArea.GetFirstChild<BarChart>()!;
                BarChartSeries secondSeries = barChart.Elements<BarChartSeries>().ElementAt(1);
                secondSeries.Remove();

                var scatterChart = new ScatterChart(new ScatterStyle { Val = ScatterStyleValues.LineMarker });
                scatterChart.Append(new ScatterChartSeries(
                    new DocumentFormat.OpenXml.Drawing.Charts.Index { Val = 1U },
                    new Order { Val = 1U },
                    new SeriesText(new NumericValue("Trend")),
                    new XValues(new NumberReference(
                        new Formula("ComboScatter!$D$2:$D$3"),
                        CreateNumberingCache(100D, 200D))),
                    new YValues(new NumberReference(
                        new Formula("ComboScatter!$C$2:$C$3"),
                        CreateNumberingCache(30D, 40D)))));

                foreach (AxisId axisId in barChart.Elements<AxisId>()) {
                    scatterChart.Append((AxisId)axisId.CloneNode(true));
                }

                plotArea.InsertAfter(scatterChart, barChart);
            });
        }

        private static NumberingCache CreateNumberingCache(params double[] values) {
            var cache = new NumberingCache(new FormatCode("General"), new PointCount { Val = (uint)values.Length });
            for (int i = 0; i < values.Length; i++) {
                cache.Append(new NumericPoint(new NumericValue(values[i].ToString(System.Globalization.CultureInfo.InvariantCulture))) { Index = (uint)i });
            }

            return cache;
        }

        [Fact]
        public void ExcelRange_ImageExportIncludesChartsThatOverlapSelectedRange() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ChartOverlap");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(10);
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(3, 2).Value(20);
            sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B3", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1, Width = OfficeLength.Pixels(260), Height = OfficeLength.Pixels(170), Title = "Overlap" });

            ExcelRangeVisualInfo snapshot = sheet.Range("B1:D8").CreateVisualSnapshot(new ExcelImageExportOptions { Gridlines = null });
            ExcelVisualChart visualChart = Assert.Single(snapshot.Charts);

            Assert.True(visualChart.X < 0D);
            Assert.True(visualChart.X + visualChart.Width > 0D);
        }

        [Fact]
        public void ExcelRange_ImageExportHonorsChartAnchorOffsets() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ChartOffset");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(10);
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(3, 2).Value(20);
            sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B3", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 2, Width = OfficeLength.Pixels(160), Height = OfficeLength.Pixels(90), Title = "Offset" });
            SetFirstChartAnchorOffset(document, offsetXPixels: 23, offsetYPixels: 17);

            ExcelVisualChart visualChart = Assert.Single(sheet.Range("A1:D8").CreateVisualSnapshot(new ExcelImageExportOptions { Gridlines = null }).Charts);

            Assert.Equal(23, visualChart.Snapshot.OffsetX.ToPixels());
            Assert.Equal(17, visualChart.Snapshot.OffsetY.ToPixels());
            Assert.True(visualChart.X > 80D, $"Expected the chart X coordinate to include the from-marker offset. X={visualChart.X}");
            Assert.Equal(17D, visualChart.Y, precision: 0);
        }

        [Fact]
        public void ExcelRange_ImageExportCarriesChartBodyTextColorsIntoSharedRenderer() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ChartBodyText");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(120);
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(3, 2).Value(180);
            sheet.Cell(4, 1).Value("Mar");
            sheet.Cell(4, 2).Value(160);
            ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(265), Height = OfficeLength.Pixels(170), Title = "Body Text" });
            chart.LegendTextStyle(color: OfficeColor.Parse("0F766E"));
            chart.DataLabels(
                showLegendKey: false,
                showValue: true,
                showCategoryName: false,
                showSeriesName: false,
                showPercent: false,
                position: OfficeChartDataLabelPosition.OutsideEnd,
                numberFormat: "0");
            chart.DataLabelTextStyle(color: OfficeColor.Parse("EA580C"));

            ExcelRange range = sheet.Range("A1:H9");
            var options = new ExcelImageExportOptions { Gridlines = null, Scale = 3D };
            ExcelRangeVisualInfo snapshot = range.CreateVisualSnapshot(options);
            ExcelVisualChart visualChart = Assert.Single(snapshot.Charts);
            OfficeImageExportResult png = range.ToImage(options.WithFormat(OfficeImageExportFormat.Png));
            string svg = System.Text.Encoding.UTF8.GetString(range.ToImage(options.WithFormat(OfficeIMO.OfficeImageExportFormat.Svg)).Bytes);

            Assert.NotNull(visualChart.Snapshot.Style);
            Assert.Equal(OfficeColor.FromRgb(15, 118, 110), visualChart.Snapshot.Style!.LegendTextColor);
            Assert.Equal(OfficeColor.FromRgb(234, 88, 12), visualChart.Snapshot.Style.DataLabelTextColor);
            Assert.DoesNotContain(png.Diagnostics, diagnostic => diagnostic.Code == ExcelImageExportDiagnosticCodes.ChartTextStyleApproximation);
            Assert.DoesNotContain(png.Diagnostics, diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
            Assert.Contains("#0F766E", svg, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("#EA580C", svg, StringComparison.OrdinalIgnoreCase);
            Assert.True(OfficePngReader.TryDecode(png.Bytes, out OfficeRasterImage? rendered));
            Assert.NotNull(rendered);
            Assert.True(
                ContainsPixelNear(
                    rendered!,
                    visualChart.X * options.Scale,
                    visualChart.Y * options.Scale,
                    (visualChart.X + visualChart.Width) * options.Scale,
                    (visualChart.Y + visualChart.Height) * options.Scale,
                    OfficeColor.FromRgb(15, 118, 110),
                    tolerance: 42),
                "Expected the exported chart to include the authored legend text color.");
            Assert.True(
                ContainsPixelNear(
                    rendered!,
                    visualChart.X * options.Scale,
                    visualChart.Y * options.Scale,
                    (visualChart.X + visualChart.Width) * options.Scale,
                    (visualChart.Y + visualChart.Height) * options.Scale,
                    OfficeColor.FromRgb(234, 88, 12),
                    tolerance: 42),
                "Expected the exported chart to include the authored data-label text color.");
        }

        [Fact]
        public void ExcelRange_ImageExportCarriesChartDataLabelShapeStyleIntoSharedRenderer() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ChartLabelBox");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(120);
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(3, 2).Value(180);
            sheet.Cell(4, 1).Value("Mar");
            sheet.Cell(4, 2).Value(160);
            ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(265), Height = OfficeLength.Pixels(170), Title = "Label Boxes" });
            chart.DataLabels(
                showLegendKey: false,
                showValue: true,
                showCategoryName: false,
                showSeriesName: false,
                showPercent: false,
                position: OfficeChartDataLabelPosition.OutsideEnd,
                numberFormat: "0");
            chart.DataLabelShapeStyle(fillColor: OfficeColor.Parse("FDE68A"), lineColor: OfficeColor.Parse("B45309"), lineWidth: OfficeLength.Points(1.5D));
            chart.DataLabelTextStyle(color: OfficeColor.Parse("7C2D12"), bold: true);

            ExcelRange range = sheet.Range("A1:H9");
            var options = new ExcelImageExportOptions { Gridlines = null, Scale = 3D };
            ExcelRangeVisualInfo snapshot = range.CreateVisualSnapshot(options);
            ExcelVisualChart visualChart = Assert.Single(snapshot.Charts);
            OfficeImageExportResult png = range.ToImage(options.WithFormat(OfficeImageExportFormat.Png));
            string svg = System.Text.Encoding.UTF8.GetString(range.ToImage(options.WithFormat(OfficeIMO.OfficeImageExportFormat.Svg)).Bytes);

            Assert.NotNull(visualChart.Snapshot.Style);
            Assert.Equal(OfficeColor.FromRgb(253, 230, 138), visualChart.Snapshot.Style!.DataLabelFillColor);
            Assert.Equal(OfficeColor.FromRgb(180, 83, 9), visualChart.Snapshot.Style.DataLabelBorderColor);
            Assert.Equal(1.5D, visualChart.Snapshot.Style.DataLabelBorderWidth!.Value.ToPoints(), 3);
            Assert.Equal(OfficeColor.FromRgb(124, 45, 18), visualChart.Snapshot.Style.DataLabelTextColor);
            Assert.DoesNotContain(png.Diagnostics, diagnostic => diagnostic.Code == ExcelImageExportDiagnosticCodes.ChartSeriesStyleApproximation);
            Assert.DoesNotContain(png.Diagnostics, diagnostic => diagnostic.Code == ExcelImageExportDiagnosticCodes.ChartTextStyleApproximation);
            Assert.DoesNotContain(png.Diagnostics, diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
            Assert.Contains("#FDE68A", svg, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("#B45309", svg, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("#7C2D12", svg, StringComparison.OrdinalIgnoreCase);
            Assert.True(OfficePngReader.TryDecode(png.Bytes, out OfficeRasterImage? rendered));
            Assert.NotNull(rendered);
            Assert.True(
                ContainsPixelNear(
                    rendered!,
                    visualChart.X * options.Scale,
                    visualChart.Y * options.Scale,
                    (visualChart.X + visualChart.Width) * options.Scale,
                    (visualChart.Y + visualChart.Height) * options.Scale,
                    OfficeColor.FromRgb(253, 230, 138),
                    tolerance: 28),
                "Expected the exported chart to include the authored data-label fill color.");
            Assert.True(
                ContainsPixelNear(
                    rendered!,
                    visualChart.X * options.Scale,
                    visualChart.Y * options.Scale,
                    (visualChart.X + visualChart.Width) * options.Scale,
                    (visualChart.Y + visualChart.Height) * options.Scale,
                    OfficeColor.FromRgb(180, 83, 9),
                    tolerance: 42),
                "Expected the exported chart to include the authored data-label border color.");
        }

        [Fact]
        public void ExcelRange_ImageExportResolvesChartSeriesThemeColorsThroughSharedResolver() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ChartThemeColor");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(120);
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(3, 2).Value(180);
            sheet.Cell(4, 1).Value("Mar");
            sheet.Cell(4, 2).Value(160);
            sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(265), Height = OfficeLength.Pixels(170), Title = "Theme Series" });
            SetFirstChartSeriesSchemeFill(document, A.SchemeColorValues.Accent2);

            ExcelRange range = sheet.Range("A1:H9");
            var options = new ExcelImageExportOptions { Gridlines = null, Scale = 3D };
            ExcelRangeVisualInfo snapshot = range.CreateVisualSnapshot(options);
            ExcelVisualChart visualChart = Assert.Single(snapshot.Charts);
            OfficeImageExportResult png = range.ToImage(options.WithFormat(OfficeImageExportFormat.Png));
            string svg = System.Text.Encoding.UTF8.GetString(range.ToImage(options.WithFormat(OfficeIMO.OfficeImageExportFormat.Svg)).Bytes);

            Assert.Equal("DC7536", visualChart.Snapshot.Data.Series[0].Color?.ToRgbHex());
            Assert.DoesNotContain(png.Diagnostics, diagnostic => diagnostic.Code == ExcelImageExportDiagnosticCodes.ChartSeriesStyleApproximation);
            Assert.DoesNotContain(png.Diagnostics, diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
            Assert.Contains("#DC7536", svg, StringComparison.OrdinalIgnoreCase);
            Assert.True(OfficePngReader.TryDecode(png.Bytes, out OfficeRasterImage? rendered));
            Assert.NotNull(rendered);
            Assert.True(
                ContainsPixelNear(
                    rendered!,
                    visualChart.X * options.Scale,
                    visualChart.Y * options.Scale,
                    (visualChart.X + visualChart.Width) * options.Scale,
                    (visualChart.Y + visualChart.Height) * options.Scale,
                    OfficeColor.FromRgb(220, 117, 54),
                    tolerance: 8),
                "Expected the exported chart to include the workbook theme accent2 series color.");
        }

        [Fact]
        public void ExcelRange_ImageExportCarriesChartAxisTextColorIntoSharedRenderer() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ChartAxisText");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(120);
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(3, 2).Value(180);
            sheet.Cell(4, 1).Value("Mar");
            sheet.Cell(4, 2).Value(160);
            ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(265), Height = OfficeLength.Pixels(170), Title = "Axis Text" });
            chart.CategoryAxisTitle("Month");
            chart.ValueAxisTitle("Actual");
            chart.CategoryAxisLabelTextStyle(color: OfficeColor.Parse("7C3AED"));
            chart.ValueAxisLabelTextStyle(color: OfficeColor.Parse("7C3AED"));
            chart.CategoryAxisTitleTextStyle(color: OfficeColor.Parse("DC2626"));
            chart.ValueAxisTitleTextStyle(color: OfficeColor.Parse("DC2626"));

            ExcelRange range = sheet.Range("A1:H9");
            var options = new ExcelImageExportOptions { Gridlines = null, Scale = 3D };
            ExcelRangeVisualInfo snapshot = range.CreateVisualSnapshot(options);
            ExcelVisualChart visualChart = Assert.Single(snapshot.Charts);
            OfficeImageExportResult png = range.ToImage(options.WithFormat(OfficeImageExportFormat.Png));
            string svg = System.Text.Encoding.UTF8.GetString(range.ToImage(options.WithFormat(OfficeIMO.OfficeImageExportFormat.Svg)).Bytes);

            Assert.NotNull(visualChart.Snapshot.Style);
            Assert.Equal(OfficeColor.FromRgb(124, 58, 237), visualChart.Snapshot.Style!.MutedTextColor);
            Assert.Equal(OfficeColor.FromRgb(220, 38, 38), visualChart.Snapshot.Style.AxisTitleColor);
            Assert.DoesNotContain(png.Diagnostics, diagnostic => diagnostic.Code == ExcelImageExportDiagnosticCodes.ChartTextStyleApproximation);
            Assert.DoesNotContain(png.Diagnostics, diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
            Assert.Contains("#7C3AED", svg, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("#DC2626", svg, StringComparison.OrdinalIgnoreCase);
            Assert.True(OfficePngReader.TryDecode(png.Bytes, out OfficeRasterImage? rendered));
            Assert.NotNull(rendered);
            Assert.True(
                ContainsPixelNear(
                    rendered!,
                    visualChart.X * options.Scale,
                    visualChart.Y * options.Scale,
                    (visualChart.X + visualChart.Width) * options.Scale,
                    (visualChart.Y + visualChart.Height) * options.Scale,
                    OfficeColor.FromRgb(124, 58, 237),
                    tolerance: 42),
                "Expected the exported chart to include the authored axis label text color.");
            Assert.True(
                ContainsPixelNear(
                    rendered!,
                    visualChart.X * options.Scale,
                    visualChart.Y * options.Scale,
                    (visualChart.X + visualChart.Width) * options.Scale,
                    (visualChart.Y + visualChart.Height) * options.Scale,
                    OfficeColor.FromRgb(220, 38, 38),
                    tolerance: 42),
                "Expected the exported chart to include the authored axis title text color.");
        }

        [Fact]
        public void ExcelRange_ImageExportCarriesChartTextFontSizesIntoSharedRenderer() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ChartTextSizes");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(120);
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(3, 2).Value(180);
            sheet.Cell(4, 1).Value("Mar");
            sheet.Cell(4, 2).Value(160);
            ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(265), Height = OfficeLength.Pixels(170), Title = "Text Sizes" });
            chart.Legend(OfficeChartLegendPosition.Right);
            chart.LegendTextStyle(fontSize: OfficeLength.Points(9D), color: OfficeColor.Parse("0F766E"));
            chart.DataLabels(
                showLegendKey: false,
                showValue: true,
                showCategoryName: false,
                showSeriesName: false,
                showPercent: false,
                position: OfficeChartDataLabelPosition.OutsideEnd,
                numberFormat: "0");
            chart.DataLabelTextStyle(fontSize: OfficeLength.Points(11D), color: OfficeColor.Parse("0F766E"));
            chart.CategoryAxisLabelTextStyle(fontSize: OfficeLength.Points(8D), color: OfficeColor.Parse("7C3AED"));
            chart.ValueAxisLabelTextStyle(fontSize: OfficeLength.Points(8D), color: OfficeColor.Parse("7C3AED"));
            chart.CategoryAxisTitle("Month")
                .ValueAxisTitle("Actual")
                .CategoryAxisTitleTextStyle(fontSize: OfficeLength.Points(10D))
                .ValueAxisTitleTextStyle(fontSize: OfficeLength.Points(10D));

            ExcelRange range = sheet.Range("A1:H9");
            var options = new ExcelImageExportOptions { Gridlines = null, Scale = 2D };
            ExcelRangeVisualInfo snapshot = range.CreateVisualSnapshot(options);
            ExcelVisualChart visualChart = Assert.Single(snapshot.Charts);
            OfficeImageExportResult png = range.ToImage(options.WithFormat(OfficeImageExportFormat.Png));
            string svg = System.Text.Encoding.UTF8.GetString(range.ToImage(options.WithFormat(OfficeIMO.OfficeImageExportFormat.Svg)).Bytes);

            Assert.NotNull(visualChart.Snapshot.Layout);
            Assert.Equal(9D, visualChart.Snapshot.Layout!.LegendFontSize.ToPoints(), 3);
            Assert.Equal(11D, visualChart.Snapshot.Layout.DataLabelFontSize.ToPoints(), 3);
            Assert.Equal(8D, visualChart.Snapshot.Layout.AxisLabelFontSize.ToPoints(), 3);
            Assert.Equal(10D, visualChart.Snapshot.Layout.AxisTitleFontSize!.Value.ToPoints(), 3);
            Assert.DoesNotContain(png.Diagnostics, diagnostic => diagnostic.Code == ExcelImageExportDiagnosticCodes.ChartTextStyleApproximation);
            Assert.DoesNotContain(png.Diagnostics, diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
            Assert.Contains("font-size=\"9\"", svg, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("font-size=\"11\"", svg, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("font-size=\"8\"", svg, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("font-size=\"10\"", svg, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void ExcelRange_ImageExportReportsUnresolvedChartFontFamilyFallback() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ChartFont");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(120);
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(3, 2).Value(180);
            sheet.Cell(4, 1).Value("Mar");
            sheet.Cell(4, 2).Value(160);
            ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(265), Height = OfficeLength.Pixels(170), Title = "Missing Font" });
            chart.TitleTextStyle(fontFamily: "OfficeIMO Missing Chart Font", color: OfficeColor.Parse("BE123C"));

            OfficeImageExportResult png = sheet.Range("A1:H9").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png, Gridlines = null, Scale = 2D });

            OfficeDiagnostic diagnostic = Assert.Single(
                png.Diagnostics,
                item => item.Code ==
                        OfficeImageExportDiagnosticCodes.FontSubstituted &&
                        item.Location == "ChartFont!" + chart.Name &&
                        item.Message.Contains(
                            "OfficeIMO Missing Chart Font",
                            StringComparison.Ordinal));
            Assert.Equal(OfficeDiagnosticSeverity.Warning, diagnostic.Severity);
            Assert.Equal("ChartFont!" + chart.Name, diagnostic.Location);
            Assert.Contains("OfficeIMO Missing Chart Font", diagnostic.Message);
            Assert.DoesNotContain(png.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ChartTextStyleApproximation);
            Assert.DoesNotContain(png.Diagnostics, item => item.Severity == OfficeDiagnosticSeverity.Error);
        }

        [Fact]
        public void ExcelRange_ImageExportUsesCallerScopedChartFont() {
            OfficeTrueTypeFont? font = OfficeTrueTypeFont.TryLoadDefault();
            string? fontPath = font?.SourcePath;
            if (font == null || string.IsNullOrWhiteSpace(fontPath)) return;

            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ChartFont");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(120);
            ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B2", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(265), Height = OfficeLength.Pixels(170), Title = "Scoped Font" });
            chart.TitleTextStyle(
                fontFamily: "OfficeIMO Scoped Chart Font",
                color: OfficeColor.Parse("BE123C"));
            var options = new ExcelImageExportOptions {
                Gridlines = null
            };
            options.Fonts.Add(
                "OfficeIMO Scoped Chart Font",
                File.ReadAllBytes(fontPath));
            options.Fonts.Add(
                "OfficeIMO Scoped Chart Font",
                File.ReadAllBytes(fontPath), OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold));
            options.Fonts.Add(
                "OfficeIMO Scoped Chart Font",
                File.ReadAllBytes(fontPath), OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Italic));
            options.Fonts.Add(
                "OfficeIMO Scoped Chart Font",
                File.ReadAllBytes(fontPath), OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold | OfficeFontStyle.Italic));

            OfficeImageExportResult svg = sheet.Range("A1:H9")
                .ToImage(options.WithFormat(OfficeImageExportFormat.Svg));

            Assert.DoesNotContain(
                svg.Diagnostics,
                item => item.Code ==
                        OfficeImageExportDiagnosticCodes.FontSubstituted &&
                        item.Location == "ChartFont!" + chart.Name &&
                        item.Message.Contains(
                            "OfficeIMO Scoped Chart Font",
                            StringComparison.Ordinal));
            Assert.Contains(
                "OfficeIMO Scoped Chart Font",
                Encoding.UTF8.GetString(svg.Bytes));
        }

        [Fact]
        public void ExcelRange_ImageExportCarriesChartVerticalValueAxisNumberFormatIntoSharedRenderer() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ChartAxisFormat");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(1200);
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(3, 2).Value(1800);
            sheet.Cell(4, 1).Value("Mar");
            sheet.Cell(4, 2).Value(1600);
            ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(265), Height = OfficeLength.Pixels(170), Title = "Axis Format" });
            chart.ValueAxisNumberFormat("#,##0.0");

            ExcelRange range = sheet.Range("A1:H9");
            var options = new ExcelImageExportOptions { Gridlines = null, Scale = 2D };
            ExcelRangeVisualInfo snapshot = range.CreateVisualSnapshot(options);
            ExcelVisualChart visualChart = Assert.Single(snapshot.Charts);
            OfficeImageExportResult png = range.ToImage(options.WithFormat(OfficeImageExportFormat.Png));
            string svg = System.Text.Encoding.UTF8.GetString(range.ToImage(options.WithFormat(OfficeIMO.OfficeImageExportFormat.Svg)).Bytes);

            Assert.NotNull(visualChart.Snapshot.Layout);
            Assert.Equal("#,##0.0", visualChart.Snapshot.Layout!.VerticalAxisNumberFormat);
            Assert.Null(visualChart.Snapshot.Layout.HorizontalAxisNumberFormat);
            Assert.DoesNotContain(png.Diagnostics, diagnostic => diagnostic.Code == ExcelImageExportDiagnosticCodes.ChartAxisNumberFormatApproximation);
            Assert.DoesNotContain(png.Diagnostics, diagnostic => diagnostic.Code == ExcelImageExportDiagnosticCodes.ChartCategoryAxisNumberFormatUnsupported);
            Assert.DoesNotContain(png.Diagnostics, diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
            Assert.Contains("2,000.0", svg, StringComparison.Ordinal);
            Assert.Contains("1,000.0", svg, StringComparison.Ordinal);
            Assert.Contains("0.0", svg, StringComparison.Ordinal);
        }

        [Fact]
        public void ExcelRange_ImageExportCarriesChartHorizontalBarValueAxisNumberFormatIntoSharedRenderer() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ChartBarAxisFormat");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(1200);
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(3, 2).Value(1800);
            sheet.Cell(4, 1).Value("Mar");
            sheet.Cell(4, 2).Value(1600);
            ExcelChart chart = sheet.AddChart(OfficeChartType.BarClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(265), Height = OfficeLength.Pixels(170), Title = "Bar Axis Format" });
            chart.ValueAxisNumberFormat("#,##0.0");

            ExcelRange range = sheet.Range("A1:H9");
            var options = new ExcelImageExportOptions { Gridlines = null, Scale = 2D };
            ExcelRangeVisualInfo snapshot = range.CreateVisualSnapshot(options);
            ExcelVisualChart visualChart = Assert.Single(snapshot.Charts);
            OfficeImageExportResult png = range.ToImage(options.WithFormat(OfficeImageExportFormat.Png));
            string svg = System.Text.Encoding.UTF8.GetString(range.ToImage(options.WithFormat(OfficeIMO.OfficeImageExportFormat.Svg)).Bytes);

            Assert.NotNull(visualChart.Snapshot.Layout);
            Assert.Equal("#,##0.0", visualChart.Snapshot.Layout!.HorizontalAxisNumberFormat);
            Assert.Null(visualChart.Snapshot.Layout.VerticalAxisNumberFormat);
            Assert.DoesNotContain(png.Diagnostics, diagnostic => diagnostic.Code == ExcelImageExportDiagnosticCodes.ChartAxisNumberFormatApproximation);
            Assert.DoesNotContain(png.Diagnostics, diagnostic => diagnostic.Code == ExcelImageExportDiagnosticCodes.ChartCategoryAxisNumberFormatUnsupported);
            Assert.DoesNotContain(png.Diagnostics, diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
            Assert.Contains("2,000.0", svg, StringComparison.Ordinal);
            Assert.Contains("0.0", svg, StringComparison.Ordinal);
        }

        [Fact]
        public void ExcelRange_ImageExportRendersSecondaryAxisChartSeriesWithoutApproximation() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("SecondaryAxis");
            OfficeChartData data = new(
                new[] { "Q1", "Q2", "Q3" },
                new[] {
                    new OfficeSeries("Sales", new[] { 120D, 180D, 160D }) {
                        ChartType = OfficeChartType.ColumnClustered,
                        AxisGroup = OfficeChartAxisGroup.Primary
                    },
                    new OfficeSeries("Margin", new[] { 0.12D, 0.18D, 0.16D }) {
                        ChartType = OfficeChartType.Line,
                        AxisGroup = OfficeChartAxisGroup.Secondary
                    }
                });
            sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(265), Height = OfficeLength.Pixels(170), Title = "Combo" });

            ExcelRange range = sheet.Range("A1:H9");
            ExcelRangeVisualInfo snapshot = range.CreateVisualSnapshot(
                new ExcelImageExportOptions { Gridlines = null, Scale = 2D });
            OfficeImageExportResult png = range.ToImage(
                new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png, Gridlines = null, Scale = 2D });

            ExcelVisualChart visualChart = Assert.Single(snapshot.Charts);
            OfficeSeries margin = Assert.Single(visualChart.Snapshot.Data.Series,
                series => series.Name == "Margin");
            Assert.Equal(OfficeChartAxisGroup.Secondary, margin.AxisGroup);
            Assert.DoesNotContain(png.Diagnostics,
                item => item.Code == ExcelImageExportDiagnosticCodes.ChartSecondaryAxisUnsupported);
            Assert.DoesNotContain(png.Diagnostics, item => item.Severity == OfficeDiagnosticSeverity.Error);
        }

        [Fact]
        public void ExcelRange_ImageExportReportsInvalidChartAxisNumberFormat() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ChartAxisFormatDiag");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(1200);
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(3, 2).Value(1800);
            sheet.Cell(4, 1).Value("Mar");
            sheet.Cell(4, 2).Value(1600);
            ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(265), Height = OfficeLength.Pixels(170), Title = "Axis Format Diagnostic" });
            chart.ValueAxisNumberFormat("0.0\"x");

            OfficeImageExportResult png = sheet.Range("A1:H9").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png, Gridlines = null, Scale = 2D });

            OfficeDiagnostic diagnostic = Assert.Single(png.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ChartAxisNumberFormatApproximation);
            Assert.Equal(OfficeDiagnosticSeverity.Warning, diagnostic.Severity);
            Assert.Equal("ChartAxisFormatDiag!" + chart.Name, diagnostic.Location);
            Assert.DoesNotContain(png.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ChartCategoryAxisNumberFormatUnsupported);
            Assert.DoesNotContain(png.Diagnostics, item => item.Severity == OfficeDiagnosticSeverity.Error);
        }

        [Fact]
        public void ExcelRange_ImageExportCarriesSimpleChartCategoryAxisNumberFormatIntoSharedRenderer() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ChartCategoryFormat");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value("1");
            sheet.Cell(2, 2).Value(1200);
            sheet.Cell(3, 1).Value("2");
            sheet.Cell(3, 2).Value(1800);
            sheet.Cell(4, 1).Value("3");
            sheet.Cell(4, 2).Value(1600);
            ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(265), Height = OfficeLength.Pixels(170), Title = "Category Axis Format" });
            chart.CategoryAxisNumberFormat("0.0");

            ExcelRange range = sheet.Range("A1:H9");
            var options = new ExcelImageExportOptions { Gridlines = null, Scale = 2D };
            ExcelRangeVisualInfo snapshot = range.CreateVisualSnapshot(options);
            ExcelVisualChart visualChart = Assert.Single(snapshot.Charts);
            OfficeImageExportResult png = range.ToImage(options.WithFormat(OfficeImageExportFormat.Png));
            string svg = System.Text.Encoding.UTF8.GetString(range.ToImage(options.WithFormat(OfficeIMO.OfficeImageExportFormat.Svg)).Bytes);

            Assert.Equal("0.0", visualChart.Snapshot.Layout!.CategoryAxisNumberFormat);
            Assert.DoesNotContain(png.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ChartCategoryAxisNumberFormatUnsupported);
            Assert.DoesNotContain(png.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ChartAxisNumberFormatApproximation);
            Assert.DoesNotContain(png.Diagnostics, item => item.Severity == OfficeDiagnosticSeverity.Error);
            Assert.Contains("1.0", svg, StringComparison.Ordinal);
            Assert.Contains("2.0", svg, StringComparison.Ordinal);
            Assert.Contains("3.0", svg, StringComparison.Ordinal);
        }

        [Fact]
        public void ExcelRange_ImageExportReportsInvalidChartCategoryAxisNumberFormat() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ChartCategoryFormatDiag");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value("1");
            sheet.Cell(2, 2).Value(1200);
            sheet.Cell(3, 1).Value("2");
            sheet.Cell(3, 2).Value(1800);
            sheet.Cell(4, 1).Value("3");
            sheet.Cell(4, 2).Value(1600);
            ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(265), Height = OfficeLength.Pixels(170), Title = "Category Axis Format Diagnostic" });
            chart.CategoryAxisNumberFormat("0.0\"x");

            OfficeImageExportResult png = sheet.Range("A1:H9").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png, Gridlines = null, Scale = 2D });

            OfficeDiagnostic diagnostic = Assert.Single(png.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ChartCategoryAxisNumberFormatUnsupported);
            Assert.Equal(OfficeDiagnosticSeverity.Warning, diagnostic.Severity);
            Assert.Equal("ChartCategoryFormatDiag!" + chart.Name, diagnostic.Location);
            Assert.DoesNotContain(png.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ChartAxisNumberFormatApproximation);
            Assert.DoesNotContain(png.Diagnostics, item => item.Severity == OfficeDiagnosticSeverity.Error);
        }

        [Fact]
        public void ExcelRange_ImageExportCarriesSuppressedCategoryAxisLabelsIntoSharedRenderer() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("NoCategoryLabels");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(120);
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(3, 2).Value(180);
            sheet.Cell(4, 1).Value("Mar");
            sheet.Cell(4, 2).Value(160);
            sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(265), Height = OfficeLength.Pixels(170), Title = "No Category Labels" })
                .CategoryAxisTickLabelPosition(OfficeChartAxisTickLabelPosition.None);

            ExcelRange range = sheet.Range("D1:H9");
            var options = new ExcelImageExportOptions { Gridlines = null, Scale = 2D };
            ExcelRangeVisualInfo snapshot = range.CreateVisualSnapshot(options);
            ExcelVisualChart visualChart = Assert.Single(snapshot.Charts);
            OfficeImageExportResult png = range.ToImage(options.WithFormat(OfficeImageExportFormat.Png));
            string svg = System.Text.Encoding.UTF8.GetString(range.ToImage(options.WithFormat(OfficeIMO.OfficeImageExportFormat.Svg)).Bytes);

            Assert.NotNull(visualChart.Snapshot.Layout);
            Assert.False(visualChart.Snapshot.Layout!.ShowCategoryAxisLabels);
            Assert.DoesNotContain("Jan", svg, StringComparison.Ordinal);
            Assert.DoesNotContain("Feb", svg, StringComparison.Ordinal);
            Assert.DoesNotContain("Mar", svg, StringComparison.Ordinal);
            Assert.DoesNotContain(png.Diagnostics, diagnostic => diagnostic.Code == ExcelImageExportDiagnosticCodes.ChartAxisTickLabelPositionApproximation);
            Assert.DoesNotContain(png.Diagnostics, diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
        }

        [Fact]
        public void ExcelRange_ImageExportCarriesSuppressedValueAxisLabelsIntoSharedRenderer() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("NoValueLabels");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(120);
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(3, 2).Value(180);
            sheet.Cell(4, 1).Value("Mar");
            sheet.Cell(4, 2).Value(160);
            sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(265), Height = OfficeLength.Pixels(170), Title = "No Value Labels" })
                .ValueAxisNumberFormat("0.0")
                .ValueAxisTickLabelPosition(OfficeChartAxisTickLabelPosition.None);

            ExcelRange range = sheet.Range("D1:H9");
            var options = new ExcelImageExportOptions { Gridlines = null, Scale = 2D };
            ExcelRangeVisualInfo snapshot = range.CreateVisualSnapshot(options);
            ExcelVisualChart visualChart = Assert.Single(snapshot.Charts);
            OfficeImageExportResult png = range.ToImage(options.WithFormat(OfficeImageExportFormat.Png));
            string svg = System.Text.Encoding.UTF8.GetString(range.ToImage(options.WithFormat(OfficeIMO.OfficeImageExportFormat.Svg)).Bytes);

            Assert.NotNull(visualChart.Snapshot.Layout);
            Assert.False(visualChart.Snapshot.Layout!.ShowValueAxisLabels);
            Assert.Equal("0.0", visualChart.Snapshot.Layout.VerticalAxisNumberFormat);
            var svgText = System.Xml.Linq.XDocument.Parse(svg).Descendants()
                .Where(element => element.Name.LocalName == "text")
                .Select(element => element.Value)
                .ToArray();
            Assert.DoesNotContain("180.0", svgText);
            Assert.DoesNotContain("0.0", svgText);
            Assert.DoesNotContain(png.Diagnostics, diagnostic => diagnostic.Code == ExcelImageExportDiagnosticCodes.ChartAxisTickLabelPositionApproximation);
            Assert.DoesNotContain(png.Diagnostics, diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
        }

        [Fact]
        public void ExcelRange_ImageExportCarriesHiddenLegendIntoSharedRenderer() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("NoLegend");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(120);
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(3, 2).Value(180);
            sheet.Cell(4, 1).Value("Mar");
            sheet.Cell(4, 2).Value(160);
            sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(265), Height = OfficeLength.Pixels(170), Title = "No Legend" })
                .HideLegend();

            ExcelRange range = sheet.Range("D1:H9");
            var options = new ExcelImageExportOptions { Gridlines = null, Scale = 2D };
            ExcelRangeVisualInfo snapshot = range.CreateVisualSnapshot(options);
            ExcelVisualChart visualChart = Assert.Single(snapshot.Charts);
            string svg = System.Text.Encoding.UTF8.GetString(range.ToImage(options.WithFormat(OfficeIMO.OfficeImageExportFormat.Svg)).Bytes);

            Assert.NotNull(visualChart.Snapshot.Layout);
            Assert.False(visualChart.Snapshot.Layout!.ShowLegend);
            Assert.DoesNotContain(">Actual<", svg, StringComparison.Ordinal);
        }

        [Fact]
        public void ExcelRange_ImageExportHonorsDeletedChartAxes() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("DeletedAxes");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(120);
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(3, 2).Value(180);
            sheet.Cell(4, 1).Value("Mar");
            sheet.Cell(4, 2).Value(160);
            sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(265), Height = OfficeLength.Pixels(170), Title = "Deleted Axes" });
            SetFirstChartAxisDeleted<CategoryAxis>(document);
            SetFirstChartAxisDeleted<ValueAxis>(document);

            ExcelRange range = sheet.Range("D1:H9");
            var options = new ExcelImageExportOptions { Gridlines = null, Scale = 2D };
            ExcelRangeVisualInfo snapshot = range.CreateVisualSnapshot(options);
            ExcelVisualChart visualChart = Assert.Single(snapshot.Charts);
            string svg = System.Text.Encoding.UTF8.GetString(range.ToImage(options.WithFormat(OfficeIMO.OfficeImageExportFormat.Svg)).Bytes);

            Assert.NotNull(visualChart.Snapshot.Layout);
            Assert.False(visualChart.Snapshot.Layout!.ShowCategoryAxis);
            Assert.False(visualChart.Snapshot.Layout.ShowValueAxis);
            Assert.False(visualChart.Snapshot.Layout.ShowCategoryAxisLine);
            Assert.False(visualChart.Snapshot.Layout.ShowValueAxisLine);
            Assert.False(visualChart.Snapshot.Layout.ShowCategoryAxisLabels);
            Assert.False(visualChart.Snapshot.Layout.ShowValueAxisLabels);
            Assert.DoesNotContain("Jan", svg, StringComparison.Ordinal);
            Assert.DoesNotContain("Feb", svg, StringComparison.Ordinal);
            Assert.DoesNotContain("Mar", svg, StringComparison.Ordinal);
        }

        [Fact]
        public void ExcelRange_ImageExportCarriesHighChartAxisTickLabelPositionIntoSharedRenderer() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ChartAxisTicks");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(120);
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(3, 2).Value(180);
            sheet.Cell(4, 1).Value("Mar");
            sheet.Cell(4, 2).Value(160);
            ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(265), Height = OfficeLength.Pixels(170), Title = "Axis Ticks" });
            chart.ValueAxisTickLabelPosition(OfficeChartAxisTickLabelPosition.High);

            ExcelRange range = sheet.Range("A1:H9");
            var options = new ExcelImageExportOptions { Gridlines = null, Scale = 2D };
            ExcelRangeVisualInfo snapshot = range.CreateVisualSnapshot(options);
            ExcelVisualChart visualChart = Assert.Single(snapshot.Charts);
            OfficeChartData chartData = new OfficeChartData(
                visualChart.Snapshot.Data.Categories,
                visualChart.Snapshot.Data.Series.Select(series => new OfficeSeries(series.Name, series.Values)));
            OfficeChartSnapshot officeChartSnapshot = new OfficeChartSnapshot(OfficeChartType.ColumnClustered, chartData) {
                Name = visualChart.Snapshot.Name,
                Title = visualChart.Snapshot.Title,
                Width = global::OfficeIMO.OfficeLength.Points(visualChart.Width),
                Height = global::OfficeIMO.OfficeLength.Points(visualChart.Height),
                Style = visualChart.Snapshot.Style,
                Layout = visualChart.Snapshot.Layout
            };
            OfficeDrawing chartDrawing = OfficeChartDrawingRenderer.Render(officeChartSnapshot);
            OfficeImageExportResult png = range.ToImage(options.WithFormat(OfficeImageExportFormat.Png));
            string svg = System.Text.Encoding.UTF8.GetString(range.ToImage(options.WithFormat(OfficeIMO.OfficeImageExportFormat.Svg)).Bytes);

            Assert.NotNull(visualChart.Snapshot.Layout);
            Assert.Equal(OfficeChartAxisTickLabelPosition.High, visualChart.Snapshot.Layout!.VerticalAxisTickLabelPosition);
            Assert.Contains(
                chartDrawing.Elements.OfType<OfficeDrawingText>(),
                text => text.Text == "200" && text.X > chartDrawing.Width / 2D && text.Alignment == OfficeTextAlignment.Left);
            Assert.Contains(">200<", svg, StringComparison.Ordinal);
            Assert.DoesNotContain(png.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ChartAxisTickLabelPositionApproximation);
            Assert.DoesNotContain(png.Diagnostics, item => item.Severity == OfficeDiagnosticSeverity.Error);
        }

        [Fact]
        public void ExcelRange_ImageExportCarriesChartAxisMajorTickMarksIntoSharedRenderer() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ChartTickMarks");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(120);
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(3, 2).Value(180);
            sheet.Cell(4, 1).Value("Mar");
            sheet.Cell(4, 2).Value(160);
            ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(265), Height = OfficeLength.Pixels(170), Title = "Tick Marks" });
            SetFirstChartValueAxisMajorTickMark(document, TickMarkValues.Outside);

            ExcelRange range = sheet.Range("A1:H9");
            var options = new ExcelImageExportOptions { Gridlines = null, Scale = 2D };
            ExcelRangeVisualInfo snapshot = range.CreateVisualSnapshot(options);
            ExcelVisualChart visualChart = Assert.Single(snapshot.Charts);
            OfficeChartData chartData = new OfficeChartData(
                visualChart.Snapshot.Data.Categories,
                visualChart.Snapshot.Data.Series.Select(series => new OfficeSeries(series.Name, series.Values)));
            OfficeChartSnapshot officeChartSnapshot = new OfficeChartSnapshot(OfficeChartType.ColumnClustered, chartData) {
                Name = visualChart.Snapshot.Name,
                Title = visualChart.Snapshot.Title,
                Width = global::OfficeIMO.OfficeLength.Points(visualChart.Width),
                Height = global::OfficeIMO.OfficeLength.Points(visualChart.Height),
                Style = visualChart.Snapshot.Style,
                Layout = visualChart.Snapshot.Layout
            };
            OfficeDrawing chartDrawing = OfficeChartDrawingRenderer.Render(officeChartSnapshot);
            OfficeImageExportResult png = range.ToImage(options.WithFormat(OfficeImageExportFormat.Png));
            string svg = System.Text.Encoding.UTF8.GetString(range.ToImage(options.WithFormat(OfficeIMO.OfficeImageExportFormat.Svg)).Bytes);

            Assert.NotNull(visualChart.Snapshot.Layout);
            Assert.Equal(OfficeChartAxisTickMark.Outside, visualChart.Snapshot.Layout!.VerticalAxisMajorTickMark);
            Assert.True(
                chartDrawing.Shapes.Count(shape =>
                    shape.Shape.Kind == OfficeShapeKind.Line &&
                    Math.Abs(shape.Shape.Width - 4D) < 0.001D &&
                    Math.Abs(shape.Shape.Height) < 0.001D &&
                    shape.Shape.Points.Count == 2 &&
                    Math.Abs(Math.Abs(shape.Shape.Points[1].X - shape.Shape.Points[0].X) - 4D) < 0.001D &&
                    Math.Abs(shape.Shape.Points[0].Y - shape.Shape.Points[1].Y) < 0.001D) >= 5,
                "Expected the shared chart renderer to draw vertical value-axis major tick marks.");
            Assert.DoesNotContain(png.Diagnostics, item => item.Code == "ExcelChartAxisTickMarkUnsupported");
            Assert.DoesNotContain(png.Diagnostics, item => item.Severity == OfficeDiagnosticSeverity.Error);
            Assert.Contains("<line", svg, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void ExcelRange_ImageExportCarriesChartAxisMinorTickMarksWithPlacementApproximation() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ChartMinorTicks");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(120);
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(3, 2).Value(180);
            sheet.Cell(4, 1).Value("Mar");
            sheet.Cell(4, 2).Value(160);
            ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(265), Height = OfficeLength.Pixels(170), Title = "Minor Ticks" });
            SetFirstChartValueAxisMinorTickMark(document, TickMarkValues.Outside);

            ExcelRange range = sheet.Range("A1:H9");
            var options = new ExcelImageExportOptions { Gridlines = null, Scale = 2D };
            ExcelRangeVisualInfo snapshot = range.CreateVisualSnapshot(options);
            ExcelVisualChart visualChart = Assert.Single(snapshot.Charts);
            OfficeChartData chartData = new OfficeChartData(
                visualChart.Snapshot.Data.Categories,
                visualChart.Snapshot.Data.Series.Select(series => new OfficeSeries(series.Name, series.Values)));
            OfficeChartSnapshot officeChartSnapshot = new OfficeChartSnapshot(OfficeChartType.ColumnClustered, chartData) {
                Name = visualChart.Snapshot.Name,
                Title = visualChart.Snapshot.Title,
                Width = global::OfficeIMO.OfficeLength.Points(visualChart.Width),
                Height = global::OfficeIMO.OfficeLength.Points(visualChart.Height),
                Style = visualChart.Snapshot.Style,
                Layout = visualChart.Snapshot.Layout
            };
            OfficeDrawing chartDrawing = OfficeChartDrawingRenderer.Render(officeChartSnapshot);
            OfficeImageExportResult png = range.ToImage(options.WithFormat(OfficeImageExportFormat.Png));

            Assert.NotNull(visualChart.Snapshot.Layout);
            Assert.Equal(OfficeChartAxisTickMark.Outside, visualChart.Snapshot.Layout!.VerticalAxisMinorTickMark);
            Assert.True(
                chartDrawing.Shapes.Count(shape =>
                    shape.Shape.Kind == OfficeShapeKind.Line &&
                    Math.Abs(shape.Shape.Width - 4D) < 0.001D &&
                    Math.Abs(shape.Shape.Height) < 0.001D &&
                    shape.Shape.Points.Count == 2 &&
                    Math.Abs(Math.Abs(shape.Shape.Points[1].X - shape.Shape.Points[0].X) - 4D) < 0.001D &&
                    Math.Abs(shape.Shape.Points[0].Y - shape.Shape.Points[1].Y) < 0.001D) >= 4,
                "Expected the shared chart renderer to draw vertical value-axis minor tick marks.");
            OfficeDiagnostic diagnostic = Assert.Single(png.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ChartAxisMinorTickMarkPlacementApproximation);
            Assert.Equal(OfficeDiagnosticSeverity.Warning, diagnostic.Severity);
            Assert.Equal("ChartMinorTicks!" + chart.Name, diagnostic.Location);
            Assert.DoesNotContain(png.Diagnostics, item => item.Code == "ExcelChartAxisTickMarkUnsupported");
            Assert.DoesNotContain(png.Diagnostics, item => item.Severity == OfficeDiagnosticSeverity.Error);
        }

        [Fact]
        public void ExcelRange_ImageExportCarriesMaximumValueAxisCrossingIntoSharedRenderer() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ChartAxisCrossing");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(120);
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(3, 2).Value(180);
            sheet.Cell(4, 1).Value("Mar");
            sheet.Cell(4, 2).Value(160);
            ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(265), Height = OfficeLength.Pixels(170), Title = "Axis Crossing" });
            chart.ValueAxisCrossing(OfficeChartAxisCrossingPosition.Maximum);

            ExcelRange range = sheet.Range("A1:H9");
            var options = new ExcelImageExportOptions { Gridlines = null, Scale = 2D };
            ExcelRangeVisualInfo snapshot = range.CreateVisualSnapshot(options);
            ExcelVisualChart visualChart = Assert.Single(snapshot.Charts);
            OfficeChartData chartData = new OfficeChartData(
                visualChart.Snapshot.Data.Categories,
                visualChart.Snapshot.Data.Series.Select(series => new OfficeSeries(series.Name, series.Values)));
            OfficeChartSnapshot officeChartSnapshot = new OfficeChartSnapshot(OfficeChartType.ColumnClustered, chartData) {
                Name = visualChart.Snapshot.Name,
                Title = visualChart.Snapshot.Title,
                Width = global::OfficeIMO.OfficeLength.Points(visualChart.Width),
                Height = global::OfficeIMO.OfficeLength.Points(visualChart.Height),
                Style = visualChart.Snapshot.Style,
                Layout = visualChart.Snapshot.Layout
            };
            OfficeDrawing chartDrawing = OfficeChartDrawingRenderer.Render(officeChartSnapshot);
            OfficeImageExportResult png = range.ToImage(options.WithFormat(OfficeImageExportFormat.Png));
            string svg = System.Text.Encoding.UTF8.GetString(range.ToImage(options.WithFormat(OfficeIMO.OfficeImageExportFormat.Svg)).Bytes);

            Assert.NotNull(visualChart.Snapshot.Layout);
            Assert.Equal(OfficeChartAxisCrossingPosition.Maximum, visualChart.Snapshot.Layout!.VerticalAxisCrossingPosition);
            Assert.Contains(
                chartDrawing.Elements.OfType<OfficeDrawingText>(),
                text => text.Text == "200" && text.X > chartDrawing.Width / 2D && text.Alignment == OfficeTextAlignment.Left);
            Assert.Contains(">200<", svg, StringComparison.Ordinal);
            Assert.DoesNotContain(png.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ChartAxisCrossingApproximation);
            Assert.DoesNotContain(png.Diagnostics, item => item.Severity == OfficeDiagnosticSeverity.Error);
        }

        [Fact]
        public void ExcelRange_ImageExportCarriesMaximumCategoryAxisCrossingIntoSharedRenderer() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ChartCategoryCrossing");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(120);
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(3, 2).Value(180);
            sheet.Cell(4, 1).Value("Mar");
            sheet.Cell(4, 2).Value(160);
            ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(265), Height = OfficeLength.Pixels(170), Title = "Category Crossing" });
            chart.CategoryAxisCrossing(OfficeChartAxisCrossingPosition.Maximum);

            ExcelRange range = sheet.Range("A1:H9");
            var options = new ExcelImageExportOptions { Gridlines = null, Scale = 2D };
            ExcelRangeVisualInfo snapshot = range.CreateVisualSnapshot(options);
            ExcelVisualChart visualChart = Assert.Single(snapshot.Charts);
            OfficeChartData chartData = new OfficeChartData(
                visualChart.Snapshot.Data.Categories,
                visualChart.Snapshot.Data.Series.Select(series => new OfficeSeries(series.Name, series.Values)));
            OfficeChartSnapshot officeChartSnapshot = new OfficeChartSnapshot(OfficeChartType.ColumnClustered, chartData) {
                Name = visualChart.Snapshot.Name,
                Title = visualChart.Snapshot.Title,
                Width = global::OfficeIMO.OfficeLength.Points(visualChart.Width),
                Height = global::OfficeIMO.OfficeLength.Points(visualChart.Height),
                Style = visualChart.Snapshot.Style,
                Layout = visualChart.Snapshot.Layout
            };
            OfficeDrawing chartDrawing = OfficeChartDrawingRenderer.Render(officeChartSnapshot);
            OfficeImageExportResult png = range.ToImage(options.WithFormat(OfficeImageExportFormat.Png));
            string svg = System.Text.Encoding.UTF8.GetString(range.ToImage(options.WithFormat(OfficeIMO.OfficeImageExportFormat.Svg)).Bytes);

            Assert.NotNull(visualChart.Snapshot.Layout);
            Assert.Equal(OfficeChartAxisCrossingPosition.Maximum, visualChart.Snapshot.Layout!.HorizontalAxisCrossingPosition);
            Assert.Contains(
                chartDrawing.Elements.OfType<OfficeDrawingText>(),
                text => text.Text == "Jan" && text.Y < chartDrawing.Height / 2D);
            Assert.Contains(">Jan<", svg, StringComparison.Ordinal);
            Assert.DoesNotContain(png.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ChartAxisCrossingApproximation);
            Assert.DoesNotContain(png.Diagnostics, item => item.Severity == OfficeDiagnosticSeverity.Error);
        }

        [Fact]
        public void ExcelRange_ImageExportCarriesChartAxisScaleIntoSharedRenderer() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ChartAxisScale");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(120);
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(3, 2).Value(180);
            sheet.Cell(4, 1).Value("Mar");
            sheet.Cell(4, 2).Value(160);
            ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(265), Height = OfficeLength.Pixels(170), Title = "Axis Scale" });
            chart.ValueAxisScale(minimum: 100D, maximum: 220D, majorUnit: 40D, minorUnit: 20D);
            chart.ValueAxisGridlines(showMajor: false, showMinor: true, lineColor: OfficeColor.Parse("14B8A6"), lineWidth: OfficeLength.Points(1.5D));
            SetFirstChartValueAxisMinorTickMark(document, TickMarkValues.Outside);

            ExcelRange range = sheet.Range("A1:H9");
            var options = new ExcelImageExportOptions { Gridlines = null, Scale = 2D };
            ExcelRangeVisualInfo snapshot = range.CreateVisualSnapshot(options);
            ExcelVisualChart visualChart = Assert.Single(snapshot.Charts);
            OfficeChartData chartData = new OfficeChartData(
                visualChart.Snapshot.Data.Categories,
                visualChart.Snapshot.Data.Series.Select(series => new OfficeSeries(series.Name, series.Values)));
            OfficeChartSnapshot officeChartSnapshot = new OfficeChartSnapshot(OfficeChartType.ColumnClustered, chartData) {
                Name = visualChart.Snapshot.Name,
                Title = visualChart.Snapshot.Title,
                Width = global::OfficeIMO.OfficeLength.Points(visualChart.Width),
                Height = global::OfficeIMO.OfficeLength.Points(visualChart.Height),
                Style = visualChart.Snapshot.Style,
                Layout = visualChart.Snapshot.Layout
            };
            OfficeDrawing chartDrawing = OfficeChartDrawingRenderer.Render(officeChartSnapshot);
            OfficeImageExportResult png = range.ToImage(options.WithFormat(OfficeImageExportFormat.Png));
            string svg = System.Text.Encoding.UTF8.GetString(range.ToImage(options.WithFormat(OfficeIMO.OfficeImageExportFormat.Svg)).Bytes);

            Assert.NotNull(visualChart.Snapshot.Layout);
            Assert.Equal(100D, visualChart.Snapshot.Layout!.VerticalAxisMinimum);
            Assert.Equal(220D, visualChart.Snapshot.Layout.VerticalAxisMaximum);
            Assert.Equal(40D, visualChart.Snapshot.Layout.VerticalAxisMajorUnit);
            Assert.Equal(20D, visualChart.Snapshot.Layout.VerticalAxisMinorUnit);
            Assert.Equal(OfficeChartAxisTickMark.Outside, visualChart.Snapshot.Layout.VerticalAxisMinorTickMark);
            Assert.Equal(true, visualChart.Snapshot.Style.ShowValueMinorGridlines);
            Assert.Equal(OfficeColor.FromRgb(20, 184, 166), visualChart.Snapshot.Style.ValueMinorGridlineColor);
            Assert.True(
                chartDrawing.Shapes.Count(shape =>
                    shape.Shape.Kind == OfficeShapeKind.Line &&
                    shape.Shape.StrokeColor == OfficeColor.FromRgb(20, 184, 166)) == 3,
                "Expected the shared chart renderer to draw value-axis minor gridlines at 120, 160, and 200.");
            Assert.DoesNotContain(png.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ChartAxisScaleApproximation);
            Assert.DoesNotContain(png.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ChartAxisMinorTickMarkPlacementApproximation);
            Assert.DoesNotContain(png.Diagnostics, item => item.Severity == OfficeDiagnosticSeverity.Error);
            Assert.Contains(">100<", svg, StringComparison.Ordinal);
            Assert.Contains(">140<", svg, StringComparison.Ordinal);
            Assert.Contains(">180<", svg, StringComparison.Ordinal);
            Assert.Contains(">220<", svg, StringComparison.Ordinal);
        }

        [Fact]
        public void ExcelRange_ImageExportReportsAxisUnitsBeyondRendererBudget() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("AxisBudget");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(20);
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(3, 2).Value(80);
            ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B3", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(265), Height = OfficeLength.Pixels(170), Title = "Axis Budget" });
            chart.ValueAxisScale(minimum: 0D, maximum: 100D, majorUnit: 4D);
            SetFirstChartValueAxisMinorTickMark(document, TickMarkValues.Outside);

            OfficeImageExportResult png = sheet.Range("A1:H9").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png, Gridlines = null });

            OfficeDiagnostic diagnostic = Assert.Single(png.Diagnostics,
                item => item.Code == ExcelImageExportDiagnosticCodes.ChartAxisUnitUnsupported);
            Assert.Equal(OfficeDiagnosticSeverity.Warning, diagnostic.Severity);
            Assert.Equal(OfficeConversionLossKind.Omission, diagnostic.LossKind);
        }

        [Fact]
        public void ExcelRange_ImageExportCarriesChartAxisDisplayUnitsIntoSharedRenderer() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ChartDisplayUnits");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(120000);
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(3, 2).Value(180000);
            sheet.Cell(4, 1).Value("Mar");
            sheet.Cell(4, 2).Value(160000);
            ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(265), Height = OfficeLength.Pixels(170), Title = "Display Units" });
            chart.ValueAxisDisplayUnits(OfficeChartDisplayUnit.Thousands, "Thousands", showLabel: true);

            ExcelRange range = sheet.Range("A1:H9");
            var options = new ExcelImageExportOptions { Gridlines = null, Scale = 2D };
            ExcelRangeVisualInfo snapshot = range.CreateVisualSnapshot(options);
            ExcelVisualChart visualChart = Assert.Single(snapshot.Charts);
            OfficeImageExportResult png = range.ToImage(options.WithFormat(OfficeImageExportFormat.Png));
            string svg = System.Text.Encoding.UTF8.GetString(range.ToImage(options.WithFormat(OfficeIMO.OfficeImageExportFormat.Svg)).Bytes);

            Assert.NotNull(visualChart.Snapshot.Layout);
            Assert.Equal(1000D, visualChart.Snapshot.Layout!.VerticalAxisDisplayUnitDivisor);
            Assert.Equal("Thousands", visualChart.Snapshot.Layout.VerticalAxisDisplayUnitLabel);
            Assert.DoesNotContain(png.Diagnostics, item => item.Code == "ExcelChartAxisDisplayUnitsUnsupported");
            Assert.DoesNotContain(png.Diagnostics, item => item.Severity == OfficeDiagnosticSeverity.Error);
            Assert.Contains(">200<", svg, StringComparison.Ordinal);
            Assert.Contains("Thousands", svg, StringComparison.Ordinal);
        }

        [Fact]
        public void ExcelRange_ImageExportCarriesCategoryAxisReverseOrderIntoSharedRenderer() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ChartAxisReverse");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(120);
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(3, 2).Value(180);
            sheet.Cell(4, 1).Value("Mar");
            sheet.Cell(4, 2).Value(160);
            ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(265), Height = OfficeLength.Pixels(170), Title = "Axis Reverse" });
            chart.CategoryAxisReverseOrder();

            ExcelRange range = sheet.Range("A1:H9");
            var options = new ExcelImageExportOptions { Gridlines = null, Scale = 2D };
            ExcelRangeVisualInfo snapshot = range.CreateVisualSnapshot(options);
            ExcelVisualChart visualChart = Assert.Single(snapshot.Charts);
            OfficeChartData chartData = new OfficeChartData(
                visualChart.Snapshot.Data.Categories,
                visualChart.Snapshot.Data.Series.Select(series => new OfficeSeries(series.Name, series.Values)));
            OfficeChartSnapshot officeChartSnapshot = new OfficeChartSnapshot(OfficeChartType.ColumnClustered, chartData) {
                Name = visualChart.Snapshot.Name,
                Title = visualChart.Snapshot.Title,
                Width = global::OfficeIMO.OfficeLength.Points(visualChart.Width),
                Height = global::OfficeIMO.OfficeLength.Points(visualChart.Height),
                Style = visualChart.Snapshot.Style,
                Layout = visualChart.Snapshot.Layout
            };
            OfficeDrawing chartDrawing = OfficeChartDrawingRenderer.Render(officeChartSnapshot);
            OfficeImageExportResult png = range.ToImage(options.WithFormat(OfficeImageExportFormat.Png));
            string svg = System.Text.Encoding.UTF8.GetString(range.ToImage(options.WithFormat(OfficeIMO.OfficeImageExportFormat.Svg)).Bytes);

            Assert.NotNull(visualChart.Snapshot.Layout);
            Assert.True(visualChart.Snapshot.Layout!.ReverseCategoryAxis);
            OfficeDrawingText janLabel = Assert.Single(chartDrawing.Elements.OfType<OfficeDrawingText>(), text => text.Text == "Jan");
            OfficeDrawingText marLabel = Assert.Single(chartDrawing.Elements.OfType<OfficeDrawingText>(), text => text.Text == "Mar");
            Assert.True(janLabel.X > marLabel.X, "Expected the shared renderer to place the first source category on the right when the category axis is reversed.");
            Assert.Contains(">Jan<", svg, StringComparison.Ordinal);
            Assert.DoesNotContain(png.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ChartAxisScaleApproximation);
            Assert.DoesNotContain(png.Diagnostics, item => item.Severity == OfficeDiagnosticSeverity.Error);
        }

        [Fact]
        public void ExcelRange_ImageExportPreservesHorizontalBarCategoryOrder() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("BarOrder");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(120);
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(3, 2).Value(180);
            sheet.Cell(4, 1).Value("Mar");
            sheet.Cell(4, 2).Value(160);
            ExcelChart chart = sheet.AddChart(OfficeChartType.BarClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(265), Height = OfficeLength.Pixels(170), Title = "Bar Order" });
            chart.CategoryAxisReverseOrder(false);

            ExcelRange range = sheet.Range("A1:H9");
            ExcelRangeVisualInfo snapshot = range.CreateVisualSnapshot(new ExcelImageExportOptions { Gridlines = null, Scale = 2D });
            ExcelVisualChart visualChart = Assert.Single(snapshot.Charts);
            OfficeChartData chartData = new OfficeChartData(
                visualChart.Snapshot.Data.Categories,
                visualChart.Snapshot.Data.Series.Select(series => new OfficeSeries(series.Name, series.Values)));
            OfficeChartSnapshot officeChartSnapshot = new OfficeChartSnapshot(OfficeChartType.BarClustered, chartData) {
                Name = visualChart.Snapshot.Name,
                Title = visualChart.Snapshot.Title,
                Width = global::OfficeIMO.OfficeLength.Points(visualChart.Width),
                Height = global::OfficeIMO.OfficeLength.Points(visualChart.Height),
                Style = visualChart.Snapshot.Style,
                Layout = visualChart.Snapshot.Layout
            };
            OfficeDrawing chartDrawing = OfficeChartDrawingRenderer.Render(officeChartSnapshot);

            Assert.NotNull(visualChart.Snapshot.Layout);
            Assert.False(visualChart.Snapshot.Layout!.ReverseCategoryAxis);
            OfficeDrawingText janLabel = Assert.Single(chartDrawing.Elements.OfType<OfficeDrawingText>(), text => text.Text == "Jan");
            OfficeDrawingText febLabel = Assert.Single(chartDrawing.Elements.OfType<OfficeDrawingText>(), text => text.Text == "Feb");
            OfficeDrawingText marLabel = Assert.Single(chartDrawing.Elements.OfType<OfficeDrawingText>(), text => text.Text == "Mar");
            // Like Office, a minMax category axis runs bottom-up on a horizontal bar chart.
            Assert.True(janLabel.Y > febLabel.Y && febLabel.Y > marLabel.Y, "Expected horizontal bar categories to follow the authored axis order from bottom to top.");
        }

        [Fact]
        public void ExcelRange_ImageExportKeepsHigherPriorityDataBarsBeforeStopIfTrueFill() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ConditionalPriority");
            sheet.Cell(1, 1).Value(10);
            sheet.Cell(2, 1).Value(20);
            sheet.Cell(3, 1).Value(30);
            sheet.Range("A1:A3").ConditionalFormat().DataBar(OfficeColor.Blue);
            sheet.Range("A1:A3").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.GreaterThan, "0", null,global::OfficeIMO.OfficeColor.FromRgba(0xFF, 0x00, 0x00, 0xFF), stopIfTrue: true);

            ExcelRangeVisualInfo snapshot = sheet.Range("A1:A3").CreateVisualSnapshot(new ExcelImageExportOptions {
                Gridlines = null,
                Content = ExcelImageExportContent.Default
            });

            Assert.Equal(3, snapshot.ConditionalDataBars.Count);
            Assert.All(snapshot.Cells, cell => Assert.Equal("FFFF0000", cell.Style.FillColorArgb));
        }

        [Fact]
        public void ExcelRange_ImageExportAllowsDistinctChartBodyTextColorBuckets() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("ChartTextConflict");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Actual");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(120);
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(3, 2).Value(180);
            sheet.Cell(4, 1).Value("Mar");
            sheet.Cell(4, 2).Value(160);
            ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 4, Width = OfficeLength.Pixels(265), Height = OfficeLength.Pixels(170), Title = "Text Conflict" });
            chart.LegendTextStyle(color: OfficeColor.Parse("0F766E"));
            chart.DataLabels(
                showLegendKey: false,
                showValue: true,
                showCategoryName: false,
                showSeriesName: false,
                showPercent: false,
                position: OfficeChartDataLabelPosition.OutsideEnd,
                numberFormat: "0");
            chart.DataLabelTextStyle(color: OfficeColor.Parse("EA580C"));

            OfficeImageExportResult png = sheet.Range("A1:H9").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png, Gridlines = null, Scale = 2D });

            Assert.DoesNotContain(png.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ChartTextStyleApproximation);
            Assert.DoesNotContain(png.Diagnostics, item => item.Severity == OfficeDiagnosticSeverity.Error);
        }

        private static void SetFirstChartValueAxisMajorTickMark(ExcelDocument document, TickMarkValues value) {
            EditFirstChartPart(document, chartPart => {
                ValueAxis valueAxis = chartPart.ChartSpace.Descendants<ValueAxis>().First();
                MajorTickMark majorTickMark = valueAxis.GetFirstChild<MajorTickMark>() ?? new MajorTickMark();
                majorTickMark.Val = value;
                if (majorTickMark.Parent == null) {
                    valueAxis.Append(majorTickMark);
                }

            });
        }

        private static void SetFirstChartValueAxisMinorTickMark(ExcelDocument document, TickMarkValues value) {
            EditFirstChartPart(document, chartPart => {
                ValueAxis valueAxis = chartPart.ChartSpace.Descendants<ValueAxis>().First();
                MinorTickMark minorTickMark = valueAxis.GetFirstChild<MinorTickMark>() ?? new MinorTickMark();
                minorTickMark.Val = value;
                if (minorTickMark.Parent == null) {
                    valueAxis.Append(minorTickMark);
                }

            });
        }

        private static void SetFirstChartAxisDeleted<TAxis>(ExcelDocument document) where TAxis : OpenXmlCompositeElement {
            EditFirstChartPart(document, chartPart => {
                TAxis axis = chartPart.ChartSpace.Descendants<TAxis>().First();
                Delete delete = axis.GetFirstChild<Delete>() ?? new Delete();
                delete.Val = true;
                if (delete.Parent == null) {
                    axis.InsertAt(delete, 0);
                }

            });
        }

        private static void SetFirstChartSeriesSchemeFill(ExcelDocument document, A.SchemeColorValues schemeColor) {
            EditFirstChartPart(document, chartPart => {
                BarChartSeries series = chartPart.ChartSpace.Descendants<BarChartSeries>().First();
                ChartShapeProperties properties = series.GetFirstChild<ChartShapeProperties>() ?? new ChartShapeProperties();
                properties.RemoveAllChildren<A.SolidFill>();
                properties.PrependChild(new A.SolidFill(new A.SchemeColor { Val = schemeColor }));
                if (properties.Parent == null) {
                    series.Append(properties);
                }

            });
        }
    }
}

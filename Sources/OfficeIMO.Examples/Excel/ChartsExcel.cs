using OfficeIMO.Excel;

namespace OfficeIMO.Examples.Excel {
    /// <summary>
    /// Demonstrates Excel chart creation.
    /// </summary>
    public class ChartsExcel {
        public static void Charts_Basic(string folderPath, bool openExcel) {
            Console.WriteLine("[*] Excel - Creating chart demo");
            string filePath = Path.Combine(folderPath, "ExcelCharts.Basic.xlsx");
            using (var document = ExcelDocument.Create(filePath)) {
                document.DefaultChartStylePreset = ExcelChartStylePreset.Default;
                var sheet = document.AddSheet("Summary");
                sheet.PageSetup.FitToWidth = 1; sheet.PageSetup.FitToHeight = 0;
                var data = new OfficeChartData(
                    new[] { "Q1", "Q2", "Q3", "Q4" },
                    new[] {
                        new OfficeSeries("Sales", new[] { 10d, 20d, 25d, 30d }),
                        new OfficeSeries("Target", new[] { 12d, 22d, 24d, 32d })
                    });

                sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 2, Column = 6, Width = OfficeLength.Pixels(640), Height = OfficeLength.Pixels(360), Title = "Quarterly Sales" });

                document.Save();
                if (openExcel) document.OpenInApplication();
            }
        }

        public static void Charts_ComboAndScatter(string folderPath, bool openExcel) {
            Console.WriteLine("[*] Excel - Creating combo + scatter chart demo");
            string filePath = Path.Combine(folderPath, "ExcelCharts.ComboScatter.xlsx");
            using (var document = ExcelDocument.Create(filePath)) {
                document.DefaultChartStylePreset = ExcelChartStylePreset.Default;
                var sheet = document.AddSheet("Summary");
                sheet.PageSetup.FitToWidth = 1; sheet.PageSetup.FitToHeight = 0;

                var comboData = new OfficeChartData(
                    new[] { "Q1", "Q2", "Q3", "Q4" },
                    new[] {
                        new OfficeSeries("Sales", new[] { 10500d, 19800d, 25300d, 30100d }) {
                            ChartType = OfficeChartType.ColumnClustered,
                            AxisGroup = OfficeChartAxisGroup.Primary
                        },
                        new OfficeSeries("Trend", new[] { 12000d, 18000d, 28000d, 35000d }) {
                            ChartType = OfficeChartType.Line,
                            AxisGroup = OfficeChartAxisGroup.Secondary
                        }
                    });

                var comboChart = sheet.AddChart(OfficeChartType.ColumnClustered, comboData, new OfficeIMO.Excel.ExcelChartOptions { Row = 2, Column = 6, Width = OfficeLength.Pixels(640), Height = OfficeLength.Pixels(360), Title = "Sales vs Trend" });
                comboChart.ApplyStylePreset()
                          .SetSeriesMarker(1, OfficeChartMarkerShape.Circle, size: OfficeLength.Points(6), lineColor: OfficeColor.Parse("4472C4"));
                comboChart.ValueAxisNumberFormat("#,##0", sourceLinked: false, axisGroup: OfficeChartAxisGroup.Secondary)
                          .SetSeriesDataLabels(1, showValue: true, position: OfficeChartDataLabelPosition.Top, numberFormat: "#,##0")
                          .SetSeriesDataLabelTextStyle(1, fontSize: OfficeLength.Points(9), color: OfficeColor.Parse("1F4E79"))
                          .SetSeriesDataLabelShapeStyle(1, fillColor: OfficeColor.Parse("FFFFFF"), lineColor: OfficeColor.Parse("1F4E79"), lineWidth: OfficeLength.Points(0.5));
                comboChart.SetSeriesDataLabelLeaderLines(1, showLeaderLines: true, lineColor: OfficeColor.Parse("1F4E79"), lineWidth: OfficeLength.Points(0.5));
                comboChart.Legend(OfficeChartLegendPosition.Right)
                          .TitleTextStyle(fontSize: OfficeLength.Points(14), bold: true, color: OfficeColor.Parse("1F4E79"))
                          .LegendTextStyle(fontSize: OfficeLength.Points(9), color: OfficeColor.Parse("404040"))
                          .CategoryAxisTitle("Quarter")
                          .ValueAxisTitle("Revenue")
                          .CategoryAxisTitleTextStyle(fontSize: OfficeLength.Points(10), bold: true)
                          .ValueAxisLabelTextStyle(fontSize: OfficeLength.Points(9), color: OfficeColor.Parse("404040"))
                          .ValueAxisGridlines(showMajor: true, showMinor: false, lineColor: OfficeColor.Parse("C0C0C0"), lineWidth: OfficeLength.Points(0.75))
                          .CategoryAxisLabelRotation(45)
                          .ValueAxisTickLabelPosition(OfficeChartAxisTickLabelPosition.Low);
                comboChart.CategoryAxisReverseOrder()
                          .ValueAxisScale(minimum: 0, maximum: 40000, majorUnit: 10000, minorUnit: 5000);
                comboChart.ValueAxisCrossing(OfficeChartAxisCrossingPosition.Maximum)
                          .CategoryAxisCrossing(OfficeChartAxisCrossingPosition.Minimum)
                          .ValueAxisCrossBetween(OfficeChartAxisCrossBetween.Between)
                          .ValueAxisDisplayUnits(OfficeChartDisplayUnit.Thousands, "Thousands USD", showLabel: true);
                comboChart.ChartAreaStyle(fillColor: OfficeColor.Parse("F2F2F2"), lineColor: OfficeColor.Parse("404040"), lineWidth: OfficeLength.Points(1))
                          .PlotAreaStyle(fillColor: OfficeColor.Parse("FFFFFF"), lineColor: OfficeColor.Parse("BFBFBF"), lineWidth: OfficeLength.Points(0.75));
                comboChart.SetSeriesTrendline(1, OfficeChartTrendlineType.Linear, displayEquation: true, displayRSquared: true,
                    lineColor: OfficeColor.Parse("A5A5A5"), lineWidth: OfficeLength.Points(1));
                var labelTemplate = new OfficeChartDataLabelTemplate {
                    ShowValue = true,
                    Position = OfficeChartDataLabelPosition.Top,
                    NumberFormat = "#,##0",
                    FontSize = OfficeLength.Points(9),
                    TextColor = OfficeColor.Parse("404040"),
                    Separator = " - "
                };
                comboChart.SetSeriesDataLabelTemplate(1, labelTemplate)
                          .SetSeriesDataLabelForPoint(1, 2, showValue: true, position: OfficeChartDataLabelPosition.OutsideEnd,
                            numberFormat: "#,##0")
                          .SetSeriesDataLabelSeparatorForPoint(1, 2, " | ")
                          .SetSeriesDataLabelTextStyleForPoint(1, 2, fontSize: OfficeLength.Points(11), bold: true, color: OfficeColor.Parse("FF0000"));

                var scatterData = new OfficeChartData(
                    new[] { "1", "2", "3", "4" },
                    new[] { new OfficeSeries("Points", new[] { 2d, 4d, 3d, 5d }) {
                        ChartType = OfficeChartType.Scatter,
                        AxisGroup = OfficeChartAxisGroup.Primary
                    } });

                var scatterChart = sheet.AddChart(OfficeChartType.Scatter, scatterData, new OfficeIMO.Excel.ExcelChartOptions { Row = 22, Column = 6, Width = OfficeLength.Pixels(640), Height = OfficeLength.Pixels(360), Title = "Scatter Sample" });
                scatterChart.ScatterXAxisScale(minimum: 1, maximum: 10, majorUnit: 1, logScale: true);
                scatterChart.ScatterYAxisScale(minimum: 0, maximum: 6, majorUnit: 1);
                scatterChart.ScatterYAxisCrossing(OfficeChartAxisCrossingPosition.Minimum, crossesAt: 2d);

                // Each chart starts on its own printed page; none is cut at an automatic row boundary.
                foreach (int row in new[] { 21, 41, 61 }) sheet.AddManualRowPageBreak(row);

                var rangeCells = new List<(int Row, int Column, object Value)> {
                    (30, 1, "X"), (30, 2, "Y1"), (30, 3, "Y2"), (30, 4, "Size"),
                    (31, 1, 1d), (31, 2, 2d), (31, 3, 3d), (31, 4, 4d),
                    (32, 1, 2d), (32, 2, 4d), (32, 3, 2d), (32, 4, 5d),
                    (33, 1, 3d), (33, 2, 3d), (33, 3, 5d), (33, 4, 6d)
                };
                sheet.SetValues(rangeCells, null);

                sheet.AddChart(OfficeChartType.Scatter, ExcelChartDataRange.From(new[] {
                    new ExcelChartSeriesRange("Series 1", "A31:A33", "B31:B33"),
                    new ExcelChartSeriesRange("Series 2", "A31:A33", "C31:C33")
                }),
                    new ExcelChartOptions { Row = 42, Column = 6, Title = "Scatter (Ranges)", Width = OfficeLength.Pixels(640), Height = OfficeLength.Pixels(360) });

                sheet.AddChart(OfficeChartType.Bubble, ExcelChartDataRange.From(new[] {
                    new ExcelChartSeriesRange("Bubbles", "A31:A33", "B31:B33", "D31:D33")
                }),
                    new ExcelChartOptions { Row = 62, Column = 6, Title = "Bubble", Width = OfficeLength.Pixels(640), Height = OfficeLength.Pixels(360) });

                document.Save();
                if (openExcel) document.OpenInApplication();
            }
        }
    }
}

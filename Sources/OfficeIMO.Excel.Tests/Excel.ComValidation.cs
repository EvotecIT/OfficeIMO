using System.Collections.Concurrent;
using System.Reflection;
using System.Runtime.InteropServices;
#if NET5_0_OR_GREATER
using System.Runtime.Versioning;
#endif
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Reports;
using OfficeColor = OfficeIMO.OfficeColor;
using Xunit;

namespace OfficeIMO.Tests
{
    public partial class Excel
    {
        private static readonly TimeSpan ExcelComOpenTimeout = TimeSpan.FromMinutes(2);
        private static readonly TimeSpan ExcelComLockTimeout = TimeSpan.FromMinutes(5);
        private static readonly TimeSpan ExcelComWorkerTimeout = ExcelComLockTimeout + ExcelComOpenTimeout;
        private const string ExcelComMutexName = @"Local\OfficeIMO.Excel.Tests.DesktopCom";

#if NET5_0_OR_GREATER
        [SupportedOSPlatformGuard("windows")]
#endif
        private static bool IsWindowsPlatform() =>
            RuntimeInformation.IsOSPlatform(OSPlatform.Windows);

#if NET5_0_OR_GREATER
        [SupportedOSPlatformGuard("windows")]
#endif
        private static bool IsExcelComAvailable() =>
            IsWindowsPlatform() && Type.GetTypeFromProgID("Excel.Application") != null;

        private static void AssertWorkbookOpensViaExcelComWhenAvailable(string path, string failureMessage,
            IReadOnlyDictionary<string, string>? expectedValues = null) =>
            AssertWorkbooksOpenViaExcelComWhenAvailable(new[] { path }, failureMessage, expectedValues);

        private static void AssertWorkbooksOpenViaExcelComWhenAvailable(IEnumerable<string> paths, string failureMessage,
            IReadOnlyDictionary<string, string>? expectedValues = null) {
            if (!IsWindowsPlatform() || !IsExcelComAvailable()) {
                return;
            }

            AssertWorkbooksOpenViaExcelComOnWindows(paths, failureMessage, expectedValues);
        }

#if NET5_0_OR_GREATER
        [SupportedOSPlatform("windows")]
#endif
        private static void AssertWorkbooksOpenViaExcelComOnWindows(IEnumerable<string> paths, string failureMessage,
            IReadOnlyDictionary<string, string>? expectedValues) {
            var failures = new ConcurrentQueue<string>();
            var thread = new Thread(() => {
                try {
                    RunWithExcelComLock(() => OpenWorkbooksViaExcelCom(paths.ToList(), failures, expectedValues));
                } catch (Exception ex) {
                    failures.Enqueue(DescribeExcelComFailure(ex));
                }
            });
            thread.IsBackground = true;
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
            if (!thread.Join(ExcelComWorkerTimeout)) {
                failures.Enqueue($"Excel COM smoke test timed out after {ExcelComWorkerTimeout.TotalSeconds:0} seconds, including up to {ExcelComLockTimeout.TotalSeconds:0} seconds waiting for the cross-process lock. The worker continues to own the lock until it exits.");
            }

            Assert.True(failures.IsEmpty, failureMessage + Environment.NewLine + string.Join(Environment.NewLine, failures));
        }

        private static void RunWithExcelComLock(Action action) {
            using var mutex = new Mutex(initiallyOwned: false, ExcelComMutexName);
            bool acquired = false;
            try {
                try {
                    acquired = mutex.WaitOne(ExcelComLockTimeout);
                } catch (AbandonedMutexException) {
                    acquired = true;
                }

                Assert.True(acquired,
                    $"Timed out after {ExcelComLockTimeout.TotalSeconds:0} seconds waiting for another OfficeIMO Excel COM validation process.");
                action();
            } finally {
                if (acquired) {
                    mutex.ReleaseMutex();
                }
            }
        }

#if NET5_0_OR_GREATER
        [SupportedOSPlatform("windows")]
#endif
        private static void OpenWorkbooksViaExcelCom(IReadOnlyList<string> paths, ConcurrentQueue<string> failures,
            IReadOnlyDictionary<string, string>? expectedValues) {
            object? excel = null;
            object? workbooks = null;

            try {
                var excelType = Type.GetTypeFromProgID("Excel.Application")
                    ?? throw new InvalidOperationException("Excel COM automation is not available.");
                excel = Activator.CreateInstance(excelType)
                    ?? throw new InvalidOperationException("Failed to create Excel COM automation instance.");

                excelType.InvokeMember("DisplayAlerts", BindingFlags.SetProperty, null, excel, new object[] { false });
                excelType.InvokeMember("Visible", BindingFlags.SetProperty, null, excel, new object[] { false });
                workbooks = excelType.InvokeMember("Workbooks", BindingFlags.GetProperty, null, excel, null);

                foreach (string path in paths) {
                    object? workbook = null;
                    try {
                        workbook = InvokeExcelComWhenReady(workbooks!, "Open", new object[] { path, 0, true });
                        if (expectedValues != null) {
                            excelType.InvokeMember("CalculateFull", BindingFlags.InvokeMethod, null, excel, null);
                            CheckExcelComValues(workbook!, expectedValues, failures);
                        }
                    } catch (Exception ex) when (ex is COMException or InvalidOperationException or MissingMethodException or TargetInvocationException) {
                        failures.Enqueue($"{Path.GetFileName(path)}: {DescribeExcelComFailure(ex)}");
                    } finally {
                        try {
                            if (workbook != null) InvokeExcelComWhenReady(workbook, "Close", new object[] { false });
                        } catch (Exception ex) when (ex is COMException or MissingMethodException or TargetInvocationException) {
                            failures.Enqueue($"{Path.GetFileName(path)} close: {DescribeExcelComFailure(ex)}");
                        }

                        if (workbook != null && Marshal.IsComObject(workbook)) {
                            Marshal.FinalReleaseComObject(workbook);
                        }
                    }
                }
            } catch (Exception ex) when (ex is COMException or InvalidOperationException or MissingMethodException or TargetInvocationException) {
                failures.Enqueue(DescribeExcelComFailure(ex));
            } finally {
                try {
                    if (excel != null) InvokeExcelComWhenReady(excel, "Quit", null);
                } catch (Exception ex) when (ex is COMException or MissingMethodException or TargetInvocationException) {
                    failures.Enqueue("Excel quit: " + DescribeExcelComFailure(ex));
                }

                if (workbooks != null && Marshal.IsComObject(workbooks)) {
                    Marshal.FinalReleaseComObject(workbooks);
                }
                if (excel != null && Marshal.IsComObject(excel)) {
                    Marshal.FinalReleaseComObject(excel);
                }
            }
        }

        private static object? InvokeExcelComWhenReady(object target, string method, object[]? arguments) {
            var elapsed = System.Diagnostics.Stopwatch.StartNew();
            while (true) {
                try {
                    return target.GetType().InvokeMember(method, BindingFlags.InvokeMethod, null, target, arguments);
                } catch (Exception exception) when (IsExcelComBusy(exception) && elapsed.Elapsed < ExcelComOpenTimeout) {
                    // Excel rejects calls while refreshing a pivot. Only retry a call
                    // that the COM server explicitly refused; crashes remain failures.
                    Thread.Sleep(50);
                }
            }
        }

        private static bool IsExcelComBusy(Exception exception) {
            Exception actual = exception is TargetInvocationException { InnerException: not null } invocation
                ? invocation.InnerException! : exception;
            return actual is COMException && (actual.HResult == unchecked((int)0x80010001)
                || actual.HResult == unchecked((int)0x8001010A));
        }

#if NET5_0_OR_GREATER
        [SupportedOSPlatform("windows")]
#endif
        private static void CheckExcelComValues(object workbook, IReadOnlyDictionary<string, string> expectedValues,
            ConcurrentQueue<string> failures) {
            object? sheets = null, sheet = null;
            try {
                sheets = workbook.GetType().InvokeMember("Worksheets", BindingFlags.GetProperty, null, workbook, null);
                sheet = sheets!.GetType().InvokeMember("Item", BindingFlags.GetProperty, null, sheets, new object[] { 1 });
                foreach (var expected in expectedValues) {
                    object? range = null;
                    try {
                        range = sheet!.GetType().InvokeMember("Range", BindingFlags.GetProperty, null, sheet, new object[] { expected.Key });
                        string? actual = range!.GetType().InvokeMember("Text", BindingFlags.GetProperty, null, range, null)?.ToString();
                        if (actual != expected.Value) failures.Enqueue($"Excel calculated {expected.Key} as '{actual}', expected '{expected.Value}'.");
                    } finally {
                        if (range != null && Marshal.IsComObject(range)) Marshal.FinalReleaseComObject(range);
                    }
                }
            } finally {
                if (sheet != null && Marshal.IsComObject(sheet)) Marshal.FinalReleaseComObject(sheet);
                if (sheets != null && Marshal.IsComObject(sheets)) Marshal.FinalReleaseComObject(sheets);
            }
        }

        private static string DescribeExcelComFailure(Exception ex) {
            var parts = new List<string>();
            for (Exception? current = ex; current is not null; current = current.InnerException) {
                if (current is not TargetInvocationException) {
                    parts.Add(current.GetType().Name + ": " + current.Message);
                }
            }

            return parts.Count == 0 ? ex.GetType().Name + ": " + ex.Message : string.Join(" <- ", parts);
        }

        [Fact]
        public void Test_ExcelWorkbooks_OpenInDesktopExcelWhenAvailable() {
            if (!IsWindowsPlatform()) {
                return;
            }

            string directory = Path.Combine(_directoryWithFiles, "DesktopExcelSmoke", GetCurrentTargetFrameworkLabel());
            Directory.CreateDirectory(directory);

            var files = new[] {
                CreateDesktopExcelValuesWorkbook(Path.Combine(directory, "Values.Formulas.xlsx")),
                CreateDesktopExcelTableWorkbook(Path.Combine(directory, "Table.Filter.Freeze.xlsx")),
                CreateDesktopExcelFormattingWorkbook(Path.Combine(directory, "Formatting.Validation.xlsx")),
                CreateDesktopExcelChartWorkbook(Path.Combine(directory, "Charts.ComboScatter.xlsx")),
                CreateDesktopExcelRecipeChartWorkbook(Path.Combine(directory, "Charts.Recipes.xlsx")),
                CreateDesktopExcelModernChartWorkbook(Path.Combine(directory, "Charts.ModernCompatible.xlsx")),
                CreateDesktopExcelPivotInteractionWorkbook(Path.Combine(directory, "Pivot.Interactions.xlsx"))
            };

            AssertWorkbooksOpenViaExcelComWhenAvailable(files,
                "One or more generated Excel workbooks required repair or failed to open in desktop Excel.");
        }

        private static string CreateDesktopExcelValuesWorkbook(string filePath) {
            using var document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Values");
            sheet.Cell(1, 1).Value("Name");
            sheet.Cell(1, 2).Value("Amount");
            sheet.Cell(2, 1).Value("Alpha");
            sheet.Cell(2, 2).Value(10d);
            sheet.Cell(3, 1).Value("Beta");
            sheet.Cell(3, 2).Value(20.5d);
            sheet.Cell(4, 2).Formula("SUM(B2:B3)");
            sheet.Range("A1:B1").Bold().FillColor(global::OfficeIMO.OfficeColor.Parse("D9EAF7")).FontColor(global::OfficeIMO.OfficeColor.Parse("1F4E79"));
            document.Save();
            return filePath;
        }

        private static string CreateDesktopExcelTableWorkbook(string filePath) {
            using var document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("Region");
            sheet.Cell(1, 2).Value("Score");
            sheet.Cell(2, 1).Value("North");
            sheet.Cell(2, 2).Value(80d);
            sheet.Cell(3, 1).Value("South");
            sheet.Cell(3, 2).Value(95d);
            sheet.AddTable("A1:B3", true, "ScoresTable", OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium9);
            sheet.Range("A1:B3").AutoFilter().Column(0).Equals(new[] { "North", "South" });
            sheet.View.Freeze(topRows: 1, leftColumns: 1);
            document.Save();
            return filePath;
        }

        private static string CreateDesktopExcelFormattingWorkbook(string filePath) {
            using var document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Formatting");
            sheet.Cell(1, 1).Value("Score");
            sheet.Cell(2, 1).Value(42d);
            sheet.Cell(3, 1).Value(87d);
            sheet.Range("A2:A3").ConditionalFormat().ColorScale(OfficeColor.Red, OfficeColor.Lime);
            sheet.Range("A2:A3").ConditionalFormat().DataBar(OfficeColor.Blue);
            sheet.Range("A2:A3").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.GreaterThan, "50");
            document.Save();
            return filePath;
        }

        private static string CreateDesktopExcelChartWorkbook(string filePath) {
            using var document = ExcelDocument.Create(filePath);
            document.DefaultChartStylePreset = ExcelChartStylePreset.Default;
            ExcelSheet sheet = document.AddSheet("Summary");

            var data = new OfficeChartData(
                new[] { "Q1", "Q2", "Q3", "Q4" },
                new[] {
                    new OfficeSeries("Sales", new[] { 10d, 20d, 25d, 30d }) {
                        ChartType = OfficeChartType.ColumnClustered,
                        AxisGroup = OfficeChartAxisGroup.Primary
                    },
                    new OfficeSeries("Trend", new[] { 12d, 18d, 28d, 35d }) {
                        ChartType = OfficeChartType.Line,
                        AxisGroup = OfficeChartAxisGroup.Secondary
                    }
                });

            ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 2, Column = 6, Width = OfficeLength.Pixels(640), Height = OfficeLength.Pixels(360), Title = "Sales vs Trend" });
            chart.SetSeriesDataLabels(1, new OfficeChartDataLabelTemplate { ShowValue = true, Position = OfficeChartDataLabelPosition.Top })
                 .SetSeriesDataLabels(1, 2, new OfficeChartDataLabelTemplate { ShowValue = true, Position = OfficeChartDataLabelPosition.OutsideEnd });

            document.Save();
            return filePath;
        }

        private static string CreateDesktopExcelRecipeChartWorkbook(string filePath)
        {
            using var document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Dashboard");
            sheet.Cell(1, 1).Value("Month");
            sheet.Cell(1, 2).Value("Revenue");
            sheet.Cell(2, 1).Value("Jan");
            sheet.Cell(2, 2).Value(10d);
            sheet.Cell(3, 1).Value("Feb");
            sheet.Cell(3, 2).Value(16d);
            sheet.Cell(4, 1).Value("Mar");
            sheet.Cell(4, 2).Value(13d);
            sheet.AddTable("A1:B4", hasHeader: true, name: "RevenueData", style: OfficeIMO.Excel.ExcelTableStyle.TableStyleMedium9);
            sheet.AddDashboardChart(new ExcelDashboardChartOptions { Preset = ExcelDashboardChartPreset.Trend, Range = "A1:B4", Row = 1, Column = 5 });
            sheet.AddDashboardChart(new ExcelDashboardChartOptions { Preset = ExcelDashboardChartPreset.TopItems, Range = "A1:B4", Row = 18, Column = 5, Title = "Top Revenue" });
            sheet.AddDashboardChart(new ExcelDashboardChartOptions { Preset = ExcelDashboardChartPreset.Comparison, Range = "A1:B4", Row = 35, Column = 5, Title = "Revenue Variance" });
            sheet.AddDashboardChart(new ExcelDashboardChartOptions { Preset = ExcelDashboardChartPreset.KpiScorecard, Range = "A1:B4", Row = 52, Column = 5, Title = "Revenue KPI" });
            sheet.AddDashboardChart(new ExcelDashboardChartOptions { Preset = ExcelDashboardChartPreset.Contribution, Range = "A1:B4", Row = 69, Column = 5, Title = "Revenue Mix" });
            sheet.AddDashboardChart(new ExcelDashboardChartOptions { Preset = ExcelDashboardChartPreset.StatusBreakdown, Range = sheet.GetTableRange("RevenueData")!, Row = 86, Column = 5, Width = OfficeLength.Pixels(520), Height = OfficeLength.Pixels(320), Title = "Revenue Mix" });
            sheet.AddDashboardChart(new ExcelDashboardChartOptions { Preset = ExcelDashboardChartPreset.VarianceBridge, Range = sheet.GetTableRange("RevenueData")!, Row = 103, Column = 5, Width = OfficeLength.Pixels(720), Height = OfficeLength.Pixels(360), Title = "Revenue Bridge" });
            document.Save();
            return filePath;
        }

        private static string CreateDesktopExcelModernChartWorkbook(string filePath) {
            using var document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Dashboard");
            sheet.AddChart(OfficeChartType.Histogram, new OfficeChartData(new[] { "Values" }, new[] { new OfficeSeries("Value", new[] { 1d, 2d, 2d, 3d, 5d, 8d }) }), new ExcelChartOptions { UseClassicChart = true, Histogram = { BinCount = 3 } });
            sheet.AddChart(OfficeChartType.Pareto, new OfficeChartData(new[] { "Returns", "Delays", "Damage" }, new[] { new OfficeSeries("Value", new[] { 8d, 13d, 3d }) }), new ExcelChartOptions { UseClassicChart = true, Column = 10 });
            sheet.AddChart(OfficeChartType.Funnel, new OfficeChartData(new[] { "Leads", "Qualified", "Won" }, new[] { new OfficeSeries("Value", new[] { 120d, 70d, 25d }) }), new ExcelChartOptions { UseClassicChart = true, Row = 20 });
            sheet.AddChart(OfficeChartType.Waterfall, new OfficeChartData(new[] { "Opening", "Growth", "Cost" }, new[] { new OfficeSeries("Value", new[] { 100d, 35d, -20d }) }), new ExcelChartOptions { UseClassicChart = true, Row = 20, Column = 10 });
            document.Save();
            return filePath;
        }

        private static string CreateDesktopExcelPivotInteractionWorkbook(string filePath)
        {
            using var document = ExcelDocument.Create(filePath);
            ExcelSheet source = document.AddSheet("Source");
            WriteDesktopPivotSource(source, 3);
            source.AddPivotTable("A1:C4", "E2", options: new ExcelPivotTableOptions { Name = "SalesPivot", RowFields = new[] { "Region" }, DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum, "Total Sales") } });
            ExcelSheet expanded = document.AddSheet("Expanded");
            WriteDesktopPivotSource(expanded, 4);
            source.UpdatePivotTableSource("SalesPivot", expanded, "$A$1:$C$5");
            document.AddPivotSlicerCache("SalesPivot", "Region");
            document.AddPivotTimelineCache("SalesPivot", "Date");
            document.Save();
            return filePath;
        }

        private static void WriteDesktopPivotSource(ExcelSheet sheet, int dataRows) {
            sheet.Cell(1, 1).Value("Region");
            sheet.Cell(1, 2).Value("Date");
            sheet.Cell(1, 3).Value("Sales");
            for (int index = 0; index < dataRows; index++) {
                sheet.Cell(index + 2, 1).Value(index % 2 == 0 ? "East" : "West");
                sheet.Cell(index + 2, 2).Value(new DateTime(2026, index + 1, 1));
                sheet.Cell(index + 2, 3).Value((index + 1) * 100d);
            }
        }
    }
}
using System.Reflection;
using System.Runtime.InteropServices;
#if NET5_0_OR_GREATER
using System.Runtime.Versioning;
#endif
using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls;
using OfficeIMO.Excel.LegacyXls.Diagnostics;
using OfficeIMO.Excel.LegacyXls.Model;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        private const string LegacyXlsComValidationEnv = "OFFICEIMO_RUN_LEGACY_XLS_COM_VALIDATION";
        private const int XlExcel8FileFormat = 56;
        private const int XlCellValueCondition = 1;
        private const int XlGreaterCondition = 5;
        private const int XlValidateList = 3;
        private const int XlValidAlertWarning = 2;
        private const int XlBetween = 1;
        private const int XlColumnClusteredChart = 51;
        private const int MsoShapeRectangle = 1;

#if NET5_0_OR_GREATER
        [SupportedOSPlatform("windows")]
#endif
        [LegacyXlsComFact]
        public void LegacyXls_ComGeneratedWorkbook_ImportsAndOpensInDesktopExcelWhenRequested() {
            Assert.True(IsWindowsPlatform(), "Legacy XLS COM validation requires Windows.");
            Assert.True(IsExcelComAvailable(), "Legacy XLS COM validation requires Microsoft Excel COM automation.");

            string targetFrameworkLabel = GetCurrentTargetFrameworkLabel();
            string directory = Path.Combine(_directoryWithFiles, "XlsCom", targetFrameworkLabel);
            Directory.CreateDirectory(directory);
            string sourceXlsPath = Path.Combine(directory, "features.xls");
            string importedXlsxPath = Path.Combine(directory, "features.xlsx");
            string convertedXlsxPath = Path.Combine(directory, "features.converted.xlsx");

            CreateLegacyXlsWorkbookViaExcelCom(sourceXlsPath);
            AssertWorkbooksOpenViaExcelComWhenAvailable(new[] { sourceXlsPath }, "The generated legacy XLS workbook did not open through desktop Excel.");

            using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(sourceXlsPath, new LegacyXlsImportOptions {
                ReportUnsupportedContent = true
            });
            string importEvidence = GetLegacyXlsImportEvidence(result);
            Assert.DoesNotContain(result.NativeDiagnostics, diagnostic => diagnostic.Severity == LegacyXlsDiagnosticSeverity.Error);
            Assert.True(result.ImportReport.CellCount >= 16, importEvidence);
            Assert.True(result.ImportReport.FormulaCellCount >= 1, importEvidence);
            Assert.True(result.ImportReport.DataValidationCount >= 1, importEvidence);
            Assert.True(result.ImportReport.ConditionalFormattingCount >= 1, importEvidence);
            Assert.True(result.ImportReport.AutoFilterCriteriaCount >= 1, importEvidence);
            Assert.Contains(result.Workbook.ChartRecords, record => record.Kind != LegacyXlsChartRecordKind.PreserveOnly);
            Assert.Contains(result.Workbook.DrawingRecords, record => record.Kind != LegacyXlsDrawingRecordKind.PreserveOnly);
            LegacyXlsWorksheet importedSheet = Assert.Single(result.Workbook.Worksheets);
            Assert.Contains(importedSheet.DataValidations, validation =>
                validation.Type == LegacyXlsDataValidationType.List
                && validation.Ranges.Contains("A2:A5")
                && validation.ListItems.Contains("Open")
                && validation.ListItems.Contains("Closed")
                && validation.ListItems.Contains("Pending")
                && validation.ErrorStyle == LegacyXlsDataValidationErrorStyle.Warning
                && validation.SuppressDropDown);
            Assert.Contains(importedSheet.ConditionalFormattings, conditionalFormatting =>
                conditionalFormatting.Type == LegacyXlsConditionalFormattingType.CellIs
                && conditionalFormatting.Operator == LegacyXlsConditionalFormattingOperator.GreaterThan
                && conditionalFormatting.Ranges.Contains("B2:B5"));
            Assert.Contains(importedSheet.AutoFilterCriteria, criteria =>
                criteria.ColumnId == 0
                && criteria.Conditions.Any(condition =>
                    condition.Operator == LegacyXlsAutoFilterOperator.Equal
                    && string.Equals(condition.Value, "Open", StringComparison.OrdinalIgnoreCase)));

            Directory.CreateDirectory(Path.GetDirectoryName(importedXlsxPath)!);
            result.Document.Save(importedXlsxPath);
            ExcelDocument.Convert(sourceXlsPath, convertedXlsxPath, new ExcelDocumentConversionOptions {
                LossPolicy = OfficeConversionLossPolicy.Allow
            });
            AssertWorkbooksOpenViaExcelComWhenAvailable(new[] { importedXlsxPath, convertedXlsxPath }, "One or more imported or converted XLSX workbooks did not open through desktop Excel.");
        }

#if NET5_0_OR_GREATER
        [SupportedOSPlatform("windows")]
#endif
        [LegacyXlsComFact]
        public void LegacyXls_CorpusFixtures_OpenBeforeAndAfterImportInDesktopExcelWhenRequested() {
            Assert.True(IsWindowsPlatform(), "Legacy XLS COM validation requires Windows.");
            Assert.True(IsExcelComAvailable(), "Legacy XLS COM validation requires Microsoft Excel COM automation.");

            string corpusDirectory = Path.Combine(GetTestsProjectRoot(), "Documents", "LegacyXlsCorpus");
            Assert.True(Directory.Exists(corpusDirectory), $"Legacy XLS corpus directory '{corpusDirectory}' was not found.");

            string[] workbookPaths = Directory.GetFiles(corpusDirectory, "*.xls", SearchOption.AllDirectories)
                .Where(path => !Path.GetFileName(path).StartsWith("~$", StringComparison.Ordinal))
                .OrderBy(path => path, StringComparer.OrdinalIgnoreCase)
                .ToArray();
            Assert.NotEmpty(workbookPaths);

            AssertWorkbooksOpenViaExcelComWhenAvailable(workbookPaths, "One or more legacy XLS corpus source workbooks failed to open in desktop Excel.");

            string outputDirectory = Path.Combine(_directoryWithFiles, "XlsCorpusCom", GetCurrentTargetFrameworkLabel());
            Directory.CreateDirectory(outputDirectory);
            var importedPaths = new List<string>(workbookPaths.Length);
            int workbookIndex = 0;
            foreach (string workbookPath in workbookPaths) {
                using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(workbookPath, new LegacyXlsImportOptions {
                    ReportUnsupportedContent = true
                });
                Assert.DoesNotContain(result.NativeDiagnostics, diagnostic => diagnostic.Severity == LegacyXlsDiagnosticSeverity.Error);

                string sourceName = Path.GetFileNameWithoutExtension(workbookPath);
                string boundedSourceName = sourceName.Substring(0, Math.Min(sourceName.Length, 32));
                string outputName = $"{workbookIndex++:D3}-{boundedSourceName}.imported.xlsx";
                string importedPath = Path.Combine(outputDirectory, outputName);
                result.Document.Save(importedPath, new ExcelSaveOptions {
                    LossPolicy = OfficeConversionLossPolicy.Allow
                });
                importedPaths.Add(importedPath);
            }

            AssertWorkbooksOpenViaExcelComWhenAvailable(importedPaths, "One or more imported legacy XLS corpus workbooks failed to open in desktop Excel.");
        }

        private static bool IsLegacyXlsComValidationRequested() {
            string? value = Environment.GetEnvironmentVariable(LegacyXlsComValidationEnv);
            return string.Equals(value, "1", StringComparison.Ordinal)
                || string.Equals(value, "true", StringComparison.OrdinalIgnoreCase);
        }

        private static string GetLegacyXlsImportEvidence(LegacyXlsLoadResult result) {
            LegacyXlsImportReport report = result.ImportReport;
            LegacyXlsWorksheet? sheet = result.Workbook.Worksheets.FirstOrDefault();
            string dataValidationTypes = sheet == null
                ? "(no sheet)"
                : string.Join(",", sheet.DataValidations.Select(validation => validation.Type.ToString()));
            string conditionalFormattingTypes = sheet == null
                ? "(no sheet)"
                : string.Join(",", sheet.ConditionalFormattings.Select(formatting => formatting.Type.ToString()));
            string autoFilterCriteria = sheet == null
                ? "(no sheet)"
                : string.Join(",", sheet.AutoFilterCriteria.Select(criteria => $"{criteria.ColumnId}:{criteria.Conditions.Count}"));
            string dataValidationUnsupportedDetails = string.Join(",", result.UnsupportedFeatures
                .Where(feature => feature.Kind == LegacyXlsUnsupportedFeatureKind.DataValidation)
                .Select(feature => feature.DetailCode ?? feature.Code)
                .Take(6));
            string conditionalFormattingUnsupportedDetails = string.Join(",", result.UnsupportedFeatures
                .Where(feature => feature.Kind == LegacyXlsUnsupportedFeatureKind.ConditionalFormatting)
                .Select(feature => feature.DetailCode ?? feature.Code)
                .Take(6));
            string unsupportedDetails = string.Join(",", result.UnsupportedFeatures.Select(feature => feature.DetailCode ?? feature.Code).Take(12));

            return "Legacy XLS COM import evidence: "
                + $"Cells={report.CellCount}, Formulas={report.FormulaCellCount}, "
                + $"DataValidations={report.DataValidationCount} [{dataValidationTypes}] UnsupportedDV=[{dataValidationUnsupportedDetails}], "
                + $"ConditionalFormatting={report.ConditionalFormattingCount} [{conditionalFormattingTypes}] UnsupportedCF=[{conditionalFormattingUnsupportedDetails}], "
                + $"AutoFilter={report.AutoFilterCriteriaCount} [{autoFilterCriteria}], "
                + $"DefinedNames={report.DefinedNameCount}, "
                + $"Unsupported={report.UnsupportedFeatureCount} [{unsupportedDetails}].";
        }

        private static string GetCurrentTargetFrameworkLabel() {
#if NET472
            return "net472";
#elif NET10_0_OR_GREATER
            return "net10";
#else
            string frameworkName = typeof(Excel).Assembly
                .GetCustomAttribute<System.Runtime.Versioning.TargetFrameworkAttribute>()?
                .FrameworkName ?? "unknown";

            var builder = new System.Text.StringBuilder(frameworkName.Length);
            foreach (char character in frameworkName) {
                builder.Append(char.IsLetterOrDigit(character) ? character : '_');
            }

            return builder.ToString().Trim('_');
#endif
        }

#if NET5_0_OR_GREATER
        [SupportedOSPlatform("windows")]
#endif
        private static void CreateLegacyXlsWorkbookViaExcelCom(string path) {
            var failures = new System.Collections.Concurrent.ConcurrentQueue<string>();
            var thread = new Thread(() => {
                try {
                    RunWithExcelComLock(() =>
                        CreateLegacyXlsWorkbookViaExcelComOnStaThread(path));
                } catch (Exception ex) {
                    failures.Enqueue(DescribeExcelComFailure(ex));
                }
            });

            thread.IsBackground = true;
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
            if (!thread.Join(ExcelComWorkerTimeout)) {
                failures.Enqueue($"Excel COM legacy XLS generation timed out after {ExcelComWorkerTimeout.TotalSeconds:0} seconds, including up to {ExcelComLockTimeout.TotalSeconds:0} seconds waiting for the cross-process lock. The worker continues to own the lock until it exits.");
            }

            Assert.True(failures.IsEmpty, "Failed to generate the legacy XLS workbook through desktop Excel." + Environment.NewLine + string.Join(Environment.NewLine, failures));
        }

#if NET5_0_OR_GREATER
        [SupportedOSPlatform("windows")]
#endif
        private static void CreateLegacyXlsWorkbookViaExcelComOnStaThread(string path) {
            object? excel = null;
            object? workbooks = null;
            object? workbook = null;
            object? worksheet = null;
            Exception? generationFailure = null;

            try {
                var excelType = Type.GetTypeFromProgID("Excel.Application")
                    ?? throw new InvalidOperationException("Excel COM automation is not available.");
                excel = Activator.CreateInstance(excelType)
                    ?? throw new InvalidOperationException("Failed to create Excel COM automation instance.");

                SetComProperty(excel, "DisplayAlerts", false);
                SetComProperty(excel, "Visible", false);
                workbooks = GetComProperty(excel, "Workbooks");
                workbook = InvokeCom(workbooks!, "Add");
                worksheet = GetComProperty(workbook!, "Worksheets", 1);
                SetComProperty(worksheet!, "Name", "Data");

                SetCellValue(worksheet!, 1, 1, "Status");
                SetCellValue(worksheet!, 1, 2, "Amount");
                SetCellValue(worksheet!, 1, 3, "Adjusted");
                SetCellValue(worksheet!, 1, 4, "When");
                SetCellValue(worksheet!, 2, 1, "Open");
                SetCellValue(worksheet!, 2, 2, 125.5d);
                SetCellFormula(worksheet!, 2, 3, "=B2*1.1");
                SetCellValue(worksheet!, 2, 4, new DateTime(2026, 1, 15));
                SetCellValue(worksheet!, 3, 1, "Closed");
                SetCellValue(worksheet!, 3, 2, 80d);
                SetCellFormula(worksheet!, 3, 3, "=B3*1.1");
                SetCellValue(worksheet!, 3, 4, new DateTime(2026, 2, 20));
                SetCellValue(worksheet!, 4, 1, "Open");
                SetCellValue(worksheet!, 4, 2, 210.25d);
                SetCellFormula(worksheet!, 4, 3, "=B4*1.1");
                SetCellValue(worksheet!, 4, 4, new DateTime(2026, 3, 10));
                SetCellValue(worksheet!, 5, 1, "Pending");
                SetCellValue(worksheet!, 5, 2, 42d);
                SetCellFormula(worksheet!, 5, 3, "=B5*1.1");
                SetCellValue(worksheet!, 5, 4, new DateTime(2026, 4, 5));

                object headerRange = GetComProperty(worksheet!, "Range", "A1:D1")!;
                SetComProperty(GetComProperty(headerRange, "Font")!, "Bold", true);
                SetComProperty(GetComProperty(headerRange, "Interior")!, "Color", 0xD9EAD3);
                SetComProperty(GetComProperty(worksheet!, "Range", "B2:C5")!, "NumberFormat", "$#,##0.00");
                SetComProperty(GetComProperty(worksheet!, "Range", "D2:D5")!, "NumberFormat", "m/d/yyyy");
                SetComProperty(GetComProperty(worksheet!, "Columns", "A:D")!, "ColumnWidth", 14d);

                object dataRange = GetComProperty(worksheet!, "Range", "A1:D5")!;
                InvokeCom(dataRange, "AutoFilter", 1, "Open");

                object statusValidation = GetComProperty(GetComProperty(worksheet!, "Range", "A2:A5")!, "Validation")!;
                InvokeCom(statusValidation, "Delete");
                InvokeCom(statusValidation, "Add", XlValidateList, XlValidAlertWarning, XlBetween, "Open,Closed,Pending");
                SetComProperty(statusValidation, "InCellDropdown", false);

                object formatConditions = GetComProperty(GetComProperty(worksheet!, "Range", "B2:B5")!, "FormatConditions")!;
                object condition = InvokeCom(formatConditions, "Add", XlCellValueCondition, XlGreaterCondition, "100")!;
                SetComProperty(GetComProperty(condition, "Interior")!, "Color", 0xC6EFCE);

                InvokeCom(GetComProperty(worksheet!, "Range", "A2")!, "AddComment", "Generated by Excel COM for legacy XLS import validation.");
                object hyperlinks = GetComProperty(worksheet!, "Hyperlinks")!;
                InvokeCom(hyperlinks, "Add", GetComProperty(worksheet!, "Range", "A6"), "https://officeimo.net/", Type.Missing, "OfficeIMO", "OfficeIMO");
                AddLegacyComShape(worksheet!);
                AddLegacyComChart(worksheet!);

                SetComProperty(GetComProperty(worksheet!, "PageSetup")!, "PrintTitleRows", "$1:$1");
                SetComProperty(GetComProperty(worksheet!, "PageSetup")!, "PrintArea", "$A$1:$D$6");
                InvokeCom(GetComProperty(workbook!, "Names")!, "Add", "Amounts", "=Data!$B$2:$B$5");

                if (File.Exists(path)) {
                    File.Delete(path);
                }

                InvokeCom(workbook!, "SaveAs", path, XlExcel8FileFormat);
            } catch (Exception ex) {
                generationFailure = ex;
                throw;
            } finally {
                // A cleanup failure after a failed generation is recorded on the generation error, which stays the one reported.
                try {
                    workbook?.GetType().InvokeMember("Close", BindingFlags.InvokeMethod, null, workbook, new object[] { false });
                } catch (Exception ex) when (ex is COMException or MissingMethodException or TargetInvocationException) {
                    if (generationFailure == null) throw new InvalidOperationException("Failed to close generated legacy XLS workbook.", ex);
                    RecordCleanupFailure(generationFailure, "Close", ex);
                } finally {
                    try {
                        excel?.GetType().InvokeMember("Quit", BindingFlags.InvokeMethod, null, excel, null);
                    } catch (Exception ex) when (ex is COMException or MissingMethodException or TargetInvocationException) {
                        if (generationFailure == null) throw new InvalidOperationException("Failed to quit Excel after legacy XLS generation.", ex);
                        RecordCleanupFailure(generationFailure, "Quit", ex);
                    }

                    ReleaseComObject(worksheet);
                    ReleaseComObject(workbook);
                    ReleaseComObject(workbooks);
                    ReleaseComObject(excel);
                }
            }
        }

        private static void RecordCleanupFailure(Exception generationFailure, string step, Exception cleanupFailure) {
            generationFailure.Data["Excel COM " + step + " failure"] = DescribeExcelComFailure(cleanupFailure);
        }

        private static void AddLegacyComShape(object worksheet) {
            object? shapes = null;
            object? shape = null;

            try {
                shapes = GetComProperty(worksheet, "Shapes");
                shape = InvokeCom(shapes!, "AddShape", MsoShapeRectangle, 260d, 28d, 120d, 45d);
            } catch (Exception ex) when (ex is COMException or MissingMethodException or TargetInvocationException) {
                throw new InvalidOperationException("Failed to add a legacy XLS COM drawing shape. " + DescribeExcelComFailure(ex), ex);
            } finally {
                ReleaseComObject(shape);
                ReleaseComObject(shapes);
            }
        }

        private static void AddLegacyComChart(object worksheet) {
            object? shapes = null;
            object? chartObject = null;
            object? chart = null;
            object? sourceRange = null;

            try {
                shapes = GetComProperty(worksheet, "Shapes");
                chartObject = InvokeCom(shapes!, "AddChart", XlColumnClusteredChart, 260d, 90d, 260d, 160d);
                chart = GetComProperty(chartObject!, "Chart");
                sourceRange = GetComProperty(worksheet, "Range", "A1:B5");
                InvokeCom(chart!, "SetSourceData", sourceRange!);
            } catch (Exception ex) when (ex is COMException or MissingMethodException or TargetInvocationException) {
                throw new InvalidOperationException("Failed to add a legacy XLS COM chart. " + DescribeExcelComFailure(ex), ex);
            } finally {
                ReleaseComObject(sourceRange);
                ReleaseComObject(chart);
                ReleaseComObject(chartObject);
                ReleaseComObject(shapes);
            }
        }

        private static object? GetComProperty(object target, string name, params object[] args) =>
            target.GetType().InvokeMember(name, BindingFlags.GetProperty, null, target, args.Length == 0 ? null : args);

        private static void SetComProperty(object target, string name, object value) =>
            target.GetType().InvokeMember(name, BindingFlags.SetProperty, null, target, new[] { value });

        private static object? InvokeCom(object target, string name, params object[] args) =>
            target.GetType().InvokeMember(name, BindingFlags.InvokeMethod, null, target, args.Length == 0 ? null : args);

        private static void SetCellValue(object worksheet, int row, int column, object value) {
            object cell = GetComProperty(worksheet, "Cells", row, column)!;
            SetComProperty(cell, "Value2", value);
            ReleaseComObject(cell);
        }

        private static void SetCellFormula(object worksheet, int row, int column, string formula) {
            object cell = GetComProperty(worksheet, "Cells", row, column)!;
            SetComProperty(cell, "Formula", formula);
            ReleaseComObject(cell);
        }

        private static void ReleaseComObject(object? value) {
            if (IsWindowsPlatform() && value != null && Marshal.IsComObject(value)) {
                Marshal.FinalReleaseComObject(value);
            }
        }
    }
}

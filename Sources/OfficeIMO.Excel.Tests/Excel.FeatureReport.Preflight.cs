using System.Reflection;
using System.Text;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;
using X = DocumentFormat.OpenXml.Spreadsheet;

namespace OfficeIMO.Tests
{
    public partial class Excel
    {
        [Fact]
        public void FeatureReport_Preflight_AllowsCleanReportWorkbookWorkflows() {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.Clean.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Report");
                sheet.Cell(1, 1).Value("Name");
                sheet.Cell(1, 2).Value("Score");
                sheet.Cell(2, 1).Value("Alpha");
                sheet.Cell(2, 2).Value(10d);
                sheet.Cell(3, 1).Value("Beta");
                sheet.Cell(3, 2).Value(20d);
                sheet.AddTable("A1:B3", hasHeaderRow: true, name: "Scores", style: ExcelTableStyle.TableStyleMedium4);
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelFeatureReport report = document.InspectFeatures();

                Assert.True(report.Can(ExcelPreflightCapability.ReadWorkbookData));
                Assert.True(report.Can(ExcelPreflightCapability.EditCellValues));
                Assert.True(report.Can(ExcelPreflightCapability.EditWorkbookStructure));
                Assert.True(report.Can(ExcelPreflightCapability.UseCachedFormulaValues));
                Assert.True(report.Can(ExcelPreflightCapability.CalculateFormulas));
                Assert.True(report.Can(ExcelPreflightCapability.BindTemplate));
                Assert.True(report.Can(ExcelPreflightCapability.ExportPdfReport));
                Assert.Empty(report.GetCapabilityDiagnostics(ExcelPreflightCapability.ExportPdfReport));
                Assert.Same(report, report.EnsureCan(ExcelPreflightCapability.ExportPdfReport));

                string markdown = report.ToMarkdown();
                Assert.Contains("## Capability Preflight", markdown);
                Assert.Contains("ExportPdfReport", markdown);
            }
        }

        [Fact]
        public void FeatureReport_Preflight_BlocksStructureTemplateAndPdfWhenPreserveOnlyPartsExist() {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.PreserveOnly.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Metadata");
                sheet.Cell(1, 1).Value("Resource");
                document.Save();
            }

            AddCustomXmlPart(filePath);

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelFeatureReport report = document.InspectFeatures();

                Assert.True(report.Can(ExcelPreflightCapability.ReadWorkbookData));
                Assert.True(report.Can(ExcelPreflightCapability.EditCellValues));
                Assert.False(report.Can(ExcelPreflightCapability.EditWorkbookStructure));
                Assert.False(report.Can(ExcelPreflightCapability.BindTemplate));
                Assert.False(report.Can(ExcelPreflightCapability.ExportPdfReport));

                Assert.Contains("Custom XML parts", string.Join(Environment.NewLine,
                    report.GetCapabilityDiagnostics(ExcelPreflightCapability.EditWorkbookStructure)));
                Assert.Contains("Custom XML parts", string.Join(Environment.NewLine,
                    report.GetCapabilityDiagnostics(ExcelPreflightCapability.ExportPdfReport)));

                InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
                    report.EnsureCan(ExcelPreflightCapability.ExportPdfReport));
                Assert.Contains("ExportPdfReport", exception.Message);
                Assert.Contains("Custom XML parts", exception.Message);
            }
        }

        [Fact]
        public void FeatureReport_Preflight_TreatsOfficeImoPivotMetadataAsEditable() {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.PivotMetadata.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                document.AddSheet("Metadata").Cell(1, 1).Value("Resource");
                document.AddWorkbookSlicerCache(new ExcelSlicerCacheOptions {
                    Name = "RegionSlicer",
                    SourceName = "Region",
                    PivotTableName = "SalesPivot"
                });
                document.Save();
            }

            using ExcelDocument inspected = ExcelDocument.Load(filePath, new ExcelLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });
            ExcelFeatureReport report = inspected.InspectFeatures();

            Assert.Empty(report.FindFeatures("Custom XML parts"));
            Assert.Equal(OfficeFeatureSupportLevel.Editable,
                Assert.Single(report.FindFeatures("Slicer binding metadata")).SupportLevel);
            Assert.True(report.Can(ExcelPreflightCapability.EditWorkbookStructure));
            Assert.True(report.Can(ExcelPreflightCapability.BindTemplate));
            Assert.True(report.Can(ExcelPreflightCapability.ExportPdfReport));
        }

        [Fact]
        public void FeatureReport_Preflight_AllowsPdfExportForExternalHyperlinks() {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.ExternalHyperlink.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Links");
                sheet.Cell(1, 1).Value("Resource");
                sheet.SetHyperlink(2, 1, "https://example.org/spec", display: "Spec");
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelFeatureReport report = document.InspectFeatures();

                Assert.True(report.Can(ExcelPreflightCapability.ReadWorkbookData));
                Assert.True(report.Can(ExcelPreflightCapability.ExportPdfReport));
                Assert.Contains(report.PartiallyEditableFeatures, feature => feature.Name == "External hyperlinks");
                Assert.DoesNotContain(report.PreservedFeatures, feature => feature.Name == "External workbook links");
                Assert.Empty(report.GetCapabilityDiagnostics(ExcelPreflightCapability.ExportPdfReport));
            }
        }

        [Fact]
        public void FeatureReport_Preflight_BlocksPdfExportForRelativeExternalHyperlinks() {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.RelativeHyperlink.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Links");
                sheet.Cell(1, 1).Value("Resource");
                sheet.Cell(2, 1).Value("Spec");
                document.Save();
            }

            AddWorksheetHyperlink(filePath, "A2", "../docs/spec.pdf", UriKind.Relative);

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelFeatureReport report = document.InspectFeatures();

                Assert.False(report.Can(ExcelPreflightCapability.ExportPdfReport));
                Assert.Contains(report.PartiallyEditableFeatures, feature => feature.Name == "PDF-unsupported hyperlinks");

                string diagnostics = string.Join(Environment.NewLine,
                    report.GetCapabilityDiagnostics(ExcelPreflightCapability.ExportPdfReport));
                Assert.Contains("PDF-unsupported hyperlinks", diagnostics);
                Assert.Contains("../docs/spec.pdf", diagnostics);
            }
        }

        [Fact]
        public void FeatureReport_Preflight_BlocksPdfExportForInternalHyperlinksToSkippedTargets() {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.InternalHiddenHyperlink.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet summary = document.AddSheet("Summary");
                summary.Cell(1, 1).Value("Resource");
                summary.Cell(2, 1).Value("Hidden target");

                ExcelSheet hidden = document.AddSheet("Hidden Details");
                hidden.Cell(1, 1).Value("Target");
                hidden.Hidden(true);
                document.Save();
            }

            AddWorksheetInternalHyperlink(filePath, "A2", "'Hidden Details'!A1");

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelFeatureReport report = document.InspectFeatures();

                Assert.False(report.Can(ExcelPreflightCapability.ExportPdfReport));
                Assert.Contains(report.PartiallyEditableFeatures, feature => feature.Name == "PDF-unsupported hyperlinks");

                string diagnostics = string.Join(Environment.NewLine,
                    report.GetCapabilityDiagnostics(ExcelPreflightCapability.ExportPdfReport));
                Assert.Contains("PDF-unsupported hyperlinks", diagnostics);
                Assert.Contains("Hidden Details", diagnostics);
                Assert.Contains("hidden and skipped", diagnostics);
            }
        }

        [Fact]
        public void FeatureReport_Preflight_BlocksFormulaCalculationAndCachedReadsWhenFormulaStateIsUnsafe() {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.Formulas.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Calc");
                sheet.Cell(1, 1).Value("A");
                sheet.Cell(2, 1).Value("B");
                sheet.Cell(1, 2).Formula("TRANSPOSE(A1:A2)");
                sheet.Cell(2, 2).Formula("B1+1");
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelFeatureReport report = document.InspectFeatures();

                Assert.False(report.Can(ExcelPreflightCapability.UseCachedFormulaValues));
                Assert.False(report.Can(ExcelPreflightCapability.CalculateFormulas));
                Assert.False(report.Can(ExcelPreflightCapability.ExportPdfReport));
                Assert.Contains(report.PreservedFeatures, feature => feature.Name == "Formula dependency issues");

                string calculationDiagnostics = string.Join(Environment.NewLine,
                    report.GetCapabilityDiagnostics(ExcelPreflightCapability.CalculateFormulas));
                Assert.Contains("Formula calculation blockers", calculationDiagnostics);
                Assert.Contains("Formula dependency issues", calculationDiagnostics);
                Assert.Contains("Formula calculation blockers", Assert.Throws<InvalidOperationException>(() =>
                    report.EnsureCan(ExcelPreflightCapability.CalculateFormulas)).Message);

                string cachedValueDiagnostics = string.Join(Environment.NewLine,
                    report.GetCapabilityDiagnostics(ExcelPreflightCapability.UseCachedFormulaValues));
                Assert.Contains("Missing formula caches", cachedValueDiagnostics);
                Assert.DoesNotContain("Formula dependency issues", cachedValueDiagnostics);
            }
        }

        [Fact]
        public void FeatureReport_Preflight_AllowsCachedReadsWhenUnsupportedDependenciesHaveCleanCaches() {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.CleanCachedDependency.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Calc");
                sheet.Cell(1, 1).Value("A");
                sheet.Cell(1, 2).Formula("CELL(\"contents\",A1)");
                sheet.Cell(1, 3).Formula("B1+1");
                document.Save();
            }

            AddCachedFormulaValue(filePath, "B1", "1");
            AddCachedFormulaValue(filePath, "C1", "2");
            ClearWorkbookRecalculationRequest(filePath);

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelFeatureReport report = document.InspectFeatures();

                Assert.True(report.Can(ExcelPreflightCapability.UseCachedFormulaValues));
                Assert.False(report.Can(ExcelPreflightCapability.CalculateFormulas));
                Assert.True(report.Can(ExcelPreflightCapability.ExportPdfReport));
                Assert.Contains(report.PreservedFeatures, feature => feature.Name == "Formula dependency issues");
                Assert.Empty(report.GetCapabilityDiagnostics(ExcelPreflightCapability.UseCachedFormulaValues));
            }
        }

        [Fact]
        public void FeatureReport_Preflight_BlocksCachedReadsWhenWorkbookRequestsRecalculation() {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.RecalcRequest.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Calc");
                sheet.Cell(1, 1).Value(2d);
                sheet.Cell(1, 2).Formula("A1+1");
                Assert.Equal(1, document.Calculate());
                document.ConfigureFullCalculationOnOpen();
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelFeatureReport report = document.InspectFeatures();

                Assert.False(report.Can(ExcelPreflightCapability.UseCachedFormulaValues));
                Assert.False(report.Can(ExcelPreflightCapability.ExportPdfReport));
                Assert.Contains(report.PreservedFeatures, feature => feature.Name == "Workbook recalculation requests");

                string diagnostics = string.Join(Environment.NewLine,
                    report.GetCapabilityDiagnostics(ExcelPreflightCapability.UseCachedFormulaValues));
                Assert.Contains("Workbook recalculation requests", diagnostics);
            }
        }

        [Fact]
        public void FeatureReport_Preflight_ReportsRepairHintsForBlockedCapabilities() {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.RepairHints.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Calc");
                sheet.Cell(1, 1).Value(2d);
                sheet.Cell(1, 2).Formula("A1+1");
                document.ConfigureFullCalculationOnOpen();
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelFeatureReport report = document.InspectFeatures();

                var hints = report.GetRepairHints(ExcelPreflightCapability.UseCachedFormulaValues);
                Assert.Contains(hints, hint => hint.FeatureName == "Missing formula caches");
                Assert.Contains(hints, hint => hint.FeatureName == "Workbook recalculation requests");
                Assert.Contains(hints, hint => hint.Action.Contains("Refresh cached formula values", StringComparison.Ordinal));

                string markdown = report.ToMarkdown();
                Assert.Contains("## Repair Hints", markdown);
                Assert.Contains("Refresh cached formula values", markdown);
            }
        }

        [Fact]
        public void FeatureReport_Preflight_AllowsPdfExportWhenUnsafeFormulaCachesAreOnlyHidden() {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.HiddenFormulaCaches.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet visible = document.AddSheet("Report");
                visible.Cell(1, 1).Value("Ready");

                ExcelSheet hidden = document.AddSheet("Scratch");
                hidden.Cell(1, 1).Value(2d);
                hidden.Cell(1, 2).Formula("A1+1");
                hidden.Hidden(true);
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelFeatureReport report = document.InspectFeatures();

                Assert.False(report.Can(ExcelPreflightCapability.UseCachedFormulaValues));
                Assert.True(report.Can(ExcelPreflightCapability.ExportPdfReport));
                Assert.Contains(report.PreservedFeatures, feature => feature.Name == "Missing formula caches");
                Assert.DoesNotContain(report.PreservedFeatures, feature => feature.Name == "PDF-missing formula caches");
                Assert.Empty(report.GetCapabilityDiagnostics(ExcelPreflightCapability.ExportPdfReport));
            }
        }

        [Fact]
        public void FeatureReport_Preflight_IgnoresWorkbookRecalculationRequestWhenNoFormulasExist() {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.RecalcNoFormulas.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Ready");
                document.ConfigureFullCalculationOnOpen();
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelFeatureReport report = document.InspectFeatures();

                Assert.True(report.Can(ExcelPreflightCapability.UseCachedFormulaValues));
                Assert.True(report.Can(ExcelPreflightCapability.ExportPdfReport));
                Assert.DoesNotContain(report.PreservedFeatures, feature => feature.Name == "Workbook recalculation requests");
                Assert.Empty(report.GetCapabilityDiagnostics(ExcelPreflightCapability.UseCachedFormulaValues));
            }
        }

        [Fact]
        public void FeatureReport_Preflight_BlocksCellEditsForSignedWorkbooks() {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.Signed.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Signed");
                sheet.Cell(1, 1).Value("Status");
                sheet.Cell(2, 1).Value("Ready");
                document.Save();
            }

            AddDigitalSignatureMetadata(filePath);

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelFeatureReport report = document.InspectFeatures();

                Assert.True(report.Can(ExcelPreflightCapability.ReadWorkbookData));
                Assert.False(report.Can(ExcelPreflightCapability.EditCellValues));
                Assert.Contains(report.PreservedFeatures, feature => feature.Name == "Digital signatures");

                string diagnostics = string.Join(Environment.NewLine,
                    report.GetCapabilityDiagnostics(ExcelPreflightCapability.EditCellValues));
                Assert.Contains("Digital signatures", diagnostics);
            }
        }

        [Fact]
        public void FeatureReport_Preflight_BlocksCachedReadsWhenFormulaCachesAreDirty() {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.DirtyFormulaCaches.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Calc");
                sheet.Cell(1, 1).Value(2d);
                sheet.Cell(1, 2).Formula("A1+1");
                Assert.Equal(1, document.Calculate());
                document.InvalidateFormulas();
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelFeatureReport report = document.InspectFeatures();

                Assert.True(report.Can(ExcelPreflightCapability.CalculateFormulas));
                Assert.False(report.Can(ExcelPreflightCapability.UseCachedFormulaValues));
                Assert.False(report.Can(ExcelPreflightCapability.ExportPdfReport));
                Assert.Contains(report.Features, feature => feature.Name == "Dirty formula caches");

                string diagnostics = string.Join(Environment.NewLine,
                    report.GetCapabilityDiagnostics(ExcelPreflightCapability.UseCachedFormulaValues));
                Assert.Contains("Dirty formula caches", diagnostics);
            }
        }

        [Fact]
        public void FeatureReport_Preflight_AllowsSupportedFormulaChainsWithoutCachedResultsToCalculate() {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.FormulaChain.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Calc");
                sheet.Cell(1, 1).Value(2d);
                sheet.Cell(1, 2).Formula("A1+1");
                sheet.Cell(1, 3).Formula("B1+1");
                sheet.Cell(1, 4).Formula("C1+1");
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelFeatureReport report = document.InspectFeatures();

                Assert.False(report.Can(ExcelPreflightCapability.UseCachedFormulaValues));
                Assert.True(report.Can(ExcelPreflightCapability.CalculateFormulas));
                Assert.Contains(report.PreservedFeatures, feature => feature.Name == "Formula dependency issues");
                Assert.Empty(report.GetCapabilityDiagnostics(ExcelPreflightCapability.CalculateFormulas));
            }
        }

        [Fact]
        public void FeatureReport_Preflight_BlocksCircularFormulasWithCleanCachedResults() {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.CircularFormulaCaches.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Calc");
                sheet.Cell(1, 1).Formula("B1+1");
                sheet.Cell(1, 2).Formula("A1+1");
                document.Save();
            }

            AddCachedFormulaValue(filePath, "A1", "1");
            AddCachedFormulaValue(filePath, "B1", "2");
            ClearWorkbookRecalculationRequest(filePath);

            using ExcelDocument loaded = ExcelDocument.Load(
                filePath,
                new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            ExcelFeatureReport report = loaded.InspectFeatures();

            Assert.True(report.Can(ExcelPreflightCapability.UseCachedFormulaValues));
            Assert.False(report.Can(ExcelPreflightCapability.CalculateFormulas));
            string diagnostics = string.Join(
                Environment.NewLine,
                report.GetCapabilityDiagnostics(ExcelPreflightCapability.CalculateFormulas));
            Assert.Contains("Formula dependency issues", diagnostics);
            Assert.Contains("Circular reference", diagnostics);
            Assert.Contains("Formula dependency issues", Assert.Throws<InvalidOperationException>(() =>
                report.EnsureCan(ExcelPreflightCapability.CalculateFormulas)).Message);
        }

        [Fact]
        public void FeatureReport_Preflight_BlocksUnsupportedFormulasEvenWhenDependenciesOnlyMissCaches() {
            const string formula = "TRANSPOSE(B1:B2)";
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.UnsupportedFormulaChain.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Calc");
                sheet.Cell(1, 1).Value(2d);
                sheet.Cell(1, 2).Formula("A1+1");
                sheet.Cell(1, 3).Formula(formula);
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelFeatureReport report = document.InspectFeatures();

                Assert.False(report.Can(ExcelPreflightCapability.UseCachedFormulaValues));
                Assert.False(report.Can(ExcelPreflightCapability.CalculateFormulas));
                Assert.False(report.Can(ExcelPreflightCapability.ExportPdfReport));

                string diagnostics = string.Join(Environment.NewLine,
                    report.GetCapabilityDiagnostics(ExcelPreflightCapability.CalculateFormulas));
                Assert.Contains("Formula calculation blockers", diagnostics);
                Assert.Contains("Array function", diagnostics);
            }
        }

        [Theory]
        [InlineData("SUM(UNIQUE(B1:B1))", "3")]
        [InlineData("SUM(_xlfn.UNIQUE(B1:B1))", "3")]
        [InlineData("SUM(_xlfn._xlws.UNIQUE(B1:B1))", "3")]
        [InlineData("SUM(SORT(B1:B1))+LEN(\"UNIQUE(\")", "10")]
        public void FeatureReport_Preflight_AllowsNestedArrayResultsBeforeDependencyCachesExist(string formula, string expected) {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Calc");
            sheet.Cell(1, 1).Value(2d);
            sheet.Cell(1, 2).Formula("A1+1");
            sheet.Cell(1, 3).Formula(formula);
            var report = document.InspectFeatures();
            Assert.False(report.Can(ExcelPreflightCapability.UseCachedFormulaValues));
            Assert.True(report.Can(ExcelPreflightCapability.CalculateFormulas));
            Assert.Empty(report.GetCapabilityDiagnostics(ExcelPreflightCapability.CalculateFormulas));
            Assert.Equal(2, document.Calculate());
            AssertFormulaCache(sheet, 1, 3, expected);
        }

        [Theory]
        [InlineData("SUM(B1,LEN(\"UNIQUE(\"))")]
        [InlineData("SUM(B1,LEN(\"_xlfn._xlws.FILTER(\"))")]
        public void FeatureReport_Preflight_IgnoresArrayNamesInsideStringLiterals(string formula) {
            using var document = ExcelDocument.Create();
            var sheet = document.AddSheet("Calc");
            sheet.Cell(1, 1).Value(2d);
            sheet.Cell(1, 2).Formula("A1+1");
            sheet.Cell(1, 3).Formula(formula);
            Assert.True(document.InspectFeatures().Can(ExcelPreflightCapability.CalculateFormulas));
            Assert.Equal(2, document.Calculate());
        }

        [Fact]
        public void FeatureReport_Preflight_AllowsPdfExportForCleanCachedUnsupportedFormulas() {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.CleanCachedUnsupportedFormula.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Calc");
                sheet.Cell(1, 1).Value(7d);
                sheet.Cell(1, 2).Formula("CELL(\"contents\",A1)");
                document.Save();
            }

            AddCachedFormulaValue(filePath, "B1", "7");
            ClearWorkbookRecalculationRequest(filePath);

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelFeatureReport report = document.InspectFeatures();

                Assert.True(report.Can(ExcelPreflightCapability.UseCachedFormulaValues));
                Assert.False(report.Can(ExcelPreflightCapability.CalculateFormulas));
                Assert.True(report.Can(ExcelPreflightCapability.ExportPdfReport));
                Assert.Contains(report.PreservedFeatures, feature => feature.Name == "Unsupported formulas");
                Assert.Empty(report.GetCapabilityDiagnostics(ExcelPreflightCapability.ExportPdfReport));
            }
        }

        [Fact]
        public void FeatureReport_Preflight_AllowsSupportedMixedChartTypes() {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.ComboChart.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Charts");
                var data = new OfficeChartData(
                    new[] { "Q1", "Q2", "Q3" },
                    new[] {
                        new OfficeSeries("Sales", new[] { 10d, 20d, 30d }) {
                            ChartType = OfficeChartType.ColumnClustered,
                            AxisGroup = OfficeChartAxisGroup.Primary
                        },
                        new OfficeSeries("Trend", new[] { 12d, 18d, 28d }) {
                            ChartType = OfficeChartType.Line,
                            AxisGroup = OfficeChartAxisGroup.Secondary
                        }
                    });
                sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5, Width = OfficeLength.Pixels(360), Height = OfficeLength.Pixels(220), Title = "Combo Chart" });
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelFeatureReport report = document.InspectFeatures();

                Assert.True(report.Can(ExcelPreflightCapability.ExportPdfReport));

                string diagnostics = string.Join(Environment.NewLine,
                    report.GetCapabilityDiagnostics(ExcelPreflightCapability.ExportPdfReport));
                Assert.DoesNotContain("PDF-unsupported charts", diagnostics);
            }
        }

        [Fact]
        public void FeatureReport_Preflight_AllowsSupportedSameFamilyMixedChartTypes() {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.SameFamilyComboChart.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Charts");
                var data = new OfficeChartData(
                    new[] { "Q1", "Q2", "Q3" },
                    new[] {
                        new OfficeSeries("Sales", new[] { 10d, 20d, 30d }) {
                            ChartType = OfficeChartType.ColumnClustered,
                            AxisGroup = OfficeChartAxisGroup.Primary
                        },
                        new OfficeSeries("Target", new[] { 12d, 18d, 28d }) {
                            ChartType = OfficeChartType.ColumnStacked,
                            AxisGroup = OfficeChartAxisGroup.Primary
                        }
                    });
                sheet.AddChart(OfficeChartType.ColumnClustered, data, new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5, Width = OfficeLength.Pixels(360), Height = OfficeLength.Pixels(220), Title = "Column Combo Chart" });
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelFeatureReport report = document.InspectFeatures();

                Assert.True(report.Can(ExcelPreflightCapability.ExportPdfReport));

                string diagnostics = string.Join(Environment.NewLine,
                    report.GetCapabilityDiagnostics(ExcelPreflightCapability.ExportPdfReport));
                Assert.DoesNotContain("PDF-unsupported charts", diagnostics);
            }
        }

        [Fact]
        public void FeatureReport_Preflight_ClassifiesMultipleUnsupportedSeriesWithinOneChart() {
            var snapshot = new ExcelChartInfo(
                "UnsupportedCombo",
                "Unsupported Combo Count",
                OfficeChartType.ColumnClustered,
                new ExcelChartData(
                    new[] { "Q1", "Q2", "Q3" },
                    new[] {
                        new ExcelChartSeries("Sales", new[] { 10d, 20d, 30d }, OfficeChartType.ColumnClustered),
                        new ExcelChartSeries("Share", new[] { 12d, 18d, 28d }, OfficeChartType.Pie),
                        new ExcelChartSeries("Ratio", new[] { 8d, 15d, 25d }, OfficeChartType.Doughnut)
                    }),
                rowIndex: 1,
                columnIndex: 5,
                offsetX: OfficeLength.Pixels(0),
                offsetY: OfficeLength.Pixels(0),
                width: OfficeLength.Pixels(360),
                height: OfficeLength.Pixels(220));
            MethodInfo method = typeof(ExcelDocument).GetMethod(
                "GetPdfUnsupportedComboChartDetails",
                BindingFlags.NonPublic | BindingFlags.Static)!;

            var details = Assert.IsType<List<string>>(method.Invoke(null, new object[] { snapshot, "Charts" }));

            Assert.Equal(2, details.Count);
            Assert.Contains(details, detail => detail.Contains("Share", StringComparison.Ordinal));
            Assert.Contains(details, detail => detail.Contains("Ratio", StringComparison.Ordinal));
        }

        [Fact]
        public void FeatureReport_Preflight_BlocksPdfExportForUnreadableChartSnapshots() {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.UnreadableChart.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Charts");
                sheet.Cell(1, 1).Value("Zone");
                sheet.Cell(1, 2).Value("Value");
                sheet.Cell(2, 1).Value("North");
                sheet.Cell(2, 2).Value(10d);
                sheet.Cell(3, 1).Value("South");
                sheet.Cell(3, 2).Value(12d);
                sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B3", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5, Width = OfficeLength.Pixels(320), Height = OfficeLength.Pixels(180), Title = "Literal Chart" });
                document.Save();
            }

            RemoveChartDataSources(filePath);

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelFeatureReport report = document.InspectFeatures();

                Assert.False(report.Can(ExcelPreflightCapability.ExportPdfReport));

                string diagnostics = string.Join(Environment.NewLine,
                    report.GetCapabilityDiagnostics(ExcelPreflightCapability.ExportPdfReport));
                Assert.Contains("PDF-unreadable charts", diagnostics);
                Assert.Contains("Literal Chart", diagnostics);
            }
        }

        [Fact]
        public void FeatureReport_Preflight_ReportsDanglingChartPartsWithoutThrowing() {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.DanglingChart.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Charts");
                sheet.Cell(1, 1).Value("Zone");
                sheet.Cell(1, 2).Value("Value");
                sheet.Cell(2, 1).Value("North");
                sheet.Cell(2, 2).Value(10d);
                sheet.Cell(3, 1).Value("South");
                sheet.Cell(3, 2).Value(12d);
                ExcelChart chart = sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B3", new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 5, Width = OfficeLength.Pixels(320), Height = OfficeLength.Pixels(180), Title = "Dangling Chart" });
                chart.Name = "Dangling chart frame";
                document.Save();
            }

            RemoveFirstChartPart(filePath);

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelFeatureReport report = document.InspectFeatures();

                Assert.False(report.Can(ExcelPreflightCapability.ExportPdfReport));

                string diagnostics = string.Join(Environment.NewLine,
                    report.GetCapabilityDiagnostics(ExcelPreflightCapability.ExportPdfReport));
                Assert.Contains("PDF-unreadable charts", diagnostics);
                Assert.Contains("Dangling chart frame", diagnostics);
            }
        }

        [Fact]
        public void FeatureReport_Preflight_AllowsPdfExportForSupportedWorksheetGif() {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.SupportedGifImage.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Images");
                sheet.Cell(1, 1).Value("Image");
                sheet.AddImage(2, 1, CreateFeatureReportGif(), new OfficeIMO.Excel.ExcelImageOptions {
                    ContentType = "image/gif",
                    Width = OfficeIMO.OfficeLength.Pixels(12),
                    Height = OfficeIMO.OfficeLength.Pixels(12),
                    Name = "GifLogo"
                });
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelFeatureReport report = document.InspectFeatures();

                Assert.True(report.Can(ExcelPreflightCapability.ExportPdfReport));
                Assert.Empty(report.GetCapabilityDiagnostics(ExcelPreflightCapability.ExportPdfReport));
            }
        }

        [Fact]
        public void FeatureReport_Preflight_AllowsPdfExportForSupportedHeaderFooterGif() {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.SupportedHeaderGif.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Images");
                sheet.Cell(1, 1).Value("Image");
                sheet.PageSetup.Header.Center.Image(CreateFeatureReportGif(), width: OfficeLength.Points(24), height: OfficeLength.Points(24));
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelFeatureReport report = document.InspectFeatures();

                Assert.True(report.Can(ExcelPreflightCapability.ExportPdfReport));
                Assert.Empty(report.GetCapabilityDiagnostics(ExcelPreflightCapability.ExportPdfReport));
            }
        }

        private static byte[] CreateFeatureReportGif() =>
            Convert.FromBase64String("R0lGODlhAQABAJAAAAAAAP///ywAAAAAAQABAAACAkwBADs=");

        [Fact]
        public void FeatureReport_Preflight_BlocksPdfExportForUnsupportedHeaderFooterFormatting() {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.UnsupportedHeaderFormatting.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Headers");
                sheet.Cell(1, 1).Value("Report");
                sheet.PageSetup.Header.Center.Text = "&K01+000Confidential";
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelFeatureReport report = document.InspectFeatures();

                Assert.False(report.Can(ExcelPreflightCapability.ExportPdfReport));

                string diagnostics = string.Join(Environment.NewLine,
                    report.GetCapabilityDiagnostics(ExcelPreflightCapability.ExportPdfReport));
                Assert.Contains("PDF-unsupported header/footer formatting", diagnostics);
                Assert.Contains("color formatting", diagnostics);
            }
        }

        [Fact]
        public void FeatureReport_Preflight_AllowsPdfExportForMultiAreaPrintAreas() {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.MultiAreaPrintArea.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Report");
                sheet.Cell(1, 1).Value("Top");
                sheet.Cell(2, 2).Value("Area one");
                sheet.Cell(2, 4).Value("Area two");
                sheet.Cell(5, 5).Value("Bottom");
                document.Save();
            }

            AddMultiAreaPrintArea(filePath);

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelFeatureReport report = document.InspectFeatures();

                Assert.True(report.Can(ExcelPreflightCapability.ExportPdfReport));

                string diagnostics = string.Join(Environment.NewLine,
                    report.GetCapabilityDiagnostics(ExcelPreflightCapability.ExportPdfReport));
                Assert.DoesNotContain("PDF-unsupported print areas", diagnostics);
            }
        }

        [Fact]
        public void FeatureReport_Preflight_BlocksPdfExportForPivotTablesAndSparklines()
        {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.PivotSparkline.xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath))
            {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Region");
                sheet.Cell(1, 2).Value("Sales");
                sheet.Cell(2, 1).Value("North");
                sheet.Cell(2, 2).Value(10d);
                sheet.Cell(3, 1).Value("South");
                sheet.Cell(3, 2).Value(12d);
                sheet.AddPivotTable("A1:B3", "D1", options: new ExcelPivotTableOptions { Name = "SalesPivot", RowFields = new[] { "Region" }, DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum, "Total Sales") }, PivotStyleName = "PivotStyleMedium9" });
                sheet.AddSparklines("B2:B3", "C2:C3");
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly }))
            {
                ExcelFeatureReport report = document.InspectFeatures();
                Assert.False(report.Can(ExcelPreflightCapability.ExportPdfReport));
                string diagnostics = string.Join(Environment.NewLine, report.GetCapabilityDiagnostics(ExcelPreflightCapability.ExportPdfReport));
                // The PDF exporter calculates a cache-backed pivot, so only the sparklines block it.
                Assert.DoesNotContain("PDF-unrendered pivot tables", diagnostics);
                Assert.Contains("PDF-unrendered sparklines", diagnostics);
            }
        }

        [Fact]
        public void FeatureReport_Preflight_IgnoresHiddenSheetPdfOnlyBlockers()
        {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.HiddenPivotSparkline.xlsx");
            using (ExcelDocument document = ExcelDocument.Create(filePath))
            {
                ExcelSheet visible = document.AddSheet("Report");
                visible.Cell(1, 1).Value("Ready");
                ExcelSheet hidden = document.AddSheet("Analysis");
                hidden.Cell(1, 1).Value("Region");
                hidden.Cell(1, 2).Value("Sales");
                hidden.Cell(2, 1).Value("North");
                hidden.Cell(2, 2).Value(10d);
                hidden.Cell(3, 1).Value("South");
                hidden.Cell(3, 2).Value(12d);
                hidden.AddPivotTable("A1:B3", "D1", options: new ExcelPivotTableOptions { Name = "HiddenPivot", RowFields = new[] { "Region" }, DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum, "Total Sales") } });
                hidden.AddSparklines("B2:B3", "C2:C3");
                hidden.Hidden(true);
                document.Save();
            }

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly }))
            {
                ExcelFeatureReport report = document.InspectFeatures();
                Assert.True(report.Can(ExcelPreflightCapability.ExportPdfReport));
                Assert.Contains(report.PartiallyEditableFeatures, feature => feature.Name == "Pivot tables");
                Assert.Contains(report.EditableFeatures, feature => feature.Name == "Sparklines");
                Assert.DoesNotContain(report.PartiallyEditableFeatures, feature => feature.Name == "PDF-unrendered pivot tables");
                Assert.DoesNotContain(report.PartiallyEditableFeatures, feature => feature.Name == "PDF-unrendered sparklines");
            }
        }

        [Fact]
        public void FeatureReport_Preflight_BlocksPdfExportForDrawingShapesAndDrawingHyperlinks() {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.DrawingShapeLink.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Shapes");
                sheet.Cell(1, 1).Value("Callout");
                document.Save();
            }

            AddDrawingShapeAndHyperlink(filePath);

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelFeatureReport report = document.InspectFeatures();

                Assert.False(report.Can(ExcelPreflightCapability.ExportPdfReport));

                string diagnostics = string.Join(Environment.NewLine,
                    report.GetCapabilityDiagnostics(ExcelPreflightCapability.ExportPdfReport));
                Assert.Contains("PDF-unrendered drawing shapes", diagnostics);

                Assert.Contains("Report connector", diagnostics);
                Assert.Contains("PDF-unsupported hyperlinks", diagnostics);
                Assert.Contains("https://example.org/callout", diagnostics);
            }
        }

        [Fact]
        public void FeatureReport_Preflight_AllowsRenderableDrawingShapesAndExportsTheirText() {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.RenderableDrawingShape.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Shapes");
                sheet.Cell(1, 1).Value("Box");
                document.Save();
            }

            AddRenderableDrawingShape(filePath);

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelFeatureReport report = document.InspectFeatures();

                Assert.True(report.Can(ExcelPreflightCapability.ExportPdfReport));
                using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
                Assert.Contains("Visible", string.Concat(pdf.GetPages().Select(page => page.Text)));
                Assert.Contains("Visible", System.Text.Encoding.UTF8.GetString(document["Shapes"].Range("A1:D5").ToImage(new ExcelImageExportOptions { Format = OfficeIMO.OfficeImageExportFormat.Svg }).Bytes));
            }
        }

        [Fact]
        public void FeatureReport_Preflight_BlocksPdfExportForNonWorksheetSheets() {
            string filePath = Path.Combine(_directoryWithFiles, "FeatureReport.Preflight.ChartSheet.xlsx");

            using (ExcelDocument document = ExcelDocument.Create(filePath)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Value");
                sheet.Cell(2, 1).Value(10d);
                document.Save();
            }

            AddChartSheet(filePath);

            using (ExcelDocument document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                ExcelFeatureReport report = document.InspectFeatures();

                Assert.False(report.Can(ExcelPreflightCapability.ReadWorkbookData));
                Assert.False(report.Can(ExcelPreflightCapability.ExportPdfReport));
                Assert.Contains(report.PreservedFeatures, feature => feature.Name == "Non-worksheet sheets");

                string readDiagnostics = string.Join(Environment.NewLine,
                    report.GetCapabilityDiagnostics(ExcelPreflightCapability.ReadWorkbookData));
                Assert.Contains("Non-worksheet sheets", readDiagnostics);

                string diagnostics = string.Join(Environment.NewLine,
                    report.GetCapabilityDiagnostics(ExcelPreflightCapability.ExportPdfReport));
                Assert.Contains("Non-worksheet sheets", diagnostics);
                Assert.Contains("ChartOnly", diagnostics);
            }
        }

        private static void AddCustomXmlPart(string filePath) {
            using SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, true);
            CustomXmlPart part = spreadsheet.WorkbookPart!.AddCustomXmlPart(CustomXmlPartType.CustomXml);
            using var stream = new MemoryStream(Encoding.UTF8.GetBytes("<metadata><owner>OfficeIMO</owner></metadata>"));
            part.FeedData(stream);
        }

        private static void AddCachedFormulaValue(string filePath, string cellReference, string value) {
            using SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, true);
            WorksheetPart worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
            X.Cell cell = worksheetPart.Worksheet!.Descendants<X.Cell>()
                .First(item => string.Equals(item.CellReference?.Value, cellReference, StringComparison.OrdinalIgnoreCase));
            cell.CellValue = new X.CellValue(value);
            cell.DataType = X.CellValues.Number;
            cell.CellFormula!.CalculateCell = false;
            worksheetPart.Worksheet.Save();
        }

        private static void AddWorksheetHyperlink(string filePath, string cellReference, string target, UriKind uriKind) {
            using SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, true);
            WorksheetPart worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
            HyperlinkRelationship relationship = worksheetPart.AddHyperlinkRelationship(new Uri(target, uriKind), true);
            X.Hyperlinks hyperlinks = worksheetPart.Worksheet!.Elements<X.Hyperlinks>().FirstOrDefault()
                ?? worksheetPart.Worksheet.AppendChild(new X.Hyperlinks());
            hyperlinks.Append(new X.Hyperlink {
                Reference = cellReference,
                Id = relationship.Id
            });
            worksheetPart.Worksheet.Save();
        }

        private static void AddWorksheetInternalHyperlink(string filePath, string cellReference, string location) {
            using SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, true);
            WorkbookPart workbookPart = spreadsheet.WorkbookPart!;
            X.Sheet firstSheet = workbookPart.Workbook.Sheets!.Elements<X.Sheet>().First();
            WorksheetPart worksheetPart = (WorksheetPart)workbookPart.GetPartById(firstSheet.Id!.Value!);
            X.Hyperlinks hyperlinks = worksheetPart.Worksheet!.Elements<X.Hyperlinks>().FirstOrDefault()
                ?? worksheetPart.Worksheet.AppendChild(new X.Hyperlinks());
            hyperlinks.Append(new X.Hyperlink {
                Reference = cellReference,
                Location = location
            });
            worksheetPart.Worksheet.Save();
        }

        private static void ClearWorkbookRecalculationRequest(string filePath) {
            using SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, true);
            X.CalculationProperties? properties = spreadsheet.WorkbookPart!.Workbook.GetFirstChild<X.CalculationProperties>();
            if (properties == null) {
                return;
            }

            properties.ForceFullCalculation = false;
            properties.FullCalculationOnLoad = false;
            spreadsheet.WorkbookPart.Workbook.Save();
        }

        private static void AddRenderableDrawingShape(string filePath) {
            using SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, true);
            WorksheetPart worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
            DrawingsPart drawingsPart = worksheetPart.DrawingsPart ?? worksheetPart.AddNewPart<DrawingsPart>();
            if (worksheetPart.Worksheet!.Elements<X.Drawing>().FirstOrDefault() == null) {
                worksheetPart.Worksheet.Append(new X.Drawing { Id = worksheetPart.GetIdOfPart(drawingsPart) });
            }

            drawingsPart.WorksheetDrawing = new Xdr.WorksheetDrawing(
                new Xdr.TwoCellAnchor(
                    new Xdr.FromMarker(
                        new Xdr.ColumnId("1"),
                        new Xdr.ColumnOffset("0"),
                        new Xdr.RowId("1"),
                        new Xdr.RowOffset("0")),
                    new Xdr.ToMarker(
                        new Xdr.ColumnId("3"),
                        new Xdr.ColumnOffset("0"),
                        new Xdr.RowId("4"),
                        new Xdr.RowOffset("0")),
                    new Xdr.Shape(
                        new Xdr.NonVisualShapeProperties(
                            new Xdr.NonVisualDrawingProperties { Id = 2U, Name = "Renderable rectangle" },
                            new Xdr.NonVisualShapeDrawingProperties(new A.ShapeLocks { NoGrouping = true })),
                        new Xdr.ShapeProperties(
                            new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle },
                            new A.SolidFill(new A.RgbColorModelHex { Val = "DDEEFF" })),
                        new Xdr.TextBody(
                            new A.BodyProperties(),
                            new A.ListStyle(),
                            new A.Paragraph(new A.Run(new A.Text("Visible"))))),
                    new Xdr.ClientData()));
            drawingsPart.WorksheetDrawing.Save();
            worksheetPart.Worksheet.Save();
        }

        private static void AddDrawingShapeAndHyperlink(string filePath) {
            using SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, true);
            WorksheetPart worksheetPart = spreadsheet.WorkbookPart!.WorksheetParts.First();
            DrawingsPart drawingsPart = worksheetPart.DrawingsPart ?? worksheetPart.AddNewPart<DrawingsPart>();
            if (worksheetPart.Worksheet!.Elements<X.Drawing>().FirstOrDefault() == null) {
                worksheetPart.Worksheet.Append(new X.Drawing { Id = worksheetPart.GetIdOfPart(drawingsPart) });
            }

            drawingsPart.AddHyperlinkRelationship(new Uri("https://example.org/callout", UriKind.Absolute), true, "rIdCalloutLink");

            drawingsPart.WorksheetDrawing = new Xdr.WorksheetDrawing(
                new Xdr.TwoCellAnchor(
                    new Xdr.FromMarker(
                        new Xdr.ColumnId("1"),
                        new Xdr.ColumnOffset("0"),
                        new Xdr.RowId("1"),
                        new Xdr.RowOffset("0")),
                    new Xdr.ToMarker(
                        new Xdr.ColumnId("3"),
                        new Xdr.ColumnOffset("0"),
                        new Xdr.RowId("4"),
                        new Xdr.RowOffset("0")),
                    new Xdr.Shape(
                        new Xdr.NonVisualShapeProperties(
                            new Xdr.NonVisualDrawingProperties { Id = 2U, Name = "Report callout" },
                            new Xdr.NonVisualShapeDrawingProperties(new A.ShapeLocks { NoGrouping = true })),
                        new Xdr.ShapeProperties(
                            new A.PresetGeometry { Preset = A.ShapeTypeValues.RoundRectangle }),
                        new Xdr.TextBody(
                            new A.BodyProperties(),
                            new A.ListStyle(),
                            new A.Paragraph(new A.Run(new A.Text("Review"))))),
                    new Xdr.ClientData()),
                new Xdr.TwoCellAnchor(
                    new Xdr.FromMarker(
                        new Xdr.ColumnId("4"),
                        new Xdr.ColumnOffset("0"),
                        new Xdr.RowId("1"),
                        new Xdr.RowOffset("0")),
                    new Xdr.ToMarker(
                        new Xdr.ColumnId("5"),
                        new Xdr.ColumnOffset("0"),
                        new Xdr.RowId("4"),
                        new Xdr.RowOffset("0")),
                    new Xdr.ConnectionShape(
                        new Xdr.NonVisualConnectionShapeProperties(
                            new Xdr.NonVisualDrawingProperties { Id = 3U, Name = "Report connector" },
                            new Xdr.NonVisualConnectorShapeDrawingProperties()),
                        new Xdr.ShapeProperties(
                            new A.PresetGeometry { Preset = A.ShapeTypeValues.Line })),
                    new Xdr.ClientData()));
            drawingsPart.WorksheetDrawing.Save();
            worksheetPart.Worksheet.Save();
        }

        private static void AddChartSheet(string filePath) {
            using SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, true);
            WorkbookPart workbookPart = spreadsheet.WorkbookPart!;
            ChartsheetPart chartsheetPart = workbookPart.AddNewPart<ChartsheetPart>();
            chartsheetPart.Chartsheet = new X.Chartsheet();

            X.Sheets sheets = workbookPart.Workbook.Sheets ?? workbookPart.Workbook.AppendChild(new X.Sheets());
            uint nextSheetId = sheets.Elements<X.Sheet>()
                .Select(sheet => sheet.SheetId?.Value ?? 0U)
                .DefaultIfEmpty(0U)
                .Max() + 1U;
            sheets.Append(new X.Sheet {
                Id = workbookPart.GetIdOfPart(chartsheetPart),
                SheetId = nextSheetId,
                Name = "ChartOnly"
            });
            chartsheetPart.Chartsheet.Save();
            workbookPart.Workbook.Save();
        }

        private static void AddMultiAreaPrintArea(string filePath) {
            using SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, true);
            WorkbookPart workbookPart = spreadsheet.WorkbookPart!;
            X.Workbook workbook = workbookPart.Workbook;
            workbook.DefinedNames ??= new X.DefinedNames();
            workbook.DefinedNames.Elements<X.DefinedName>()
                .Where(name => string.Equals(name.Name?.Value, "_xlnm.Print_Area", StringComparison.OrdinalIgnoreCase))
                .ToList()
                .ForEach(name => name.Remove());
            workbook.DefinedNames.Append(new X.DefinedName {
                Name = "_xlnm.Print_Area",
                LocalSheetId = 0U,
                Text = "'Report'!$B$2:$B$2,'Report'!$D$2:$D$2"
            });
            workbook.Save();
        }

        private static void RemoveFirstChartPart(string filePath) {
            using SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, true);
            DrawingsPart drawingsPart = spreadsheet.WorkbookPart!.WorksheetParts
                .Select(part => part.DrawingsPart)
                .First(part => part?.ChartParts.Any() == true)!;
            ChartPart chartPart = drawingsPart.ChartParts.First();
            drawingsPart.DeletePart(chartPart);
            drawingsPart.WorksheetDrawing?.Save();
        }

        private static void RemoveChartDataSources(string filePath) {
            using SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, true);
            ChartPart chartPart = spreadsheet.WorkbookPart!.WorksheetParts
                .SelectMany(part => part.DrawingsPart?.ChartParts ?? Enumerable.Empty<ChartPart>())
                .First();
            foreach (C.Formula formula in chartPart.ChartSpace!.Descendants<C.Formula>().ToList()) {
                formula.Remove();
            }

            foreach (C.StringReference reference in chartPart.ChartSpace.Descendants<C.StringReference>()) {
                reference.StringCache?.Remove();
            }
            foreach (C.NumberReference reference in chartPart.ChartSpace.Descendants<C.NumberReference>()) {
                reference.NumberingCache?.Remove();
            }

            chartPart.ChartSpace.Save();
        }

        private static void AddDigitalSignatureMetadata(string filePath) {
            byte[] signatureBytes = Encoding.UTF8.GetBytes(
                "<Signature xmlns=\"http://www.w3.org/2000/09/xmldsig#\"><SignedInfo /></Signature>");

            using SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(filePath, true);
            spreadsheet.AddDigitalSignatureOriginPart();
            DigitalSignatureOriginPart originPart = spreadsheet.DigitalSignatureOriginPart!;
            XmlSignaturePart signaturePart = originPart.AddNewPart<XmlSignaturePart>();
            using (var stream = new MemoryStream(signatureBytes)) {
                signaturePart.FeedData(stream);
            }

            ExtendedFilePropertiesPart appPart = spreadsheet.ExtendedFilePropertiesPart ?? spreadsheet.AddExtendedFilePropertiesPart();
            appPart.Properties ??= new DocumentFormat.OpenXml.ExtendedProperties.Properties();
            appPart.Properties.DigitalSignature = new DocumentFormat.OpenXml.ExtendedProperties.DigitalSignature();
            appPart.Properties.Save();
        }
    }
}
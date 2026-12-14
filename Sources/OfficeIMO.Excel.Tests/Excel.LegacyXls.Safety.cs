using OfficeIMO.Core.Internal;
using OfficeIMO.Excel.Legacy;
using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls;
using OfficeIMO.Excel.LegacyXls.Model;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void LegacyXls_LoadResult_ProjectsCapturedProjectionExceptionAsTypedFailure() {
            var failed = new LegacyXlsLoadResult(
                document: null,
                new LegacyXlsWorkbook(),
                new InvalidDataException("Projection failed."));

            OfficeDiagnostic diagnostic = Assert.Single(
                failed.Diagnostics,
                item => item.Code == "xls-projection-failed");

            Assert.Equal(OfficeConversionLossKind.Failure, diagnostic.LossKind);
            Assert.True(failed.HasLoss);
            Assert.True(failed.HasImportErrors);
            Assert.ThrowsAny<OfficeConversionException>(failed.ThrowIfLoss);
            Assert.Throws<InvalidOperationException>(() => failed.EnsureNoImportErrors());
        }

        [Fact]
        public async Task FormatApi_ToXlsxToXlsAndLoadAsyncStream_RoundTrips() {
            string path = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(path);
            document.AddSheet("Data").Cell(1, 1).Value("Explicit format API");

            byte[] xlsx = document.ToBytes();
            Assert.Equal(0x50, xlsx[0]);
            Assert.Equal(0x4b, xlsx[1]);

            byte[] xls = document.ToBytes(OfficeIMO.Excel.ExcelFileFormat.Xls);
            Assert.Equal(0xd0, xls[0]);
            Assert.Equal(0xcf, xls[1]);

            using var stream = new MemoryStream(xls);
            using ExcelDocument loaded = await ExcelDocument.LoadAsync(stream);
            Assert.Equal(ExcelFileFormat.Xls, loaded.SourceFormat);
            Assert.True(loaded.Sheets[0].TryGetCellText(1, 1, out string? value));
            Assert.Equal("Explicit format API", value);
        }

        [Fact]
        public void LegacyXls_LoadResult_CachesCompactReports() {
            byte[] workbookStream = LegacyXlsTestWorkbookBuilder.CreateMinimalWorkbookStream();
            byte[] compound = LegacyXlsCompoundTestBuilder.CreateWorkbookCompoundFile(workbookStream);
            using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(new MemoryStream(compound));

            Assert.Equal(1, result.Summary.WorksheetCount);
            Assert.False(result.Summary.HasImportErrors);
            Assert.Same(result.Summary, result.Summary);
            Assert.Same(result.ImportReport, result.CreateImportReport());
        }

        [Fact]
        public void LegacyXls_ImportReport_ExposesOnlyCompactPublicTotals() {
            string[] expectedProperties = {
                nameof(LegacyXlsImportReport.AutoFilterCriteriaCount),
                nameof(LegacyXlsImportReport.CellCount),
                nameof(LegacyXlsImportReport.ChartRecordCount),
                nameof(LegacyXlsImportReport.ChartSheetCount),
                nameof(LegacyXlsImportReport.CommentCount),
                nameof(LegacyXlsImportReport.ConditionalFormattingCount),
                nameof(LegacyXlsImportReport.DataValidationCount),
                nameof(LegacyXlsImportReport.DefinedNameCount),
                nameof(LegacyXlsImportReport.DrawingRecordCount),
                nameof(LegacyXlsImportReport.ErrorCount),
                nameof(LegacyXlsImportReport.ExternalReferenceCount),
                nameof(LegacyXlsImportReport.FormulaCellCount),
                nameof(LegacyXlsImportReport.HasImportErrors),
                nameof(LegacyXlsImportReport.HasUnsupportedFeatures),
                nameof(LegacyXlsImportReport.HyperlinkCount),
                nameof(LegacyXlsImportReport.PivotTableRecordCount),
                nameof(LegacyXlsImportReport.PreservedFeatureRecordCount),
                nameof(LegacyXlsImportReport.UnsupportedFeatureCount),
                nameof(LegacyXlsImportReport.UnsupportedProjectionGapCount),
                nameof(LegacyXlsImportReport.UnsupportedSheetCount),
                nameof(LegacyXlsImportReport.WarningCount),
                nameof(LegacyXlsImportReport.WorksheetCount)
            };

            string[] actualProperties = typeof(LegacyXlsImportReport)
                .GetProperties(System.Reflection.BindingFlags.Instance
                    | System.Reflection.BindingFlags.Public
                    | System.Reflection.BindingFlags.DeclaredOnly)
                .Select(property => property.Name)
                .OrderBy(name => name, StringComparer.Ordinal)
                .ToArray();

            Assert.Equal(expectedProperties.OrderBy(name => name, StringComparer.Ordinal), actualProperties);
        }

        [Fact]
        public void LegacyXls_LoadResult_CountsPreservedOnlyRecordsAsConversionLoss() {
            byte[] workbookStream = LegacyXlsTestWorkbookBuilder.CreateUnsupportedFeatureWorkbookStream();
            byte[] compound = LegacyXlsCompoundTestBuilder.CreateWorkbookCompoundFile(workbookStream);
            using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(new MemoryStream(compound));
            Assert.NotEmpty(result.PreservedFeatures);

            result.Workbook.MutableUnsupportedFeatures.Clear();
            Assert.Empty(result.UnsupportedFeatures);

            Assert.True(result.HasUnsupportedFeatures);
            Assert.True(result.HasConversionLoss);
            Assert.True(result.Summary.HasConversionLoss);
            OfficeConversionReport commonResult = result;
            Assert.Contains(commonResult.Diagnostics,
                diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission);
            Assert.True(result.Summary.HasLoss);
            Assert.ThrowsAny<OfficeConversionException>(commonResult.ThrowIfLoss);
            Assert.ThrowsAny<OfficeConversionException>(result.Summary.ThrowIfLoss);
            LegacyXlsImportReport report = result.CreateImportReport();
            Assert.True(report.PreservedFeatureRecordCount > 0);
            Assert.True(report.HasUnsupportedFeatures);
            Assert.Throws<InvalidOperationException>(() => result.EnsureNoUnsupportedFeatures());
            Assert.Throws<InvalidOperationException>(() => result.EnsureNoConversionLoss());
        }

        [Fact]
        public void LegacyXls_FeatureReport_IncludesPreservedOnlyRecords() {
            byte[] workbookStream = LegacyXlsTestWorkbookBuilder.CreateUnsupportedFeatureWorkbookStream();
            byte[] compound = LegacyXlsCompoundTestBuilder.CreateWorkbookCompoundFile(workbookStream);
            using LegacyXlsLoadResult result = ExcelDocument.LoadLegacyXlsWithReport(new MemoryStream(compound));
            ExcelDocument document = result.Document;
            Assert.NotEmpty(document.LegacyXlsPreservedFeatures);

            typeof(ExcelDocument)
                .GetField("_legacyXlsUnsupportedFeatures", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)!
                .SetValue(document, Array.Empty<XlsUnsupportedFeature>());

            ExcelFeatureReport report = document.InspectFeatures();
            ExcelFeatureFinding finding = Assert.Single(
                report.PreservedFeatures,
                feature => feature.Name == "Legacy XLS preserved records");
            Assert.Equal(document.LegacyXlsPreservedFeatures.Count, finding.Count);
            Assert.All(document.LegacyXlsPreservedFeatures, preserved =>
                Assert.Contains(finding.Details, detail => detail.Contains(preserved.Code, StringComparison.Ordinal)));
        }

        [Fact]
        public void Load_WhenInputIsLegacyWord_ReportsFormatMismatch() {
            string path = Path.Combine(
                AppContext.BaseDirectory,
                "Documents",
                "LegacyDocCorpus",
                "ComSimpleParagraphs.doc");

            OfficeInvalidFileException exception = Assert.Throws<OfficeInvalidFileException>(() => ExcelDocument.Load(path));
            Assert.Equal(OfficeLimitOwners.Excel, exception.Owner);

            Assert.Contains("legacy Word document", exception.Message, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Load_WhenInputIsLegacyPowerPoint_ReportsFormatMismatch() {
            string path = Path.Combine(
                AppContext.BaseDirectory,
                "Documents",
                "LegacyPptCorpus",
                "BasicPowerPoint.ppt");

            OfficeInvalidFileException exception = Assert.Throws<OfficeInvalidFileException>(() => ExcelDocument.Load(path));
            Assert.Equal(OfficeLimitOwners.Excel, exception.Owner);

            Assert.Contains("legacy PowerPoint presentation", exception.Message, StringComparison.OrdinalIgnoreCase);
        }

    }
}

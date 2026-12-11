using System.Reflection;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class ExcelImageExportTests {
        [Fact]
        public void ExcelImageExportDiagnosticClassifier_CoversEveryPublishedCode() {
            string[] codes = typeof(ExcelImageExportDiagnosticCodes)
                .GetFields(BindingFlags.Public | BindingFlags.Static)
                .Where(field => field.IsLiteral && field.FieldType == typeof(string))
                .Select(field => Assert.IsType<string>(field.GetRawConstantValue()))
                .ToArray();

            Assert.NotEmpty(codes);
            Assert.All(codes, code =>
                Assert.True(Enum.IsDefined(typeof(OfficeConversionLossKind), ExcelImageExportDiagnosticClassifier.Classify(code))));
        }

        [Fact]
        public void ExcelImageExportDiagnosticClassifier_TreatsCategoryAxisFormatFallbackAsApproximation() {
            Assert.Equal(
                OfficeConversionLossKind.Approximation,
                ExcelImageExportDiagnosticClassifier.Classify(
                    ExcelImageExportDiagnosticCodes.ChartCategoryAxisNumberFormatUnsupported));
        }

        [Theory]
        [InlineData(ExcelImageExportDiagnosticCodes.CellTextOccludedByDrawing)]
        [InlineData(ExcelImageExportDiagnosticCodes.ImageFormatUnknown)]
        public void ExcelImageExportDiagnosticClassifier_TreatsDroppedVisualContentAsOmission(string code) {
            Assert.Equal(
                OfficeConversionLossKind.Omission,
                ExcelImageExportDiagnosticClassifier.Classify(code));
        }

        [Fact]
        public void ExcelRange_StrictOmissionPolicyRejectsTextSuppressedByDrawing() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("AnchorOverlay");
            sheet.ColumnWidth(1, ExcelColumnWidth.Characters(18));
            sheet.RowHeight(1, ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(24)));
            sheet.Cell(1, 1).Value("Covered anchor text should not show fragments");
            sheet.AddImage(1, 1, CreateSolidOpaquePng(120, 32, OfficeColor.FromRgb(37, 99, 235)), new OfficeIMO.Excel.ExcelImageOptions {
                ContentType = "image/png",
                Width = OfficeIMO.OfficeLength.Pixels(120),
                Height = OfficeIMO.OfficeLength.Pixels(32),
                Name = "AnchorOverlay"
            });

            OfficeImageExportPolicyException exception = Assert.Throws<OfficeImageExportPolicyException>(() =>
                sheet.Range("A1:A1").ToImage(
                    new ExcelImageExportOptions {
                        Format = OfficeImageExportFormat.Svg,
                        Gridlines = null,
                        Policy = new OfficeImageExportPolicy { RequireNoOmissions = true }
                    }));

            Assert.Contains(
                exception.Diagnostics,
                diagnostic =>
                    diagnostic.Code == ExcelImageExportDiagnosticCodes.CellTextOccludedByDrawing &&
                    diagnostic.LossKind == OfficeConversionLossKind.Omission);
        }

        [Fact]
        public void ExcelRange_StrictOmissionPolicyRejectsUnrenderedCommentBody() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Strict");
            sheet.Cell(1, 1).Value("Reviewed");
            sheet.SetComment("A1", "Needs design review", "Reviewer");

            OfficeImageExportPolicyException exception = Assert.Throws<OfficeImageExportPolicyException>(() =>
                sheet.Range("A1:B2").ToImage(
                    new ExcelImageExportOptions {
                        Format = OfficeImageExportFormat.Svg,
                        Gridlines = null,
                        Policy = new OfficeImageExportPolicy { RequireNoOmissions = true }
                    }));

            Assert.Contains(
                exception.Diagnostics,
                diagnostic =>
                    diagnostic.Code == ExcelImageExportDiagnosticCodes.CellCommentUnsupported &&
                    diagnostic.LossKind == OfficeConversionLossKind.Omission);
        }

        [Fact]
        public void ExcelRange_StrictOmissionPolicyAllowsRenderedCommentApproximation() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            using ExcelDocument document = ExcelDocument.Create(filePath);
            ExcelSheet sheet = document.AddSheet("Approximation");
            sheet.Cell(1, 1).Value("Reviewed");
            sheet.SetComment("A1", "Needs design review", "Reviewer");

            OfficeImageExportResult result = sheet.Range("A1:F8").ToImage(
                new ExcelImageExportOptions {
                    Format = OfficeImageExportFormat.Svg,
                    Gridlines = null,
                    DefaultColumnWidth = OfficeIMO.OfficeLength.Pixels(92D),
                    DefaultRowHeight = OfficeIMO.OfficeLength.Pixels(28D),
                    Policy = new OfficeImageExportPolicy { RequireNoOmissions = true }
                ,
                    Content = ExcelImageExportContent.Default | ExcelImageExportContent.CommentBodies
                });

            Assert.Contains(
                result.Diagnostics,
                diagnostic =>
                    diagnostic.Code == ExcelImageExportDiagnosticCodes.CellCommentBodyApproximation &&
                    diagnostic.LossKind == OfficeConversionLossKind.Approximation);
        }
    }
}

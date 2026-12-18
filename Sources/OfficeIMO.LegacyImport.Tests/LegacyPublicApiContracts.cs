using System.Text;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Legacy;
using OfficeIMO.Legacy;
using OfficeIMO.Word;
using OfficeIMO.Word.Legacy;

namespace OfficeIMO.LegacyImport.Tests;

public sealed class LegacyPublicApiContracts {
    [Fact]
    public void LegacyReportsAndResultsUseTheSharedLossContract() {
        Assert.True(typeof(OfficeConversionReport).IsAssignableFrom(typeof(LegacyImportReport)));
        Assert.NotNull(typeof(LegacyImportReport).GetMethod("ThrowIfLoss", Type.EmptyTypes));
        Assert.Null(typeof(LegacyImportReport).GetMethod("RequireStructuredNoLoss", Type.EmptyTypes));
    }

    [Theory]
    [InlineData(OfficeCompatibilityState.Approximated, OfficeConversionLossKind.Approximation)]
    [InlineData(OfficeCompatibilityState.Rasterized, OfficeConversionLossKind.Approximation)]
    [InlineData(OfficeCompatibilityState.Dropped, OfficeConversionLossKind.Omission)]
    [InlineData(OfficeCompatibilityState.Blocked, OfficeConversionLossKind.Failure)]
    public void TypedFindingLossDrivesStrictLegacyPolicy(
        OfficeCompatibilityState state,
        OfficeConversionLossKind expectedLossKind) {
        var finding = new OfficeCompatibilityFinding(
            "LEGACY_TYPED_LOSS",
            "LegacyProjection",
            "The source feature requires a lossy projection.",
            state,
            representsLoss: false);
        var report = new LegacyImportReport(
            "legacy-test",
            LegacyImportQuality.Structured,
            new[] { finding });

        OfficeDiagnostic diagnostic = Assert.Single(report.Diagnostics);
        Assert.Equal(expectedLossKind, diagnostic.LossKind);
        Assert.True(report.HasLoss);
        Assert.ThrowsAny<OfficeConversionException>(() => report.ThrowIfLoss());
    }

    [Fact]
    public void WordDocumentLoadOpensLegacyWordProcessorFilesAsDetachedDocuments() {
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO-WordProcessor-" + Guid.NewGuid().ToString("N") + ".wpd");
        File.WriteAllBytes(path, LegacyFixtureFactory.WordPerfect());
        try {
            OfficeConversionReport? report = null;
            using (WordDocument document = WordDocument.Load(path, new WordLoadOptions { OnReport = completed => report = completed })) {
                Assert.Contains(document.Paragraphs, paragraph => paragraph.Text.Contains("Recovered WordPerfect text"));
                Assert.Null(document.FilePath);
            }
            OfficeDiagnostic imported = Assert.Single(report!.Diagnostics, diagnostic => diagnostic.Code == "legacy-word-processor-imported");
            Assert.Contains("WordPerfect", imported.Message);
            Assert.True(report.HasLoss);

            using (var stream = new MemoryStream(LegacyFixtureFactory.WordPerfect(), writable: false))
            using (WordDocument fromStream = WordDocument.Load(stream)) {
                Assert.Contains(fromStream.Paragraphs, paragraph => paragraph.Text.Contains("Second paragraph"));
            }

            Assert.ThrowsAny<Exception>(() => WordDocument.Load(path, new WordLoadOptions { LegacyImport = { RequireStructured = true } }));
            Assert.ThrowsAny<OfficeConversionException>(() => WordDocument.Load(path, new WordLoadOptions { LossPolicy = OfficeLossPolicy.Fail }));
            Assert.ThrowsAny<Exception>(() => WordDocument.Load(path, new WordLoadOptions { AllowLegacyProjection = false }));
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void ExcelDocumentLoadOpensLegacySpreadsheetFilesAsDetachedWorkbooks() {
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO-Spreadsheet-" + Guid.NewGuid().ToString("N") + ".wk1");
        File.WriteAllBytes(path, LegacyFixtureFactory.Wk());
        try {
            OfficeConversionReport? report = null;
            using (ExcelDocument workbook = ExcelDocument.Load(path, new ExcelLoadOptions { OnReport = completed => report = completed })) {
                Assert.NotEmpty(workbook.Inspect().Worksheets);
                Assert.Null(workbook.FilePath);
            }
            OfficeDiagnostic imported = Assert.Single(report!.Diagnostics, diagnostic => diagnostic.Code == "legacy-spreadsheet-imported");
            Assert.Contains("Lotus123", imported.Message);
        } finally {
            File.Delete(path);
        }

        using var sylk = new MemoryStream(Encoding.ASCII.GetBytes("ID;PTEST\nC;X1;Y1;K42\nE\n"), writable: false);
        using ExcelDocument fromStream = ExcelDocument.Load(sylk, new ExcelLoadOptions {
            LegacyImport = { RequireStructured = true, TextEncoding = Encoding.UTF8 }
        });
        var cell = Assert.Single(Assert.Single(fromStream.Inspect().Worksheets).Cells);
        Assert.Equal(42D, Convert.ToDouble(cell.Value, System.Globalization.CultureInfo.InvariantCulture));
    }
}

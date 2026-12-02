using System.Text.Json;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Fact]
    public void ValidateDocumentRetainsSupportedDiagnosticsAcrossMasterWorkbookFixtures() {
        // Captured once through master 26d00ff1e6's public validation API on each tracked
        // XLS/XLSB/Open XML workbook. 27 files did not open with the default load settings.
        // Missing OwnedId records document SDK checks outside the owned schema surface.
        string root = RepositoryTestPaths.Find();
        string baseline = Path.Combine(root, "OfficeIMO.Excel.Tests", "Fixtures", "ExcelSchema.Master26d00ff1.jsonl");
        var differences = new List<string>();
        foreach (string line in File.ReadLines(baseline)) {
            using JsonDocument captured = JsonDocument.Parse(line);
            JsonElement fixture = captured.RootElement;
            string relativePath = fixture.GetProperty("File").GetString()!;
            string path = Path.Combine(root, relativePath);
            if (fixture.TryGetProperty("Failure", out _)) {
                using ExcelDocument? opened = TryOpenRejectedFixture(path);
                if (opened != null) differences.Add($"{relativePath} now opens and its validation baseline needs review.");
                continue;
            }

            using ExcelDocument workbook = ExcelDocument.Load(path);
            List<OfficeOpenXmlValidationError> actual = workbook.ValidateDocument();
            if (!fixture.TryGetProperty("Findings", out JsonElement expected)) continue;

            foreach (JsonElement finding in expected.EnumerateArray()) {
                string? code = finding.GetProperty("OwnedId").GetString();
                if (code == null) continue;
                string part = finding.GetProperty("PartUri").GetString()!;
                string match = finding.GetProperty("Match").GetString()!;
                int count = actual.Count(error => error.Id == code && error.PartUri == part
                    && error.Description.Contains(match, StringComparison.Ordinal));
                int expectedCount = finding.GetProperty("Count").GetInt32();
                if (count < expectedCount)
                    differences.Add($"{relativePath}: {part} expected {expectedCount} {code} findings matching {match}, found {count}.");
            }

            if (relativePath.EndsWith("/excel-preservation-readback.xlsx", StringComparison.Ordinal) && workbook.DocumentIsValid)
                differences.Add($"{relativePath}: DocumentIsValid accepted the invalid DPI attributes.");
        }
        Assert.True(differences.Count == 0, string.Join(Environment.NewLine, differences));

        static ExcelDocument? TryOpenRejectedFixture(string path) {
            try { return ExcelDocument.Load(path); }
            catch (InvalidDataException) { return null; }
        }
    }

    [Theory]
    [InlineData("horizontalDpi", "0", "1")]
    [InlineData("verticalDpi", "4294967296", "4294967295")]
    [InlineData("fitToWidth", "-1", "0")]
    [InlineData("useFirstPageNumber", "yes", "1")]
    [InlineData("orientation", "horizontal", "landscape")]
    public void ValidateDocumentChecksLivePageSetupAttributes(string attribute, string invalid, string valid) {
        using ExcelDocument workbook = ExcelDocument.Create();
        ExcelSheet sheet = workbook.AddSheet("Print");
        var setup = sheet.WorksheetMetadataRoot;
        var pageSetup = ExcelSheet.InsertWorksheetElement(setup, "pageSetup");
        pageSetup.SetAttribute(attribute, invalid);
        Assert.Contains(workbook.ValidateDocument(), error => error.Id == "page-setup-attribute"
            && error.Description.Contains("'" + attribute + "'", StringComparison.Ordinal));

        pageSetup.SetAttribute(attribute, valid);
        Assert.DoesNotContain(workbook.ValidateDocument(), error => error.Id == "page-setup-attribute");
    }
}

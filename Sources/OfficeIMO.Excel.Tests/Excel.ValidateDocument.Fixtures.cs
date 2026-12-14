using System.Text.Json;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Fact]
    public void ValidateDocumentRetainsFindingsOrReportsIncompleteCoverageAcrossMasterWorkbookFixtures() {
        // Captured once through master 26d00ff1e6's public validation API on each tracked
        // binary or Open XML workbook and SpreadsheetML fixture. 27 files did not open with default settings.
        // Unmapped findings must have an explicit incomplete-coverage diagnostic for their part.
        string root = RepositoryTestPaths.Find();
        string baseline = Path.Combine(root, "Sources", "OfficeIMO.Excel.Tests", "Fixtures", "ExcelSchema.Master26d00ff1.jsonl");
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

            using ExcelDocument workbook = Path.GetExtension(path) == ".xml"
                ? ExcelDocument.ImportSpreadsheetXml(path, new ExcelSpreadsheetXmlOptions {
                    DefaultFontMaximumDigitWidth = OfficeLength.Pixels(8)
                }).Value
                : ExcelDocument.Load(path);
            IReadOnlyList<OfficeOpenXmlValidationError> actual = workbook.ValidateDocument();
            int expectedComparedCount = 0;
            bool hasMasterFindings = fixture.TryGetProperty("Findings", out JsonElement expected)
                && expected.GetArrayLength() != 0;
            if ((actual.Count == 0) == hasMasterFindings)
                differences.Add($"{relativePath}: the public validity verdict differs from master.");

            if (hasMasterFindings) {
                foreach (JsonElement finding in expected.EnumerateArray()) {
                    string? code = finding.GetProperty("OwnedId").GetString();
                    string part = finding.GetProperty("PartUri").GetString()!;
                    if (code == null) {
                        if (!actual.Any(error => error.Id == "schema-coverage-incomplete" && error.PartUri == part)) {
                            string masterCode = finding.GetProperty("Id").GetString()!;
                            differences.Add($"{relativePath}: {part} lost {masterCode} without an incomplete-coverage diagnostic.");
                        }
                        continue;
                    }
                    string match = finding.GetProperty("Match").GetString()!;
                    int count = actual.Count(error => error.Id == code && error.PartUri == part
                        && error.Description.Contains(match, StringComparison.Ordinal));
                    int expectedCount = finding.GetProperty("Count").GetInt32();
                    if (IsComparedFinding(code)) expectedComparedCount += expectedCount;
                    if (count < expectedCount)
                        differences.Add($"{relativePath}: {part} expected {expectedCount} {code} findings matching {match}, found {count}.");
                }
            }

            int actualComparedCount = actual.Count(error => IsComparedFinding(error.Id));
            if (actualComparedCount != expectedComparedCount)
                differences.Add($"{relativePath}: expected {expectedComparedCount} compared findings, found {actualComparedCount}.");

        }
        Assert.True(differences.Count == 0, string.Join(Environment.NewLine, differences));

        static bool IsComparedFinding(string code) =>
            code is "page-setup-attribute" or "table-style-name" or "conditional-format-color" or "font-child-order";

        static ExcelDocument? TryOpenRejectedFixture(string path) {
            try { return ExcelDocument.Load(path); }
            catch (Exception error) when (error is OfficeInvalidFileException or OfficePasswordException) { return null; }
        }
    }

    [Theory]
    [InlineData("horizontalDpi", "0", "1")]
    [InlineData("verticalDpi", "4294967296", "4294967295")]
    [InlineData("fitToWidth", "-1", "0")]
    [InlineData("useFirstPageNumber", "yes", "1")]
    [InlineData("orientation", "horizontal", "landscape")]
    [InlineData("copies", "0", "1")]
    [InlineData("copies", "32768", "32767")]
    [InlineData("fitToHeight", "32768", "32767")]
    [InlineData("fitToWidth", "32768", "32767")]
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

    [Fact]
    public void ValidateDocumentChecksPrintSettingsInCustomSheetViews() {
        using ExcelDocument workbook = ExcelDocument.Create();
        var worksheet = workbook.AddSheet("Print").WorksheetMetadataRoot;
        var views = ExcelSheet.InsertWorksheetElement(worksheet, "customSheetViews");
        var view = views.Append(views.CreateElement(views.NamespaceId, "customSheetView"));
        view.SetAttribute("guid", "{F3A061A9-D5FD-4F9C-A7CD-483AD476BA25}");
        var pageSetup = view.Append(view.CreateElement(view.NamespaceId, "pageSetup"));
        pageSetup.SetAttribute("horizontalDpi", "0");

        Assert.Contains(workbook.ValidateDocument(), error => error.Id == "page-setup-attribute"
            && error.Path == "/worksheet/customSheetViews/customSheetView/pageSetup"
            && error.Description.Contains("'horizontalDpi' has invalid value '0'", StringComparison.Ordinal));
    }

    [Fact]
    public void ValidateDocumentChecksArgbInStandardDataBars() {
        using ExcelDocument workbook = ExcelDocument.Create();
        var worksheet = workbook.AddSheet("Data").WorksheetMetadataRoot;
        var format = ExcelSheet.InsertWorksheetElement(worksheet, "conditionalFormatting");
        format.SetAttribute("sqref", "A1");
        var rule = format.Append(format.CreateElement(format.NamespaceId, "cfRule"));
        rule.SetAttribute("type", "dataBar");
        rule.SetAttribute("priority", "1");
        var dataBar = rule.Append(rule.CreateElement(rule.NamespaceId, "dataBar"));
        foreach (string type in new[] { "min", "max" }) {
            var limit = dataBar.Append(dataBar.CreateElement(dataBar.NamespaceId, "cfvo"));
            limit.SetAttribute("type", type);
        }
        var color = dataBar.Append(dataBar.CreateElement(dataBar.NamespaceId, "color"));
        color.SetAttribute("rgb", "C9ECD3");

        Assert.Contains(workbook.ValidateDocument(), error => error.Id == "conditional-format-color"
            && error.Path == "/worksheet/conditionalFormatting/cfRule/dataBar/color");
        color.SetAttribute("rgb", "FFC9ECD3");
        Assert.DoesNotContain(workbook.ValidateDocument(), error => error.Id == "conditional-format-color");
    }

    [Fact]
    public void ValidateDocumentChecksTableStyleNameLength() {
        using ExcelDocument created = ExcelDocument.Create();
        ExcelSheet sheet = created.AddSheet("Data");
        sheet.Cell(1, 1).Value("Heading");
        sheet.Cell(2, 1).Value(1);
        sheet.AddTable("A1:A2", true, "DataTable");

        using (ExcelDocument workbook = SdkMarkupEdits.EditTableAndLoad(created, "Data", table => table.TableStyleInfo!.Name = new string('a', 256))) {
            Assert.Contains(workbook.ValidateDocument(), error => error.Id == "table-style-name"
                && error.Path == "/table/tableStyleInfo");
        }
        using (ExcelDocument workbook = SdkMarkupEdits.EditTableAndLoad(created, "Data", table => table.TableStyleInfo!.Name = new string('a', 255))) {
            Assert.DoesNotContain(workbook.ValidateDocument(), error => error.Id == "table-style-name");
        }
    }
}

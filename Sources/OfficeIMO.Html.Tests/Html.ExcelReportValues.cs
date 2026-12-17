using OfficeIMO.Excel;
using OfficeIMO.Excel.Html;
using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public class HtmlExcelReportValues {
    [Theory]
    [InlineData(HtmlImportMode.Generic)]
    [InlineData(HtmlImportMode.Semantic)]
    public void IsoDatesRetainTheirValuesThroughWorkbookAndSemanticHtmlRoundTrips(HtmlImportMode mode) {
        var cases = new[] {
            (Value: "2024-02-29", Expected: new DateTime(2024, 2, 29)),
            (Value: "2026-09-08T12:34", Expected: new DateTime(2026, 9, 8, 12, 34, 0)),
            (Value: "2026-09-08T12:34Z", Expected: new DateTime(2026, 9, 8, 12, 34, 0)),
            (Value: "2026-09-08T14:34+02:00", Expected: new DateTime(2026, 9, 8, 12, 34, 0)),
            (Value: "2026-09-08T12:34:56.1", Expected: new DateTime(2026, 9, 8, 12, 34, 56, 100)),
            (Value: "2026-09-08T12:34:56.1234567Z", Expected: new DateTime(2026, 9, 8, 12, 34, 56, 123)),
            (Value: "2026-09-08T19:04:56.1234567+06:30", Expected: new DateTime(2026, 9, 8, 12, 34, 56, 123))
        };
        string cells = string.Concat(cases.Select(item =>
            $"<td data-officeimo-value-kind='date-time' data-officeimo-value='{item.Value}'>Recorded</td>"));
        HtmlToExcelResult result = HtmlConversionDocument.Parse(
            "<section class='officeimo-sheet' data-officeimo-sheet='Dates'><table><tr>" + cells + "</tr></table></section>")
            .ConvertToExcelWithEvidence(new HtmlExcelExportOptions { Mode = mode, ImportTypedCellValues = true });
        using ExcelDocument workbook = result.RequireValue();
        using MemoryStream artifact = new System.IO.MemoryStream(workbook.ToBytes());
        using ExcelDocument reopened = ExcelDocument.Load(artifact);
        string html = reopened.ToHtml(new ExcelHtmlExportOptions { HeaderMode = ExcelHtmlHeaderMode.None });
        HtmlToExcelResult roundTrip = HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence();
        using ExcelDocument reimported = roundTrip.RequireValue();
        foreach (ExcelDocument document in new[] { reopened, reimported }) {
            ExcelSheet sheet = Assert.Single(document.Sheets);
            for (int column = 1; column <= cases.Length; column++) {
                ExcelNativeCellValueInfo snapshot = Snapshot(sheet, 1, column);
                Assert.Equal(ExcelCellValueKind.DateTime, snapshot.Kind);
                Assert.InRange(Math.Abs((snapshot.DateTimeValue!.Value - cases[column - 1].Expected).TotalMilliseconds), 0D, 1D);
            }
        }
        Assert.DoesNotContain(result.Report.Diagnostics, diagnostic => diagnostic.Code == HtmlConversionDiagnosticCodes.SemanticValueInvalid);
        Assert.DoesNotContain(roundTrip.Report.Diagnostics, diagnostic => diagnostic.Code == HtmlConversionDiagnosticCodes.SemanticValueInvalid);
    }

    [Theory]
    [InlineData(HtmlImportMode.Generic)]
    [InlineData(HtmlImportMode.Auto)]
    [InlineData(HtmlImportMode.Semantic)]
    public void IncompleteOrNonIsoDateMetadataFallsBackAfterSaveAndReopen(HtmlImportMode mode) {
        string[] values = { "12:00", "Sep 8", "2026-09", "09/08/2026", "2026-9-8",
            "2026-09-08 12:00:00", "2026-09-08T12:00:00.", "2026-09-08T12:00:00+02",
            "2026-09-08T12:00:00+14:01", "2026-02-29", "0100-01-01T00:00:00+01:00" };
        string cells = string.Concat(values.Select(value =>
            $"<td data-officeimo-value-kind='date-time' data-officeimo-value='{value}'><strong>Unavailable</strong></td>"));
        string table = "<table><tr>" + cells + "</tr></table>";
        if (mode == HtmlImportMode.Semantic)
            table = "<section class='officeimo-sheet' data-officeimo-sheet='Dates'>" + table + "</section>";
        HtmlToExcelResult result = HtmlConversionDocument.Parse(table).ConvertToExcelWithEvidence(
            new HtmlExcelExportOptions { Mode = mode, ImportTypedCellValues = true });
        using ExcelDocument workbook = result.RequireValue();
        using MemoryStream artifact = new System.IO.MemoryStream(workbook.ToBytes());
        using ExcelDocument reopened = ExcelDocument.Load(artifact);
        ExcelSheet sheet = Assert.Single(reopened.Sheets);
        for (int column = 1; column <= values.Length; column++) {
            Assert.Equal(ExcelCellValueKind.Text, Snapshot(sheet, 1, column).Kind);
            Assert.Equal("Unavailable", Snapshot(sheet, 1, column).Text);
        }
        Assert.Equal(values.Length, result.Report.Diagnostics.Count(diagnostic => diagnostic.Code == HtmlConversionDiagnosticCodes.SemanticValueInvalid));
    }

    [Theory]
    [InlineData(HtmlImportMode.Generic)]
    [InlineData(HtmlImportMode.Semantic)]
    public void DateMetadataUsesUtcForOffsetsAndPreservesUnzonedWallClock(HtmlImportMode mode) {
        string[] values = { "2026-09-01T00:30:00+02:00", "2026-08-31T22:30:00Z",
            "2026-08-31T15:30:00-07:00", "2026-09-01T00:30:00" };
        string cells = string.Concat(values.Select(value =>
            $"<td data-officeimo-value-kind='date-time' data-officeimo-value='{value}'>Recorded</td>"));
        using ExcelDocument workbook = HtmlConversionDocument.Parse(
            "<section class='officeimo-sheet' data-officeimo-sheet='Dates'><table><tr>" + cells + "</tr></table></section>")
            .ToExcel(new HtmlExcelExportOptions { Mode = mode, ImportTypedCellValues = true });
        using MemoryStream artifact = new System.IO.MemoryStream(workbook.ToBytes());
        using ExcelDocument reopened = ExcelDocument.Load(artifact);
        ExcelSheet sheet = Assert.Single(reopened.Sheets);
        for (int column = 1; column <= 3; column++)
            Assert.Equal(new DateTime(2026, 8, 31, 22, 30, 0), Snapshot(sheet, 1, column).DateTimeValue);
        Assert.Equal(new DateTime(2026, 9, 1, 0, 30, 0), Snapshot(sheet, 1, 4).DateTimeValue);
    }

    [Theory]
    [InlineData("number", "12.5")]
    [InlineData("boolean", "true")]
    [InlineData("date-time", "2026-09-01T00:00:00")]
    public void TypedCellsKeepHeaderAndCellStylesWhileAllowingExplicitRunOverrides(string kind, string value) {
        string attributes = $"data-officeimo-value-kind='{kind}' data-officeimo-value='{value}'";
        string html = "<style>.emphasis { font-weight:bold; font-style:italic; text-decoration:underline line-through; }</style>"
            + $"<table><tr><th {attributes}>Value</th>"
            + $"<td class='emphasis' {attributes}>Value</td>"
            + $"<td style='font-weight:bold;font-style:italic' {attributes}><span style='font-weight:normal;font-style:normal'>Value</span></td>"
            + $"<td style='font-weight:bold;font-style:italic' {attributes}><span style='font-weight:normal;font-style:normal'><span>Value</span></span></td>"
            + $"<th {attributes}><span style='font-weight:normal'><span>Value</span></span></th>"
            + "</tr></table>";
        using ExcelDocument workbook = HtmlConversionDocument.Parse(html).ToExcel(
            new HtmlExcelExportOptions { Mode = HtmlImportMode.Generic, ImportTypedCellValues = true });
        using MemoryStream artifact = new System.IO.MemoryStream(workbook.ToBytes());
        using ExcelDocument reopened = ExcelDocument.Load(artifact);
        ExcelSheet sheet = Assert.Single(reopened.Sheets);
        Assert.True(sheet.Cell(1, 1).GetStyle().Bold);
        Assert.True(sheet.Cell(1, 2).GetStyle().Bold);
        Assert.True(sheet.Cell(1, 2).GetStyle().Italic);
        Assert.True(sheet.Cell(1, 2).GetStyle().Underline);
        Assert.True(sheet.Cell(1, 2).GetStyle().Strikethrough);
        Assert.False(sheet.Cell(1, 3).GetStyle().Bold);
        Assert.False(sheet.Cell(1, 3).GetStyle().Italic);
        Assert.False(sheet.Cell(1, 4).GetStyle().Bold);
        Assert.False(sheet.Cell(1, 4).GetStyle().Italic);
        Assert.False(sheet.Cell(1, 5).GetStyle().Bold);
    }

    [Fact]
    public void SemanticRichTextKeepsExplicitUnderlineOffInUnderlinedCells() {
        const string html = """
            <section class="officeimo-sheet" data-officeimo-sheet="Notes">
              <table><tr><td style="text-decoration:underline">Before<span style="text-decoration:none">Plain</span></td></tr></table>
            </section>
            """;
        using ExcelDocument imported = HtmlConversionDocument.Parse(html).ToExcel(
            new HtmlExcelExportOptions { Mode = HtmlImportMode.Semantic });
        using MemoryStream artifact = new MemoryStream(imported.ToBytes());
        using ExcelDocument reopened = ExcelDocument.Load(artifact);
        ExcelCell cell = Assert.Single(reopened.Sheets).Cell(1, 1);
        Assert.True(cell.GetStyle().Underline);
        Assert.Equal(OfficeTextDecorationStyle.None, Assert.Single(cell.GetRichText(), run => run.Text == "Plain").UnderlineStyle);
    }

    [Theory]
    [InlineData("First\n", "Second")]
    [InlineData(" First", "  Second ")]
    [InlineData("First\t", "Second")]
    public void SemanticRichTextPreservesWhitespaceAndRunFormatting(string first, string second) {
        using ExcelDocument source = ExcelDocument.Create(new MemoryStream());
        source.AddSheet("Notes").Cell(1, 1).RichText(
            new ExcelRichTextRun(first) { Bold = true },
            new ExcelRichTextRun(second) { Italic = true });
        string html = source.ToHtml(new ExcelHtmlExportOptions { HeaderMode = ExcelHtmlHeaderMode.None });
        using ExcelDocument imported = HtmlConversionDocument.Parse(html).ToExcel();
        using MemoryStream artifact = new System.IO.MemoryStream(imported.ToBytes());
        using ExcelDocument reopened = ExcelDocument.Load(artifact);
        ExcelCell cell = Assert.Single(reopened.Sheets).Cell(1, 1);
        Assert.Equal(first + second, cell.GetValue<string>());
        Assert.Contains(cell.GetRichText(), run => run.Text == first && run.Bold);
        Assert.Contains(cell.GetRichText(), run => run.Text == second && run.Italic);
    }

    [Theory]
    [InlineData(HtmlImportMode.Semantic)]
    [InlineData(HtmlImportMode.Generic)]
    public void AnnotatedTextCannotBeReplacedByDifferentRichText(HtmlImportMode mode) {
        const string html = "<section class='officeimo-sheet' data-officeimo-sheet='Notes'><table><tr>"
            + "<td style='white-space:pre' data-officeimo-value-kind='text' data-officeimo-value='A B'><strong>A\nB</strong></td>"
            + "</tr></table></section>";
        using ExcelDocument workbook = HtmlConversionDocument.Parse(html).ToExcel(
            new HtmlExcelExportOptions { Mode = mode, ImportTypedCellValues = true });
        Assert.Equal("A B", Assert.Single(workbook.Sheets).Cell(1, 1).GetValue<string>());
    }

    [Theory]
    [InlineData(HtmlImportMode.Generic)]
    [InlineData(HtmlImportMode.Auto)]
    public void ExplicitReportValuesRemainTypedAfterSaveAndReopen(HtmlImportMode mode) {
        const string html = """
            <table><caption>Service usage</caption>
              <thead><tr><th>Reference</th><th>Hours</th><th>Approved</th><th>Recorded</th></tr></thead>
              <tbody><tr>
                <td>00127</td>
                <td style="color: #123456" data-officeimo-value-kind="number" data-officeimo-value="12.5"><strong style="color: #a12030">12.50</strong></td>
                <td data-officeimo-value-kind="boolean" data-officeimo-value="true"><em>Yes</em></td>
                <td data-officeimo-value-kind="date-time" data-officeimo-value="2026-09-01T00:00:00">1 September 2026</td>
              </tr></tbody>
            </table>
            """;

        HtmlToExcelResult result = HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence(
            new HtmlExcelExportOptions { Mode = mode, ImportTypedCellValues = true });
        using ExcelDocument workbook = result.RequireValue();
        using MemoryStream artifact = new System.IO.MemoryStream(workbook.ToBytes());
        using ExcelDocument reopened = ExcelDocument.Load(artifact);
        ExcelSheet sheet = Assert.Single(reopened.Sheets);

        Assert.Equal("Service usage", sheet.Name);
        Assert.Equal(ExcelCellValueKind.Text, Snapshot(sheet, 2, 1).Kind);
        Assert.Equal("00127", Snapshot(sheet, 2, 1).Text);
        Assert.Equal(ExcelCellValueKind.Number, Snapshot(sheet, 2, 2).Kind);
        Assert.Equal(12.5D, sheet.Cell(2, 2).GetValue<double>());
        Assert.True(sheet.Cell(2, 2).GetStyle().Bold);
        Assert.Equal("FFA12030", sheet.Cell(2, 2).GetStyle().FontColorArgb);
        Assert.Equal(ExcelCellValueKind.Boolean, Snapshot(sheet, 2, 3).Kind);
        Assert.True(sheet.Cell(2, 3).GetValue<bool>());
        Assert.Equal(ExcelCellValueKind.DateTime, Snapshot(sheet, 2, 4).Kind);
        Assert.Equal(new DateTime(2026, 9, 1), Snapshot(sheet, 2, 4).DateTimeValue);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void TypedValuesAreExplicitAndDoNotGuessLiteralIdentifiers(bool importTypedValues) {
        const string html = """
            <table><tr>
              <td data-officeimo-value-kind="text" data-officeimo-value="00027"><strong>Account 00027</strong></td>
              <td data-officeimo-value-kind="number" data-officeimo-value="12.5">12,50 hours</td>
              <td>00127</td><td>1E12</td><td>=1+1</td>
            </tr></table>
            """;
        using ExcelDocument workbook = HtmlConversionDocument.Parse(html).ToExcel(
            new HtmlExcelExportOptions { Mode = HtmlImportMode.Generic, ImportTypedCellValues = importTypedValues });
        ExcelSheet sheet = Assert.Single(workbook.Sheets);

        Assert.Equal(importTypedValues ? "00027" : "Account 00027", Snapshot(sheet, 1, 1).Text);
        Assert.Equal(importTypedValues ? ExcelCellValueKind.Number : ExcelCellValueKind.Text, Snapshot(sheet, 1, 2).Kind);
        Assert.Equal("00127", Snapshot(sheet, 1, 3).Text);
        Assert.Equal("1E12", Snapshot(sheet, 1, 4).Text);
        Assert.Equal(ExcelCellValueKind.Text, Snapshot(sheet, 1, 4).Kind);
        Assert.Equal("=1+1", Snapshot(sheet, 1, 5).Text);
        Assert.Equal(ExcelCellValueKind.Text, Snapshot(sheet, 1, 5).Kind);
    }

    [Theory]
    [InlineData(HtmlInputTrust.Untrusted)]
    [InlineData(HtmlInputTrust.Trusted)]
    public void GenericScalarsDoNotRestoreFormulaOrWorkbookStructure(HtmlInputTrust trust) {
        const string html = """
            <table><tr>
              <td data-officeimo-cell="XFD100" data-officeimo-value-kind="formula" data-officeimo-value="=1+1"><strong>Calculated elsewhere</strong></td>
              <td data-officeimo-empty="true" data-officeimo-value-kind="number" data-officeimo-value="42">42</td>
            </tr></table>
            """;
        HtmlToExcelResult result = HtmlConversionDocument.Parse(html,
            new HtmlLoadOptions { Trust = trust }).ConvertToExcelWithEvidence(
            new HtmlExcelExportOptions {
                Mode = HtmlImportMode.Generic,
                ImportTypedCellValues = true,
                ImportFormulas = true,
                ImportUntrustedFormulas = true
            });
        using ExcelDocument workbook = result.RequireValue();
        using MemoryStream artifact = new System.IO.MemoryStream(workbook.ToBytes());
        using ExcelDocument reopened = ExcelDocument.Load(artifact);
        ExcelSheet sheet = Assert.Single(reopened.Sheets);

        Assert.Equal("A1:B1", sheet.UsedRange.Address);
        Assert.Equal(ExcelCellValueKind.Text, Snapshot(sheet, 1, 1).Kind);
        Assert.Equal("Calculated elsewhere", Snapshot(sheet, 1, 1).Text);
        Assert.Equal(42D, sheet.Cell(1, 2).GetValue<double>());
        Assert.Equal(0, result.Formulas);
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == HtmlConversionDiagnosticCodes.SemanticValueInvalid);
    }

    [Theory]
    [InlineData("number", "NaN")]
    [InlineData("number", "Infinity")]
    [InlineData("number", "1,25")]
    [InlineData("boolean", "perhaps")]
    [InlineData("date-time", "not-a-date")]
    [InlineData("date-time", "0001-01-02T00:00:00")]
    [InlineData("date-time", "0001-01-01T00:00:00")]
    public void InvalidScalarsKeepVisibleTextAndReportLoss(string kind, string rawValue) {
        string html = $"<table><tr><td data-officeimo-value-kind='{kind}' data-officeimo-value='{rawValue}'><strong>Unavailable</strong></td></tr></table>";
        HtmlToExcelResult result = HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence(
            new HtmlExcelExportOptions { Mode = HtmlImportMode.Generic, ImportTypedCellValues = true });
        using ExcelDocument workbook = result.RequireValue();

        Assert.Equal("Unavailable", Snapshot(Assert.Single(workbook.Sheets), 1, 1).Text);
        Assert.True(result.HasLoss);
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == HtmlConversionDiagnosticCodes.SemanticValueInvalid);
    }

    [Fact]
    public void TypedMetadataAndRichTextRespectImportLimits() {
        const string html = """
            <table>
              <tr><td data-officeimo-value-kind="number" data-officeimo-value="12345678901234567890"><strong>Short</strong></td></tr>
              <tr><td><strong>Text exceeding the field budget</strong></td></tr>
              <tr><td><strong>Past cell limit</strong></td></tr>
            </table>
            """;
        HtmlToExcelResult result = HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence(
            new HtmlExcelExportOptions {
                Mode = HtmlImportMode.Generic,
                ImportTypedCellValues = true,
                Limits = new HtmlImportLimits { MaxMetadataCharacters = 16, MaxTableCells = 2 }
            });
        using ExcelDocument workbook = result.Value;
        ExcelSheet sheet = Assert.Single(workbook.Sheets);

        Assert.Equal("Short", Snapshot(sheet, 1, 1).Text);
        Assert.False(sheet.TryGetCellValueSnapshot(2, 1, out _));
        Assert.False(sheet.TryGetCellValueSnapshot(3, 1, out _));
        Assert.Equal(1, result.Cells);
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == HtmlConversionDiagnosticCodes.SemanticMetadataLimitExceeded);
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == HtmlConversionDiagnosticCodes.TargetLimitExceeded);
    }

    [Fact]
    public void GenericTableFormattingFollowsRowSpansAndEmptyRows() {
        const string html = """
            <style>.attention { color: #a12030; font-weight: bold; }</style>
            <table>
              <tr><th rowspan="3">Operations</th><th>Owner</th></tr>
              <tr></tr>
              <tr><td class="attention"><a href="https://example.test/review">Review required</a></td></tr>
            </table>
            """;
        HtmlToExcelResult result = HtmlConversionDocument.Parse(html).ConvertToExcelWithEvidence(
            new HtmlExcelExportOptions { Mode = HtmlImportMode.Generic });
        using ExcelDocument workbook = result.RequireValue();
        using MemoryStream artifact = new System.IO.MemoryStream(workbook.ToBytes());
        using ExcelDocument reopened = ExcelDocument.Load(artifact);
        ExcelSheet sheet = Assert.Single(reopened.Sheets);

        Assert.Equal("A1:A3", Assert.Single(sheet.GetMergedRanges()).A1Range);
        Assert.Equal("Operations", Snapshot(sheet, 1, 1).Text);
        Assert.Equal("Review required", Snapshot(sheet, 3, 2).Text);
        Assert.False(sheet.TryGetCellValueSnapshot(2, 1, out _));
        Assert.False(sheet.TryGetCellValueSnapshot(3, 1, out _));
        ExcelRichTextRun run = Assert.Single(sheet.Cell(3, 2).GetRichText());
        Assert.True(run.Bold);
        Assert.Equal("FFA12030", sheet.Cell(3, 2).GetStyle().FontColorArgb);
        Assert.Equal("https://example.test/review", sheet.GetHyperlinks()["B3"].Target);
    }

    [Fact]
    public void GenericCellsRetainExplicitLineBreaksWithoutRequiringOtherFormatting() {
        using ExcelDocument workbook = HtmlConversionDocument.Parse("<table><tr><td>First line<br>Second line</td></tr></table>")
            .ToExcel(new HtmlExcelExportOptions { Mode = HtmlImportMode.Generic });
        Assert.Equal("First line\nSecond line", Snapshot(Assert.Single(workbook.Sheets), 1, 1).Text);
    }

    private static ExcelNativeCellValueInfo Snapshot(ExcelSheet sheet, int row, int column) {
        Assert.True(sheet.TryGetCellValueSnapshot(row, column, out ExcelNativeCellValueInfo? value));
        return value!;
    }
}

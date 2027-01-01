using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    // SaveAsPdf composes a page when it writes it, ToPdf before: the file and the findings can't tell which one ran.
    [Theory]
    [InlineData("Plain note")]
    [InlineData("Żółta kartka, Жёлтая карточка, Κίτρινη κάρτα")]
    [InlineData("שלום עולם مرحبا بالعالم नमस्ते दुनिया")]
    [InlineData("Unassigned \U000E0FFF and private \uE123 characters")]
    public void SaveAsPdf_WritesTheSameFileAndFindingsAsToPdf(string lateText) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Notes");
        sheet.ColumnWidth(2, ExcelColumnWidth.Characters(30));
        for (int row = 1; row <= 160; row++) {
            sheet.Cell(row, 1).Value("Row " + row);
            sheet.Cell(row, 2).Value($"Visit {row}: the re-examined, well-known pump/valve set runs again; see https://example.com/reports/{row}.");
            sheet.Cell(row, 2).WrapText();
        }
        // On a page after the first, so pages with nothing to report are laid out before it.
        sheet.Cell(150, 1).Value(lateText);
        // Pictures that repeat, one that runs over a page break, and a chart that has pages without one around it.
        byte[] picture = File.ReadAllBytes(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
        for (int row = 5; row <= 155; row += 30) {
            sheet.AddImage(row, 1, picture, new ExcelImageOptions { Width = OfficeIMO.OfficeLength.Pixels(60), Height = OfficeIMO.OfficeLength.Pixels(row == 65 ? 1500 : 30), LockAspectRatio = false });
        }
        sheet.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Visits", new[] { 3D, 5D })
        }), new ExcelChartOptions { Row = 90, Column = 1, Width = OfficeIMO.OfficeLength.Pixels(200), Height = OfficeIMO.OfficeLength.Pixels(120) });
        sheet.AddShape("A20:A140", new ExcelShapeOptions { Text = "Runs over every page" });
        // A font no machine has, so there is always a finding from the conversion as well.
        sheet.Cell(3, 1).FontFamily("OfficeIMO Missing Sans");
        sheet.PageSetup.Footer.Center.Text = "Page &P of &N";
        AssertSavesTheSameAsToPdf(document, "font-family-substitution");
    }

    // The pivot table is calculated in a copy of the workbook, which the pages still read when they are written.
    [Fact]
    public void SaveAsPdf_WritesTheSameFileAndFindingsAsToPdfForManyChartsAndACalculatedPivot() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Sales");
        sheet.Cell(1, 1).Value("Region");
        sheet.Cell(1, 2).Value("Revenue");
        for (int row = 2; row <= 9; row++) {
            // Too long for the column in every font.
            sheet.Cell(row, 1).Value(row % 2 == 0 ? "Northern stores" : "Southern stores");
            sheet.Cell(row, 2).Value(row * 100D);
        }
        sheet.AddPivotTable("A1:B9", "D1", new ExcelPivotTableOptions {
            Name = "RevenuePivot", RowFields = new[] { "Region" }, DataFields = new[] { new ExcelPivotDataField("Revenue", ExcelPivotDataFunction.Sum, "Total Revenue") }
        });
        // Charts that run over the right edge of the page, so each is drawn on two pages far apart.
        for (int index = 0; index < 40; index++) {
            sheet.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Visits", new[] { 3D, 5D + index }) }),
                new ExcelChartOptions { Row = 12 + index * 8, Column = 7, Title = "Chart " + index, Width = OfficeIMO.OfficeLength.Pixels(500), Height = OfficeIMO.OfficeLength.Pixels(120) });
        }
        AssertSavesTheSameAsToPdf(document, "table-cell-content-clipped");
    }

    private static void AssertSavesTheSameAsToPdf(ExcelDocument document, string finding) {
        var options = new ExcelPdfExportOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report };

        using PdfDocument model = document.ToPdf(options, out OfficeIMO.OfficeConversionReport expectedReport);
        using var expected = new MemoryStream();
        model.Save(expected, new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        using var actual = new MemoryStream();
        OfficeIMO.OfficeConversionReport actualReport = document.SaveAsPdf(actual, options);

        Assert.True(PdfReadDocument.Open(actual.ToArray()).Pages.Count > 2);
        Assert.Equal(expected.ToArray(), actual.ToArray());
        Assert.Contains(expectedReport.Diagnostics, item => item.Code == finding);
        Assert.Equal(Findings(expectedReport), Findings(actualReport));
        static string[] Findings(OfficeIMO.OfficeConversionReport report) => report.Diagnostics
            .Select(finding => $"{finding.Code} | {finding.Severity} | {finding.LossKind} | {finding.Location} | {finding.Message}").ToArray();
    }
}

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
        // A font no machine has, so there is always a finding from the conversion as well.
        sheet.Cell(3, 1).FontFamily("OfficeIMO Missing Sans");
        sheet.PageSetup.Footer.Center.Text = "Page &P of &N";
        var options = new ExcelPdfExportOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report };

        using PdfDocument model = document.ToPdf(options, out OfficeIMO.OfficeConversionReport expectedReport);
        using var expected = new MemoryStream();
        model.Save(expected, new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        using var actual = new MemoryStream();
        OfficeIMO.OfficeConversionReport actualReport = document.SaveAsPdf(actual, options);

        Assert.True(PdfReadDocument.Open(actual.ToArray()).Pages.Count > 2);
        Assert.Equal(expected.ToArray(), actual.ToArray());
        Assert.Contains(expectedReport.Diagnostics, finding => finding.Code == "font-family-substitution");
        Assert.Equal(Findings(expectedReport), Findings(actualReport));
        static string[] Findings(OfficeIMO.OfficeConversionReport report) => report.Diagnostics
            .Select(finding => $"{finding.Code} | {finding.Severity} | {finding.LossKind} | {finding.Location} | {finding.Message}").ToArray();
    }
}

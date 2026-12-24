using System.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Csv;
using OfficeIMO.Excel.GoogleSheets;
using OfficeIMO.Excel.Html;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.GoogleWorkspace;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelTextOutsideCellsTests {
    private static ExcelDocument CreateWorkbook() {
        var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Report");
        sheet.Cell(1, 1).Value("Plain");
        sheet.Cell(2, 1).Value("Alpha").NumberFormat("\"Ref \"@");
        sheet.AddShape(6, 2, new ExcelShapeOptions {
            TextBox = true, Text = "Boxword", Width = OfficeLength.Points(150), Height = OfficeLength.Points(40)
        });
        string root = sheet.AddThreadedComment("A1", "Rootword", "Ann").Id;
        sheet.AddThreadedComment("A1", "Replyword", "Ben", root);
        sheet.PageSetup.Header.Center.Text = "Headerword &P";
        return document;
    }

    [Fact]
    public void Html_ShowsFormatWordsShapesThreadsAndHeaders() {
        using ExcelDocument document = CreateWorkbook();
        string html = document.ToHtml().ToString();
        foreach (string word in new[] { "Ref Alpha", "Boxword", "Rootword", "Replyword", "Headerword" }) Assert.Contains(word, html);
    }

    [Fact]
    public void Csv_ShowsFormatWords() {
        using ExcelDocument document = CreateWorkbook();
        Assert.Contains("Ref Alpha", document.Sheets[0].ToCsv(new ExcelCsvExportOptions { Range = "A1:A2" }).ToString());
    }

    [Fact]
    public void Pdf_KeepsShapesOutsideTheCellsAndReportsTheOnesInHiddenRows() {
        using ExcelDocument document = CreateWorkbook();
        ExcelSheet sheet = document.Sheets[0];
        string text = OfficeIMO.Pdf.PdfDocument.Load(document.ToPdf().ToBytes()).ExtractText();
        Assert.Contains("Boxword", text);
        Assert.Contains("Ref Alpha", text);

        sheet.RowHidden(6, true);
        var hidden = document.ToPdf();
        Assert.DoesNotContain("Boxword", OfficeIMO.Pdf.PdfDocument.Load(hidden.ToBytes()).ExtractText());
        Assert.Contains(hidden.Diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.WorksheetDrawingObject);
    }

    [Fact]
    public void GoogleSheets_PutsTheWholeThreadInTheNoteAndReportsShapes() {
        using ExcelDocument document = CreateWorkbook();
        GoogleSheetsBatch batch = document.BuildGoogleSheetsBatch();
        string note = batch.Requests.OfType<GoogleSheetsUpdateCellsRequest>().SelectMany(request => request.Cells)
            .Single(cell => cell.Comment != null).Comment!.Text;
        Assert.Contains("Rootword", note);
        Assert.Contains("Replyword", note);
        Assert.Contains(batch.Report.Notices, notice => notice.Feature == "Drawings" && notice.Severity == OfficeDiagnosticSeverity.Warning);
    }
}

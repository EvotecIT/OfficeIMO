using System.IO;
using System.IO.Compression;
using System.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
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

    [Theory]
    [InlineData("@", "Alpha")]
    [InlineData("&quot;New &quot;@", "New Alpha")]
    public void Html_AConditionalNumberFormatReplacesTheWordsOfTheCellFormat(string conditionalFormat, string expected) {
        using var stream = new MemoryStream();
        using (ExcelDocument document = ExcelDocument.Create()) {
            ExcelSheet sheet = document.AddSheet("Report");
            sheet.Cell(1, 1).Value("Alpha").NumberFormat("\"Ref \"@");
            sheet.Cell(2, 1).RichText(new ExcelRichTextRun("Al") { Bold = true }, new ExcelRichTextRun("pha")).NumberFormat("\"Ref \"@");
            sheet.Range("A1:A2").ConditionalFormat().Text(ExcelConditionalFormatType.ContainsText, "Alpha", OfficeColor.Yellow);
            document.Save(stream);
        }
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = archive.GetEntry("xl/styles.xml")!;
            string styles;
            using (var reader = new StreamReader(entry.Open())) styles = reader.ReadToEnd();
            string changed = System.Text.RegularExpressions.Regex.Replace(styles, "(<(?:\\w+:)?dxf>)(<(?:\\w+:)?fill>)",
                "$1<numFmt xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" numFmtId=\"190\" formatCode=\"" + conditionalFormat + "\"/>$2");
            Assert.NotEqual(styles, changed);
            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry("xl/styles.xml").Open());
            writer.Write(changed);
        }
        stream.Position = 0;
        using ExcelDocument loaded = ExcelDocument.Load(stream);
        string text = System.Text.RegularExpressions.Regex.Replace(loaded.ToHtml().ToString(), "<[^>]+>", string.Empty);
        Assert.Equal(2, System.Text.RegularExpressions.Regex.Matches(text, expected).Count);
        Assert.DoesNotContain("Ref ", text);
        ExcelRangeVisualInfo picture = ExcelRangeVisualSnapshotBuilder.Build(loaded.Sheets[0], "A2:A2", new ExcelImageExportOptions());
        Assert.Equal(expected, string.Concat(picture.Cells.Single().RichTextRuns.Select(run => run.Text)));
    }

    [Fact]
    public void Html_KeepsANoteBesideAThreadAndLeavesErrorValuesUnformatted() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Report");
        sheet.Cell(1, 1).Value("Plain");
        sheet.Cell(2, 1).Formula("1/0").NumberFormat("\"Ref \"@");
        document.Calculate();
        sheet.AddComment("A1", "Ownnote", "Cid");
        sheet.AddThreadedComment("A1", "Threadword", "Ann");

        string html = document.ToHtml().ToString();
        Assert.Contains("Ownnote", html);
        Assert.Contains("Threadword", html);
        Assert.Contains("#DIV/0!", html);
        Assert.DoesNotContain("Ref #DIV/0!", html);
        Assert.DoesNotContain("Ref #DIV/0!", OfficeIMO.Pdf.PdfDocument.Load(document.ToPdf().ToBytes()).ExtractText());
    }

    [Fact]
    public void Pdf_KeepsShapesOutsideTheCellsAndReportsTheOnesInHiddenRows() {
        using ExcelDocument document = CreateWorkbook();
        ExcelSheet sheet = document.Sheets[0];
        string text = OfficeIMO.Pdf.PdfDocument.Load(document.ToPdf().ToBytes()).ExtractText();
        Assert.Contains("Boxword", text);
        Assert.Contains("Ref Alpha", text);

        sheet.RowHidden(6, true);
        var hidden = document.ConvertToPdfWithEvidence();
        Assert.DoesNotContain("Boxword", OfficeIMO.Pdf.PdfDocument.Load(hidden.ToBytes()).ExtractText());
        Assert.Contains(hidden.Warnings, warning => warning.Code == OfficeDiagnosticCodes.WorksheetDrawingObject);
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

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
        Assert.DoesNotContain("Ref Alpha", document.ToHtml(new ExcelHtmlExportOptions { IncludeCellPresentation = false }).ToString());
    }

    [Fact]
    public void Picture_AConditionalFormatShowsAnIsoDateAndAMergedFormulaWithoutAResultIsReported() {
        using var stream = new MemoryStream();
        using (ExcelDocument document = ExcelDocument.Create()) {
            ExcelSheet sheet = document.AddSheet("Report");
            sheet.Cell(1, 1).Value(45000).NumberFormat("yyyy-mm-dd");
            sheet.Range("A1:A1").ConditionalFormat().Text(ExcelConditionalFormatType.ContainsText, "2023", OfficeColor.Yellow);
            sheet.Cell(1, 2).Formula("A1");
            sheet.Range("B1:B2").Merge();
            document.Save(stream);
        }
        EditPart(stream, "xl/styles.xml", "(<(?:\\w+:)?dxf>)", "$1<numFmt xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" numFmtId=\"190\" formatCode=\"yyyy&quot; year&quot;;yyyy;yyyy;&quot;TEXT&quot;\"/>");
        EditPart(stream, "xl/worksheets/sheet1.xml", "(<(?:\\w+:)?c r=\"A1\"[^>]*?)(?: t=\"n\")?>(<(?:\\w+:)?v>)45000", "$1 t=\"d\">${2}2023-03-15");
        stream.Position = 0;
        using ExcelDocument loaded = ExcelDocument.Load(stream);
        Assert.Equal("2023 year", ExcelRangeVisualSnapshotBuilder.Build(loaded.Sheets[0], "A1:A1", new ExcelImageExportOptions()).Cells.Single().Text);
        ExcelRangeVisualInfo merged = ExcelRangeVisualSnapshotBuilder.Build(loaded.Sheets[0], "B2:B2", new ExcelImageExportOptions());
        Assert.Contains(merged.Diagnostics, diagnostic => diagnostic.Message.Contains("saved without a result", StringComparison.Ordinal));
    }

    [Fact]
    public void Chart_ALabelLinkedToACellInAnotherWorkbookIsListedOnce() {
        using var stream = new MemoryStream();
        using (ExcelDocument document = ExcelDocument.Create()) {
            ExcelSheet sheet = document.AddSheet("Report");
            sheet.AddChart(OfficeChartType.Line, new OfficeChartData(new[] { "Alpha" }, new[] { new OfficeSeries("Count", new[] { 3D }) }), new ExcelChartOptions { Row = 5, Column = 1 });
            document.Save(stream);
        }
        EditPart(stream, "^xl/.*chart\\w*\\.xml$", "<((?:\\w+:)?)cat>", "<$1dLbls><$1dLbl><$1idx val=\"0\"/><$1tx><$1strRef><$1f>[1]Other!$$A$$1</$1f><$1strCache><$1ptCount val=\"1\"/>" +
            "<$1pt idx=\"0\"><$1v>Labelword</$1v></$1pt></$1strCache></$1strRef></$1tx></$1dLbl></$1dLbls><$1cat>");
        stream.Position = 0;
        using ExcelDocument loaded = ExcelDocument.Load(stream);
        ExcelChart chart = loaded.Sheets[0].Charts.Single();
        Assert.Equal(new[] { "Labelword" }, chart.GetUndrawnWords());
        Assert.DoesNotContain("Labelword", chart.GetWordsStoredInChart());
    }

    private static void EditPart(MemoryStream stream, string part, string pattern, string replacement) {
        using var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true);
        ZipArchiveEntry entry = archive.Entries.First(item => System.Text.RegularExpressions.Regex.IsMatch(item.FullName, part));
        string content;
        using (var reader = new StreamReader(entry.Open())) content = reader.ReadToEnd();
        string changed = System.Text.RegularExpressions.Regex.Replace(content, pattern, replacement);
        Assert.NotEqual(content, changed);
        entry.Delete();
        using var writer = new StreamWriter(archive.CreateEntry(entry.FullName).Open());
        writer.Write(changed);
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
        EditPart(stream, "xl/styles.xml", "(<(?:\\w+:)?dxf>)(<(?:\\w+:)?fill>)",
            "$1<numFmt xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" numFmtId=\"190\" formatCode=\"" + conditionalFormat + "\"/>$2");
        stream.Position = 0;
        using ExcelDocument loaded = ExcelDocument.Load(stream);
        string text = System.Text.RegularExpressions.Regex.Replace(loaded.ToHtml().ToString(), "<[^>]+>", string.Empty);
        Assert.Equal(2, System.Text.RegularExpressions.Regex.Matches(text, expected).Count);
        Assert.DoesNotContain("Ref ", text);
        ExcelRangeVisualInfo picture = ExcelRangeVisualSnapshotBuilder.Build(loaded.Sheets[0], "A2:A2", new ExcelImageExportOptions());
        Assert.Equal(expected, string.Concat(picture.Cells.Single().RichTextRuns.Select(run => run.Text)));
    }

    // Files from other applications and earlier versions can hold both, which the API refuses to write.
    private static ExcelDocument MoveThreadFromH9ToA1(ExcelDocument source) {
        using var workbook = new MemoryStream();
        source.Save(workbook);
        using (var package = new System.IO.Compression.ZipArchive(workbook, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true)) {
            foreach (System.IO.Compression.ZipArchiveEntry entry in package.Entries.Where(item => item.FullName.EndsWith(".xml", StringComparison.Ordinal)
                && item.FullName.IndexOf("comments", StringComparison.OrdinalIgnoreCase) >= 0).ToArray()) {
                using Stream part = entry.Open();
                System.Xml.Linq.XDocument xml = System.Xml.Linq.XDocument.Load(part);
                foreach (System.Xml.Linq.XElement comment in xml.Descendants().Where(item => (string?)item.Attribute("ref") == "H9").ToArray()) {
                    if (comment.Name.LocalName == "threadedComment") comment.SetAttributeValue("ref", "A1");
                    else comment.Remove();
                }
                part.SetLength(0);
                xml.Save(part);
            }
        }
        return ExcelDocument.Load(new MemoryStream(workbook.ToArray()));
    }

    [Fact]
    public void Html_KeepsANoteBesideAThreadAndLeavesErrorValuesUnformatted() {
        using ExcelDocument created = ExcelDocument.Create();
        ExcelSheet sheet = created.AddSheet("Report");
        sheet.Cell(1, 1).Value("Plain");
        sheet.Cell(2, 1).Formula("1/0").NumberFormat("\"Ref \"@");
        created.Calculate();
        sheet.AddComment("A1", "Ownnote", "Cid");
        sheet.AddThreadedComment("H9", "Threadword", "Ann");
        using ExcelDocument document = MoveThreadFromH9ToA1(created);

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

        for (int row = 6; row <= 9; row++) sheet.RowHidden(row, true);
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

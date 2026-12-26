using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Reader.Excel;
using Xunit;

namespace OfficeIMO.Reader.Tests;

public sealed class ReaderExcelTextOutsideCellsTests {
    [Fact]
    public void NotesShapesChartsAndHeadersFollowTheRowsWithinTheChunkSize() {
        const int maxChars = 300;
        string author = new('_', 60);
        string longNote = string.Join(" ", Enumerable.Range(0, 200).Select(index => "note_" + index));
        using var stream = new MemoryStream();
        using (ExcelDocument document = ExcelDocument.Create()) {
            ExcelSheet sheet = document.AddSheet("Report");
            sheet.Cell(1, 1).Value("Name");
            sheet.Cell(2, 1).Value("Alpha").NumberFormat("\"Ref \"@");
            sheet.AddComment("A2", longNote, author);
            sheet.AddShape(6, 2, new ExcelShapeOptions {
                TextBox = true, Text = "Boxword", Width = OfficeLength.Points(150), Height = OfficeLength.Points(40)
            });
            sheet.PageSetup.Footer.Left.Text = "Footerword &P";
            document.Save(stream);
        }

        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddExcelHandler().Build();
        OfficeDocumentReadResult result = reader.ReadDocument(stream.ToArray(), "report.xlsx", new ReaderOptions { MaxChars = maxChars });

        string text = string.Join("\n", result.Chunks.Select(chunk => chunk.Text));
        foreach (string word in new[] { "Ref Alpha", "Note A2 (", "Boxword", "Footerword" }) Assert.Contains(word, text);
        string note = string.Concat(result.Chunks.Where(chunk => chunk.Text.StartsWith("Note A2", StringComparison.Ordinal))
            .Select(chunk => chunk.Text.Split('\n')[0].Substring($"Note A2 ({author}): ".Length)));
        Assert.Equal(longNote, note);
        Assert.All(result.Chunks, chunk => Assert.InRange(Math.Max(chunk.Text.Length, chunk.Markdown?.Length ?? 0), 0, maxChars));
    }
}

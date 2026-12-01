using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed partial class PdfUnderstandingPipelineTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void StructuredRead_ResolvesTaggedTableCellsWithinTheirContentStreams(bool ambiguousPageReference) {
        const string firstStream = """
            /TD << /MCID 0 >> BDC BT /F1 12 Tf 50 700 Td (First stream) Tj ET EMC
            /TD << /MCID 1 >> BDC BT /F1 12 Tf 50 680 Td (Unique page cell) Tj ET EMC
            """ + "\n";
        const string secondStream = """
            /TD << /MCID 0 >> BDC BT /F1 12 Tf 200 700 Td (Second stream) Tj ET EMC
            /Fx1 Do
            """ + "\n";
        const string formStream = "/TD << /MCID 1 >> BDC BT /F1 12 Tf 200 680 Td (Form cell) Tj ET EMC\n";
        string firstCell = ambiguousPageReference ? "0" : "<< /Type /MCR /Stm 4 0 R /MCID 0 >>";
        byte[] bytes = BuildClassicPdf(
            "<< /Type /Catalog /Pages 2 0 R /StructTreeRoot 8 0 R /MarkInfo << /Marked true >> >>",
            "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 5 0 R >> /XObject << /Fx1 7 0 R >> >> /Contents [4 0 R 6 0 R] >>",
            BuildStreamBody(string.Empty, firstStream),
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
            BuildStreamBody(string.Empty, secondStream),
            BuildStreamBody("/Type /XObject /Subtype /Form /BBox [0 0 612 792] /Resources << /Font << /F1 5 0 R >> >>", formStream),
            "<< /Type /StructTreeRoot /K 9 0 R >>",
            "<< /Type /StructElem /S /Table /P 8 0 R /Pg 3 0 R /K [10 0 R 11 0 R] >>",
            "<< /Type /StructElem /S /TR /P 9 0 R /K [12 0 R 13 0 R] >>",
            "<< /Type /StructElem /S /TR /P 9 0 R /K [14 0 R 15 0 R] >>",
            "<< /Type /StructElem /S /TD /P 10 0 R /K " + firstCell + " >>",
            "<< /Type /StructElem /S /TD /P 10 0 R /K << /Type /MCR /Stm 6 0 R /MCID 0 >> >>",
            "<< /Type /StructElem /S /TD /P 11 0 R /K 1 >>",
            "<< /Type /StructElem /S /TD /P 11 0 R /K << /Type /MCR /Stm 7 0 R /MCID 1 >> >>");

        PdfDocumentReadResult read;
        using (var source = new MemoryStream(bytes, writable: false))
        using (PdfDocument document = PdfDocument.LoadSeekable(source)) {
            read = document.Read();
        }

        if (ambiguousPageReference) {
            PdfTaggedTableDiagnostic diagnostic = Assert.Single(read.TaggedTableDiagnostics);
            Assert.Equal(PdfTaggedTableFallbackReason.UnresolvedContent, diagnostic.Reason);
            Assert.DoesNotContain(read.Pages[0].Tables, static table => table.DetectionKind == "tagged-structure");
        } else {
            Assert.Empty(read.TaggedTableDiagnostics);
            PdfLogicalTable table = Assert.Single(read.Pages[0].Tables);
            Assert.Equal("tagged-structure", table.DetectionKind);
            Assert.Collection(table.Rows,
                row => Assert.Equal(new[] { "First stream", "Second stream" }, row),
                row => Assert.Equal(new[] { "Unique page cell", "Form cell" }, row));
            Assert.Equal("Form cell", table.Cells.Single(cell => cell.RowIndex == 1 && cell.ColumnIndex == 1).Text);
            PdfLogicalTextBlock firstLine = Assert.Single(read.Pages[0].TextBlocks,
                static block => block.Text.Contains("First stream", StringComparison.Ordinal));
            Assert.Equal(firstLine.Text, string.Concat(firstLine.Runs.Select(static run => run.Text)));
            Assert.Contains(firstLine.Runs, static run => run.SourceSpan?.Text == "First stream");
        }
    }
}

using System.Globalization;
using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfXrefChainTests {
    public enum Previous { Exact, FewBytesEarly, Lost }

    // The catalog and page tree of the first revision live in an object stream, so they are
    // only reachable through the cross-reference stream that the update's /Prev names.
    [Theory]
    [InlineData(Previous.Exact, true)]
    [InlineData(Previous.FewBytesEarly, true)]
    [InlineData(Previous.Lost, true)]
    [InlineData(Previous.Exact, false)]
    [InlineData(Previous.FewBytesEarly, false)]
    [InlineData(Previous.Lost, false)]
    public void UpdateKeepsThePagesOfTheRevisionItsPrevNames(Previous previous, bool updateUsesTable) {
        byte[] pdf = BuildUpdatedPdf(previous, updateUsesTable);

        PdfReadDocument document = PdfReadDocument.Open(pdf);

        Assert.Equal("Updated", document.ExtractText().Trim());
        // The update replaced the page, so the version in the object stream must not return.
        Assert.Equal(300D, Assert.Single(document.Pages).ToDrawing().Width);
        Assert.Equal(previous == Previous.Lost, document.RepairReport.Diagnostics.Any(static item => item.Code == "broken-xref-chain"));
        if (previous == Previous.Lost) {
            Assert.Equal("broken-xref-chain", Assert.Throws<OfficeInvalidFileException>(() =>
                PdfReadDocument.Open(pdf, new PdfLoadOptions { ParsingMode = PdfParsingMode.Strict })).Code);
        }
    }

    [Fact]
    public void ProvenanceReadsRevisionsWhosePointersStopInTheWhiteSpaceBeforeTheirSection() {
        byte[] pdf = BuildUpdatedPdf(Previous.FewBytesEarly, updateUsesTable: true, firstPointer: -4);

        Assert.Single(PdfSyntax.GetHistoricalRevisionEnds(pdf, PdfReadDocument.Open(pdf), default));
        Assert.NotNull(PdfProvenance.Inspect(pdf));
    }

    [Fact]
    public void SectionWhoseStreamObjectALaterUpdateFreesStaysInTheChain() {
        byte[] pdf = BuildUpdatedPdf(Previous.Exact, updateUsesTable: true, freesFirstSection: true);

        PdfReadDocument document = PdfReadDocument.Open(pdf, new PdfLoadOptions { ParsingMode = PdfParsingMode.Strict });

        Assert.Equal("Updated", document.ExtractText().Trim());
        Assert.False(document.Objects.ContainsKey(7));
    }

    private static byte[] BuildUpdatedPdf(Previous previous, bool updateUsesTable, int firstPointer = 0, bool freesFirstSection = false) {
        var file = new MemoryStream();
        var offsets = new Dictionary<int, int>();
        void Write(string text) {
            byte[] bytes = Encoding.GetEncoding("ISO-8859-1").GetBytes(text);
            file.Write(bytes, 0, bytes.Length);
        }
        void Object(int number, string body) {
            offsets[number] = (int)file.Position;
            Write(number + " 0 obj\n" + body + "\nendobj\n");
        }
        string Stream(string entries, string data) => "<< " + entries + " /Length " + data.Length + " >>\nstream\n" + data + "\nendstream";
        string Row(int type, int field1, int field2) => new string(new[] { (char)type, (char)(field1 >> 8), (char)(field1 & 255), (char)field2 });

        Write("%PDF-1.7\n");
        Object(4, Stream("", "BT /F1 12 Tf 20 50 Td (Original) Tj ET"));
        string[] compressed = {
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 100] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"
        };
        int[] numbers = { 1, 2, 3, 5 };
        var header = new StringBuilder();
        var body = new StringBuilder();
        for (int index = 0; index < numbers.Length; index++) {
            header.Append(numbers[index]).Append(' ').Append(body.Length).Append(' ');
            body.Append(compressed[index]).Append('\n');
        }
        Object(6, Stream("/Type /ObjStm /N 4 /First " + header.Length, header.ToString() + body));
        Write("     \n");
        int firstXref = (int)file.Position;
        Object(7, Stream("/Type /XRef /Size 8 /W [1 2 1] /Root 1 0 R",
            Row(0, 0, 0) + Row(2, 6, 0) + Row(2, 6, 1) + Row(2, 6, 2) + Row(1, offsets[4], 0) + Row(2, 6, 3) + Row(1, offsets[6], 0) + Row(1, firstXref, 0)));
        Write("startxref\n" + (firstXref + firstPointer) + "\n%%EOF\n");

        Object(3, "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 100] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>");
        Object(4, Stream("", "BT /F1 12 Tf 20 50 Td (Updated) Tj ET"));
        int prev = previous == Previous.Exact ? firstXref : previous == Previous.FewBytesEarly ? firstXref - 4 : offsets[6] + 9;
        int xref = (int)file.Position;
        if (updateUsesTable) {
            Write("xref\n3 2\n" + offsets[3].ToString("D10", CultureInfo.InvariantCulture) + " 00000 n \n" +
                offsets[4].ToString("D10", CultureInfo.InvariantCulture) + " 00000 n \n" + (freesFirstSection ? "7 1\n0000000000 00001 f \n" : "") + "trailer\n<< /Size 9 /Root 1 0 R /Prev " + prev + " >>\n");
        } else {
            Object(8, Stream("/Type /XRef /Size 9 /W [1 2 1] /Index [3 2 8 1] /Root 1 0 R /Prev " + prev,
                Row(1, offsets[3], 0) + Row(1, offsets[4], 0) + Row(1, xref, 0)));
        }
        Write("startxref\n" + xref + "\n%%EOF\n");
        return file.ToArray();
    }
}

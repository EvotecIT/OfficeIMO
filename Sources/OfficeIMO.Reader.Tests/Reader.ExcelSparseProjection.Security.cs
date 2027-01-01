using System.Text;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Excel;
using Xunit;

namespace OfficeIMO.Reader.Tests;

public sealed class ReaderExcelSparseProjectionSecurityTests {
    [Fact]
    public void LegacySylkValueInADistantColumnIsReadWithoutTheBlankColumns() {
        byte[] source = Encoding.ASCII.GetBytes("ID;PTEST\nC;X1;Y1;K1\nC;X16384;Y101;K2\nE\n");
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddLegacySpreadsheetHandler().Build();

        ReaderTable[] tables = reader.ReadDocument(source, "sparse.slk").Tables.ToArray();

        Assert.All(tables, table => Assert.Equal(2, table.Columns.Count));
        Assert.Contains(tables, table => table.Rows.Any(row => row[1] == "2"));
    }

    [Fact]
    public void LegacySylkSmallSparseRangeStillProjectsItsValues() {
        byte[] source = Encoding.ASCII.GetBytes("ID;PTEST\nC;X1;Y1;K1\nC;X3;Y3;K2\nE\n");
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddLegacySpreadsheetHandler().Build();

        OfficeDocumentReadResult result = reader.ReadDocument(source, "small.slk");

        Assert.Contains(result.Tables, table => table.Rows.Any(row => row.Contains("2")));
    }
}

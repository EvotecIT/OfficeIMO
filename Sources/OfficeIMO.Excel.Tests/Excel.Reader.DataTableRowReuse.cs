using System.Data;
using System.Text;
using Xunit;

namespace OfficeIMO.Excel.Tests;

public partial class Excel {
    [Theory]
    [InlineData(8, false, false, false)]
    [InlineData(8, true, false, false)]
    [InlineData(65, false, false, false)]
    [InlineData(65, true, false, false)]
    [InlineData(8, false, true, false)]
    [InlineData(8, true, true, false)]
    [InlineData(65, false, true, false)]
    [InlineData(65, true, true, false)]
    [InlineData(8, false, false, true)]
    [InlineData(8, true, false, true)]
    [InlineData(65, false, false, true)]
    [InlineData(65, true, false, true)]
    [InlineData(8, false, true, true)]
    [InlineData(8, true, true, true)]
    [InlineData(65, false, true, true)]
    [InlineData(65, true, true, true)]
    public void Reader_DataTablePreservesSparseAndRepeatedRows(int width, bool utf16, bool inferTypes, bool startsLate) {
        string path = CreateCompactFastPathWorkbook();
        string lastColumn = width == 8 ? "I" : "BN";
        string encodingName = utf16 ? "utf-16" : "utf-8";
        const string rowThree = "<row r=\"3\"><c r=\"B3\"><v>30</v></c><c r=\"C3\" t=\"str\"><v>three</v></c><c r=\"D3\"><v>0</v></c></row>";
        const string rowSix = "<row r=\"6\"><c r=\"B6\"><v>60</v></c><c r=\"C6\" t=\"str\"><v>six</v></c></row>";
        string firstDataRows = startsLate ? rowSix + rowThree : rowThree + rowSix;
        string xml = $$"""
            <?xml version="1.0" encoding="{{encodingName}}"?>
            <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>
              <row r="2"><c r="B2" t="inlineStr"><is><t>Key</t></is></c></row>
              {{firstDataRows}}
              <row r="5"><c r="B5"><v>50</v></c><c r="{{lastColumn}}5"><v>500</v></c></row>
              <row r="3"><c r="B3"><v>31</v></c><c r="C3" t="inlineStr"><is/></c><c r="D3"><v>-0</v></c></row>
              <row r="8"><c r="B8"><v>80</v></c><c r="C8" t="str"><v>eight</v></c><c r="{{lastColumn}}8"><v>800</v></c></row>
              <row r="6"><c r="{{lastColumn}}6"><v>600</v></c></row>
              <row r="8"><c r="{{lastColumn}}8"/></row>
            </sheetData></worksheet>
            """;
        try {
            PackageEntries.Replace(path, "xl/worksheets/sheet1.xml", (utf16 ? Encoding.Unicode : Encoding.UTF8).GetBytes(xml));
            using var owner = ExcelDocumentReader.Open(path, new ExcelReaderOptions {
                NumericAsDecimal = false, InferDataTableColumnTypes = inferTypes
            });
            using var table = owner.GetSheet("Data").ReadRangeAsDataTable($"B2:{lastColumn}8", headersInFirstRow: true);

            Assert.Equal(width, table.Columns.Count);
            Assert.Equal("Key", table.Columns[0].ColumnName);
            Assert.Equal(inferTypes ? typeof(double) : typeof(object), table.Columns[0].DataType);
            Assert.Equal(6, table.Rows.Count);
            Assert.Equal(31d, table.Rows[0][0]);
            Assert.Equal(string.Empty, table.Rows[0][1]);
            Assert.Equal(0d, table.Rows[0][2]);
#if NET8_0_OR_GREATER
            // Object columns preserve the decoded value's bits. DataTable's typed
            // double storage normalizes signed zero, independently of this reader.
            if (!inferTypes) Assert.Equal(long.MinValue, BitConverter.DoubleToInt64Bits((double)table.Rows[0][2]));
#endif
            foreach (int row in new[] { 1, 4 }) {
                for (int column = 0; column < width; column++) Assert.True(table.Rows[row].IsNull(column));
            }
            Assert.Equal(50d, table.Rows[2][0]);
            Assert.Equal(500d, table.Rows[2][width - 1]);
            Assert.Equal(60d, table.Rows[3][0]);
            Assert.Equal("six", table.Rows[3][1]);
            Assert.Equal(600d, table.Rows[3][width - 1]);
            Assert.Equal(80d, table.Rows[5][0]);
            Assert.Equal("eight", table.Rows[5][1]);
            Assert.True(table.Rows[5].IsNull(width - 1));
            foreach (DataRow row in table.Rows) Assert.Equal(DataRowState.Added, row.RowState);
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(2)]
    [InlineData(3)]
    public void Reader_DataTableKeepsEarlierValuesWhenALaterRowChangesTheColumnType(int negativeZeroRow) {
        const int count = 600;
        string path = CreateCompactFastPathWorkbook();
        var xml = new StringBuilder("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">")
            // The declared dimension is larger than the cells, as some producers leave it.
            .Append("<dimension ref=\"A1:D700\"/><sheetData>")
            .Append("<row r=\"1\"><c r=\"A1\" t=\"str\"><v>Mixed</v></c><c r=\"B1\" t=\"str\"><v>Number</v></c></row>");
        for (int row = 2; row <= count + 1; row++) {
            string mixed = row == 500 ? "<c r=\"A500\" t=\"str\"><v>late</v></c>" : $"<c r=\"A{row}\"><v>{(row == negativeZeroRow ? "-0" : row.ToString())}</v></c>";
            xml.Append($"<row r=\"{row}\">{mixed}<c r=\"B{row}\"><v>{row}</v></c></row>");
        }
        xml.Append("</sheetData></worksheet>");
        try {
            PackageEntries.Replace(path, "xl/worksheets/sheet1.xml", Encoding.UTF8.GetBytes(xml.ToString()));
            using ExcelDocument document = ExcelDocument.Load(path, new ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            using DataTable table = document.Sheets[0].ToDataTable();

            Assert.Equal(new[] { "Mixed", "Number" }, table.Columns.Cast<DataColumn>().Select(column => column.ColumnName));
            Assert.Equal(new[] { typeof(object), typeof(double) }, table.Columns.Cast<DataColumn>().Select(column => column.DataType));
            Assert.Equal(count, table.Rows.Count);
            Assert.Equal(BitConverter.DoubleToInt64Bits(-0d), BitConverter.DoubleToInt64Bits((double)table.Rows[negativeZeroRow - 2][0]));
            for (int row = 0; row < count; row++) {
                int number = row + 2;
                Assert.Equal(number == 500 ? "late" : number == negativeZeroRow ? -0d : (object)(double)number, table.Rows[row][0]);
                Assert.Equal((double)number, table.Rows[row][1]);
            }
        } finally {
            File.Delete(path);
        }
    }

    /// <summary>Worksheets over 1 MB arrive in batches while the rest of the part is still being checked.</summary>
    [Theory]
    [InlineData("plain")]
    [InlineData("cell below the dimension")]
    [InlineData("cell right of the dimension")]
    [InlineData("oversized dimension")]
    [InlineData("shared formula")]
    [InlineData("comment")]
    [InlineData("late text")]
    [InlineData("damaged")]
    public void Reader_DataTableReadsLargeWorksheetsLikeSmallOnes(string shape) {
        const int rows = 24_000;
        string path = CreateCompactFastPathWorkbook();
        string dimension = shape == "oversized dimension" ? "A1:C200000" : $"A1:C{rows}";
        var xml = new StringBuilder("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">")
            .Append($"<dimension ref=\"{dimension}\"/><sheetData>")
            .Append("<row r=\"1\"><c r=\"A1\" t=\"str\"><v>A</v></c><c r=\"B1\" t=\"str\"><v>B</v></c><c r=\"C1\" t=\"str\"><v>C</v></c></row>");
        for (int row = 2; row <= rows; row++) {
            if (row == 9_000) continue;
            string last = row != 20_000 ? $"<v>{row}.5</v></c>" : shape switch {
                "shared formula" => $"<f t=\"shared\" ref=\"C{row}:C{row}\" si=\"0\">A{row}</f><v>{row}.5</v></c>",
                "damaged" => $"<v>{row}.5</w></c>",
                "comment" => $"<v>{row}<!-- note -->.5</v></c>",
                _ => $"<v>{row}.5</v></c>"
            };
            string first = shape == "late text" && row == 20_000 ? $"<c r=\"A{row}\" t=\"str\"><v>late</v></c>" : $"<c r=\"A{row}\"><v>{row}</v></c>";
            xml.Append($"<row r=\"{row}\">{first}<c r=\"B{row}\"><v>{row * 2}</v></c><c r=\"C{row}\">{last}");
            if (shape == "cell right of the dimension" && row == 20_000) xml.Append($"<c r=\"D{row}\"><v>7</v></c>");
            xml.Append("</row>");
        }
        if (shape == "cell below the dimension") xml.Append($"<row r=\"{rows + 1}\"><c r=\"A{rows + 1}\"><v>7</v></c></row>");
        xml.Append("</sheetData></worksheet>");
        try {
            PackageEntries.Replace(path, "xl/worksheets/sheet1.xml", Encoding.UTF8.GetBytes(xml.ToString()));
            using ExcelDocument document = ExcelDocument.Load(path, new ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            if (shape == "damaged") {
                Assert.Throws<System.Xml.XmlException>(() => document.Sheets[0].ToDataTable());
                Assert.Throws<System.Xml.XmlException>(() => document.Sheets[0].EnumerateCells().Count());
                return;
            }
            using DataTable table = document.Sheets[0].ToDataTable();

            Assert.Equal(shape == "cell below the dimension" ? rows : rows - 1, table.Rows.Count);
            Assert.Equal(shape == "cell right of the dimension" ? 4 : 3, table.Columns.Count);
            Assert.Equal(shape == "late text" ? typeof(object) : typeof(double), table.Columns[0].DataType);
            Assert.Equal(shape == "late text" ? "late" : 20_000d, table.Rows[19_998][0]);
            Assert.All(table.Rows[8_998].ItemArray, value => Assert.Equal(DBNull.Value, value));
            for (int row = 2; row <= rows; row++) {
                if (row == 9_000) continue;
                Assert.Equal(row * 2d, table.Rows[row - 2][1]);
                Assert.Equal(row + 0.5, table.Rows[row - 2][2]);
            }
            if (shape == "cell right of the dimension") Assert.Equal(7d, table.Rows[19_998][3]);
            if (shape == "cell below the dimension") Assert.Equal(7d, table.Rows[rows - 1][0]);
            var cells = document.Sheets[0].EnumerateCells().Where(cell => cell.Row > 1).ToList();
            Assert.Equal(table.Rows.Cast<DataRow>().Sum(row => row.ItemArray.Count(value => value != DBNull.Value)), cells.Count);
            Assert.All(cells, cell => Assert.Equal(cell.Value, table.Rows[cell.Row - 2][cell.Column - 1]));
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void Reader_SinglePassCellsOutsideTheDimensionAreReturnedOnce() {
        const int rows = 24_000;
        string path = CreateCompactFastPathWorkbook();
        var xml = new StringBuilder("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">")
            .Append($"<dimension ref=\"A1:A{rows}\"/><sheetData>");
        for (int row = 1; row <= rows; row++) {
            string outside = row == 20_000 ? $"<c r=\"B{row}\"><v>7</v></c>" : "";
            xml.Append($"<row r=\"{row}\"><c r=\"A{row}\"><v>{row}.125</v></c>{outside}</row>");
        }
        xml.Append("</sheetData></worksheet>");
        try {
            PackageEntries.Replace(path, "xl/worksheets/sheet1.xml", Encoding.UTF8.GetBytes(xml.ToString()));
            using ExcelDocument document = ExcelDocument.Load(path, new ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            var cells = document.Sheets[0].EnumerateCells(new ExcelReaderOptions { EnableSinglePassReading = true }).ToList();

            Assert.Equal(rows + 1, cells.Count);
            Assert.Equal(rows + 1, cells.Select(cell => (cell.Row, cell.Column)).Distinct().Count());
            Assert.Equal(7d, Assert.Single(cells, cell => cell.Column == 2).Value);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void Reader_DataTableRangeIgnoresDamageInOtherColumns() {
        const int rows = 5_000;
        string path = CreateCompactFastPathWorkbook();
        var xml = new StringBuilder("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">")
            .Append($"<dimension ref=\"A1:B{rows}\"/><sheetData>");
        for (int row = 1; row <= rows; row++) {
            string style = row == 4_500 ? " s=\"9999\"" : "";
            xml.Append($"<row r=\"{row}\"><c r=\"A{row}\"><v>{row}</v></c><c r=\"B{row}\"{style}><v>1</v></c></row>");
        }
        xml.Append("</sheetData></worksheet>");
        try {
            PackageEntries.Replace(path, "xl/worksheets/sheet1.xml", Encoding.UTF8.GetBytes(xml.ToString()));
            using ExcelDocument document = ExcelDocument.Load(path, new ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });
            using DataTable table = document.Sheets[0].ToDataTable($"A1:A{rows}", headersInFirstRow: false);

            Assert.Equal(Enumerable.Range(1, rows).Select(row => (object)(double)row), table.Rows.Cast<DataRow>().Select(row => row[0]));
        } finally {
            File.Delete(path);
        }
    }
}

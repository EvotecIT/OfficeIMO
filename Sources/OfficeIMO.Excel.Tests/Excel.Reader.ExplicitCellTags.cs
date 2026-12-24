using System.Data.Common;
using System.Globalization;
using System.Text;
using Xunit;

namespace OfficeIMO.Excel.Tests;

public partial class Excel {
    /// <summary>Cell tags that change style, type, attribute order or presence between rows keep their own meaning.</summary>
    [Fact]
    public void OpenReader_ReadsExplicitCellTagsThatChangeBetweenRows() {
        const int rowCount = 600;
        var rows = new StringBuilder();
        for (int row = 1; row <= rowCount; row++) {
            string r = row.ToString(CultureInfo.InvariantCulture);
            rows.Append("<row r=\"").Append(r).Append("\"><c r=\"A").Append(r).Append("\"><v>").Append(r).Append("</v></c>");
            // Style 1 is a date.
            rows.Append("<c r=\"B").Append(r).Append(row / 7 % 2 == 0 ? "\" s=\"0\"><v>" : "\" s=\"1\"><v>").Append(40000 + row).Append("</v></c>");
            if (row % 5 != 0) {
                rows.Append("<c r=\"C").Append(r).Append((row / 3 % 4) switch {
                    0 => "\" t=\"str\"><v>7</v></c>",
                    1 => "\"><v>7</v></c>",
                    2 => "\" t=\"b\"><v>1</v></c>",
                    _ => "\"/>"
                });
            }
            rows.Append(row % 2 == 0 ? "<c s=\"1\" r=\"D" + r + "\">" : "<c r=\"D" + r + "\" s=\"1\">").Append("<v>").Append(row + 100).Append(".5</v></c></row>");
        }
        string path = CreateWindowedIndexWorkbook(WindowedIndexWorksheet(rows.ToString(), "A1:D" + rowCount));
        try {
            using DbDataReader reader = ExcelDocument.OpenReader(path, new ExcelReaderOptions { HasHeaderRow = false });
            for (int row = 1; row <= rowCount; row++) {
                Assert.True(reader.Read());
                Assert.Equal(row, reader.GetInt32(0));
                Assert.Equal(row / 7 % 2 == 0 ? (object)(40000d + row) : ExcelDateSystemConverter.FromSerial(40000 + row, ExcelDateSystem.NineteenHundred), reader.GetValue(1));
                object? third = row % 5 == 0 ? DBNull.Value : (row / 3 % 4) switch { 0 => "7", 1 => 7d, 2 => true, _ => DBNull.Value };
                Assert.Equal(third, reader.GetValue(2));
                Assert.Equal(ExcelDateSystemConverter.FromSerial(row + 100.5, ExcelDateSystem.NineteenHundred), reader.GetDateTime(3));
            }
            Assert.False(reader.Read());
        } finally {
            File.Delete(path);
        }
    }
}

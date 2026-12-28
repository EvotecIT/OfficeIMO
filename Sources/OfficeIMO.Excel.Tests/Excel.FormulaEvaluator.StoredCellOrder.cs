using System.IO.Compression;
using System.Text;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    // A worksheet's rows and cells can come with gaps, out of order or twice; the first cell at a position counts.
    [Theory]
    [InlineData("<row r=\"5\"><c r=\"A5\"><v>4</v></c><c r=\"D5\"><v>6</v></c></row><row r=\"9\"/>", "12", "6")]
    [InlineData("<row r=\"9\"><c r=\"A9\"><v>3</v></c></row><row r=\"5\"><c r=\"A5\"><v>4</v></c><c r=\"D5\"><v>6</v></c></row>", "15", "6")]
    [InlineData("<row r=\"5\"><c r=\"D5\"><v>6</v></c><c r=\"A5\"><v>4</v></c><c r=\"B5\"><v>8</v></c></row>", "20", "6")]
    [InlineData("<row r=\"5\"><c r=\"D5\"><v>6</v></c><c r=\"D5\"><v>60</v></c></row><row r=\"6\"><c r=\"A6\"><v>1</v></c></row>", "9", "6")]
    [InlineData("<row r=\"5\"><c r=\"D5\"><v>6</v></c></row><row r=\"5\"><c r=\"A5\"><v>4</v></c><c r=\"D5\"><v>60</v></c></row>", "12", "6")]
    public void FormulaEvaluator_FindsStoredCellsInAnyOrder(string rows, string sum, string single) {
        string path = Path.Combine(_directoryWithFiles, "StoredCellOrder.xlsx");
        using (var document = ExcelDocument.Create()) {
            document.AddSheet("Data").Cell(1, 1).Value(1);
            document.Save(path);
        }
        using (ZipArchive package = ZipFile.Open(path, ZipArchiveMode.Update)) {
            string name = package.Entries.Single(entry => entry.FullName.StartsWith("xl/worksheets/", StringComparison.Ordinal)
                && entry.FullName.EndsWith(".xml", StringComparison.Ordinal)).FullName;
            package.GetEntry(name)!.Delete();
            using var writer = new StreamWriter(package.CreateEntry(name).Open(), new UTF8Encoding(false));
            writer.Write("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData><row r=\"1\">"
                + "<c r=\"A1\"><v>2</v></c><c r=\"H1\"><f>SUM(A1:G20)</f></c><c r=\"I1\"><f>D5</f><v>0</v></c></row>" + rows + "</sheetData></worksheet>");
        }

        using var loaded = ExcelDocument.Load(path);
        ExcelSheet sheet = loaded["Data"];
        Assert.Equal(2, loaded.Calculate());
        Assert.True(sheet.TryGetCachedFormulaValue(1, 8, out string? result));
        Assert.Equal(sum, result);
        Assert.True(sheet.TryGetCachedFormulaValue(1, 9, out result));
        Assert.Equal(single, result);

        // Cells written between and after the stored ones count from the next pass on.
        sheet.Cell(3, 2).Value(100);
        sheet.Cell(20, 7).Value(1000);
        loaded.Calculate();
        Assert.True(sheet.TryGetCachedFormulaValue(1, 8, out result));
        Assert.Equal((int.Parse(sum, System.Globalization.CultureInfo.InvariantCulture) + 1100).ToString(System.Globalization.CultureInfo.InvariantCulture), result);
    }
}

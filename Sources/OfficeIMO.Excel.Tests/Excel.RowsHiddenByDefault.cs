using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelRowsHiddenByDefaultTests {
    [Fact]
    public void A_range_image_shows_a_row_written_after_opening_a_sheet_that_hides_rows_by_default() {
        using var file = new MemoryStream();
        using (ExcelDocument created = ExcelDocument.Create()) {
            ExcelSheet rows = created.AddSheet("Rows");
            rows.Cell(1, 1).Value("Stored");
            rows.DefaultRowHeight(OfficeLength.Points(15), hidden: true);
            created.Save(file);
        }
        file.Position = 0;
        using ExcelDocument document = ExcelDocument.Load(file);
        ExcelSheet sheet = document.Sheets[0];
        sheet.Cell(5, 1).Value("Written");

        string image = Encoding.UTF8.GetString(sheet.Range("A1:B9").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);

        Assert.Contains("Stored", image);
        Assert.Contains("Written", image);
        // The rows between them have no cells, so they stay hidden.
        Assert.Equal(new[] { 1, 5 }, sheet.GetRowDefinitions().Where(row => !row.Hidden).Select(row => row.Index));
    }
}

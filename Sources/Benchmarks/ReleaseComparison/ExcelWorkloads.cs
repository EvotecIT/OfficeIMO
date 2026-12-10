using System.Globalization;
using OfficeIMO.Excel;

namespace OfficeIMO.ReleaseComparison;

/// <summary>Excel workloads at 100,000 rows. The XLBench and editable-scale runners cover the narrower Excel lanes.</summary>
internal static class ExcelWorkloads {
    internal static byte[] Write100k() => Write(Content.ExcelRows);

    internal static byte[] Write(int rows) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        string[] header = { "Id", "Name", "Region", "Amount", "Quantity", "Date", "Active", "Note" };
        for (int column = 0; column < header.Length; column++) Set(sheet, 1, column + 1, header[column]);
        var start = new DateTime(2026, 1, 1);
        for (int row = 0; row < rows; row++) {
            int r = row + 2;
            Set(sheet, r, 1, row);
            Set(sheet, r, 2, "Customer " + row.ToString(CultureInfo.InvariantCulture));
            Set(sheet, r, 3, (row % 4) switch { 0 => "North", 1 => "South", 2 => "East", _ => "West" });
            Set(sheet, r, 4, row * 1.25);
            Set(sheet, r, 5, row % 50);
            Set(sheet, r, 6, start.AddDays(row % 365));
            Set(sheet, r, 7, row % 2 == 0);
            Set(sheet, r, 8, row % 10 == 0 ? "Contoso priority account" : "Standard");
        }
        using var output = new MemoryStream();
        document.Save(output);
        return output.ToArray();
    }

    internal static long ReadAll() {
        using ExcelDocument document = ExcelDocument.Load(Fixtures.Excel100k);
        long checksum = 0;
        int cells = 0;
        foreach (var cell in document.Sheets[0].EnumerateCells()) {
            checksum += (cell.Value?.ToString() ?? string.Empty).Length;
            cells++;
        }
        return checksum * 10_000_000L + cells;
    }

    internal static byte[] OpenEditSave() {
        using ExcelDocument document = ExcelDocument.Load(Fixtures.Excel100k);
        ExcelSheet sheet = document.Sheets[0];
        for (int row = 2; row < 2 + 1_000; row++) Set(sheet, row, 4, row * 2.5);
        Set(sheet, Content.ExcelRows + 2, 1, "Total");
        using var output = new MemoryStream();
        document.Save(output);
        return output.ToArray();
    }

    internal static long ReadBack(byte[] workbook) {
        using ExcelDocument document = ExcelDocument.Load(new MemoryStream(workbook, writable: false));
        long checksum = 0;
        int cells = 0;
        foreach (var cell in document.Sheets[0].EnumerateCells()) {
            checksum += (cell.Value?.ToString() ?? string.Empty).Length;
            cells++;
        }
        return checksum * 10_000_000L + cells;
    }

    // 3.6.2 sets cells with SetValue; 4.0 with Value. Typed overloads keep both free of boxing.
#if OFFICEIMO_RELEASE
    private static void Set(ExcelSheet sheet, int row, int column, string value) => sheet.Cell(row, column).SetValue(value);
    private static void Set(ExcelSheet sheet, int row, int column, int value) => sheet.Cell(row, column).SetValue(value);
    private static void Set(ExcelSheet sheet, int row, int column, double value) => sheet.Cell(row, column).SetValue(value);
    private static void Set(ExcelSheet sheet, int row, int column, DateTime value) => sheet.Cell(row, column).SetValue(value);
    private static void Set(ExcelSheet sheet, int row, int column, bool value) => sheet.Cell(row, column).SetValue(value);
#else
    private static void Set(ExcelSheet sheet, int row, int column, string value) => sheet.Cell(row, column).Value(value);
    private static void Set(ExcelSheet sheet, int row, int column, int value) => sheet.Cell(row, column).Value(value);
    private static void Set(ExcelSheet sheet, int row, int column, double value) => sheet.Cell(row, column).Value(value);
    private static void Set(ExcelSheet sheet, int row, int column, DateTime value) => sheet.Cell(row, column).Value(value);
    private static void Set(ExcelSheet sheet, int row, int column, bool value) => sheet.Cell(row, column).Value(value);
#endif
}

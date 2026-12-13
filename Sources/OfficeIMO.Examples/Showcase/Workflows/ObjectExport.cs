using OfficeIMO.Excel;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Exports typed application records as a filterable Excel table.</summary>
internal static class ObjectExport {
    private sealed record Asset(string Tag, string Category, string Team, DateTime Purchased, decimal Cost, string Status);

    internal static void Create(string folder) {
        Asset[] assets = [
            new("NW-1042", "Laptop", "Delivery", new DateTime(2026, 1, 12), 1240, "In use"),
            new("NW-1043", "Monitor", "Support", new DateTime(2026, 1, 12), 320, "In use"),
            new("NW-1044", "Dock", "Engineering", new DateTime(2026, 2, 3), 185, "In stock"),
            new("NW-1045", "Laptop", "Operations", new DateTime(2026, 2, 17), 1390, "In use"),
            new("NW-1046", "Tablet", "Delivery", new DateTime(2026, 3, 2), 680, "In repair"),
            new("NW-1047", "Laptop", "Support", new DateTime(2026, 3, 9), 1240, "In use"),
            new("NW-1048", "Monitor", "Operations", new DateTime(2026, 3, 23), 320, "In stock"),
            new("NW-1049", "Phone", "Delivery", new DateTime(2026, 4, 6), 540, "In use"),
            new("NW-1050", "Dock", "Support", new DateTime(2026, 4, 6), 185, "In use"),
            new("NW-1051", "Laptop", "Engineering", new DateTime(2026, 4, 20), 1590, "In stock")
        ];

        using ExcelDocument document = ExcelDocument.Create(
            Path.Combine(folder, "example.xlsx"), new ExcelCreateOptions { Theme = OfficeTheme.Modern });
        ExcelSheet sheet = document.AddSheet("Assets");
        sheet.AddTable(assets, [
            ("Asset tag", asset => asset.Tag),
            ("Category", asset => asset.Category),
            ("Assigned team", asset => asset.Team),
            ("Purchased", asset => asset.Purchased),
            ("Cost", asset => asset.Cost),
            ("Status", asset => asset.Status)
        ], new ExcelTableOptions { Name = "Assets", Style = ExcelTableStyle.TableStyleMedium2 });
        sheet.Range("D2:D11").NumberFormat("d mmm yyyy");
        sheet.Range("E2:E11").NumberFormat("#,##0.00");
        for (int column = 1; column <= 6; column++) sheet.ColumnWidth(column, ExcelColumnWidth.Characters(17));
        sheet.View.Freeze(topRows: 1);

        sheet.Range("A1:F11").ToImage()
            .Save(Path.Combine(folder, "preview.png"), OfficeFileConflictPolicy.Replace);
        document.Save();
    }
}

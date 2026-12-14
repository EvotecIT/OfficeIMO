using System.Data;
using OfficeIMO.Access;
using OfficeIMO.Csv;
using OfficeIMO.Excel;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Imports a CSV file into an Access table with typed columns and a primary key.</summary>
internal static class ProductImport {
    internal static void Create(string folder) {
        string source = Path.Combine(folder, "products.csv");
        File.WriteAllText(source, """
            Sku,Name,Price,Stock,Checked,Active
            1001,Notebook A5,3.20,240,2026-10-02,true
            1002,Gel pen blue,1.15,900,2026-10-02,true
            1003,Desk lamp,34.90,18,2026-09-28,true
            1004,Paper tray,12.50,0,2026-09-28,false
            1005,Monitor arm,79.00,12,2026-10-05,true
            """);

        using (AccessDocument database = AccessDocument.Create(new AccessCreateOptions { DatabaseTitle = "Products" })) {
            AccessTable products = database.Tables.Add("Products");
            products.Columns.Add("Sku", AccessDataType.Int32);
            products.Columns.Add("Name", AccessDataType.ShortText, maxLength: 80);
            products.Columns.Add("Price", AccessDataType.Currency);
            products.Columns.Add("Stock", AccessDataType.Int32);
            products.Columns.Add("Checked", AccessDataType.DateTime);
            products.Columns.Add("Active", AccessDataType.Boolean);
            products.Indexes.AddPrimaryKey("PK_Products", "Sku");

            foreach (CsvRow row in CsvDocument.Load(source).AsEnumerable()) {
                products.AppendRow(new AccessRowValues {
                    ["Sku"] = row.Get<int>("Sku"),
                    ["Name"] = row.Get<string>("Name"),
                    ["Price"] = row.Get<decimal>("Price"),
                    ["Stock"] = row.Get<int>("Stock"),
                    ["Checked"] = row.Get<DateTime>("Checked"),
                    ["Active"] = row.Get<bool>("Active")
                });
            }
            database.Save(Path.Combine(folder, "example.accdb"));
        }

        // Read the saved table back and list it in Excel, where the column types are still in place.
        using AccessDocument saved = AccessDocument.Load(Path.Combine(folder, "example.accdb"));
        using var rows = new DataTable("Products");
        using (AccessDataReader reader = saved.Tables["Products"].OpenDataReader()) rows.Load(reader);

        using ExcelDocument workbook = ExcelDocument.Create();
        ExcelSheet sheet = workbook.AddSheet("Products");
        sheet.AddTable(rows);
        sheet.Range("C2:C6").NumberFormat("#,##0.00");
        sheet.Range("E2:E6").NumberFormat("yyyy-mm-dd");
        sheet.AutoFitColumns();
        workbook.Save(Path.Combine(folder, "products.xlsx"));
    }
}

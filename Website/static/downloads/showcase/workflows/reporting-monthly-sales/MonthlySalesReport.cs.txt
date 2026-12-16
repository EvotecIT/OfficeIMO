using System.Data;
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Examples.Showcase.Workflows;

/// <summary>Fills an existing RDL report with application rows and saves it as PDF and Excel.</summary>
internal static class MonthlySalesReport {
    internal static void Create(string folder) {
        // The rows can come from any query or service. Column names match the fields of the report.
        var sales = new DataTable("Sales");
        sales.Columns.Add("Region", typeof(string));
        sales.Columns.Add("Product", typeof(string));
        sales.Columns.Add("Units", typeof(int));
        sales.Columns.Add("Revenue", typeof(int));
        sales.Rows.Add("North", "Docking station", 42, 6258);
        sales.Rows.Add("North", "Monitor 27 inch", 31, 8339);
        sales.Rows.Add("North", "Headset", 96, 5664);
        sales.Rows.Add("South", "Docking station", 28, 4172);
        sales.Rows.Add("South", "Monitor 27 inch", 45, 12105);
        sales.Rows.Add("South", "Headset", 61, 3599);
        sales.Rows.Add("West", "Docking station", 17, 2533);
        sales.Rows.Add("West", "Monitor 27 inch", 22, 5918);
        sales.Rows.Add("West", "Headset", 54, 3186);

        // The report definition stays as it is. The rows and the month come from the application.
        ReportDocument report = RdlReport.Load(Path.Combine(AppContext.BaseDirectory, "Assets", "monthly-sales.rdl"));
        foreach (ReportParameter parameter in report.Parameters)
            Console.WriteLine($"{parameter.Name}: {parameter.ValueType.Name}");

        var data = new ReportData(sales);
        data.Parameters.Set("Month", "October 2026");

        ReportDocument filled = report.WithData(data);
        filled.SaveAsPdf(Path.Combine(folder, "preview.pdf"));
        filled.SaveAsExcel(Path.Combine(folder, "report.xlsx"));
    }
}

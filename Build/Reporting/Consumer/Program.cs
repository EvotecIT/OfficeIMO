using System;
using System.IO;
using System.Globalization;
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Csv;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;
using OfficeIMO.Reporting.Rtf;
using OfficeIMO.Reporting.Word;

if (args.Length == 3 && args[0] == "--scenarios") {
    ReferenceScenarios.Render(args[1], args[2]);
    return;
}

if (args.Length is < 1 or > 2) throw new ArgumentException("Expected output folder and optional saved order summary RPT.");
string output = Directory.CreateDirectory(args[0]).FullName;
string sales = Path.Combine(output, "RegionalSales");
string fixture = Path.Combine(AppContext.BaseDirectory, "RegionalSales.rdlc");
var definition = RdlReport.Load(fixture);
using var rows = definition.CreateDataTable("Sales", new[] {
    new { Region = "North", Amount = 10m },
    new { Region = "South", Amount = 7.5m },
    new { Region = "North", Amount = 27.5m }
});
var options = new ReportRunOptions { Culture = CultureInfo.GetCultureInfo("en-US") };
options.SetData("Sales", rows);
var plan = definition.Compile(ReportOutputs.Pdf | ReportOutputs.TabularXlsx | ReportOutputs.Csv |
    ReportOutputs.FixedHtml | ReportOutputs.Docx | ReportOutputs.Rtf | ReportOutputs.LayoutXlsx);
var result = plan.Prepare(options).Run();
if (result.PageCount != 1) throw new InvalidDataException("Expected one regional sales page.");
result.SaveAsPdf(sales + ".pdf");
result.SaveAsTabularXlsx(sales + ".xlsx");
result.SaveAsLayoutXlsx(sales + ".layout.xlsx");
result.SaveAsCsv("Sales", sales + ".csv");
result.SaveAsFixedHtml(sales + ".html");
result.SaveAsDocx(sales + ".docx");
result.SaveAsRtf(sales + ".rtf");
Console.WriteLine("RegionalSales: " + definition.Profile);

if (args.Length == 2) {
    string? encoded = Environment.GetEnvironmentVariable("REPORTING_TEST_KEY");
    var read = new CrystalReportOptions { FormatKey = encoded == null ? null : Convert.FromBase64String(encoded) };
    var entry = ReportEstate.Inspect(args[1], CrystalReportImport.CreateEstateFormat(read));
    if (entry.DeclaredSavedRows != 3) throw new InvalidDataException(entry.Finding?.Code ?? "Expected three orders.");
    var parameters = CrystalReportImport.ReadParameters(args[1], read);
    var formulas = CrystalReportImport.ReadFormulas(args[1], read);
    var orders = CrystalReportImport.Load(args[1], read, useSavedData: true);
    if (parameters.Count != orders.Parameters.Count || formulas.Count == 0) throw new InvalidDataException("Unexpected order declarations.");
    var snapshot = CrystalReportImport.ExtractSavedRecords(args[1], read);
    using var storedRows = snapshot.CopyData("SavedRecords");
    if (storedRows.Rows.Count != 3) throw new InvalidDataException("Expected three stored orders.");
    snapshot.SaveAsTabularXlsx(Path.Combine(output, "StoredOrders.xlsx"));
    var orderResult = orders.Compile(ReportOutputs.Pdf | ReportOutputs.TabularXlsx).Prepare(new ReportRunOptions()).Run();
    if (orderResult.PageCount != 1) throw new InvalidDataException("Expected one order page.");
    orderResult.SaveAsPdf(Path.Combine(output, "Orders.pdf"));
    orderResult.SaveAsTabularXlsx(Path.Combine(output, "Orders.xlsx"));
    var pushed = CrystalReportImport.Load(args[1], read);
    using var applicationRows = pushed.CreateDataTable("Records");
    for (int i = 1; i <= 60; i++) applicationRows.Rows.Add($"APP-{i:D3}", "Application customer", 10d);
    var bindings = new ReportRunOptions();
    bindings.SetData("Records", applicationRows);
    var batch = pushed.Compile(ReportOutputs.Pdf | ReportOutputs.TabularXlsx).Prepare(bindings).Run();
    if (batch.PageCount < 2) throw new InvalidDataException("Expected a second page of application orders.");
    batch.SaveAsPdf(Path.Combine(output, "Pushed.pdf"));
    batch.SaveAsTabularXlsx(Path.Combine(output, "Pushed.xlsx"));
    Console.WriteLine("Orders: " + orders.Profile);
}

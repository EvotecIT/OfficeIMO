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
var culture = CultureInfo.GetCultureInfo("en-US");
var report = definition.WithData(new ReportData(rows));
var pdf = report.SaveAsPdf(sales + ".pdf", options: new ReportPdfExportOptions { Culture = culture });
if (pdf.ItemsWritten != 1) throw new InvalidDataException("Expected one regional sales page.");
report.SaveAsExcel(sales + ".xlsx", options: new ReportExcelExportOptions { Culture = culture });
report.SaveAsExcel(sales + ".layout.xlsx", options: new ReportExcelExportOptions { Culture = culture, Layout = ReportExcelLayout.Pages });
report.SaveAsCsv(sales + ".csv", options: new ReportCsvExportOptions { Culture = culture });
report.SaveAsHtml(sales + ".html", options: new ReportHtmlExportOptions { Culture = culture });
report.SaveAsWord(sales + ".docx", options: new ReportWordExportOptions { Culture = culture });
report.SaveAsRtf(sales + ".rtf", options: new ReportRtfExportOptions { Culture = culture });
Console.WriteLine("RegionalSales: " + definition.Profile);

if (args.Length == 2) {
    string? encoded = Environment.GetEnvironmentVariable("REPORTING_TEST_KEY");
    var read = new CrystalReportLoadOptions { FormatKey = encoded == null ? null : Convert.FromBase64String(encoded) };
    var entry = ReportInventory.Inspect(args[1], CrystalReport.CreateFormat(read));
    if (entry.DeclaredSavedRows != 3) throw new InvalidDataException(entry.Finding?.Code ?? "Expected three orders.");
    var parameters = CrystalReport.ReadParameters(args[1], read);
    var formulas = CrystalReport.ReadFormulas(args[1], read);
    var savedData = new CrystalReportLoadOptions { FormatKey = read.FormatKey, UseSavedData = true };
    var orders = CrystalReport.Load(args[1], savedData);
    if (parameters.Count != orders.Parameters.Count || formulas.Count == 0) throw new InvalidDataException("Unexpected order declarations.");
    using var storedRows = CrystalReport.ReadSavedRecords(args[1], read);
    if (storedRows.Rows.Count != 3) throw new InvalidDataException("Expected three stored orders.");
    if (orders.CountPages() != 1) throw new InvalidDataException("Expected one order page.");
    orders.SaveAsPdf(Path.Combine(output, "Orders.pdf"));
    orders.SaveAsExcel(Path.Combine(output, "Orders.xlsx"));
    var pushed = CrystalReport.Load(args[1], read);
    using var applicationRows = pushed.CreateDataTable("Records");
    for (int i = 1; i <= 60; i++) applicationRows.Rows.Add($"APP-{i:D3}", "Application customer", 10d);
    var batch = pushed.WithData(new ReportData(applicationRows));
    if (batch.CountPages() < 2) throw new InvalidDataException("Expected a second page of application orders.");
    batch.SaveAsPdf(Path.Combine(output, "Pushed.pdf"));
    batch.SaveAsExcel(Path.Combine(output, "Pushed.xlsx"));
    Console.WriteLine("Orders: " + orders.Profile);
}

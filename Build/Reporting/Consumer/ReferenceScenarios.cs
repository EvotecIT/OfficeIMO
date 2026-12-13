using System;
using System.Data;
using System.Globalization;
using System.IO;
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;
using OfficeIMO.Reporting.Word;

internal static class ReferenceScenarios {
    internal static void Render(string suite, string destination) {
        int count = 0;
        foreach (var path in Directory.EnumerateDirectories(suite)) {
            var definition = Path.Combine(path, "Report.rdlc");
            if (!File.Exists(definition)) continue;
            var output = Directory.CreateDirectory(Path.Combine(destination, Path.GetFileName(path))).FullName;
            var report = RdlReport.Load(definition);
            using var sales = new DataTable("Sales");
            sales.Columns.Add("Region", typeof(string));
            sales.Columns.Add("Amount", typeof(decimal));
            foreach (var line in File.ReadLines(Path.Combine(path, "sales.txt"))) {
                string[] fields = line.Split(',');
                sales.Rows.Add(fields[0], fields[1].Length == 0 ? DBNull.Value : decimal.Parse(fields[1], CultureInfo.InvariantCulture));
            }
            var culture = CultureInfo.GetCultureInfo("en-US");
            var bound = report.WithData(new ReportData(sales));
            bound.SaveAsPdf(Path.Combine(output, "Report.pdf"), options: new ReportPdfExportOptions { Culture = culture });
            bound.SaveAsExcel(Path.Combine(output, "Report.xlsx"),
                options: new ReportExcelExportOptions { Culture = culture, Layout = ReportExcelLayout.Pages });
            bound.SaveAsWord(Path.Combine(output, "Report.docx"), options: new ReportWordExportOptions { Culture = culture });
            Console.WriteLine($"{Path.GetFileName(path)} {bound.CountPages()}");
            count++;
        }
        if (count == 0) throw new InvalidDataException("No reference definitions found.");
    }
}

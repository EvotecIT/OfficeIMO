using System.Data;
using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Reporting.Csv;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;
using OfficeIMO.Reporting.Word;
using PdfDocument = OfficeIMO.Pdf.PdfDocument;

namespace OfficeIMO.Reporting.Tests;

public sealed class ReportDocumentExportTests {
    private static readonly string ReportPath = Path.Combine(AppContext.BaseDirectory, "Fixtures", "RegionalSales.rdlc");

    [Fact]
    public async Task AReportFileAndATableAreEnoughToSaveAPdf() {
        using var folder = new TemporaryFolder();
        string path = folder.File("sales.pdf");
        using var rows = Sales();

        var written = RdlReport.Load(ReportPath).SaveAsPdf(path, new ReportData(rows));

        Assert.Equal(path, written.OutputPath);
        Assert.Equal(1, written.ItemsWritten);
        using var pdf = PdfDocument.Load(path);
        Assert.Contains("North", pdf.ExtractText());
        var report = await RdlReport.LoadAsync(ReportPath);
        using var stream = new MemoryStream();
        await report.SaveAsPdfAsync(stream, new ReportData(rows));
        Assert.Equal("%PDF"u8.ToArray(), stream.ToArray().Take(4));
    }

    [Fact]
    public void AttachedDataIsCopiedAndSharedByEverySave() {
        using var rows = Sales();
        var report = RdlReport.Load(ReportPath).WithData(new ReportData(rows));
        rows.Clear();

        Assert.Equal(1, report.CountPages());
        Assert.Equal(3, report.ToDataTable().Rows.Count);
        Assert.Same(report.Evaluate(ReportOutputs.Pdf, null, null, default), report.Evaluate(ReportOutputs.Images, null, null, default));
        using var workbookStream = new MemoryStream();
        report.SaveAsExcel(workbookStream);
        using var workbook = ExcelDocument.Load(workbookStream);
        Assert.Equal("Sales", Assert.Single(workbook.Sheets).Name);
        using var csv = new MemoryStream();
        Assert.Equal(3, report.SaveAsCsv(csv).ItemsWritten);
        Assert.StartsWith("Region,Amount\r\nNorth,10", Encoding.UTF8.GetString(csv.ToArray()));
    }

    [Fact]
    public void LayoutOptionsPickPagesOrReflowAndTheCultureFormatsValues() {
        using var rows = Sales();
        var report = RdlReport.Load(ReportPath).WithData(new ReportData(rows));
        var culture = CultureInfo.GetCultureInfo("de-DE");
        string Html(ReportHtmlLayout layout, CultureInfo? formatting = null) {
            using var stream = new MemoryStream();
            report.SaveAsHtml(stream, options: new ReportHtmlExportOptions { Layout = layout, Culture = formatting });
            return Encoding.UTF8.GetString(stream.ToArray());
        }

        Assert.Contains("report-page", Html(ReportHtmlLayout.Pages));
        Assert.DoesNotContain("report-page", Html(ReportHtmlLayout.Responsive));
        Assert.Contains("7,5", Html(ReportHtmlLayout.Pages, culture));
        Assert.DoesNotContain("7,5", Html(ReportHtmlLayout.Pages, CultureInfo.GetCultureInfo("en-US")));
        var image = Assert.Single(report.ToImages(options: new ReportImageExportOptions { Scale = 2, Culture = culture }));
        Assert.Equal(OfficeImageExportFormat.Png, image.Format);
    }

    [Fact]
    public void ExistingFilesFollowTheConflictPolicyAndFailedSavesLeaveThemAlone() {
        using var folder = new TemporaryFolder();
        string path = folder.File("sales.docx");
        File.WriteAllText(path, "existing");
        using var rows = Sales();
        var report = RdlReport.Load(ReportPath);

        Assert.Throws<IOException>(() => report.SaveAsWord(path, new ReportData(rows),
            new ReportWordExportOptions { FileConflict = OfficeFileConflictPolicy.Fail }));
        Assert.Throws<ReportException>(() => report.SaveAsWord(path));
        Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => report.SaveAsWord(path, new ReportData(rows), new ReportWordExportOptions { MaxOutputBytes = 10 })).LimitName);
        Assert.Equal("existing", File.ReadAllText(path));

        var renamed = report.SaveAsWord(path, new ReportData(rows), new ReportWordExportOptions { FileConflict = OfficeFileConflictPolicy.Rename });
        Assert.NotEqual(path, renamed.OutputPath);
        Assert.True(File.Exists(renamed.OutputPath));
        Assert.Equal("existing", File.ReadAllText(path));
    }

    [Fact]
    public void ReportsWithSeveralDatasetsNeedMatchingTableNames() {
        string second = "<DataSet Name=\"Costs\"><Fields><Field Name=\"Value\"><DataField>Value</DataField></Field></Fields></DataSet></DataSets>";
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(File.ReadAllText(ReportPath).Replace("</DataSets>", second)));
        var report = RdlReport.Load(source);
        using var rows = Sales();
        Assert.Equal("Sales", Assert.Throws<ReportException>(() => report.CountPages(new ReportData(rows))).Location);

        using var tables = new DataSet();
        rows.TableName = "Sales";
        tables.Tables.Add(rows);
        tables.Tables.Add("Costs").Columns.Add("Value", typeof(int));
        Assert.Equal(1, report.CountPages(new ReportData(tables)));
        using var output = new MemoryStream();
        Assert.Equal("REPORT_DATASET_REQUIRED", Assert.Throws<ReportException>(() => report.SaveAsCsv(output, new ReportData(tables))).Code);
        Assert.Equal(3, report.SaveAsCsv(output, new ReportData(tables), new ReportCsvExportOptions { DatasetName = "Sales" }).ItemsWritten);
    }

    private static DataTable Sales() {
        var rows = new DataTable();
        rows.Columns.Add("Region", typeof(string));
        rows.Columns.Add("Amount", typeof(decimal));
        rows.Rows.Add("North", 10m);
        rows.Rows.Add("South", 7.5m);
        rows.Rows.Add("North", 27.5m);
        return rows;
    }

    private sealed class TemporaryFolder : IDisposable {
        private readonly string _path = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "report-export-" + Path.GetRandomFileName())).FullName;

        internal string File(string name) => Path.Combine(_path, name);

        public void Dispose() => Directory.Delete(_path, recursive: true);
    }
}

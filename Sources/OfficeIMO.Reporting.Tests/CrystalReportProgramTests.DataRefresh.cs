using System.Data;
using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(0, "03:04", "HH':'mm")]
    [InlineData(1, "3:04", "H':'mm")]
    [InlineData(0, "03:04", "HH':'mm", true)]
    public void NativeDataRefreshFieldsUsePreparedRetrievalOffsetAndKeepExcelClockValues(
        int hourStyle, string expectedTime, string rdlFormat, bool compact = false) {
        var limits = new OfficeLegacyImportLimits();
        byte[] source = [.. compact ? Record(0x0064, Word(14), new byte[3]) : [], .. DeclarativeDefinition()];
        byte[] layout = Layout(hourStyle, compact: compact);
        var fields = CrystalDatabaseField.ReadPushedFields([.. source, .. layout], limits, default);
        var compiled = CrystalReportProgram.Read(source, fields, 16, limits, default);
        var definition = CrystalLayoutReader.Read(layout, fields, compiled, null!, 200, limits, default);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add((short)7, "Record");
        var options = new ReportRunOptions {
            Culture = CultureInfo.GetCultureInfo("fr-FR"),
            PrintDate = new DateTimeOffset(2027, 1, 4, 12, 0, 0, TimeSpan.Zero),
            Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows }
        };
        options.Parameters.Set("LanguageCode", 11d);
        var combined = definition.Compile(ReportOutputs.Pdf | ReportOutputs.LayoutXlsx | ReportOutputs.TabularXlsx);
        var missing = Assert.Throws<ReportException>(() => combined.Prepare(options));
        Assert.Equal("REPORT_DATA_REFRESH_MISSING", missing.Code);
        Assert.Equal((short)7, definition.Compile(ReportOutputs.TabularXlsx).Prepare(options).Run().Tables.Single().Rows[0][0]);

        var retrieved = new DateTimeOffset(2026, 12, 4, 3, 4, 5, TimeSpan.FromHours(5.5));
        options.DataRefreshedAt = retrieved;
        var prepared = combined.Prepare(options);
        options.DataRefreshedAt = null;
        var result = prepared.Run();
        var text = Assert.Single(result.Pages).Items.OfType<PlacedReportText>().ToArray();
        Assert.Equal(new[] { "04/12/2026", expectedTime, "Record" }, text.Select(item => item.Value));
        Assert.Equal(retrieved.Date, text[0].ScalarValue);
        Assert.Equal(retrieved.TimeOfDay, text[1].ScalarValue);

        using var pdfStream = new MemoryStream();
        result.SaveAsPdf(pdfStream);
        pdfStream.Position = 0;
        using var pdf = OfficeIMO.Pdf.PdfDocument.Load(pdfStream);
        Assert.Contains("04/12/2026", pdf.ExtractText());
        Assert.Contains(expectedTime, pdf.ExtractText());

        using var xlsx = new MemoryStream();
        result.SaveAsLayoutXlsx(xlsx, OfficeConversionLossPolicy.Allow);
        xlsx.Position = 0;
        using var workbook = new ZipArchive(xlsx, ZipArchiveMode.Read);
        using var sheet = workbook.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        XNamespace spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        var clock = Assert.Single(XDocument.Load(sheet).Descendants(spreadsheet + "c"), cell =>
            double.TryParse(cell.Element(spreadsheet + "v")?.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out double serial)
                && serial > 0 && serial < 1);
        Assert.True(clock.Attribute("t")?.Value is null or "n");
        Assert.Equal(retrieved.TimeOfDay.TotalDays, double.Parse(clock.Element(spreadsheet + "v")!.Value, CultureInfo.InvariantCulture), 14);

        using var rdl = new MemoryStream();
        var conversion = RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        var report = XDocument.Load(rdl);
        var ns = report.Root!.Name.Namespace;
        var parameter = Assert.Single(report.Descendants(ns + "ReportParameter"),
            entry => entry.Element(ns + "DataType")?.Value == "DateTime");
        Assert.Equal("DataRefreshedAt", parameter.Attribute("Name")?.Value);
        var refreshRuns = report.Descendants(ns + "TextRun").Where(run =>
            run.Element(ns + "Value")?.Value.Contains("Parameters!DataRefreshedAt.Value") == true).ToArray();
        Assert.Equal(new[] { "=CDate(Parameters!DataRefreshedAt.Value).Date",
                "=DateTime.MinValue.Add(CDate(Parameters!DataRefreshedAt.Value).TimeOfDay)" },
            refreshRuns.Select(run => run.Element(ns + "Value")?.Value));
        Assert.Equal(new[] { "d", rdlFormat }, refreshRuns.Select(run => run.Element(ns + "Style")?.Element(ns + "Format")?.Value));
        Assert.Contains(conversion.Diagnostics, diagnostic => diagnostic.Code == "RDL_EXPORT_CRYSTAL_DATA_REFRESH");

        var invalid = Assert.Throws<ReportException>(() => CrystalLayoutReader.Read(Layout(2), fields, compiled, null!, 200, limits, default));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", invalid.Code);
        Assert.Contains("Data time display style", invalid.Message);

        var hidden = CrystalLayoutReader.Read(Layout(hourStyle, suppressed: true), fields, compiled, null!, 200, limits, default);
        var hiddenRun = hidden.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        var record = Assert.Single(Assert.Single(hiddenRun.Pages).Items.OfType<PlacedReportText>());
        Assert.Equal("Record", record.Value);
        Assert.Equal(text[2].Rectangle.Top, record.Rectangle.Top);
        using var hiddenRdl = new MemoryStream();
        RdlReport.Save(hidden, hiddenRdl, OfficeConversionLossPolicy.Allow);
        var hiddenReport = XDocument.Load(hiddenRdl);
        Assert.DoesNotContain(hiddenReport.Descendants(ns + "ReportParameter"),
            entry => entry.Element(ns + "DataType")?.Value == "DateTime");
        Assert.Equal(4, hiddenReport.Descendants(ns + "Hidden").Count(element => element.Value == "true"));
    }

    private static byte[] Layout(int hourStyle, bool suppressed = false, bool compact = false) => RecordScopedPageLayout(
        pageHeaderBackground: RefreshFieldObject(dataTime: false, hourStyle, suppressed),
        pageHeaderObject: RefreshFieldObject(dataTime: true, hourStyle, suppressed, compact),
        includeReportFooter: false);

    private static byte[] RefreshFieldObject(bool dataTime, int hourStyle, bool suppressed, bool compact = false) {
        int index = dataTime ? 5 : 4;
        return [
            .. Record(0x009f, Record(0x009e, Dword(2400), Dword(250), new byte[8], Name(string.Empty), Dword(-1),
                Record(0x0151), Record(0x0165), Name(string.Empty)), Reference(dataTime ? "Data Time" : "Data Date", 3, index),
                new byte[6], Word(index), [3]),
            .. Record(0x00be, Word(dataTime ? 2500 : 0), Word(0)),
            .. Record(0x00fd, Record(0x00fc, Word(suppressed ? 0 : 1), [1, 6], Word(1), new byte[4], Name(string.Empty), Name(string.Empty),
                Word(0), Name(string.Empty)), UnsetTextReferences(14)),
            .. Record(0x00ed, Record(0x00ec, new byte[14], Dword(-1),
                [0, 0, 0, 20, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0]), UnsetTextReferences(11)),
            .. Record(0x0101, Record(0x0100, Dword(0)), UnsetTextReferences(6)),
            .. Record(0x0008, Name("Arial"), new byte[11], Word(400), Dword(200)), .. Record(0x0102),
            .. Record(0x00ea), .. Record(0x00f1, Record(0x00f0, Word(0), Word(dataTime ? 0 : 1)), UnsetTextReferences(1)),
            .. Record(0x00f9), .. Record(0x00f9), .. Record(0x00ef),
            .. (dataTime ? Record(0x00f3) : Record(0x00f3, Record(0x00f2,
                [1, 1, 1, 1, 2, 1, 2, 1], Name(string.Empty), Name("-"), Name("-"), Name(string.Empty), Name(string.Empty), [0, 0]),
                UnsetTextReferences(15))),
            .. (dataTime ? Record(0x00f7, Record(0x00f6, [1, 1, (byte)hourStyle, 0, 2],
                Name(compact ? "" : " am"), Name(compact ? "" : " pm"), Name(":"), Name(compact ? ":" : "")), UnsetTextReferences(9)) : Record(0x00f7)),
            .. Record(0x00f5, Record(0x00f4, [dataTime && !compact ? (byte)3 : (byte)0, 0, 0, 0, 3, 32, 32, 0]), UnsetTextReferences(2)),
            .. Record(0x00fb), .. Record(0x00eb), .. Record(0x00a0)
        ];
    }
}

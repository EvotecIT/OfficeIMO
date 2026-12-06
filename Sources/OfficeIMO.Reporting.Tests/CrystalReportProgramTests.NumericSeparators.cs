using System.Data;
using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void CrystalAuthoredSeparatorsStayOnTheirNumericTextboxAcrossLayouts() {
        var (definition, fields) = ReadSeparatedNumber(".");
        using var rows = new DataTable();
        foreach (var field in fields) rows.Columns.Add(field.Name, field.ClrType);
        rows.Rows.Add(1234.5d, "Record");
        var plan = definition.Compile(ReportOutputs.Pdf | ReportOutputs.LayoutXlsx | ReportOutputs.TabularXlsx);

        var english = Run("en-US");
        Check(english, "1.234,50", "1234.50", 1234.5d);
        rows.Rows[0]["Items.Code"] = -1234.5d;
        var german = Run("de-DE");
        Check(german, "-1.234,50", "-1234,50", -1234.5d);
        Assert.Equal(1234.5d, english.Tables.Single().Rows[0]["Items.Code"]);

        using var workbook = new MemoryStream();
        german.SaveAsLayoutXlsx(workbook, OfficeConversionLossPolicy.Allow);
        workbook.Position = 0;
        using (var package = new ZipArchive(workbook, ZipArchiveMode.Read)) {
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            using var sheet = package.GetEntry("xl/worksheets/sheet1.xml")!.Open();
            using var styles = package.GetEntry("xl/styles.xml")!.Open();
            var cells = XDocument.Load(sheet).Descendants(ns + "c")
                .Where(cell => cell.Element(ns + "v")?.Value == "-1234.5").ToArray();
            Assert.Equal(2, cells.Length);
            Assert.All(cells, cell => Assert.True(cell.Attribute("t") is null || cell.Attribute("t")!.Value == "n"));
            var style = XDocument.Load(styles);
            var formats = style.Descendants(ns + "numFmt").ToDictionary(item => (int)item.Attribute("numFmtId")!,
                item => item.Attribute("formatCode")!.Value);
            var xfs = style.Descendants(ns + "cellXfs").Single().Elements().ToArray();
            Assert.Contains("#,##0.00", cells.Select(cell => formats[(int)xfs[(int)cell.Attribute("s")!].Attribute("numFmtId")!]));
        }

        string directory = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string path = Path.Combine(directory, "report.xlsx");
            File.WriteAllBytes(path, workbook.ToArray());
            var failure = Assert.Throws<ReportException>(() => english.SaveAsLayoutXlsx(path, OfficeConversionLossPolicy.Allow, default));
            Assert.Equal("REPORT_XLSX_LAYOUT", failure.Code);
            Assert.Contains("separators", failure.Message);
            Assert.Equal(workbook.ToArray(), File.ReadAllBytes(path));
            Assert.Equal(path, Assert.Single(Directory.GetFiles(directory)));
        } finally {
            Directory.Delete(directory, recursive: true);
        }

        using var rdl = new MemoryStream();
        RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        var doc = XDocument.Load(rdl);
        var rdlNs = doc.Root!.Name.Namespace;
        var numbers = doc.Descendants(rdlNs + "TextRun")
            .Select(run => (Run: run, Style: run.Element(rdlNs + "Style")))
            .Where(item => item.Style?.Element(rdlNs + "Format") is not null).ToArray();
        Assert.Collection(numbers,
            header => {
                Assert.Equal("N2", header.Style!.Element(rdlNs + "Format")!.Value);
                Assert.Equal("de-DE", header.Style.Element(rdlNs + "Language")?.Value);
                string expression = header.Run.Element(rdlNs + "Value")!.Value;
                Assert.StartsWith("=", expression);
                Assert.Contains("Sum(", expression);
            },
            footer => {
                Assert.Equal("F2", footer.Style!.Element(rdlNs + "Format")!.Value);
                Assert.Null(footer.Style.Element(rdlNs + "Language"));
            });

        ReportResult Run(string culture) {
            var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows }, Culture = CultureInfo.GetCultureInfo(culture) };
            options.Parameters.Set("LanguageCode", 11d);
            return plan.Prepare(options).Run();
        }

        static void Check(ReportResult result, string authored, string standard, double amount) {
            var items = Assert.Single(result.Pages).Items.OfType<PlacedReportText>().ToArray();
            Assert.Equal(new[] { authored, "Record", standard }, items.Select(item => item.Value));
            Assert.Equal(amount, Assert.IsType<double>(items[0].ScalarValue));
            Assert.Equal(amount, Assert.IsType<double>(items[2].ScalarValue));
        }
    }

    [Fact]
    public void CrystalUnqualifiedSeparatorStillStopsPrintImport() {
        var error = Assert.Throws<ReportException>(() => ReadSeparatedNumber("_"));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", error.Code);
        Assert.Contains("Numeric separators", error.Message);
    }

    private static (ReportDefinition Definition, IReadOnlyList<CrystalDatabaseField> Fields) ReadSeparatedNumber(string group) {
        const string sum = "Sum of Items.Code";
        byte[] layout = RecordScopedPageLayout(sum, 0, sum, 2, 0, numericFurniture: true,
            headerPool: 2, headerSeparators: (group, ","));
        byte[] summary = Record(0x007f,
            Record(0x007e, Record(0x0071, [0, 0, 0, 1, 0, 6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]),
                new byte[4], Reference("Items.Code", 0, 0), Reference(string.Empty, 0, 0xffff), new byte[4]),
            Word(1), Word(0));
        byte[] source = [.. DeclarativeDefinition(codeType: CrystalSavedFieldType.Number), .. summary, .. layout];
        var limits = new OfficeLegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields(source, limits, default);
        var program = CrystalReportProgram.Read(source, fields, 16, limits, default);
        return (CrystalLayoutReader.Read(layout, fields, program, null!, 200, limits, default), fields);
    }
}

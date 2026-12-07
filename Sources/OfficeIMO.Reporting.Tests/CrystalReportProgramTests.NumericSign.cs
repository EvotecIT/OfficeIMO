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
    [InlineData(true, "1.235", "#,##0;#,##0")]
    [InlineData(false, "2147483648", "0;0")]
    public void NativeDigitsOnlyNumberFormatPreservesSignedDataAcrossExports(bool grouped, string magnitude, string expectedFormat) {
        var type = grouped ? CrystalSavedFieldType.Number : CrystalSavedFieldType.Int32;
        byte[] format = Record(0x00f9, Record(0x00f8, Word(0), [0], Word(grouped ? 1 : 0),
            Word(grouped ? 1 : 0), Word(0), [11, 0], Word(0), [0], Name("."), Name(","), Name(string.Empty),
            new byte[6], Name("<Default Format>"), [0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0]), UnsetTextReferences(14));
        var definition = ReadNativeNumericField(type, format);
        object negative = grouped ? (object)(-1234.5d) : int.MinValue;
        var valueType = grouped ? typeof(double) : typeof(int);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Amount", valueType);
        rows.Rows.Add(negative);
        rows.Rows.Add(38);
        rows.Rows.Add(0);
        rows.Rows.Add(DBNull.Value);
        var options = new ReportRunOptions { Culture = CultureInfo.GetCultureInfo("de-DE"), Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        var result = definition.Compile(ReportOutputs.Pdf | ReportOutputs.TabularXlsx | ReportOutputs.LayoutXlsx).Prepare(options).Run();
        var placed = Assert.Single(result.Pages).Items.OfType<PlacedReportText>().ToArray();
        Assert.Equal(new[] { magnitude, "38", "0", "" }, placed.Select(text => text.Value));
        Assert.Equal(negative, placed[0].ScalarValue);
        var table = Assert.Single(result.Tables);
        Assert.Equal(valueType, table.Columns[0].DataType);
        Assert.Equal(negative, table.Rows[0][0]);

        using var pdfStream = new MemoryStream();
        result.SaveAsPdf(pdfStream);
        pdfStream.Position = 0;
        using var pdf = OfficeIMO.Pdf.PdfDocument.Load(pdfStream);
        Assert.Equal(new[] { magnitude, "38", "0" },
            pdf.ExtractText().Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries));

        using var xlsx = new MemoryStream();
        result.SaveAsLayoutXlsx(xlsx, OfficeConversionLossPolicy.Allow);
        xlsx.Position = 0;
        using var workbook = new ZipArchive(xlsx, ZipArchiveMode.Read);
        using var sheet = workbook.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        using var styles = workbook.GetEntry("xl/styles.xml")!.Open();
        XNamespace spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        var sheetXml = XDocument.Load(sheet);
        var stylesXml = XDocument.Load(styles);
        var cell = Assert.Single(sheetXml.Descendants(spreadsheet + "c"),
            cell => cell.Element(spreadsheet + "v")?.Value == Convert.ToString(negative, CultureInfo.InvariantCulture));
        Assert.True(cell.Attribute("t")?.Value is null or "n");
        int styleIndex = (int)cell.Attribute("s")!;
        var cellStyle = stylesXml.Root!.Element(spreadsheet + "cellXfs")!.Elements(spreadsheet + "xf").ElementAt(styleIndex);
        int formatId = (int)cellStyle.Attribute("numFmtId")!;
        var numberFormat = Assert.Single(stylesXml.Descendants(spreadsheet + "numFmt"),
            element => (int?)element.Attribute("numFmtId") == formatId);
        Assert.Equal(expectedFormat, (string?)numberFormat.Attribute("formatCode"));

        using var rdl = new MemoryStream();
        var conversion = RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        var report = XDocument.Load(rdl);
        var ns = report.Root!.Name.Namespace;
        var textbox = Assert.Single(report.Descendants(ns + "Textbox"));
        string alias = (string)Assert.Single(report.Descendants(ns + "Field")).Attribute("Name")!;
        Assert.Equal($"=Fields!{alias}.Value", Assert.Single(textbox.Descendants(ns + "Value")).Value);
        Assert.Equal(expectedFormat, Assert.Single(textbox.Descendants(ns + "Format")).Value);
        Assert.Contains(conversion.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_NUMERIC_FORMAT");
    }
}

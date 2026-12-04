using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Fact]
    public void WorkbookEditsKeepStrictStylesheetNamespaceAfterReopen() {
        const string transitional = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        const string strict = "http://purl.oclc.org/ooxml/spreadsheetml/main";
        const string stylesPart = "xl/styles.xml";
        XNamespace spreadsheet = strict;
        using var input = new MemoryStream();
        using (var document = ExcelDocument.Create()) {
            document.AddSheet("Data").Cell(1, 1).SetValue(12.5).SetItalic();
            document.Save(input);
        }

        using (var archive = new ZipArchive(input, ZipArchiveMode.Update, leaveOpen: true)) {
            // Keep the relationship types so opening the editable package preserves the Strict stylesheet.
            XElement sourceStyles = XElement.Parse(PackageEntries.ReadText(archive, stylesPart).Replace(transitional, strict));
            sourceStyles.SetAttributeValue(XNamespace.Xmlns + "legacy", transitional);
            PackageEntries.Write(archive, stylesPart, sourceStyles.ToString(SaveOptions.DisableFormatting));
        }

        input.Position = 0;
        using var saved = new MemoryStream();
        using (var document = ExcelDocument.Load(input)) {
            ExcelSheet sheet = document["Data"];
            sheet.Cell(1, 1).SetFillColor(OfficeColor.Parse("#123456")).SetBold().SetWrapText().SetNumberFormat("0.000");
            sheet.Range("A1:A1").ConditionalFormat().Formula("A1>0", fillColor: OfficeColor.Parse("#654321"));
            document.Save(saved);
        }

        XElement styles;
        saved.Position = 0;
        using (var archive = new ZipArchive(saved, ZipArchiveMode.Read, leaveOpen: true)) {
            styles = XElement.Parse(PackageEntries.ReadText(archive, stylesPart));
        }
        Assert.Equal(spreadsheet, styles.Name.Namespace);
        Assert.DoesNotContain(styles.Descendants(), element => element.Name.Namespace != spreadsheet);

        saved.Position = 0;
        using SpreadsheetDocument reopened = SpreadsheetDocument.Open(saved, false);
        Worksheet worksheet = GetWorksheetPartByNameForOperations(reopened, "Data").Worksheet;
        Cell cell = worksheet.Descendants<Cell>().Single();
        Assert.Equal("12.5", cell.CellValue!.Text);
        XElement format = Entry("cellXfs", "xf", (int)cell.StyleIndex!.Value);
        XElement font = Entry("fonts", "font", (int)format.Attribute("fontId")!);
        XElement fill = Entry("fills", "fill", (int)format.Attribute("fillId")!);
        Assert.NotNull(font.Element(spreadsheet + "b"));
        Assert.NotNull(font.Element(spreadsheet + "i"));
        Assert.Equal("FF123456", FillColor(fill));
        Assert.True((bool)format.Element(spreadsheet + "alignment")!.Attribute("wrapText")!);
        string? numberFormatId = (string?)format.Attribute("numFmtId");
        XElement numberFormat = styles.Element(spreadsheet + "numFmts")!.Elements(spreadsheet + "numFmt")
            .Single(entry => (string?)entry.Attribute("numFmtId") == numberFormatId);
        Assert.Equal("0.000", (string?)numberFormat.Attribute("formatCode"));
        int dxf = (int)worksheet.Descendants<ConditionalFormattingRule>().Single().FormatId!.Value;
        Assert.Equal("FF654321", FillColor(Entry("dxfs", "dxf", dxf).Element(spreadsheet + "fill")!));

        XElement Entry(string table, string name, int index) =>
            styles.Element(spreadsheet + table)!.Elements(spreadsheet + name).ElementAt(index);

        string? FillColor(XElement element) => (string?)element.Descendants(spreadsheet + "fgColor").Single().Attribute("rgb");
    }
}

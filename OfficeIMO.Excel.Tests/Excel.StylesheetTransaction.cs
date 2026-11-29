using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelStylesheetTransactionTests {
    private const string StylesPartName = "xl/styles.xml";
    private static readonly XNamespace Spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace Compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    private static readonly XNamespace Unknown = "urn:officeimo:test:unknown-style";

    [Fact]
    public void NamedStyleAppendedAfterSelectedCellFormatsSurvivesSave() {
        using MemoryStream input = CreateWorkbook(styles => {
            XElement cellFormats = styles.Element(Spreadsheet + "cellXfs")!;
            cellFormats.Add(Alternate(new XElement(Spreadsheet + "xf", new XAttribute("numFmtId", "14"))));
            cellFormats.SetAttributeValue("count", 2);
            styles.Element(Spreadsheet + "fonts")!.Add(new XElement(Spreadsheet + "font", new XElement(Spreadsheet + "b")));
            styles.Element(Spreadsheet + "cellStyleXfs")!.Add(new XElement(Spreadsheet + "xf", new XAttribute("fontId", "1")));
            styles.Element(Spreadsheet + "cellStyles")!.Add(new XElement(Spreadsheet + "cellStyle",
                new XAttribute("name", "Accent"), new XAttribute("xfId", "1")));
        });
        using ExcelDocument document = OpenUnprocessed(input);
        ExcelSheet sheet = document.Sheets[0];
        sheet.ApplyNamedStyle("Accent", "A1:A1");
        Assert.Equal(2U, sheet.Cell(1, 1).GetStyle().StyleIndex);

        using var saved = new MemoryStream(document.ToBytes());
        using ExcelDocument reopened = OpenUnprocessed(saved);
        ExcelCellStyleInfo style = reopened.Sheets[0].Cell(1, 1).GetStyle();
        Assert.Equal(2U, style.StyleIndex);
        Assert.True(style.Bold);
    }

    [Fact]
    public void DifferentialStyleIndexesIncludeSelectedEntriesAndKeepHeldFonts() {
        using MemoryStream input = CreateWorkbook(styles => styles.Element(Spreadsheet + "dxfs")!.Add(
            Alternate(new XElement(Spreadsheet + "dxf",
                new XElement(Spreadsheet + "fill", new XElement(Spreadsheet + "patternFill",
                    new XAttribute("patternType", "solid"), new XElement(Spreadsheet + "fgColor", new XAttribute("rgb", "FF00FF00"))))))));
        using ExcelDocument document = OpenUnprocessed(input);
        Stylesheet attachedStylesheet = document.OpenXmlDocument.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
        Fonts fonts = attachedStylesheet.Fonts!;

        ExcelConditionalFormattingInfo applied = AddSolidFill(document.Sheets[0]);
        Assert.Equal(1U, applied.DifferentialFormatId);
        Assert.Equal("FFFF0000", applied.DifferentialFillColorArgb);
        Assert.Same(fonts, attachedStylesheet.Fonts);
        fonts.GetFirstChild<Font>()!.FontName = new FontName { Val = "Arial" };

        using var saved = new MemoryStream(document.ToBytes());
        using ExcelDocument reopened = OpenUnprocessed(saved);
        ExcelConditionalFormattingInfo rule = Assert.Single(reopened.Sheets[0].GetConditionalFormattingRules());
        Assert.Equal(1U, rule.DifferentialFormatId);
        Assert.Equal("FFFF0000", rule.DifferentialFillColorArgb);
        Assert.Equal("Arial", reopened.OpenXmlDocument.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.Fonts!.GetFirstChild<Font>()!.FontName!.Val!.Value);
    }

    [Fact]
    public void MissingDifferentialCollectionIsInsertedBetweenSelectedNeighbors() {
        using MemoryStream input = CreateWorkbook(styles => {
            XElement cellStyles = styles.Element(Spreadsheet + "cellStyles")!;
            XElement tableStyles = styles.Element(Spreadsheet + "tableStyles")!;
            cellStyles.ReplaceWith(Alternate(new XElement(cellStyles), new XElement(tableStyles)));
            tableStyles.Remove();
            styles.Element(Spreadsheet + "dxfs")!.Remove();
        });
        using ExcelDocument document = OpenUnprocessed(input);
        _ = AddSolidFill(document.Sheets[0]);

        using var saved = new MemoryStream(document.ToBytes());
        using var archive = new ZipArchive(saved);
        using Stream xml = archive.GetEntry(StylesPartName)!.Open();
        XElement alternate = XDocument.Load(xml).Root!.Element(Compatibility + "AlternateContent")!;
        Assert.Equal(new[] { "cellStyles", "dxfs", "tableStyles" },
            alternate.Element(Compatibility + "Fallback")!.Elements().Select(element => element.Name.LocalName));
        Assert.Equal("keep", alternate.Element(Compatibility + "Choice")!.Element(Unknown + "opaque")!.Value);
    }

    [Fact]
    public void UnloadedStylesheetRespectsTheOpenXmlCharacterLimit() {
        using MemoryStream input = CreateWorkbook(styles => styles.Add(new XComment(new string('a', 20_000))));
        using ExcelDocument document = OpenUnprocessed(input, maxCharacters: 8192);
        Assert.Throws<XmlException>(() => document.GetNamedStyles());
    }

    private static ExcelDocument OpenUnprocessed(Stream stream, long maxCharacters = 0) =>
        ExcelDocument.Load(stream, new ExcelLoadOptions {
            OpenSettings = new OfficeOpenXmlLoadSettings {
                MarkupCompatibilityMode = OfficeOpenXmlMarkupCompatibilityMode.NoProcess,
                MaxCharactersInPart = maxCharacters
            }
        });

    private static ExcelConditionalFormattingInfo AddSolidFill(ExcelSheet sheet) =>
        sheet.AddConditionalFormattingRule(new ExcelConditionalFormattingInfo {
            Range = "A1",
            Type = "Expression",
            Formulas = new[] { "A1>0" },
            DifferentialFillColorArgb = "FFFF0000"
        });

    private static XElement Alternate(params XElement[] selected) =>
        new(Compatibility + "AlternateContent",
            new XAttribute(XNamespace.Xmlns + "future", Unknown.NamespaceName),
            new XElement(Compatibility + "Choice", new XAttribute("Requires", "future"), new XElement(Unknown + "opaque", "keep")),
            new XElement(Compatibility + "Fallback", selected));

    private static MemoryStream CreateWorkbook(Action<XElement> edit) {
        using ExcelDocument document = ExcelDocument.Create();
        document.AddSheet("Data").Cell(1, 1).SetValue(1);
        var package = new MemoryStream();
        document.Save(package);
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = archive.GetEntry(StylesPartName)!;
            XDocument xml;
            using (Stream input = entry.Open()) xml = XDocument.Load(input);
            edit(xml.Root!);
            entry.Delete();
            using Stream output = archive.CreateEntry(StylesPartName).Open();
            xml.Save(output);
        }
        package.Position = 0;
        return package;
    }
}

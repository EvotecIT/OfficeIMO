using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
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
    public void BatchAndStandaloneWritersAppendBeforeCellFormatExtensions() {
        using MemoryStream input = CreateWorkbook(styles => {
            styles.Element(Spreadsheet + "cellXfs")!.Add(new XElement(Spreadsheet + "extLst",
                new XElement(Spreadsheet + "ext", new XAttribute("uri", "{B1CC0C46-2BBB-4F85-AD67-811D8088AD2C}"))));
        });
        using ExcelDocument document = OpenUnprocessed(input);
        _ = document.OpenXmlDocument;
        ExcelSheet sheet = document.Sheets[0];
        sheet.Cell(1, 1).SetWrapText();
        sheet.Batch(batch => batch.Cell(1, 1).SetHorizontalAlignment(ExcelHorizontalAlignment.Center));
        sheet.Cell(1, 1).SetVerticalAlignment(ExcelVerticalAlignment.Top);

        using var saved = new MemoryStream(document.ToBytes());
        using ExcelDocument reopened = OpenUnprocessed(saved);
        uint index = reopened.Sheets[0].Cell(1, 1).GetStyle().StyleIndex;
        var formats = reopened.OpenXmlDocument.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.CellFormats!;
        Alignment alignment = formats.Elements<CellFormat>().ElementAt((int)index).Alignment!;
        Assert.True(alignment.WrapText!.Value);
        Assert.Equal(HorizontalAlignmentValues.Center, alignment.Horizontal!.Value);
        Assert.Equal(VerticalAlignmentValues.Top, alignment.Vertical?.Value);
        Assert.Equal("extLst", formats.LastChild!.LocalName);
    }

    [Fact]
    public void BoldStyleAppendedAfterSelectedCellFormatsSurvivesSave() {
        using MemoryStream input = CreateWorkbook(styles => {
            XElement cellFormats = styles.Element(Spreadsheet + "cellXfs")!;
            cellFormats.Add(Alternate(new XElement(Spreadsheet + "xf",
                new XAttribute("numFmtId", "14"), new XAttribute("applyNumberFormat", "1"))));
            cellFormats.SetAttributeValue("count", 2);
        });
        using ExcelDocument document = OpenUnprocessed(input);
        ExcelSheet sheet = document.Sheets[0];
        sheet.Cell(1, 1).SetBold();
        sheet.Cell(2, 1).SetValue(45000);
        sheet.SetCellStyleIndex(2, 1, 1, save: false);
        sheet.Cell(2, 1).SetBold();

        using var saved = new MemoryStream(document.ToBytes());
        using ExcelDocument reopened = OpenUnprocessed(saved);
        ExcelCellStyleInfo style = reopened.Sheets[0].Cell(1, 1).GetStyle();
        Assert.Equal(2U, style.StyleIndex);
        Assert.True(style.Bold);
        Assert.False(style.IsDateLike);
        ExcelCellStyleInfo date = reopened.Sheets[0].Cell(2, 1).GetStyle();
        Assert.Equal(3U, date.StyleIndex);
        Assert.True(date.Bold);
        Assert.Equal(14U, date.NumberFormatId);
    }

    [Fact]
    public void RedefinedNamedStyleKeepsEditsMadeThroughItsHeldHandle() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).SetValue(1);
        sheet.DefineNamedStyle("Accent", 1, 1);
        CellStyle held = document.OpenXmlDocument.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.CellStyles!
            .Elements<CellStyle>().Single(style => style.Name?.Value == "Accent");

        sheet.DefineNamedStyle("Accent", 1, 1, hidden: true);
        bool? hiddenAfterRedefinition = held.Hidden?.Value;
        held.Hidden = false;

        using var saved = new MemoryStream(document.ToBytes());
        using ExcelDocument reopened = ExcelDocument.Load(saved);
        ExcelNamedStyleInfo style = Assert.Single(reopened.GetNamedStyles(), item => item.Name == "Accent");
        Assert.False(style.Hidden);
        Assert.True(hiddenAfterRedefinition);
    }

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

#if NET
    [Fact]
    [Trait("Category", "Performance")]
    public void DistinctConditionalFormatsAllocateProportionallyToTheBatchSize() {
        _ = AddStyledRules(20);
        long small = AddStyledRules(150);
        long large = AddStyledRules(450);
        Assert.True(large < 5 * small, $"150 rules allocated {small:N0} bytes; 450 rules allocated {large:N0} bytes.");

        static long AddStyledRules(int count) {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            long before = GC.GetAllocatedBytesForCurrentThread();
            sheet.Batch(batch => {
                for (int i = 0; i < count; i++) {
                    string color = (0xFF000000U + (uint)i).ToString("X8");
                    ExcelConditionalFormattingInfo rule = AddSolidFill(batch, color, i + 1);
                    Assert.Equal((uint)i, rule.DifferentialFormatId);
                    Assert.Equal(color, rule.DifferentialFillColorArgb);
                }
            });
            return GC.GetAllocatedBytesForCurrentThread() - before;
        }
    }

#endif

    [Fact]
    public void ConditionalFormatIndexReusesEntriesAndReadsLaterSdkEdits() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Batch(batch => {
            Assert.Equal(0U, AddSolidFill(batch, "FFFF0000", 1).DifferentialFormatId);
            Assert.Equal(1U, AddSolidFill(batch, "FF00FF00", 2).DifferentialFormatId);
            Assert.Equal(0U, AddSolidFill(batch, "FFFF0000", 3).DifferentialFormatId);
        });

        var formats = document.OpenXmlDocument.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.DifferentialFormats!;
        formats.Elements<DifferentialFormat>().First().Descendants<ForegroundColor>().Single().Rgb = new HexBinaryValue("FF0000FF");

        ExcelConditionalFormattingInfo added = AddSolidFill(sheet, "FFFF0000", 4);
        Assert.Equal(2U, added.DifferentialFormatId);
        Assert.Equal("FFFF0000", added.DifferentialFillColorArgb);

        using var saved = new MemoryStream(document.ToBytes());
        using ExcelDocument reopened = OpenUnprocessed(saved);
        var stored = reopened.Sheets[0].GetConditionalFormattingRules().OrderBy(rule => rule.Range, StringComparer.Ordinal).ToArray();
        Assert.Equal(new[] { "FF0000FF", "FF00FF00", "FF0000FF", "FFFF0000" },
            stored.Select(rule => rule.DifferentialFillColorArgb));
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

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void MissingDifferentialCollectionIsInsertedWithinTheSelectedBranch(bool tableStylesInFallback) {
        using MemoryStream input = CreateWorkbook(styles => {
            XElement cellStyles = styles.Element(Spreadsheet + "cellStyles")!;
            XElement tableStyles = styles.Element(Spreadsheet + "tableStyles")!;
            XElement alternate = Alternate(new XElement(cellStyles));
            alternate.Element(Compatibility + "Choice")!.Add(new XElement(cellStyles), new XElement(Spreadsheet + "dxfs"));
            if (tableStylesInFallback) {
                alternate.Element(Compatibility + "Fallback")!.Add(new XElement(tableStyles));
                tableStyles.Remove();
            }
            cellStyles.ReplaceWith(alternate);
            styles.Element(Spreadsheet + "dxfs")!.Remove();
        });
        using ExcelDocument document = OpenUnprocessed(input);
        Stylesheet attachedStylesheet = document.OpenXmlDocument.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
        AlternateContent original = attachedStylesheet.GetFirstChild<AlternateContent>()!;
        AlternateContentFallback fallback = original.GetFirstChild<AlternateContentFallback>()!;
        OpenXmlElement originalCellStyles = fallback.FirstChild!;
        _ = AddSolidFill(document.Sheets[0]);
        Assert.Same(original, attachedStylesheet.GetFirstChild<AlternateContent>());
        Assert.Same(originalCellStyles, fallback.FirstChild);

        using var saved = new MemoryStream(document.ToBytes());
        using var archive = new ZipArchive(saved);
        using Stream xml = archive.GetEntry(StylesPartName)!.Open();
        XElement root = XDocument.Load(xml).Root!;
        Assert.Null(root.Element(Spreadsheet + "dxfs"));
        XElement alternate = root.Element(Compatibility + "AlternateContent")!;
        Assert.Equal(tableStylesInFallback ? new[] { "cellStyles", "dxfs", "tableStyles" } : new[] { "cellStyles", "dxfs" },
            alternate.Element(Compatibility + "Fallback")!.Elements().Select(element => element.Name.LocalName));
        Assert.Equal("keep", alternate.Element(Compatibility + "Choice")!.Element(Unknown + "opaque")!.Value);
        Assert.Single(alternate.Element(Compatibility + "Choice")!.Elements(Spreadsheet + "dxfs"));
    }

    [Fact]
    public void NamedStyleRedefinitionKeepsUnchangedDuplicateFormatAtItsOriginalIndex() {
        using MemoryStream input = CreateWorkbook(styles => {
            styles.Element(Spreadsheet + "fonts")!.Add(new XElement(Spreadsheet + "font", new XElement(Spreadsheet + "b")),
                new XElement(Spreadsheet + "font", new XElement(Spreadsheet + "i")));
            styles.Element(Spreadsheet + "cellStyleXfs")!.Add(Format(1));
            styles.Element(Spreadsheet + "cellStyles")!.Add(new XElement(Spreadsheet + "cellStyle",
                new XAttribute("name", "Accent"), new XAttribute("xfId", "1")));
            styles.Element(Spreadsheet + "cellXfs")!.Add(Format(1, 1), Format(2, 1), Format(2, 0));
        });
        using ExcelDocument document = OpenUnprocessed(input);
        var workbook = document.OpenXmlDocument.WorkbookPart!;
        workbook.WorksheetParts.Single().Worksheet!.Descendants<Cell>().Single().StyleIndex = 3U;
        CellFormats formats = workbook.WorkbookStylesPart!.Stylesheet!.CellFormats!;
        CellFormat held = formats.Elements<CellFormat>().ElementAt(2);
        document.Sheets[0].DefineNamedStyle("Accent", 1, 1);

        CellFormat updated = formats.Elements<CellFormat>().ElementAt(1);
        Assert.Equal(2U, updated.FontId!.Value);
        Assert.Same(held, formats.Elements<CellFormat>().ElementAt(2));
        held.QuotePrefix = true;
        Assert.Null(updated.QuotePrefix);

        static XElement Format(uint font, uint? style = null) =>
            new(Spreadsheet + "xf", new XAttribute("fontId", font), style.HasValue ? new XAttribute("xfId", style.Value) : null);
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

    private static ExcelConditionalFormattingInfo AddSolidFill(ExcelSheet sheet, string color = "FFFF0000", int priority = 1) =>
        sheet.AddConditionalFormattingRule(new ExcelConditionalFormattingInfo {
            Range = $"A{priority}",
            Type = "Expression",
            Formulas = new[] { "A1>0" },
            Priority = priority,
            DifferentialFillColorArgb = color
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

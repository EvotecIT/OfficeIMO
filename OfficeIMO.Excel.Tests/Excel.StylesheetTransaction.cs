using System.Diagnostics;
using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class ExcelStylesheetTransactionTests {
    private const string StylesPartName = "xl/styles.xml";
    private static readonly XNamespace Spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace Compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    private static readonly XNamespace Unknown = "urn:officeimo:test:unknown-style";

    [Theory]
    [InlineData(ExcelFileFormat.Xls)]
    [InlineData(ExcelFileFormat.Xlsb)]
    public void NativeBinaryExportUsesProcessedFontProperties(ExcelFileFormat format) {
        using MemoryStream input = CreateWorkbook(styles => {
            styles.SetAttributeValue(XNamespace.Xmlns + "vendor", Unknown.NamespaceName);
            styles.SetAttributeValue(Compatibility + "Ignorable", "vendor");
            styles.SetAttributeValue(Compatibility + "ProcessContent", "vendor:format");
            XElement font = styles.Element(Spreadsheet + "fonts")!.Element(Spreadsheet + "font")!;
            font.AddFirst(new XElement(Unknown + "format", new XElement(Spreadsheet + "b"), new XElement(Spreadsheet + "i")));
        });
        using ExcelDocument document = ExcelDocument.Load(input, new ExcelLoadOptions {
            OpenSettings = new OfficeOpenXmlLoadSettings { MarkupCompatibilityMode = OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts }
        });

        using var output = new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = format }));
        using ExcelDocument reopened = ExcelDocument.Load(output);
        ExcelCellStyleInfo style = reopened.Sheets[0].Cell(1, 1).GetStyle();
        Assert.True(style.Bold);
        Assert.True(style.Italic);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void NativeXlsbExportUsesTheSelectedDifferentialFormats(bool wrapEntry, bool containsOpaqueContent) {
        using MemoryStream input = CreateWorkbook(styles => {
            XElement entry = new(Spreadsheet + "dxf",
                new XElement(Spreadsheet + "font", new XElement(Spreadsheet + "color", new XAttribute("rgb", "FF123456"))));
            XElement wrapped = Alternate(entry);
            XElement formats = new(Spreadsheet + "dxfs", new XAttribute("count", 1));
            if (wrapEntry) {
                formats.Add(wrapped);
                if (containsOpaqueContent) wrapped.Element(Compatibility + "Fallback")!.Add(new XComment("Keep this comment."));
                styles.Element(Spreadsheet + "cellStyles")!.AddAfterSelf(formats);
            } else {
                formats.Add(entry);
                if (containsOpaqueContent) formats.Add(new XComment("Keep this comment."));
                styles.Element(Spreadsheet + "cellStyles")!.AddAfterSelf(Alternate(formats));
            }
        }, AddExpressionRuleForFirstDifferentialFormat);
        using ExcelDocument document = ExcelDocument.Load(input, new ExcelLoadOptions {
            OpenSettings = new OfficeOpenXmlLoadSettings { MarkupCompatibilityMode = OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts }
        });

        var options = new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb };
        if (containsOpaqueContent) {
            var error = Assert.Throws<NotSupportedException>(() => document.ToBytes(options));
            Assert.Contains("opaque differential format collection content", error.Message);
            return;
        }

        using var output = new MemoryStream(document.ToBytes(options));
        using ExcelDocument reopened = ExcelDocument.Load(output);
        ExcelConditionalFormattingInfo rule = Assert.Single(reopened.Sheets[0].GetConditionalFormattingRules());
        Assert.Equal("FF123456", rule.DifferentialFontColorArgb);
        Assert.Equal("A1>0", Assert.Single(rule.Formulas));
    }

    [Fact]
    public void NativeXlsbExportUsesProcessedDifferentialFontProperties() {
        using MemoryStream input = CreateWorkbook(styles => {
            styles.SetAttributeValue(XNamespace.Xmlns + "vendor", Unknown.NamespaceName);
            styles.SetAttributeValue(Compatibility + "Ignorable", "vendor");
            styles.SetAttributeValue(Compatibility + "ProcessContent", "vendor:format vendor:properties");
            XElement font = new(Spreadsheet + "font", new XElement(Unknown + "properties",
                new XElement(Spreadsheet + "b"),
                new XElement(Spreadsheet + "color", new XAttribute("rgb", "FF123456"))));
            XElement formats = new(Spreadsheet + "dxfs", new XAttribute("count", 1),
                new XElement(Spreadsheet + "dxf", new XElement(Unknown + "format", font)));
            styles.Element(Spreadsheet + "cellStyles")!.AddAfterSelf(formats);
        }, AddExpressionRuleForFirstDifferentialFormat);
        using ExcelDocument document = ExcelDocument.Load(input, new ExcelLoadOptions {
            OpenSettings = new OfficeOpenXmlLoadSettings { MarkupCompatibilityMode = OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts }
        });

        using var output = new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));
        using ExcelDocument reopened = ExcelDocument.Load(output);
        ExcelConditionalFormattingInfo rule = Assert.Single(reopened.Sheets[0].GetConditionalFormattingRules());
        Assert.True(rule.DifferentialFontBold);
        Assert.Equal("FF123456", rule.DifferentialFontColorArgb);
        Assert.Equal("A1>0", Assert.Single(rule.Formulas));
    }

    private static void AddExpressionRuleForFirstDifferentialFormat(XElement sheet) =>
        sheet.Element(Spreadsheet + "sheetData")!.AddAfterSelf(
            new XElement(Spreadsheet + "conditionalFormatting", new XAttribute("sqref", "A1"),
                new XElement(Spreadsheet + "cfRule", new XAttribute("type", "expression"),
                    new XAttribute("priority", 1), new XAttribute("dxfId", 0), new XElement(Spreadsheet + "formula", "A1>0"))));

    [Fact]
    public void NativeXlsbExportRejectsUnsupportedRequiredStylesheetMarkup() {
        using MemoryStream input = CreateWorkbook(styles => {
            styles.SetAttributeValue(XNamespace.Xmlns + "vendor", Unknown.NamespaceName);
            styles.SetAttributeValue(Compatibility + "MustUnderstand", "vendor");
        });
        using ExcelDocument document = ExcelDocument.Load(input, new ExcelLoadOptions {
            OpenSettings = new OfficeOpenXmlLoadSettings { MarkupCompatibilityMode = OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts }
        });

        var error = Assert.Throws<InvalidDataException>(() => document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));
        Assert.Contains("prefix 'vendor'", error.Message);
    }

    [Fact]
    public void EditingLeftBorderPreservesOffice2019ChildOrder() {
        using MemoryStream input = CreateWorkbook(styles => {
            XElement border = styles.Element(Spreadsheet + "borders")!.Element(Spreadsheet + "border")!;
            border.ReplaceNodes(
                new XElement(Spreadsheet + "start", new XAttribute("style", "dashed")),
                new XElement(Spreadsheet + "end", new XAttribute("style", "double")));
        });
        using ExcelDocument document = ExcelDocument.Load(input);
        document.Sheets[0].Cell(1, 1).SetBorder(ExcelCellBorders.Left, ExcelBorderStyle.Thin);

        using var saved = new MemoryStream(document.ToBytes());
        using ExcelDocument reopened = ExcelDocument.Load(saved);
        uint styleIndex = reopened.Sheets[0].Cell(1, 1).GetStyle().StyleIndex;
        Stylesheet styles = reopened.OpenXmlDocument.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
        CellFormat format = styles.CellFormats!.Elements<CellFormat>().ElementAt((int)styleIndex);
        Border border = styles.Borders!.Elements<Border>().ElementAt((int)format.BorderId!.Value);
        var errors = new OpenXmlValidator(FileFormatVersions.Office2019).Validate(border);
        Assert.Empty(errors.Select(error => error.Description));
        Assert.Collection(border.ChildElements,
            side => Assert.Equal(BorderStyleValues.Dashed, Assert.IsType<StartBorder>(side).Style!.Value),
            side => Assert.Equal(BorderStyleValues.Double, Assert.IsType<EndBorder>(side).Style!.Value),
            side => Assert.Equal(BorderStyleValues.Thin, Assert.IsType<LeftBorder>(side).Style!.Value));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void BranchDependentBorderEditLeavesBothViewsIntactAfterSave(bool deferred) {
        using MemoryStream input = CreateBranchDependentBorder("left");
        using ExcelDocument document = ExcelDocument.Load(input);
        if (!deferred) _ = document.OpenXmlDocument;
        Assert.Equal(deferred, document.IsSdkDeferred);
        ExcelCell cell = document.Sheets[0].Cell(1, 1);
        NotSupportedException error;
        if (deferred) {
            cell.SetBorder(ExcelCellBorders.Left, ExcelBorderStyle.Thin);
            error = Assert.Throws<NotSupportedException>(() => document.ToBytes());
        } else {
            error = Assert.Throws<NotSupportedException>(() => cell.SetBorder(ExcelCellBorders.Left, ExcelBorderStyle.Thin));
        }
        Assert.Contains("markup-compatibility branches", error.Message);

        byte[] saved = document.ToBytes();
        ExcelCellStyleInfo fallback = ReopenStyle(saved, OfficeOpenXmlFileFormatVersion.Office2007);
        ExcelCellStyleInfo choice = ReopenStyle(saved, OfficeOpenXmlFileFormatVersion.Office2010);
        Assert.Equal((0U, "double"), (fallback.StyleIndex, fallback.Border?.Left?.Style));
        Assert.Equal((0U, "dashed"), (choice.StyleIndex, choice.Border?.Left?.Style));
    }

    [Fact]
    public void InsertingBorderAtSharedAnchorPreservesTheAlternativeSides() {
        using MemoryStream input = CreateBranchDependentBorder("bottom");
        using ExcelDocument document = ExcelDocument.Load(input);
        _ = document.OpenXmlDocument;
        document.Sheets[0].Cell(1, 1).SetBorder(ExcelCellBorders.Top, ExcelBorderStyle.Thin);

        byte[] saved = document.ToBytes();
        ExcelCellStyleInfo fallback = ReopenStyle(saved, OfficeOpenXmlFileFormatVersion.Office2007);
        ExcelCellStyleInfo choice = ReopenStyle(saved, OfficeOpenXmlFileFormatVersion.Office2010);
        Assert.Equal(("thin", "double"), (fallback.Border?.Top?.Style, fallback.Border?.Bottom?.Style));
        Assert.Equal(("thin", "dashed"), (choice.Border?.Top?.Style, choice.Border?.Bottom?.Style));
    }

    private static MemoryStream CreateBranchDependentBorder(string side) => CreateWorkbook(styles => {
        styles.SetAttributeValue(XNamespace.Xmlns + "x14", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main");
        XElement border = styles.Element(Spreadsheet + "borders")!.Element(Spreadsheet + "border")!;
        border.ReplaceNodes(new XElement(Compatibility + "AlternateContent",
            new XElement(Compatibility + "Choice", new XAttribute("Requires", "x14"), BorderSide("dashed")),
            new XElement(Compatibility + "Fallback", BorderSide("double"))));

        XElement BorderSide(string style) => new(Spreadsheet + side, new XAttribute("style", style));
    });

    private static ExcelCellStyleInfo ReopenStyle(byte[] saved, OfficeOpenXmlFileFormatVersion version) {
        using var output = new MemoryStream(saved, writable: false);
        using ExcelDocument reopened = ExcelDocument.Load(output, new ExcelLoadOptions {
            OpenSettings = new OfficeOpenXmlLoadSettings {
                MarkupCompatibilityMode = OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts,
                MarkupCompatibilityTargetVersion = version
            }
        });
        return reopened.Sheets[0].Cell(1, 1).GetStyle();
    }

    [Fact]
    public void RemovingBoldKeepsOtherFontPropertiesInInheritedProcessContent() {
        using MemoryStream input = CreateWorkbook(styles => {
            styles.SetAttributeValue(XNamespace.Xmlns + "vendor", Unknown.NamespaceName);
            styles.SetAttributeValue(Compatibility + "Ignorable", "vendor");
            styles.SetAttributeValue(Compatibility + "ProcessContent", "vendor:fontProperties");
            XElement font = styles.Element(Spreadsheet + "fonts")!.Element(Spreadsheet + "font")!;
            font.AddFirst(new XElement(Unknown + "fontProperties",
                new XElement(Spreadsheet + "b"), new XElement(Spreadsheet + "i")));
        });
        var options = new ExcelLoadOptions {
            OpenSettings = new OfficeOpenXmlLoadSettings {
                MarkupCompatibilityMode = OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts
            }
        };
        using ExcelDocument document = ExcelDocument.Load(input, options);
        ExcelSheet sheet = document.Sheets[0];
        Assert.True(sheet.Cell(1, 1).GetStyle().Bold);
        sheet.Cell(1, 2).SetValue(2);
        sheet.Cell(1, 2).SetBold(false);

        using var saved = new MemoryStream(document.ToBytes());
        using ExcelDocument reopened = ExcelDocument.Load(saved, options);
        Assert.True(reopened.Sheets[0].Cell(1, 1).GetStyle().Bold);
        ExcelCellStyleInfo edited = reopened.Sheets[0].Cell(1, 2).GetStyle();
        Assert.False(edited.Bold);
        Assert.True(edited.Italic);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void EditingAlignmentRetainsPropertiesInInheritedProcessContent(bool onWrappedFormat) {
        using MemoryStream input = CreateWorkbook(styles => {
            XNamespace properties = "urn:officeimo:test:format-properties";
            styles.SetAttributeValue(XNamespace.Xmlns + "vendor", Unknown.NamespaceName);
            styles.SetAttributeValue(XNamespace.Xmlns + "props", properties.NamespaceName);
            styles.SetAttributeValue(Compatibility + "Ignorable", onWrappedFormat ? "vendor" : "props");
            styles.SetAttributeValue(Compatibility + "ProcessContent", onWrappedFormat ? "vendor:entry" : "props:formatProperties");
            XElement format = styles.Element(Spreadsheet + "cellXfs")!.Element(Spreadsheet + "xf")!;
            format.Add(new XElement(properties + "formatProperties", new XElement(Spreadsheet + "alignment",
                new XAttribute("wrapText", "1"), new XAttribute("vertical", "top"))));
            if (onWrappedFormat) {
                var wrapper = new XElement(Unknown + "entry", new XAttribute(Compatibility + "Ignorable", "props"));
                format.SetAttributeValue(Compatibility + "ProcessContent", "props:formatProperties");
                format.ReplaceWith(wrapper);
                wrapper.Add(format);
            }
        });
        var options = new ExcelLoadOptions {
            OpenSettings = new OfficeOpenXmlLoadSettings {
                MarkupCompatibilityMode = OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts
            }
        };
        using ExcelDocument document = ExcelDocument.Load(input, options);
        document.Sheets[0].Cell(1, 1).SetHorizontalAlignment(ExcelHorizontalAlignment.Center);

        using var saved = new MemoryStream(document.ToBytes());
        using ExcelDocument reopened = ExcelDocument.Load(saved, options);
        uint index = reopened.Sheets[0].Cell(1, 1).GetStyle().StyleIndex;
        CellFormats formats = reopened.OpenXmlDocument.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.CellFormats!;
        var alignment = Assert.Single(formats.Elements<CellFormat>().ElementAt((int)index).Elements<Alignment>());
        Assert.Equal(HorizontalAlignmentValues.Center, alignment.Horizontal!.Value);
        Assert.True(alignment.WrapText!.Value);
        Assert.Equal(VerticalAlignmentValues.Top, alignment.Vertical!.Value);
    }

    [Fact]
    public void EditingConditionalColorKeepsPropertiesInInheritedProcessContent() {
        using MemoryStream input = CreateWorkbook(styles => {
            styles.SetAttributeValue(XNamespace.Xmlns + "vendor", Unknown.NamespaceName);
            styles.SetAttributeValue(Compatibility + "Ignorable", "vendor");
            styles.SetAttributeValue(Compatibility + "ProcessContent", "vendor:formatProperties");
            XElement formats = styles.Element(Spreadsheet + "dxfs")!;
            formats.Add(new XElement(Spreadsheet + "dxf", new XElement(Unknown + "formatProperties",
                new XElement(Spreadsheet + "font", new XElement(Spreadsheet + "b"),
                    new XElement(Spreadsheet + "color", new XAttribute("rgb", "FFFF0000"))))));
            formats.SetAttributeValue("count", 1);
        });
        using ExcelDocument document = OpenUnprocessed(input);
        ExcelSheet sheet = document.Sheets[0];
        var nativeRule = new ConditionalFormattingRule(new Formula("A1>0")) {
            Type = ConditionalFormatValues.Expression, FormatId = 0U, Priority = 1
        };
        sheet.WorksheetPart.Worksheet!.Append(new ConditionalFormatting(nativeRule) {
            SequenceOfReferences = new ListValue<StringValue> { InnerText = "A1" }
        });
        ExcelConditionalFormattingInfo initial = Assert.Single(sheet.GetConditionalFormattingRules("A1"));
        Assert.Equal("FFFF0000", initial.DifferentialFontColorArgb);

        sheet.SetConditionalFormattingColors(initial, OfficeColor.Parse("#0000FF"));

        using ExcelDocument reopened = OpenUnprocessed(new MemoryStream(document.ToBytes()));
        ExcelConditionalFormattingInfo edited = Assert.Single(reopened.Sheets[0].GetConditionalFormattingRules("A1"));
        Assert.Equal("FF0000FF", edited.DifferentialFontColorArgb);
        Assert.True(edited.DifferentialFontBold);
    }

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
        document.Sheets[0].SetCellStyleIndex(1, 1, 3U, save: false);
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

    [Theory]
    [InlineData("separate-cell-format-tables")]
    [InlineData("different-cell-format-entries")]
    [InlineData("different-number-format-tables")]
    public void CellStylesRefuseBranchDependentStyleIndexes(string layout) {
        using MemoryStream input = CreateWorkbook(styles => {
            styles.SetAttributeValue(XNamespace.Xmlns + "x14", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main");
            XElement formats = styles.Element(Spreadsheet + "cellXfs")!;
            if (layout == "different-cell-format-entries") {
                XElement format = formats.Element(Spreadsheet + "xf")!;
                XElement date = new(format);
                date.SetAttributeValue("numFmtId", 14);
                format.ReplaceWith(Branches(new XElement(format), date));
            } else if (layout == "different-number-format-tables") {
                formats.AddBeforeSelf(Branches(
                    CustomNumberFormats(164, "0.00"), CustomNumberFormats(164, "0.000")));
            } else {
                formats.ReplaceWith(Branches(new XElement(formats), new XElement(formats)));
            }
        });
        using ExcelDocument document = OpenUnprocessed(input);
        Stylesheet styles = document.OpenXmlDocument.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
        string original = styles.OuterXml;
        ExcelCell cell = document.Sheets[0].Cell(1, 1);

        if (layout == "different-number-format-tables") {
            Assert.Throws<NotSupportedException>(() => cell.SetNumberFormat("0.0000"));
        } else {
            Assert.Throws<NotSupportedException>(() => cell.SetBold());
        }
        Assert.Equal(original, styles.OuterXml);
        Assert.Equal(0U, cell.GetStyle().StyleIndex);

        static XElement Branches(XElement choice, XElement fallback) =>
            new(Compatibility + "AlternateContent",
                new XElement(Compatibility + "Choice", new XAttribute("Requires", "x14"), choice),
                new XElement(Compatibility + "Fallback", fallback));

        static XElement CustomNumberFormats(uint id, string code) =>
            new(Spreadsheet + "numFmts", new XElement(Spreadsheet + "numFmt",
                new XAttribute("numFmtId", id), new XAttribute("formatCode", code)));
    }

    [Fact]
    public void BatchKeepsBorrowedStylesCurrentAndPreservesDirectEdits() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).SetValue("Styled");
        var workbook = document.OpenXmlDocument.WorkbookPart!;
        Stylesheet styles = workbook.WorkbookStylesPart!.Stylesheet!;
        Font normal = styles.Fonts!.Elements<Font>().First();

        sheet.Batch(target => {
            target.Cell(1, 1).SetBold();
            uint index = target.Cell(1, 1).GetStyle().StyleIndex;
            CellFormat styled = styles.CellFormats!.Elements<CellFormat>().ElementAt((int)index);
            Assert.NotNull(styles.Fonts.Elements<Font>().ElementAt((int)styled.FontId!.Value).Bold);
            normal.FontName = new FontName { Val = "Consolas" };
        });

        using var input = new MemoryStream(document.ToBytes());
        using ExcelDocument reopened = OpenUnprocessed(input);
        Assert.True(reopened.Sheets[0].Cell(1, 1).GetStyle().Bold);
        Assert.Equal("Consolas", reopened.OpenXmlDocument.WorkbookPart!.WorkbookStylesPart!.Stylesheet!
            .Fonts!.Elements<Font>().First().FontName!.Val!.Value);
    }

    [Fact]
    public void FirstDeferredBorderEditInitializesAnEmptyBorderTable() {
        using MemoryStream input = CreateWorkbook(styles => styles.Element(Spreadsheet + "borders")!
            .ReplaceWith(new XElement(Spreadsheet + "borders", new XAttribute("count", 0))));
        using ExcelDocument document = ExcelDocument.Load(input);
        document.Sheets[0].Cell(1, 1).SetBorder(ExcelCellBorders.Left, ExcelBorderStyle.Thin);
        Assert.True(document.IsSdkDeferred);

        using var output = new MemoryStream(document.ToBytes());
        Assert.True(document.IsSdkDeferred);
        using ExcelDocument reopened = ExcelDocument.Load(output);
        Assert.Equal("thin", reopened.Sheets[0].Cell(1, 1).GetStyle().Border?.Left?.Style);
        Borders borders = reopened.OpenXmlDocument.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.Borders!;
        Assert.Equal(2U, borders.Count!.Value);
        Assert.Equal(2, borders.Elements<Border>().Count());
    }

    [Fact]
    public void UnloadedStylesheetRespectsTheOpenXmlCharacterLimit() {
        using MemoryStream input = CreateWorkbook(styles => styles.Add(new XComment(new string('a', 20_000))));
        using ExcelDocument document = OpenUnprocessed(input, maxCharacters: 8192);
        Assert.Throws<XmlException>(() => document.GetNamedStyles());
    }

    [Fact]
    public void StylesheetCharacterLimitAllowsMultibyteTextWithinTheLimit() {
        using MemoryStream input = CreateWorkbook(styles => styles.Add(new XComment(new string('界', 4_000))));
        using ExcelDocument document = OpenUnprocessed(input, maxCharacters: 8192);
        document.Sheets[0].Cell(1, 1).SetBold();

        using var output = new MemoryStream(document.ToBytes());
        using ExcelDocument reopened = OpenUnprocessed(output, maxCharacters: 8192);
        Assert.True(reopened.Sheets[0].Cell(1, 1).GetStyle().Bold);
    }

    [Fact]
    public void StreamingStylesheetValidationObservesCancellationDuringRead() {
        using var cancellation = new CancellationTokenSource();
        using var input = new CancelingStylesheetStream(cancellation);
        Assert.Throws<OperationCanceledException>(() => ExcelStylesheet.ValidateXml(input, cancellation.Token, maxCharacters: 8192));
    }

    [Fact]
    public void CustomNumberFormatsReuseExistingCodesAndAllocateAfterTheHighestSelectedId() {
        const string existing = "0.00 \"existing\"";
        const string newFormat = "0.00 \"new\"";
        using MemoryStream input = CreateWorkbook(styles => {
            styles.Element(Spreadsheet + "numFmts")?.Remove();
            styles.AddFirst(Alternate(new XElement(Spreadsheet + "numFmts", new XAttribute("count", 1),
                new XElement(Spreadsheet + "numFmt", new XAttribute("numFmtId", 240), new XAttribute("formatCode", existing)))));
        });
        using ExcelDocument document = OpenUnprocessed(input);
        _ = document.Inspect();
        ExcelSheet sheet = document.Sheets[0];
        sheet.Batch(batch => {
            batch.Cell(1, 1).SetNumberFormat(existing);
            batch.Cell(1, 2).SetValue(2).SetNumberFormat(newFormat);
            batch.Cell(1, 3).SetValue(3).SetNumberFormat(newFormat);
        });

        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(document.ToBytes()));
        ExcelSheet saved = reopened.Sheets[0];
        Assert.Equal((240U, existing), FormatAt(1));
        Assert.Equal((241U, newFormat), FormatAt(2));
        Assert.Equal((241U, newFormat), FormatAt(3));

        (uint, string?) FormatAt(int column) {
            ExcelCellStyleInfo style = saved.Cell(1, column).GetStyle();
            return (style.NumberFormatId, style.NumberFormatCode);
        }
    }

    [Fact]
    [Trait("Category", "Performance")]
    public void DistinctNumberFormatAllocationScalesWithBatchSize() {
        const int small = 1024;
        const int large = 4 * small;
        Measure(small);
        Measure(large);

        long smallTicks = Enumerable.Range(0, 3).Min(_ => Measure(small));
        long largeTicks = Enumerable.Range(0, 3).Min(_ => Measure(large));

        Assert.True(largeTicks < 8L * smallTicks,
            $"Allocating {large} distinct formats took {largeTicks} ticks; {small} formats took {smallTicks} ticks.");

        static long Measure(int count) {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            ExcelCell cell = sheet.Cell(1, 1).SetValue(1);
            _ = document.Inspect();
            string[] codes = Enumerable.Range(0, count).Select(index => $"0.00 \"unit {index}\"").ToArray();

            Stopwatch stopwatch = Stopwatch.StartNew();
            sheet.Batch(_ => {
                foreach (string code in codes) cell.SetNumberFormat(code);
            });
            stopwatch.Stop();
            Assert.Equal(codes.Last(), cell.GetStyle().NumberFormatCode);
            return stopwatch.ElapsedTicks;
        }
    }

    private sealed class CancelingStylesheetStream : MemoryStream {
        private readonly CancellationTokenSource _cancellation;

        internal CancelingStylesheetStream(CancellationTokenSource cancellation)
            : base(System.Text.Encoding.UTF8.GetBytes("<styleSheet />"), writable: false) {
            _cancellation = cancellation;
        }

        public override int Read(byte[] buffer, int offset, int count) {
            if (_cancellation.IsCancellationRequested) throw new InvalidOperationException("Read continued after cancellation.");
            int read = base.Read(buffer, offset, Math.Min(count, 1));
            _cancellation.Cancel();
            return read;
        }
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

    private static MemoryStream CreateWorkbook(Action<XElement> edit, Action<XElement>? editWorksheet = null) {
        using ExcelDocument document = ExcelDocument.Create();
        document.AddSheet("Data").Cell(1, 1).SetValue(1);
        var package = new MemoryStream();
        document.Save(package);
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            Rewrite(StylesPartName, edit);
            if (editWorksheet != null) Rewrite("xl/worksheets/sheet1.xml", editWorksheet);

            void Rewrite(string name, Action<XElement> update) {
                ZipArchiveEntry entry = archive.GetEntry(name)!;
                XDocument xml;
                using (Stream input = entry.Open()) xml = XDocument.Load(input);
                update(xml.Root!);
                entry.Delete();
                using Stream output = archive.CreateEntry(name).Open();
                xml.Save(output);
            }
        }
        package.Position = 0;
        return package;
    }
}

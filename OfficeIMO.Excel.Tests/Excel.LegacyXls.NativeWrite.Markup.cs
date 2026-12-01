using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel;
using OfficeIMO.Excel.LegacyXls;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Excel.LegacyXls.Write;
using System.Text;
using System.Xml;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    private const string LegacyXlsMarkupNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    private static ExcelGridCell GetLegacyXlsMarkupCell(ExcelSheet sheet) =>
        Assert.Single(ExcelWorksheetScan.Cells(sheet.GetOrCreateSheetData()));

    private static void AppendLegacyXlsCellFragment(ExcelGridCell cell, string xml) {
        byte[] bytes = Encoding.UTF8.GetBytes(xml);
        var fragment = OfficeXmlTree.Parse(bytes, bytes.Length, cell.Markup.Tree!.Namespaces);
        cell.Markup.InsertFragment(fragment, default, cell.Markup.LastChild);
    }

    [Fact]
    public void LegacyXls_NativeSave_RejectsProcessingInstructionsInSortState() {
        AssertNativeXlsSaveNotSupported("sort states", (_, sheet) => {
            sheet.Cell(1, 1).SetValue("Sort key");
            sheet.Cell(2, 1).SetValue(1);
            var sort = new SortState(new SortCondition { Reference = "A2:A2" }) { Reference = "A1:A2" };
            sort.Append(new OpenXmlMiscNode(XmlNodeType.ProcessingInstruction, "<?keep sort?>"));
            sheet.WorksheetPart.Worksheet!.Append(sort);
        });
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LegacyXls_NativeSave_RejectsProcessingInstructionsInRichText(bool inFontProperties) {
        AssertNativeXlsSaveNotSupported(inFontProperties ? "font properties" : "rich-text cell run metadata", (_, sheet) => {
            sheet.Cell(1, 1).SetValue("Text");
            ExcelGridCell cell = GetLegacyXlsMarkupCell(sheet);
            var properties = new RunProperties(new Bold());
            var run = new Run(properties, new Text("Text"));
            OpenXmlElement target = inFontProperties ? properties : run;
            target.Append(new OpenXmlMiscNode(XmlNodeType.ProcessingInstruction, "<?keep text?>"));
            ExcelGridMarkup.ClearChildren(cell.Markup);
            cell.ValueType = ExcelCellValueType.InlineString;
            AppendLegacyXlsCellFragment(cell, new InlineString(run).OuterXml);
        });
    }

    [Fact]
    public void LegacyXls_NativeSave_RejectsOversizedUnreferencedSharedString() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).SetValue("Text");
        SharedStringTablePart part = document.WorkbookPartRoot.SharedStringTablePart
            ?? document.WorkbookPartRoot.AddNewPart<SharedStringTablePart>();
        part.SharedStringTable = new SharedStringTable(new SharedStringItem(new Text("Text")),
            new SharedStringItem(new Text(new string('x', 32_768))));
        ExcelGridCell cell = GetLegacyXlsMarkupCell(sheet);
        ExcelGridMarkup.ClearChildren(cell.Markup);
        cell.ValueType = ExcelCellValueType.SharedString;
        cell.ValueText = "0";

        using var output = new MemoryStream();
        var limit = Assert.Throws<OfficeInspectionResourceLimitException>(() =>
            document.Save(output, new ExcelSaveOptions { Format = ExcelFileFormat.Xls }));
        Assert.Equal(nameof(ExcelReaderOptions.MaxSharedStringItemCharacters), limit.LimitName);
        Assert.Equal(0, output.Length);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void LegacyXls_NativeSave_RejectsChildMarkupInCellScalars(bool formula, bool duplicate) {
        string kind = formula ? "formula" : "value";
        AssertNativeXlsSaveNotSupported($"cell {kind} at A1", (_, sheet) => {
            sheet.Cell(1, 1).SetValue(1);
            SetMalformedLegacyXlsScalar(GetLegacyXlsMarkupCell(sheet), formula, duplicate);
        });
    }

    [Fact]
    public void LegacyXls_NativeSave_RejectsChildMarkupWhenPreservingNativeCells() {
        using var source = ExcelDocument.Create();
        source.AddSheet("Data").Cell(1, 1).SetValue(1);
        using var input = new MemoryStream(source.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls }));
        using var document = ExcelDocument.Load(input);
        SetMalformedLegacyXlsScalar(GetLegacyXlsMarkupCell(document.Sheets[0]), formula: false);
        using var output = new MemoryStream();

        var exception = Assert.Throws<NotSupportedException>(() => document.Save(output, ExcelFileFormat.Xls));

        Assert.Contains("cell value at A1", exception.Message);
        Assert.Equal(0, output.Length);
    }

    private static void SetMalformedLegacyXlsScalar(ExcelGridCell cell, bool formula, bool duplicate = false) {
        const string child = "<v:payload xmlns:v=\"urn:officeimo:cell-scalar-test\">2</v:payload>";
        string name = formula ? "f" : "v";
        ExcelGridMarkup.ClearChildren(cell.Markup);
        if (duplicate) AppendLegacyXlsCellFragment(cell, $"<{name} xmlns=\"{LegacyXlsMarkupNamespace}\">1</{name}>");
        AppendLegacyXlsCellFragment(cell, $"<{name} xmlns=\"{LegacyXlsMarkupNamespace}\">1{child}</{name}>");
        if (formula) cell.ValueText = "1";
    }

    [Theory]
    [InlineData(false, XmlNodeType.ProcessingInstruction)]
    [InlineData(false, XmlNodeType.Comment)]
    [InlineData(true, XmlNodeType.ProcessingInstruction)]
    public void LegacyXls_NativeSave_RejectsOpaqueMarkupInUntypedCellScalars(bool formula, XmlNodeType nodeType) {
        string kind = formula ? "formula" : "value";
        AssertNativeXlsSaveNotSupported($"cell {kind} at A1", (_, sheet) => {
            sheet.Cell(1, 1).SetValue(1);
            ExcelGridCell cell = GetLegacyXlsMarkupCell(sheet);
            string name = formula ? "f" : "v";
            string markup = nodeType == XmlNodeType.Comment ? "<!--keep scalar-->" : "<?keep scalar?>";
            ExcelGridMarkup.ClearChildren(cell.Markup);
            AppendLegacyXlsCellFragment(cell, $"<{name} xmlns=\"{LegacyXlsMarkupNamespace}\">1{markup}</{name}>");
            if (formula) cell.ValueText = "1";
        });
    }

    [Theory]
    [InlineData(null)]
    [InlineData("invalid-size")]
    public void LegacyXls_NativeSave_RejectsMalformedFontSize(string? sizeValue) {
        AssertNativeXlsSaveNotSupported("cell font sizes that are not numbers", (document, sheet) => {
            sheet.Cell(1, 1).SetValue("Font");
            Stylesheet styles = document.OpenXmlDocument.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
            Font font = styles.Fonts!.Elements<Font>().First();
            var size = new FontSize();
            if (sizeValue != null) size.SetAttribute(new OpenXmlAttribute("val", string.Empty, sizeValue));
            font.FontSize = size;
        });
    }

    [Theory]
    [InlineData("fontId", true)]
    [InlineData("fillId", true)]
    [InlineData("borderId", true)]
    [InlineData("numFmtId", false)]
    [InlineData("numFmtId", true)]
    public void LegacyXls_NativeSave_RejectsMalformedStyleReferences(string attribute, bool inherited) {
        AssertNativeXlsSaveNotSupported($"{attribute} '-1'", (document, sheet) => {
            sheet.Cell(1, 1).SetValue("Style").SetFontFamily("Arial");
            ExcelGridCell cell = GetLegacyXlsMarkupCell(sheet);
            Stylesheet styles = document.OpenXmlDocument.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
            CellFormat format = styles.CellFormats!.Elements<CellFormat>().ElementAt((int)cell.StyleIndex!.Value);
            if (inherited) {
                if (format.GetAttributes().Any(item => item.LocalName == attribute)) format.RemoveAttribute(attribute, string.Empty);
                format.FormatId = 0U;
                format = styles.CellStyleFormats!.Elements<CellFormat>().First();
            }
            format.SetAttribute(new OpenXmlAttribute(attribute, string.Empty, "-1"));
        });
    }

    [Fact]
    public void LegacyXls_NativeSave_RejectsMalformedParentFormatOnUntypedStyle() {
        AssertNativeXlsSaveNotSupported("xfId '-1' for Open XML style index 0", (document, sheet) => {
            sheet.Cell(1, 1).SetValue(1);
            Stylesheet styles = document.OpenXmlDocument.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
            var format = new OpenXmlUnknownElement("x", "xf", styles.NamespaceUri);
            format.SetAttribute(new OpenXmlAttribute("xfId", string.Empty, "-1"));
            styles.CellFormats!.PrependChild(format);
        });
    }

    [Theory]
    [InlineData("textRotation")]
    [InlineData("indent")]
    [InlineData("readingOrder")]
    public void LegacyXls_NativeSave_RejectsMalformedAlignmentValues(string attribute) {
        AssertNativeXlsSaveNotSupported($"{attribute} '-1' for Open XML style index", (document, sheet) => {
            sheet.Cell(1, 1).SetValue("Alignment").SetFontFamily("Arial");
            ExcelGridCell cell = GetLegacyXlsMarkupCell(sheet);
            Stylesheet styles = document.OpenXmlDocument.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
            CellFormat format = styles.CellFormats!.Elements<CellFormat>().ElementAt((int)cell.StyleIndex!.Value);
            var alignment = format.Alignment ??= new Alignment();
            alignment.SetAttribute(new OpenXmlAttribute(attribute, string.Empty, "-1"));
        });
    }

    [Fact]
    public void LegacyXls_NativeSave_RejectsMalformedCellStyleIndex() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).SetValue(1);
        GetLegacyXlsMarkupCell(sheet)
            .Markup.SetAttribute("s", "-1");

        var error = Assert.Throws<NotSupportedException>(() => LegacyXlsWriter.WriteWorkbook(document));

        Assert.Contains("cell style index '-1'", error.Message);
    }

    [Fact]
    public void LegacyXls_NativeSave_RejectsMalformedIndexedFontColor() {
        AssertNativeXlsSaveNotSupported("indexed", (document, sheet) => {
            sheet.Cell(1, 1).SetValue("Font").SetFontFamily("Arial");
            Stylesheet styles = document.OpenXmlDocument.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
            ExcelGridCell cell = GetLegacyXlsMarkupCell(sheet);
            uint fontId = styles.CellFormats!.Elements<CellFormat>().ElementAt((int)cell.StyleIndex!.Value).FontId!.Value;
            Font font = styles.Fonts!.Elements<Font>().ElementAt((int)fontId);
            font.RemoveAllChildren<Color>();
            var color = new Color();
            color.SetAttribute(new OpenXmlAttribute("indexed", string.Empty, "-1"));
            font.Append(color);
        });
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LegacyXls_NativeSave_RejectsChildMarkupInTextElements(bool rich) {
        AssertNativeXlsSaveNotSupported("text element", (_, sheet) => {
            sheet.Cell(1, 1).SetValue("Text");
            ExcelGridCell cell = GetLegacyXlsMarkupCell(sheet);
            cell.ValueType = ExcelCellValueType.InlineString;
            ExcelGridMarkup.ClearChildren(cell.Markup);
            const string text = "<x:t>A<v:payload xmlns:v=\"urn:officeimo:text-test\">B</v:payload></x:t>";
            AppendLegacyXlsCellFragment(cell, $"<x:is xmlns:x=\"{LegacyXlsMarkupNamespace}\">{(rich ? "<x:r>" + text + "</x:r>" : text)}</x:is>");
        });
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LegacyXls_NativeSave_EmptyCellTypeKeepsNumericValues(bool formula) {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).SetValue(42d);
        if (formula) sheet.Cell(1, 1).SetFormula("40+2");
        ExcelGridCell cell = GetLegacyXlsMarkupCell(sheet);
        cell.ValueText = "42";
        cell.Markup.SetAttribute("t", string.Empty);

        using var stream = new MemoryStream(document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls }));
        using var loaded = ExcelDocument.LoadLegacyXlsWithReport(stream);
        loaded.EnsureNoImportErrors();
        var worksheet = Assert.Single(loaded.Workbook.Worksheets);
        if (formula) {
            AssertNumericFormula(worksheet, 1, 42d, "40+2");
        } else {
            var reopenedCell = Assert.Single(worksheet.Cells);
            Assert.Equal(LegacyXlsCellValueKind.Number, reopenedCell.Kind);
            Assert.Equal(42d, reopenedCell.Value);
        }
    }

    [Fact]
    public void LegacyXls_NativeSave_RejectsUnrecognizedCellType() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).SetValue(42d);
        GetLegacyXlsMarkupCell(sheet).Markup.SetAttribute("t", "unknown");

        var error = Assert.Throws<FormatException>(() => LegacyXlsWriter.WriteWorkbook(document));
        Assert.Contains("Unrecognized worksheet cell type 'unknown'", error.Message);
    }

    [Theory]
    [InlineData("wrapText")]
    [InlineData("shrinkToFit")]
    public void LegacyXls_NativeSave_RejectsMalformedAlignmentFlags(string name) {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).SetValue("Alignment").SetFontFamily("Arial");
        uint styleIndex = GetLegacyXlsMarkupCell(sheet).StyleIndex!.Value;
        Stylesheet styles = document.OpenXmlDocument.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
        var format = styles.CellFormats!.Elements<CellFormat>().ElementAt((int)styleIndex);
        (format.Alignment ??= new Alignment()).SetAttribute(new OpenXmlAttribute(name, string.Empty, "bad"));

        Assert.Throws<FormatException>(() => LegacyXlsWriter.WriteWorkbook(document));
    }

    [Fact]
    public void LegacyXls_NativeSave_RejectsMalformedCalculationIterationCount() {
        AssertNativeXlsSaveNotSupported("workbook calculation properties", (document, sheet) => {
            sheet.Cell(1, 1).SetValue(1);
            var calculation = document.WorkbookRoot.CalculationProperties ??= new CalculationProperties();
            calculation.SetAttribute(new OpenXmlAttribute("iterateCount", string.Empty, "-1"));
        });
    }
}

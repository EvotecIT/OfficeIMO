using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using System.Xml;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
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
            Cell cell = sheet.WorksheetPart.Worksheet!.Descendants<Cell>().Single();
            var properties = new RunProperties(new Bold());
            var run = new Run(properties, new Text("Text"));
            OpenXmlElement target = inFontProperties ? properties : run;
            target.Append(new OpenXmlMiscNode(XmlNodeType.ProcessingInstruction, "<?keep text?>"));
            cell.RemoveAllChildren();
            cell.DataType = CellValues.InlineString;
            cell.Append(new InlineString(run));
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
        Cell cell = sheet.WorksheetPart.Worksheet!.Descendants<Cell>().Single();
        cell.RemoveAllChildren();
        cell.DataType = CellValues.SharedString;
        cell.Append(new CellValue("0"));

        using var output = new MemoryStream();
        var limit = Assert.Throws<OfficeInspectionResourceLimitException>(() =>
            document.Save(output, new ExcelSaveOptions { Format = ExcelFileFormat.Xls }));
        Assert.Equal(nameof(ExcelReaderOptions.MaxSharedStringItemCharacters), limit.LimitName);
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public void LegacyXls_NativeSave_RejectsMalformedCalculationIterationCount() {
        AssertNativeXlsSaveNotSupported("workbook calculation properties", (document, sheet) => {
            sheet.Cell(1, 1).SetValue(1);
            var calculation = document.WorkbookRoot.CalculationProperties ??= new CalculationProperties();
            calculation.SetAttribute(new OpenXmlAttribute("iterateCount", null, "-1"));
        });
    }
}

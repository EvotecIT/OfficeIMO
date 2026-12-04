using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CopyWorksheetFrom_MergesStylesInDestinationNamespace(bool strictDestination) {
        const string transitional = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        const string strict = "http://purl.oclc.org/ooxml/spreadsheetml/main";
        const string stylesPart = "xl/styles.xml";
        string sourcePath = Path.Combine(_directoryWithFiles, "StyleNamespaceSource.xlsx");
        string targetPath = Path.Combine(_directoryWithFiles, "StyleNamespaceTarget.xlsx");
        XNamespace targetNamespace = strictDestination ? strict : transitional;
        string sourceNamespace = strictDestination ? transitional : strict;

        using (var source = ExcelDocument.Create(sourcePath)) {
            source.AddSheet("Data").Cell(1, 1).SetValue(12.5).SetBold();
            source.Save();
        }

        using (SpreadsheetDocument source = SpreadsheetDocument.Open(sourcePath, true)) {
            Worksheet worksheet = GetWorksheetPartByNameForOperations(source, "Data").Worksheet;
            worksheet.Descendants<Cell>().Single().StyleIndex = 1U;
            worksheet.InsertAfter(CreateExpressionRule("A1", "A1>0", 0U, 1), worksheet.GetFirstChild<SheetData>());
            worksheet.Save();
        }

        using (ZipArchive source = ZipFile.Open(sourcePath, ZipArchiveMode.Update)) {
            PackageEntries.Write(source, stylesPart, $$"""
                <styleSheet xmlns="{{sourceNamespace}}" xmlns:s="{{sourceNamespace}}">
                  <numFmts count="1"><numFmt numFmtId="164" formatCode="0.000"/></numFmts>
                  <fonts count="1"><font><sz val="14"/><name val="Courier New"/></font></fonts>
                  <fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>
                    <fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/></patternFill></fill></fills>
                  <borders count="1"><border><left style="thin"><color rgb="FF112233"/></left></border></borders>
                  <cellStyleXfs count="1"><xf numFmtId="164" fontId="0" fillId="2" borderId="0"/></cellStyleXfs>
                  <cellXfs count="2"><xf xfId="0"/><xf xfId="0" numFmtId="164" fontId="0" fillId="2" borderId="0">
                    <s:alignment horizontal="right"/></xf></cellXfs>
                  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
                  <dxfs count="1"><dxf><font><b/></font></dxf></dxfs>
                </styleSheet>
                """);
        }

        using (var target = ExcelDocument.Create(targetPath)) {
            target.AddSheet("Existing").Cell(1, 1).SetValue(9).SetBold();
            target.Save();
        }

        if (strictDestination) {
            using ZipArchive target = ZipFile.Open(targetPath, ZipArchiveMode.Update);
            PackageEntries.Write(target, stylesPart, PackageEntries.ReadText(target, stylesPart).Replace(transitional, strict));
        }

        using (var source = ExcelDocument.Load(sourcePath, new ExcelLoadOptions { AccessMode = DocumentAccessMode.ReadOnly }))
        using (var target = ExcelDocument.Load(targetPath)) {
            target.CopyWorksheetFrom(source, "Data", "Imported", ExcelSheetNameValidationMode.Strict, new ExcelWorksheetCopyOptions {
                CopyMode = ExcelWorksheetCopyMode.Package
            });
            target.Save();
        }

        XElement styles;
        using (ZipArchive saved = ZipFile.OpenRead(targetPath)) {
            styles = XElement.Parse(PackageEntries.ReadText(saved, stylesPart));
        }
        Assert.All(styles.DescendantsAndSelf(), element => Assert.Equal(targetNamespace, element.Name.Namespace));
        Assert.DoesNotContain(styles.DescendantsAndSelf().Attributes(), attribute => attribute.IsNamespaceDeclaration && attribute.Value == sourceNamespace);

        using SpreadsheetDocument reopened = SpreadsheetDocument.Open(targetPath, false);
        Worksheet imported = GetWorksheetPartByNameForOperations(reopened, "Imported").Worksheet;
        Cell cell = imported.Descendants<Cell>().Single();
        Assert.Equal("12.5", cell.CellValue!.Text);
        XElement format = Entry("cellXfs", "xf", (int)cell.StyleIndex!.Value);
        XElement inherited = Entry("cellStyleXfs", "xf", (int)format.Attribute("xfId")!);
        int font = (int)format.Attribute("fontId")!;
        int fill = (int)format.Attribute("fillId")!;
        int border = (int)format.Attribute("borderId")!;
        int numberFormatId = (int)format.Attribute("numFmtId")!;
        int dxf = (int)imported.Descendants<ConditionalFormattingRule>().Single().FormatId!.Value;
        Assert.Equal("right", (string?)format.Element(targetNamespace + "alignment")?.Attribute("horizontal"));
        Assert.Equal(font, (int)inherited.Attribute("fontId")!);
        Assert.Equal("Courier New", (string?)Entry("fonts", "font", font).Element(targetNamespace + "name")?.Attribute("val"));
        Assert.Equal("FFFF0000", (string?)Entry("fills", "fill", fill).Descendants(targetNamespace + "fgColor").Single().Attribute("rgb"));
        Assert.Equal("FF112233", (string?)Entry("borders", "border", border).Descendants(targetNamespace + "color").Single().Attribute("rgb"));
        XElement numberFormat = styles.Element(targetNamespace + "numFmts")!.Elements(targetNamespace + "numFmt")
            .Single(entry => (int)entry.Attribute("numFmtId")! == numberFormatId);
        Assert.Equal("0.000", (string?)numberFormat.Attribute("formatCode"));
        Assert.NotNull(Entry("dxfs", "dxf", dxf).Descendants(targetNamespace + "b").SingleOrDefault());

        XElement Entry(string table, string name, int index) =>
            styles.Element(targetNamespace + table)!.Elements(targetNamespace + name).ElementAt(index);
    }
}

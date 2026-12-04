using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using Xm = DocumentFormat.OpenXml.Office.Excel;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Fact]
    public void TemplateCopy_RewritesRecognizedExtensionFormulas() {
        using var created = ExcelDocument.Create();
        created.AddSheet("Template").AddSparklines("Template!A1:A2", "B1");
        using var document = EditSheetPartAndLoad(created, "Template", part => {
            OpenXmlElement extensions = part.Worksheet.ChildElements.Single(element => element.LocalName == "extLst");
            X14.SparklineGroup sparklineGroup = Assert.Single(extensions.Descendants<X14.SparklineGroup>());
            sparklineGroup.InsertBefore(new Xm.Formula("Template!$A$1:$A$2"), sparklineGroup.GetFirstChild<X14.Sparklines>());
            sparklineGroup.DateAxis = true;
            var validation = new X14.DataValidation(
                new X14.DataValidationForumla1(new Xm.Formula("Template!A1")), new Xm.ReferenceSequence("C1"));
            var formatting = new X14.ConditionalFormatting(
                new X14.ConditionalFormattingRule(new Xm.Formula("Template!A1>0")) {
                    Type = ConditionalFormatValues.Expression, Priority = 1, Id = "{91D89B06-E47D-42C6-9088-E873D84008F2}"
                }, new Xm.ReferenceSequence("D1"));
            var payload = new OpenXmlUnknownElement("v", "settings", "urn:officeimo:test:vendor");
            payload.SetAttribute(new OpenXmlAttribute("formula", string.Empty, "Template!A1"));
            extensions.Append(
                new Extension(new X14.DataValidations(validation) { Count = 1U }) { Uri = "{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}" },
                new Extension(new X14.ConditionalFormattings(formatting)) { Uri = "{78C0D931-6437-407D-A8EE-F0AAD7539E65}" },
                new Extension(payload) { Uri = "urn:officeimo:test:vendor" });
        });
        ExcelSheet template = document["Template"];

        template.CopyTemplateWorksheet("Copy");

        using var saved = new MemoryStream();
        document.Save(saved);
        saved.Position = 0;
        using var reopened = ExcelDocument.Load(saved);
        Assert.Equal("Template!A1:A2", Assert.Single(reopened["Template"].GetSparklines()).DataRange);
        ExcelSheet copy = reopened["Copy"];
        Assert.Equal("'Copy'!A1:A2", Assert.Single(copy.GetSparklines()).DataRange);
        using Stream markup = copy.SdkWorksheetPart().GetStream(FileMode.Open, FileAccess.Read);
        XDocument xml = XDocument.Load(markup);
        XNamespace x14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
        XNamespace xm = "http://schemas.microsoft.com/office/excel/2006/main";
        Assert.Equal("'Copy'!$A$1:$A$2", Assert.Single(Assert.Single(xml.Descendants(x14 + "sparklineGroup")).Elements(xm + "f")).Value);
        Assert.Equal("'Copy'!A1", Assert.Single(Assert.Single(xml.Descendants(x14 + "dataValidation")).Descendants(xm + "f")).Value);
        Assert.Equal("'Copy'!A1>0", Assert.Single(Assert.Single(xml.Descendants(x14 + "cfRule")).Descendants(xm + "f")).Value);
        Assert.Equal("Template!A1", (string?)Assert.Single(xml.Descendants(XName.Get("settings", "urn:officeimo:test:vendor"))).Attribute("formula"));
    }

    [Fact]
    public void TemplateCopy_RepairsWhitespaceHeaderInCopiedTable() {
        using var created = ExcelDocument.Create();
        ExcelSheet authored = created.AddSheet("Template");
        authored.Cell(1, 1).SetValue("Header");
        authored.Cell(2, 1).SetValue(7);
        authored.AddTable("A1:A2", hasHeader: true, name: "TemplateTable", ExcelTableStyle.TableStyleMedium2);
        ExcelGridCell header = ExcelWorksheetScan.Cells(authored.GetWorksheetGridIncludingPendingCells()).Single(cell => cell.Reference == "A1");
        header.ValueText = null;
        header.ValueType = ExcelCellValueType.InlineString;
        var inline = header.GetOrCreateInlineString();
        var text = inline.Append(inline.CreateElement(OfficeXmlNamespaces.SpreadsheetML, "t"));
        text.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
        text.SetInnerText(" ");
        using var document = EditSheetPartAndLoad(created, "Template", part =>
            Assert.Single(Assert.Single(part.TableDefinitionParts).Table!.TableColumns!.Elements<TableColumn>()).Name = " ");
        ExcelSheet template = document["Template"];

        template.CopyTemplateWorksheet("Copy");

        using var saved = new MemoryStream();
        document.Save(saved);
        saved.Position = 0;
        using var reopened = ExcelDocument.Load(saved);
        ExcelSheet copy = reopened["Copy"];
        Table copied = Assert.Single(copy.SdkWorksheetPart().TableDefinitionParts).Table;
        Assert.Equal("Column1", Assert.Single(copied.TableColumns!.Elements<TableColumn>()).Name?.Value);
        Assert.Equal(7, copy.Cell(2, 1).GetValue<int>());
    }

    [Fact]
    public void Sparklines_DeleteRowsKeepsHandlesWithSurvivingGroups() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        ExcelSparklineGroup removed = sheet.AddSparklines("A1:B1", "C1");
        ExcelSparklineGroup surviving = sheet.AddSparklines("A2:B2", "C2");

        sheet.DeleteRows(1);
        surviving.Type = ExcelSparklineType.Column;
        removed.Type = ExcelSparklineType.Stacked;
        Assert.Equal(ExcelSparklineType.Column, surviving.Type);

        using var saved = new MemoryStream();
        document.Save(saved);
        saved.Position = 0;
        using var reopened = ExcelDocument.Load(saved);
        ExcelSparklineInfo result = Assert.Single(reopened["Data"].GetSparklines());
        Assert.Equal("C1", result.LocationRange);
        Assert.Equal("A1:B1", result.DataRange);
        Assert.Equal(ExcelSparklineType.Column, result.Type);
    }

    [Fact]
    public void Sparklines_RolledBackRowDeletionRestoresBothHandles() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        ExcelSparklineGroup first = sheet.AddSparklines("A1:B1", "C1");
        ExcelSparklineGroup second = sheet.AddSparklines("A2:B2", "C2");
        using var cancellation = new CancellationTokenSource();

        Assert.ThrowsAny<OperationCanceledException>(() => sheet.ApplyTransactionalMutation(token => {
            sheet.DeleteRows(1);
            Assert.Equal("C1", Assert.Single(sheet.GetSparklines()).LocationRange);
            cancellation.Cancel();
            token.ThrowIfCancellationRequested();
        }, 0, new ExcelMutationPlanOptions(), cancellation.Token));

        first.Type = ExcelSparklineType.Column;
        second.Type = ExcelSparklineType.Stacked;
        using var saved = new MemoryStream();
        document.Save(saved);
        saved.Position = 0;
        using var reopened = ExcelDocument.Load(saved);
        Assert.Collection(reopened["Data"].GetSparklines(),
            item => Assert.Equal(("C1", ExcelSparklineType.Column), (item.LocationRange, item.Type)),
            item => Assert.Equal(("C2", ExcelSparklineType.Stacked), (item.LocationRange, item.Type)));
    }

    [Fact]
    public void Sparklines_RejectsChangesToReadOnlyWorkbook() {
        using var source = new MemoryStream();
        using (var original = ExcelDocument.Create()) {
            original.AddSheet("Data").AddSparklines("A1:B1", "C1");
            original.Save(source);
        }

        source.Position = 0;
        using var document = ExcelDocument.Load(source, new ExcelLoadOptions { AccessMode = DocumentAccessMode.ReadOnly });
        ExcelSheet sheet = document["Data"];
        Assert.Throws<IOException>(() => sheet.RemoveSparklines("C1"));
        Assert.Equal("C1", Assert.Single(sheet.GetSparklines()).LocationRange);
    }

    [Fact]
    public void Sparklines_PruningEmptyGroupKeepsRemainingHandle() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.AddSparklines("A1:B1", "C1");
        ExcelSparklineGroup remaining = sheet.AddSparklines("A2:B2", "C2");

        sheet.ClearRange("C1:C1", ExcelClearOptions.Sparklines);
        Assert.Equal(0, sheet.RemoveSparklines("C1"));
        remaining.Type = ExcelSparklineType.Stacked;

        using var saved = new MemoryStream();
        document.Save(saved);
        saved.Position = 0;
        using var reopened = ExcelDocument.Load(saved);
        ExcelSparklineInfo item = Assert.Single(reopened["Data"].GetSparklines());
        Assert.Equal(("C2", ExcelSparklineType.Stacked), (item.LocationRange, item.Type));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Sparklines_ClearingLastGroupKeepsExtensionListComments(bool openSdk) {
        const string sheetPart = "xl/worksheets/sheet1.xml";
        XNamespace main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        using var source = new MemoryStream();
        using (var original = ExcelDocument.Create()) {
            original.AddSheet("Data").AddSparklines("A1:B1", "C1");
            original.Save(source);
        }
        using (var zip = new ZipArchive(source, ZipArchiveMode.Update, leaveOpen: true)) {
            using Stream entry = zip.GetEntry(sheetPart)!.Open();
            XDocument xml = XDocument.Load(entry);
            XElement extensions = xml.Root!.Element(main + "extLst")!;
            extensions.AddBeforeSelf(new XComment("keep before sparkline extensions"));
            extensions.AddFirst(new XComment("keep inside sparkline extensions"));
            entry.Position = 0;
            entry.SetLength(0);
            xml.Save(entry);
        }

        source.Position = 0;
        using var document = ExcelDocument.Load(source);
        if (openSdk) _ = document.WorkbookPartRoot;
        Assert.Equal(1, document["Data"].ClearSparklines());
        using var saved = new MemoryStream();
        document.Save(saved);
        saved.Position = 0;
        using var reopened = ExcelDocument.Load(saved);
        Assert.Empty(reopened["Data"].GetSparklines());
        saved.Position = 0;
        using var output = new ZipArchive(saved, ZipArchiveMode.Read, leaveOpen: true);
        using Stream worksheet = output.GetEntry(sheetPart)!.Open();
        XDocument result = XDocument.Load(worksheet);
        Assert.Equal(new[] { "keep before sparkline extensions", "keep inside sparkline extensions" },
            result.Root!.DescendantNodes().OfType<XComment>().Select(comment => comment.Value));
    }

    [Fact]
    public void SaveAsPdf_PivotInspectionIncludesPendingOutputCell() {
        using var input = new MemoryStream();
        using (ExcelDocument original = ExcelDocument.Create()) {
            ExcelSheet source = original.AddSheet("Sales");
            source.Cell(1, 1).SetValue("Region");
            source.Cell(1, 2).SetValue("Revenue");
            source.Cell(2, 1).SetValue("North");
            source.Cell(2, 2).SetValue(100);
            source.AddPivotTable("A1:B2", "D1", new ExcelPivotTableOptions {
                Name = "RevenuePivot", RowFields = new[] { "Region" },
                DataFields = new[] { new ExcelPivotDataField("Revenue", ExcelPivotDataFunction.Sum, "Total Revenue") }
            });
            original.Save(input);
        }

        input.Position = 0;
        using ExcelDocument document = ExcelDocument.Load(input);
        ExcelSheet sheet = document["Sales"];
        Assert.Equal("RevenuePivot", Assert.Single(sheet.GetPivotTablesWithoutRenderedCells()));
        sheet.Cell(1, 4).SetValue("PersistedPivotLabel");
        Assert.Empty(sheet.GetPivotTablesWithoutRenderedCells());

        using var pdfStream = new MemoryStream();
        document.SaveAsPdf(pdfStream, new ExcelPdfExportOptions());
        using PdfPigDocument pdf = PdfPigDocument.Open(pdfStream.ToArray());
        Assert.Contains(pdf.GetPages().SelectMany(page => page.GetWords()), word => word.Text == "PersistedPivotLabel");

        using var saved = new MemoryStream();
        document.Save(saved);
        saved.Position = 0;
        using ExcelDocument reopened = ExcelDocument.Load(saved);
        Assert.Empty(reopened["Sales"].GetPivotTablesWithoutRenderedCells());
        Assert.Equal("PersistedPivotLabel", reopened["Sales"].Cell(1, 4).GetValue<string>());
    }
}

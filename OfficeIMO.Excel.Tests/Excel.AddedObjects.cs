using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AddedPageBreak_ReturnsAttachedObjectAndRejectsAReplacement(bool rowBreak) {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Data");
        ExcelPageBreak pageBreak = rowBreak
            ? sheet.AddManualRowPageBreak(4) : sheet.AddManualColumnPageBreak(4);
        Assert.Same(sheet, pageBreak.Sheet);
        Assert.Equal(rowBreak, pageBreak.IsRowBreak);
        Assert.Equal(4, pageBreak.Index);
        using var output = new MemoryStream();
        document.Save(output);
        using (var package = SpreadsheetDocument.Open(new MemoryStream(output.ToArray()), false))
            Assert.Empty(new OpenXmlValidator().Validate(package));
        using (var loaded = ExcelDocument.Load(new MemoryStream(output.ToArray()))) {
            var rows = rowBreak ? loaded.Sheets[0].GetManualRowPageBreaks() : loaded.Sheets[0].GetManualColumnPageBreaks();
            Assert.Equal(new[] { 4 }, rows);
        }
        pageBreak.Remove();
        ExcelPageBreak replacement = rowBreak
            ? sheet.AddManualRowPageBreak(4) : sheet.AddManualColumnPageBreak(4);
        Assert.Throws<InvalidOperationException>(() => pageBreak.Remove());
        Assert.Throws<InvalidOperationException>(() => pageBreak.Index);
        Assert.Equal(4, replacement.Index);
        replacement.Remove();
        Assert.Empty(rowBreak ? sheet.GetManualRowPageBreaks() : sheet.GetManualColumnPageBreaks());
    }

    [Fact]
    public void PageBreakHandlesFollowStructuralEditsAndPreserveExcelAuthoredMarkup() {
        string path = Path.Combine(AppContext.BaseDirectory, "Documents", "BasicExcel.xlsx");
        using var source = new MemoryStream(File.ReadAllBytes(path));
        XDocument original = ReadSecondWorksheet(source.ToArray());
        using var document = ExcelDocument.Load(source);
        ExcelSheet sheet = document.Sheets[1];
        sheet.Cell(2, 2).SetValue("Pending");
        ExcelPageBreak row = sheet.AddManualRowPageBreak(4, save: false);
        ExcelPageBreak column = sheet.AddManualColumnPageBreak(4, save: false);
        sheet.InsertRows(2);
        sheet.InsertColumns(2);
        Assert.Equal(5, row.Index);
        Assert.Equal(5, column.Index);

        byte[] bytes = document.ToBytes();
        using var reopened = ExcelDocument.Load(new MemoryStream(bytes));
        ExcelSheet saved = reopened.Sheets[1];
        Assert.Equal("Pending", saved.Cell(3, 3).GetValue<string>());
        Assert.Equal(new[] { 5 }, saved.GetManualRowPageBreaks());
        Assert.Equal(new[] { 5 }, saved.GetManualColumnPageBreaks());
        XName uid = XName.Get("uid", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision");
        XAttribute originalUid = Assert.Single(original.Root!.Attributes(uid));
        Assert.Equal(originalUid.Value, (string?)ReadSecondWorksheet(bytes).Root!.Attribute(uid));

        Assert.True(sheet.RemoveManualRowPageBreak(5, save: false));
        sheet.AddManualRowPageBreak(5, save: false);
        Assert.Throws<InvalidOperationException>(() => row.Remove());
        Assert.True(sheet.ClearManualColumnPageBreaks(save: false));
        Assert.Throws<InvalidOperationException>(() => column.Index);

        static XDocument ReadSecondWorksheet(byte[] package) {
            using var archive = new ZipArchive(new MemoryStream(package));
            using Stream xml = archive.GetEntry("xl/worksheets/sheet2.xml")!.Open();
            return XDocument.Load(xml);
        }
    }

    [Fact]
    public void DeferredPageBreakHandleRemovesTheShiftedBreakAfterAnUncachedWorksheetEdit() {
        using var document = ExcelDocument.Create();
        document.SheetCachingEnabled = false;
        ExcelSheet sheet = document.AddSheet("Data");
        ExcelPageBreak original = sheet.AddManualRowPageBreak(10);
        Assert.True(document.IsSdkDeferred);

        sheet.SetComment(1, 1, "Note");
        Assert.False(document.IsSdkDeferred);
        ExcelSheet alias = document["Data"];
        Assert.NotSame(sheet, alias);
        alias.InsertRows(2);
        alias.AddManualRowPageBreak(10);
        original.Remove();

        using var reopened = ExcelDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Equal(new[] { 10 }, reopened["Data"].GetManualRowPageBreaks());
    }

    [Fact]
    public void PageBreakHandlesStayOwnedDuringPendingCellEditsAndRejectReusedIndices() {
        string path = Path.Combine(AppContext.BaseDirectory, "Documents", "BasicExcel.xlsx");
        using var document = ExcelDocument.Load(new MemoryStream(File.ReadAllBytes(path)));
        ExcelSheet sheet = document.Sheets[1];
        Assert.True(document.IsSdkDeferred);
        sheet.Cell(2, 2).SetValue("Pending");
        ExcelPageBreak first = sheet.AddManualRowPageBreak(10, save: false);
        ExcelPageBreak duplicate = sheet.AddManualRowPageBreak(10, save: false);
        Assert.Equal(10, first.Index);
        Assert.Equal(10, duplicate.Index);
        Assert.True(sheet.ClearManualRowPageBreaks(save: false));
        ExcelPageBreak replacement = sheet.AddManualRowPageBreak(10, save: false);
        Assert.Throws<InvalidOperationException>(() => duplicate.Remove());
        Assert.Throws<InvalidOperationException>(() => first.Index);
        Assert.Equal(10, replacement.Index);
        Assert.True(document.IsSdkDeferred);

        using var reread = ExcelDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Equal(new[] { 10 }, reread.Sheets[1].GetManualRowPageBreaks());
        Assert.Equal("Pending", reread.Sheets[1].Cell(2, 2).GetValue<string>());
    }

    [Fact]
    public void OwnedPageBreakIsWrittenBeforeAnOpaqueExtensionWithoutPrintSettings() {
        string path = Path.Combine(AppContext.BaseDirectory, "Documents", "BasicExcel.xlsx");
        const string sheetPart = "xl/worksheets/sheet2.xml";
        XNamespace spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        XNamespace vendor = "urn:page-break-order-proof";
        using var source = new MemoryStream();
        byte[] fixture = File.ReadAllBytes(path);
        source.Write(fixture, 0, fixture.Length);
        using (var archive = new ZipArchive(source, ZipArchiveMode.Update, leaveOpen: true)) {
            var entry = archive.GetEntry(sheetPart)!;
            XDocument xml;
            using (Stream contents = entry.Open()) xml = XDocument.Load(contents);
            xml.Root!.Element(spreadsheet + "pageMargins")?.Remove();
            var extensions = xml.Root.Element(spreadsheet + "extLst");
            if (extensions == null) {
                extensions = new XElement(spreadsheet + "extLst");
                xml.Root.Add(extensions);
            }
            extensions.Add(new XElement(spreadsheet + "ext", new XAttribute("uri", "{25AE6E8D-2AFE-4379-8CEC-D98FB3B25521}"),
                new XElement(vendor + "marker", "unchanged")));
            entry.Delete();
            using Stream replacement = archive.CreateEntry(sheetPart).Open();
            xml.Save(replacement);
        }

        using var document = ExcelDocument.Load(new MemoryStream(source.ToArray()));
        Assert.True(document.IsSdkDeferred);
        document.Sheets[1].AddManualRowPageBreak(10, save: false);
        byte[] saved = document.ToBytes();
        using var workbook = ExcelDocument.Load(new MemoryStream(saved));
        Assert.Equal(new[] { 10 }, workbook.Sheets[1].GetManualRowPageBreaks());
        using var savedPackage = new ZipArchive(new MemoryStream(saved));
        using Stream savedSheet = savedPackage.GetEntry(sheetPart)!.Open();
        XElement markup = XDocument.Load(savedSheet).Root!;
        Assert.Equal(spreadsheet + "extLst", markup.Element(spreadsheet + "rowBreaks")!.ElementsAfterSelf().Single().Name);
        Assert.Equal("unchanged", (string?)markup.Descendants(vendor + "marker").Single());
    }

    [Fact]
    public void ReadOnlyWorksheetWithoutPageBreaksAllowsNoOpRemovalAndClear() {
        string path = Path.Combine(AppContext.BaseDirectory, "Documents", "BasicExcel.xlsx");
        using var document = ExcelDocument.Load(path, new ExcelLoadOptions { AccessMode = DocumentAccessMode.ReadOnly });
        ExcelSheet sheet = document.Sheets[1];
        Assert.False(sheet.RemoveManualRowPageBreak(4));
        Assert.False(sheet.RemoveManualColumnPageBreak(4));
        Assert.False(sheet.ClearManualPageBreaks());
    }

    [Fact]
    public void AddedMacro_ReturnsTheAttachedOpaqueProjectAndRejectsReplacement() {
        using var document = ExcelDocument.Create();
        document.AddSheet("Data");
        ExcelMacroProject project = document.AddMacro(new byte[] { 1, 2, 3 });
        Assert.Same(document, project.Document);
        Assert.EndsWith("vbaProject.bin", project.PartUri, StringComparison.Ordinal);
        using var savedPackage = new MemoryStream();
        document.Save(savedPackage, new ExcelSaveOptions { DisableFastPackageWriter = true });
        Assert.Equal(new byte[] { 1, 2, 3 }, project.ToBytes());
        using var reopened = ExcelDocument.Load(new MemoryStream(savedPackage.ToArray(), writable: false));
        Assert.Equal(new byte[] { 1, 2, 3 }, reopened.ExtractMacros());
        using var source = new MemoryStream(new byte[] { 4, 5 });
        ExcelMacroProject replacement = document.AddMacro(source);
        Assert.True(source.CanRead);
        Assert.Throws<InvalidOperationException>(() => project.ToBytes());
        Assert.Throws<InvalidOperationException>(() => project.Remove());
        Assert.Equal(new byte[] { 4, 5 }, replacement.ToBytes());
        replacement.Remove();
        Assert.Empty(document.ExtractMacros());
        Assert.Throws<InvalidOperationException>(() => replacement.ToBytes());
    }

    [Fact]
    public void AddedIgnoredErrorRegionAndBackLinks_ReturnTheirCreatedMetadata() {
        using var document = ExcelDocument.Create();
        var first = document.AddSheet("First");
        document.AddSheet("Second");
        ExcelIgnoredErrorRegionInfo region = first.AddIgnoredErrorRegion(new[] { "a1:b4" }, ExcelIgnoredErrorKind.NumberStoredAsText);
        Assert.Equal(new[] { "A1:B4" }, region.Ranges);
        Assert.Equal(ExcelIgnoredErrorKind.NumberStoredAsText, region.Errors);
        Assert.Equal(region.Ranges, Assert.Single(first.GetIgnoredErrorRegions()).Ranges);
        var toc = document.AddTableOfContents(styled: false);
        var links = document.AddBackLinksToToc(toc.Name);
        Assert.Equal(new[] { "First", "Second" }, links.Keys.Select(sheet => sheet.Name).OrderBy(name => name));
        foreach (var link in links) {
            Assert.False(link.Value.IsExternal);
            Assert.Equal(link.Key.GetHyperlinks()["A2"].Target, link.Value.Target);
            Assert.Contains(toc.Name, link.Value.Target, StringComparison.Ordinal);
        }
        using var loaded = ExcelDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Equal(2, loaded.Sheets.Where(sheet => sheet.Name != toc.Name).Sum(sheet => sheet.GetHyperlinks().Count));
    }
    [Fact]
    public void CustomProperties_ReturnAttachedValuesAndKeepDictionaryContracts() {
        using var document = ExcelDocument.Create();
        document.AddSheet("Data");
        var properties = document.CustomProperties;
        var supplied = new ExcelCustomProperty { Value = "Draft", PropertyType = ExcelCustomPropertyType.Text };
        var added = properties.Add(" Workflow ", supplied);
        Assert.Same(supplied, added);
        Assert.Same(added, properties["Workflow"]);
        var pair = new KeyValuePair<string, ExcelCustomProperty>("Reviewer",
            new ExcelCustomProperty { Value = "First", PropertyType = ExcelCustomPropertyType.Text });
        Assert.Same(pair.Value, properties.Add(pair));
        ((IDictionary<string, ExcelCustomProperty>)properties).Add("Dictionary",
            new ExcelCustomProperty { Value = "Present", PropertyType = ExcelCustomPropertyType.Text });
        ((ICollection<KeyValuePair<string, ExcelCustomProperty>>)properties).Add(
            new KeyValuePair<string, ExcelCustomProperty>("Collection",
                new ExcelCustomProperty { Value = "Present", PropertyType = ExcelCustomPropertyType.Text }));
        added.Value = "Reviewed";
        pair.Value.Value = "Second";
        using var loaded = ExcelDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Equal("Reviewed", loaded.CustomProperties["Workflow"].Text);
        Assert.Equal("Second", loaded.CustomProperties["Reviewer"].Text);
        Assert.Equal("Present", loaded.CustomProperties["Dictionary"].Text);
        Assert.Equal("Present", loaded.CustomProperties["Collection"].Text);
    }

}

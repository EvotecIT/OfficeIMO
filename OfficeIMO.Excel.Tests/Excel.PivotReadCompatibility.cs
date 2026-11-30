using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    private static ExcelPivotTable AddCompatibilityTestPivot(ExcelDocument document) {
        ExcelSheet sheet = document.AddSheet("Sales");
        WritePivotSource(sheet, "Region", "Product", "Sales", 4);
        return sheet.AddPivotTable("A1:C4", "F2", new ExcelPivotTableOptions {
            Name = "SalesPivot",
            RowFields = new[] { "Region" },
            DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum, "Revenue") },
            SaveSourceData = true
        });
    }

    [Fact]
    public void StrictPivotPartsSupportLookupRefreshAndSourceUpdate() {
        using var input = new MemoryStream();
        const double expectedTotal = 60d;
        using (var original = ExcelDocument.Create()) {
            ExcelPivotTable pivot = AddCompatibilityTestPivot(original);
            pivot.Sheet.MaterializePivotTable(pivot.Name);
            original.Save(input);
        }

        using (var archive = new ZipArchive(input, ZipArchiveMode.Update, leaveOpen: true)) {
            string[] parts = archive.Entries.Where(entry => entry.Name.StartsWith("pivot", StringComparison.Ordinal)
                && entry.Name.EndsWith(".xml", StringComparison.Ordinal)).Select(entry => entry.FullName).ToArray();
            Assert.True(parts.Length == 3, string.Join(", ", archive.Entries.Select(entry => entry.FullName)));
            foreach (string part in parts) {
                ZipArchiveEntry entry = archive.GetEntry(part)!;
                string xml;
                using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
                entry.Delete();
                using var writer = new StreamWriter(archive.CreateEntry(part).Open());
                writer.Write(xml.Replace("http://schemas.openxmlformats.org/spreadsheetml/2006/main", "http://purl.oclc.org/ooxml/spreadsheetml/main")
                    .Replace("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "http://purl.oclc.org/ooxml/officeDocument/relationships"));
            }
        }

        input.Position = 0;
        using var saved = new MemoryStream();
        using (var document = ExcelDocument.Load(input)) {
            ExcelSheet sheet = document["Sales"];
            Assert.Equal(expectedTotal, sheet.GetPivotData("SalesPivot", "Revenue").Value);
            sheet.MaterializePivotTable("SalesPivot");
            Assert.Equal(expectedTotal, sheet.GetPivotData("SalesPivot", "Revenue").Value);
            sheet.UpdatePivotTableSource("SalesPivot", sheet, "A1:C5");
            document.Save(saved);
        }
        using var reopened = ExcelDocument.Load(saved);
        Assert.Equal("A1:C5", Assert.Single(reopened.GetPivotTables()).SourceRange);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AuthoredPivotHandleReadsTheCurrentNameAfterAnSdkEdit(bool saveToFileFirst) {
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO-Pivot-" + Guid.NewGuid() + ".xlsx");
        try {
            using var document = ExcelDocument.Create();
            ExcelPivotTable pivot = AddCompatibilityTestPivot(document);
            if (saveToFileFirst) document.Save(path);
            var part = document.OpenXmlDocument.WorkbookPart!.WorksheetParts.Single().PivotTableParts.Single();
            part.PivotTableDefinition!.Name = "RenamedPivot";

            Assert.Equal("RenamedPivot", pivot.Name);
            pivot.Sheet.MaterializePivotTable(pivot.Name);
            Assert.Equal(ExcelCellDataKind.Number, pivot.Sheet.GetPivotData(pivot.Name, "Revenue").Kind);
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Theory]
    [InlineData(null)]
    [InlineData(999U)]
    public void PivotRefreshAcceptsOmittedCountsAndRejectsExplicitMismatches(uint? count) {
        using var document = ExcelDocument.Create();
        ExcelPivotTable pivot = AddCompatibilityTestPivot(document);
        var part = pivot.Sheet.WorksheetPart.PivotTableParts.Single();
        var definition = part.PivotTableDefinition!;
        if (count is uint explicitCount) {
            definition.PivotFields!.Count = explicitCount;
            CommitPivotFixture(definition);
            Assert.Throws<InvalidOperationException>(() => pivot.Sheet.MaterializePivotTable("SalesPivot"));
            Assert.Equal(explicitCount, part.PivotTableDefinition!.PivotFields!.Count!.Value);
        } else {
            definition.PivotFields!.Count = null;
            definition.DataFields!.Count = null;
            CommitPivotFixture(definition);
            var cache = part.PivotTableCacheDefinitionPart!.PivotCacheDefinition!;
            cache.CacheFields!.Count = null;
            CommitPivotFixture(cache);
            pivot.Sheet.MaterializePivotTable("SalesPivot");
            Assert.Equal(ExcelCellDataKind.Number, pivot.Sheet.GetPivotData("SalesPivot", "Revenue").Kind);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ExposedRecordsReadHonorsThePartLimitBeforeChangingTheSource(bool loadSdkRoot) {
        const int limit = 4096;
        using var input = new MemoryStream();
        using (var original = ExcelDocument.Create()) {
            AddCompatibilityTestPivot(original);
            original.Save(input);
        }

        using var document = ExcelDocument.Load(input, new ExcelLoadOptions {
            OpenSettings = new OfficeOpenXmlLoadSettings { MaxCharactersInPart = limit }
        });
        ExcelSheet sheet = document["Sales"];
        var records = document.OpenXmlDocument.WorkbookPart!.WorksheetParts.Single().PivotTableParts.Single()
            .PivotTableCacheDefinitionPart!.PivotTableCacheRecordsPart!;
        if (loadSdkRoot) {
            var padding = new DocumentFormat.OpenXml.OpenXmlUnknownElement("v", "padding", "urn:example:padding");
            padding.SetAttribute(new DocumentFormat.OpenXml.OpenXmlAttribute("", "value", "", new string('x', limit)));
            records.PivotCacheRecords!.AppendChild(padding);
        } else {
            records.UnloadRootElement();
            string markup = "<pivotCacheRecords xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
                + new string(' ', limit) + "</pivotCacheRecords>";
            using var replacement = new MemoryStream(Encoding.UTF8.GetBytes(markup));
            records.FeedData(replacement);
        }

        var error = Assert.Throws<XmlException>(() => sheet.UpdatePivotTableSource("SalesPivot", sheet, "A1:C5"));
        Assert.Contains("configured character limit", error.Message, StringComparison.Ordinal);
        Assert.Equal("A1:C4", Assert.Single(document.GetPivotTables()).SourceRange);
    }

    [Fact]
    public void RestoringExposedCacheBytesInvalidatesTheTypedPivotView() {
        using var document = ExcelDocument.Create();
        ExcelPivotTable pivot = AddCompatibilityTestPivot(document);
        var cache = document.OpenXmlDocument.WorkbookPart!.WorksheetParts.Single().PivotTableParts.Single().PivotTableCacheDefinitionPart!;
        byte[] originalCache = ReadPivotFixtureBytes(cache);
        Assert.Equal("A1:C5", pivot.Sheet.UpdatePivotTableSource(pivot.Name, pivot.Sheet, "A1:C5").SourceRange);

        cache.UnloadRootElement();
        using var restored = new MemoryStream(originalCache);
        cache.FeedData(restored);

        Assert.Equal(3, pivot.Sheet.MaterializePivotTable(pivot.Name).SourceRecordCount);
    }

    [Theory]
    [InlineData("refresh", 3)]
    [InlineData("source", 0)]
    [InlineData("rows", 0)]
    public void CacheReplacementClearsOldRowsFromBothCompatibilityBranches(string operation, int expectedRecords) {
        using var document = ExcelDocument.Create();
        ExcelPivotTable pivot = AddCompatibilityTestPivot(document);
        var records = document.OpenXmlDocument.WorkbookPart!.WorksheetParts.Single().PivotTableParts.Single()
            .PivotTableCacheDefinitionPart!.PivotTableCacheRecordsPart!;
        WrapFirstCacheRecord(records);

        switch (operation) {
            case "refresh": pivot.Sheet.MaterializePivotTable(pivot.Name); break;
            case "source": pivot.Sheet.UpdatePivotTableSource(pivot.Name, pivot.Sheet, "A1:C5"); break;
            case "rows": pivot.Sheet.InsertRows(1); break;
        }

        using Stream output = records.GetStream(FileMode.Open, FileAccess.Read);
        XElement root = XElement.Load(output);
        XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        XElement alternate = Assert.Single(root.Elements(mc + "AlternateContent"));
        Assert.Empty(alternate.Descendants(root.Name.Namespace + "r"));
        Assert.Single(alternate.Descendants(XName.Get("preserved", "urn:example:pivot")));
        Assert.Equal(expectedRecords, root.Elements(root.Name.Namespace + "r").Count());
        Assert.Equal(expectedRecords, (int?)root.Attribute("count"));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ExposedCompatibilityRecordsDistinguishReorderingFromTypeReplacement(bool replaceItem) {
        using var input = new MemoryStream();
        using (var original = ExcelDocument.Create()) {
            AddCompatibilityTestPivot(original);
            var part = original.OpenXmlDocument.WorkbookPart!.WorksheetParts.Single().PivotTableParts.Single();
            WrapFirstCacheRecord(part.PivotTableCacheDefinitionPart!.PivotTableCacheRecordsPart!, mixedRecord: true);
            original.Save(input);
        }

        using var document = ExcelDocument.Load(input, PivotCompatibilityLoadOptions());
        ExcelSheet sheet = document["Sales"];
        var records = document.OpenXmlDocument.WorkbookPart!.WorksheetParts.Single().PivotTableParts.Single()
            .PivotTableCacheDefinitionPart!.PivotTableCacheRecordsPart!;
        byte[] before = ReadPivotFixtureBytes(records);
        var row = records.PivotCacheRecords!.FirstChild!;
        if (replaceItem) {
            row.ReplaceChild(new DocumentFormat.OpenXml.Spreadsheet.NumberItem { Val = 42d }, row.FirstChild!);
            using var saved = new MemoryStream();
            document.Save(saved, new ExcelSaveOptions { SafePreflight = true });
            XElement output = ReadSavedPivotXml(saved, records.Uri.OriginalString.TrimStart('/'));
            XElement alternate = Assert.Single(output.Elements(PivotCompatibility + "AlternateContent"));
            XElement selected = alternate.Element(PivotCompatibility + "Choice")!.Elements(output.Name.Namespace + "r").Single();
            Assert.Equal(new[] { "n", "s", "n" }, selected.Elements().Select(cell => cell.Name.LocalName));
            Assert.Equal(42d, (double?)selected.Elements().First().Attribute("v"));
            XElement fallback = alternate.Element(PivotCompatibility + "Fallback")!.Elements(output.Name.Namespace + "r").Single();
            Assert.Equal("East", (string?)fallback.Elements().First().Attribute("v"));
            return;
        }
        var last = row.LastChild!;
        last.Remove();
        row.PrependChild(last);

        var error = Assert.Throws<NotSupportedException>(() => sheet.UpdatePivotTableSource("SalesPivot", sheet, "A1:C5"));
        Assert.Contains("reorder", error.Message, StringComparison.Ordinal);
        Assert.Equal(before, ReadPivotFixtureBytes(records));
    }

    [Fact]
    public void ExposedCompatibilityViewCanRemoveASourceRelationshipAttribute() {
        using var input = new MemoryStream();
        using (var original = ExcelDocument.Create()) {
            AddCompatibilityTestPivot(original);
            var part = original.OpenXmlDocument.WorkbookPart!.WorksheetParts.Single().PivotTableParts.Single()
                .PivotTableCacheDefinitionPart!;
            XElement root;
            using (Stream source = part.GetStream(FileMode.Open, FileAccess.Read)) root = XElement.Load(source);
            var cacheSource = root.Element(root.Name.Namespace + "cacheSource")!;
            XNamespace relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            cacheSource.Element(root.Name.Namespace + "worksheetSource")!.SetAttributeValue(relationships + "id", "rIdSource");
            cacheSource.ReplaceWith(WrapCompatibilityChild(root, cacheSource));
            WritePivotFixture(root, part);
            original.Save(input);
        }

        using var document = ExcelDocument.Load(input, PivotCompatibilityLoadOptions());
        var cache = document.OpenXmlDocument.WorkbookPart!.WorksheetParts.Single().PivotTableParts.Single()
            .PivotTableCacheDefinitionPart!.PivotCacheDefinition!;
        Assert.Equal("rIdSource", cache.CacheSource!.WorksheetSource!.Id!.Value);
        cache.CacheSource.WorksheetSource.Id = null;

        Assert.Equal(3, document["Sales"].MaterializePivotTable("SalesPivot").SourceRecordCount);
    }

    private static ExcelLoadOptions PivotCompatibilityLoadOptions() => new() {
        OpenSettings = new OfficeOpenXmlLoadSettings {
            MarkupCompatibilityMode = OfficeOpenXmlMarkupCompatibilityMode.ProcessLoadedPartsOnly,
            MarkupCompatibilityTargetVersion = OfficeOpenXmlFileFormatVersion.Office2010
        }
    };

    private static void WrapFirstCacheRecord(DocumentFormat.OpenXml.Packaging.OpenXmlPart part, bool mixedRecord = false) {
        XElement root;
        using (Stream source = part.GetStream(FileMode.Open, FileAccess.Read)) root = XElement.Load(source);
        XNamespace main = root.Name.Namespace;
        XElement first = root.Elements(main + "r").First();
        if (mixedRecord) first.ReplaceNodes(
            new XElement(main + "s", new XAttribute("v", "East")),
            new XElement(main + "s", new XAttribute("v", "A")),
            new XElement(main + "n", new XAttribute("v", "10")));
        XElement wrapper = WrapCompatibilityChild(root, first);
        wrapper.Elements().Last().Add(new XElement(root.Name.Namespace + "extLst",
            new XElement(root.Name.Namespace + "ext", new XAttribute("uri", "urn:example:pivot"),
                new XElement(XName.Get("preserved", "urn:example:pivot")))));
        first.ReplaceWith(wrapper);
        WritePivotFixture(root, part);
    }

    private static XElement WrapCompatibilityChild(XElement root, XElement child) {
        XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        root.SetAttributeValue(XNamespace.Xmlns + "x14", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main");
        return new XElement(mc + "AlternateContent",
            new XElement(mc + "Choice", new XAttribute("Requires", "x14"), new XElement(child)),
            new XElement(mc + "Fallback", new XElement(child)));
    }

    private static void WritePivotFixture(XElement root, DocumentFormat.OpenXml.Packaging.OpenXmlPart part) {
        using var replacement = new MemoryStream();
        using (XmlWriter writer = XmlWriter.Create(replacement, new XmlWriterSettings { NewLineHandling = NewLineHandling.Entitize }))
            root.Save(writer);
        replacement.Position = 0;
        part.FeedData(replacement);
    }
}

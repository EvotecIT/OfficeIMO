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
    [InlineData(null)]
    [InlineData(999U)]
    public void PivotRefreshAcceptsOmittedCountsAndRejectsExplicitMismatches(uint? count) {
        using var created = ExcelDocument.Create();
        AddCompatibilityTestPivot(created);
        using var document = SdkPackageSnapshot.EditAndLoad(created, package => {
            var part = package.WorkbookPart!.WorksheetParts.Single().PivotTableParts.Single();
            var definition = part.PivotTableDefinition!;
            if (count is uint explicitCount) {
                definition.PivotFields!.Count = explicitCount;
            } else {
                definition.PivotFields!.Count = null;
                definition.DataFields!.Count = null;
                part.PivotTableCacheDefinitionPart!.PivotCacheDefinition!.CacheFields!.Count = null;
            }
        });
        ExcelSheet sheet = document["Sales"];
        if (count is uint expectedCount) {
            Assert.Throws<InvalidOperationException>(() => sheet.MaterializePivotTable("SalesPivot"));
            var saved = sheet.SdkWorksheetPart().PivotTableParts.Single();
            Assert.Equal(expectedCount, saved.PivotTableDefinition!.PivotFields!.Count!.Value);
        } else {
            sheet.MaterializePivotTable("SalesPivot");
            Assert.Equal(ExcelCellDataKind.Number, sheet.GetPivotData("SalesPivot", "Revenue").Kind);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RecordsReadHonorsThePartLimitBeforeChangingTheSource(bool paddingElement) {
        const int limit = 4096;
        byte[] input;
        using (var original = ExcelDocument.Create()) {
            AddCompatibilityTestPivot(original);
            input = SdkPackageSnapshot.Edit(original, package => {
                var records = package.WorkbookPart!.WorksheetParts.Single().PivotTableParts.Single()
                    .PivotTableCacheDefinitionPart!.PivotTableCacheRecordsPart!;
                if (paddingElement) {
                    var padding = new DocumentFormat.OpenXml.OpenXmlUnknownElement("v", "padding", "urn:example:padding");
                    padding.SetAttribute(new DocumentFormat.OpenXml.OpenXmlAttribute("", "value", "", new string('x', limit)));
                    records.PivotCacheRecords!.AppendChild(padding);
                } else {
                    string markup = "<pivotCacheRecords xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
                        + new string(' ', limit) + "</pivotCacheRecords>";
                    using var replacement = new MemoryStream(Encoding.UTF8.GetBytes(markup));
                    records.FeedData(replacement);
                }
            });
        }

        using var document = ExcelDocument.Load(new MemoryStream(input), new ExcelLoadOptions {
            PackageOptions = new OfficeOpenXmlPackageOptions { MaxCharactersInPart = limit }
        });
        ExcelSheet sheet = document["Sales"];
        // The pivot reader applies the part limit through XmlReaderSettings.MaxCharactersInDocument.
        var error = Assert.Throws<XmlException>(() => sheet.UpdatePivotTableSource("SalesPivot", sheet, "A1:C5"));
        Assert.Contains("MaxCharactersInDocument", error.Message, StringComparison.Ordinal);
        Assert.Equal("A1:C4", Assert.Single(document.GetPivotTables()).SourceRange);
    }

    [Theory]
    [InlineData("refresh", 3)]
    [InlineData("source", 0)]
    [InlineData("rows", 0)]
    public void CacheReplacementClearsOldRowsFromBothCompatibilityBranches(string operation, int expectedRecords) {
        using var created = ExcelDocument.Create();
        AddCompatibilityTestPivot(created);
        using var document = SdkPackageSnapshot.EditAndLoad(created, package =>
            WrapFirstCacheRecord(package.WorkbookPart!.WorksheetParts.Single().PivotTableParts.Single()
                .PivotTableCacheDefinitionPart!.PivotTableCacheRecordsPart!));
        ExcelSheet sheet = document["Sales"];

        switch (operation) {
            case "refresh": sheet.MaterializePivotTable("SalesPivot"); break;
            case "source": sheet.UpdatePivotTableSource("SalesPivot", sheet, "A1:C5"); break;
            case "rows": sheet.InsertRows(1); break;
        }

        using var saved = SdkPackageSnapshot.Open(document);
        var records = saved.WorkbookPart.WorksheetParts.Single().PivotTableParts.Single()
            .PivotTableCacheDefinitionPart!.PivotTableCacheRecordsPart!;
        using Stream output = records.GetStream(FileMode.Open, FileAccess.Read);
        XElement root = XElement.Load(output);
        XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        XElement alternate = Assert.Single(root.Elements(mc + "AlternateContent"));
        Assert.Empty(alternate.Descendants(root.Name.Namespace + "r"));
        Assert.Single(alternate.Descendants(XName.Get("preserved", "urn:example:pivot")));
        Assert.Equal(expectedRecords, root.Elements(root.Name.Namespace + "r").Count());
        Assert.Equal(expectedRecords, (int?)root.Attribute("count"));
    }

    private static ExcelLoadOptions PivotCompatibilityLoadOptions() => new() {
        PackageOptions = new OfficeOpenXmlPackageOptions {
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

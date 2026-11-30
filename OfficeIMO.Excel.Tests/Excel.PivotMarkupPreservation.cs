using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Fact]
    public void PivotSourceEditPreservesUnrecognizedCacheExtensionOnSaveAndReopen() {
        using var original = new MemoryStream();
        using (var document = ExcelDocument.Create()) {
            ExcelSheet sheet = document.AddSheet("Sales");
            WritePivotSource(sheet, "Region", "Product", "Sales", 4);
            sheet.AddPivotTable("A1:C4", "F2", new ExcelPivotTableOptions {
                Name = "SalesPivot",
                RowFields = new[] { "Region" },
                DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum) },
                SaveSourceData = true
            });
            document.Save(original);
        }

        XNamespace main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        XNamespace vendor = "urn:example:pivot-extension";
        const string uri = "{A9193631-AD70-4EB5-BB99-556E8FB64E73}";
        string[] pivotParts;
        using (var package = new ZipArchive(original, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry[] entries = package.Entries.Where(entry =>
                (entry.Name.StartsWith("pivotCacheDefinition", StringComparison.Ordinal)
                    || entry.Name.StartsWith("pivotCacheRecords", StringComparison.Ordinal))
                && entry.Name.EndsWith(".xml", StringComparison.Ordinal)).ToArray();
            Assert.Equal(2, entries.Length);
            pivotParts = entries.Select(entry => entry.FullName).ToArray();
            foreach (ZipArchiveEntry part in entries) {
                XDocument payload;
                using (Stream stream = part.Open()) payload = XDocument.Load(stream);
                payload.Root!.SetAttributeValue(XNamespace.Xmlns + "x", null);
                payload.Root.SetAttributeValue("xmlns", main.NamespaceName);
                payload.Root.Add(new XElement(main + "extLst", new XElement(main + "ext",
                    new XAttribute("uri", uri), new XAttribute(XNamespace.Xmlns + "x", vendor.NamespaceName), new XComment("Retain this extension note"),
                    new XElement(vendor + "cacheState", new XAttribute(vendor + "version", "17"), "retain me"))));
                string partName = part.FullName;
                part.Delete();
                using Stream replacement = package.CreateEntry(partName).Open();
                payload.Save(replacement, System.Xml.Linq.SaveOptions.DisableFormatting);
            }
        }

        original.Position = 0;
        using var updated = new MemoryStream();
        using (var document = ExcelDocument.Load(original)) {
            ExcelSheet sheet = document["Sales"];
            sheet.UpdatePivotTableSource("SalesPivot", sheet, "A1:C5");
            sheet.MaterializePivotTable("SalesPivot");
            document.Save(updated);
        }

        using (var reopened = ExcelDocument.Load(updated)) {
            ExcelPivotTableInfo pivot = Assert.Single(reopened.GetPivotTables());
            Assert.Equal("A1:C5", pivot.SourceRange);
            Assert.True(pivot.SaveSourceData);
        }
        updated.Position = 0;
        using var saved = new ZipArchive(updated, ZipArchiveMode.Read, leaveOpen: true);
        foreach (string part in pivotParts) {
            using Stream savedPart = saved.GetEntry(part)!.Open();
            XElement savedRoot = XDocument.Load(savedPart).Root!;
            XElement extension = Assert.Single(savedRoot.Element(main + "extLst")!.Elements(main + "ext"), e => (string?)e.Attribute("uri") == uri);
            XElement state = Assert.Single(extension.Elements(vendor + "cacheState"));
            Assert.Equal(vendor, state.GetNamespaceOfPrefix("x"));
            Assert.Equal("17", (string?)state.Attribute(vendor + "version"));
            Assert.Equal("retain me", state.Value);
            Assert.Equal("Retain this extension note", Assert.Single(extension.Nodes().OfType<XComment>()).Value);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PivotNameEditedThroughOpenXmlDocumentSurvivesPackageSerialization(bool editPartStream) {
        using var input = new MemoryStream();
        using (var original = ExcelDocument.Create()) {
            ExcelSheet sheet = original.AddSheet("Sales");
            WritePivotSource(sheet, "Region", "Product", "Sales", 3);
            sheet.AddPivotTable("A1:C4", "F2", new ExcelPivotTableOptions {
                Name = "SalesPivot",
                RowFields = new[] { "Region" },
                DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum, "Revenue") }
            });
            sheet.MaterializePivotTable("SalesPivot");
            original.Save(input);
        }

        using var saved = new MemoryStream();
        using (var document = ExcelDocument.Load(input)) {
            Assert.Equal(ExcelCellDataKind.Number, document["Sales"].GetPivotData("SalesPivot", "Revenue").Kind);
            var part = document.OpenXmlDocument.WorkbookPart!.WorksheetParts.SelectMany(item => item.PivotTableParts).Single();
            if (editPartStream) {
                part.UnloadRootElement();
                XDocument definition;
                using (Stream stream = part.GetStream(FileMode.Open, FileAccess.Read)) definition = XDocument.Load(stream);
                definition.Root!.SetAttributeValue("name", "RenamedPivot");
                using var replacement = new MemoryStream();
                definition.Save(replacement, System.Xml.Linq.SaveOptions.DisableFormatting);
                replacement.Position = 0;
                part.FeedData(replacement);
            } else {
                part.PivotTableDefinition!.Name = "RenamedPivot";
                Assert.Equal("RenamedPivot", Assert.Single(document.GetPivotTables()).Name);
            }
            // Serialize the live package even though the edit did not mark it dirty.
            document.Save(saved, new ExcelSaveOptions { SafePreflight = true });
        }
        using var reopened = ExcelDocument.Load(saved);
        Assert.Equal("RenamedPivot", Assert.Single(reopened.GetPivotTables()).Name);
    }

    [Theory]
    [InlineData(OfficeOpenXmlFileFormatVersion.Office2007, "E2:F3", false, false)]
    [InlineData(OfficeOpenXmlFileFormatVersion.Office2010, "H2:I3", false, false)]
    [InlineData(OfficeOpenXmlFileFormatVersion.Office2021, "H2:I3", true, true)]
    public void PivotMaterializesTheSelectedAlternateContentAndRetainsBothBranches(
        OfficeOpenXmlFileFormatVersion version, string expectedLocation, bool newerNamespace, bool exposeSdk) {
        using var input = new MemoryStream();
        using (var document = ExcelDocument.Create()) {
            ExcelSheet sheet = document.AddSheet("Sales");
            WritePivotSource(sheet, "Region", "Product", "Sales", 3);
            sheet.AddPivotTable("A1:C4", "E2", new ExcelPivotTableOptions {
                Name = "SalesPivot",
                RowFields = new[] { "Region" },
                DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum, "Revenue") }
            });
            document.Save(input);
        }

        using (var package = new ZipArchive(input, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry part = Assert.Single(package.Entries,
                entry => entry.Name.StartsWith("pivotTable", StringComparison.Ordinal) && entry.Name.EndsWith(".xml", StringComparison.Ordinal));
            XDocument definition;
            using (Stream stream = part.Open()) definition = XDocument.Load(stream);
            XNamespace main = definition.Root!.Name.Namespace;
            XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
            definition.Root.SetAttributeValue(XNamespace.Xmlns + "choiceVersion", newerNamespace
                ? "http://schemas.microsoft.com/office/spreadsheetml/2020/pivotNov2020"
                : "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main");
            XElement original = definition.Root.Element(main + "location")!;
            original.SetAttributeValue("ref", "E2:F3");
            var choice = new XElement(original);
            choice.SetAttributeValue("ref", "H2:I3");
            original.ReplaceWith(new XElement(mc + "AlternateContent",
                new XElement(mc + "Choice", new XAttribute("Requires", "choiceVersion"), choice),
                new XElement(mc + "Fallback", new XElement(original))));
            string partName = part.FullName;
            part.Delete();
            using Stream replacement = package.CreateEntry(partName).Open();
            definition.Save(replacement, System.Xml.Linq.SaveOptions.DisableFormatting);
        }

        input.Position = 0;
        using var loaded = ExcelDocument.Load(input, new ExcelLoadOptions {
            OpenSettings = new OfficeOpenXmlLoadSettings {
                MarkupCompatibilityMode = OfficeOpenXmlMarkupCompatibilityMode.ProcessLoadedPartsOnly,
                MarkupCompatibilityTargetVersion = version
            }
        });
        Assert.Equal(expectedLocation, Assert.Single(loaded.GetPivotTables()).Location);
        ExcelSheet sales = loaded["Sales"];
        string pivotName = "SalesPivot";
        if (exposeSdk) {
            var definition = loaded.OpenXmlDocument.WorkbookPart!.WorksheetParts.Single().PivotTableParts.Single().PivotTableDefinition!;
            Assert.Equal(expectedLocation, definition.Location!.Reference!.Value);
            definition.Name = pivotName = "RenamedPivot";
        }
        string outputRange = sales.MaterializePivotTable(pivotName).OutputRange;
        Assert.StartsWith(expectedLocation.Split(':')[0] + ":", outputRange, StringComparison.Ordinal);
        Assert.Equal(ExcelCellDataKind.Number, sales.GetPivotData(pivotName, "Revenue").Kind);

        using var saved = new MemoryStream();
        loaded.Save(saved);
        using var archive = new ZipArchive(saved, ZipArchiveMode.Read, leaveOpen: true);
        ZipArchiveEntry savedPart = Assert.Single(archive.Entries,
            entry => entry.Name.StartsWith("pivotTable", StringComparison.Ordinal) && entry.Name.EndsWith(".xml", StringComparison.Ordinal));
        using Stream savedXml = savedPart.Open();
        XElement root = XDocument.Load(savedXml).Root!;
        XNamespace compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        XElement alternate = Assert.Single(root.Elements(compatibility + "AlternateContent"));
        string? choiceRange = (string?)alternate.Element(compatibility + "Choice")?.Element(root.Name.Namespace + "location")?.Attribute("ref");
        string? fallbackRange = (string?)alternate.Element(compatibility + "Fallback")?.Element(root.Name.Namespace + "location")?.Attribute("ref");
        bool selectedChoice = version != OfficeOpenXmlFileFormatVersion.Office2007;
        Assert.Equal(pivotName, (string?)root.Attribute("name"));
        Assert.Equal(selectedChoice ? outputRange : "H2:I3", choiceRange);
        Assert.Equal(selectedChoice ? "E2:F3" : outputRange, fallbackRange);
    }
}

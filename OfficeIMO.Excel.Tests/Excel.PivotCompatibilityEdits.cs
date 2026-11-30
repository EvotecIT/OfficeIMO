using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    private static readonly XNamespace PivotCompatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";

    [Fact]
    public void PivotColumnInsertionShiftsTheSelectedLocationAndKeepsTheFallback() {
        using var input = new MemoryStream();
        string partName;
        string before;
        using (var original = ExcelDocument.Create()) {
            ExcelPivotTable pivot = AddCompatibilityTestPivot(original);
            before = pivot.Sheet.MaterializePivotTable(pivot.Name).OutputRange;
            PivotTablePart part = original.OpenXmlDocument.WorkbookPart!.WorksheetParts.Single().PivotTableParts.Single();
            partName = part.Uri.OriginalString.TrimStart('/');
            XElement root = ReadPivotXml(part);
            XElement location = root.Element(root.Name.Namespace + "location")!;
            location.ReplaceWith(WrapCompatibilityChild(root, location));
            WritePivotFixture(root, part);
            original.Save(input);
        }

        using var document = ExcelDocument.Load(input, PivotCompatibilityLoadOptions());
        ExcelSheet sheet = document["Sales"];
        Assert.Equal(before, Assert.Single(document.GetPivotTables()).Location);
        sheet.InsertColumns(5, 2);
        string? moved = Assert.Single(document.GetPivotTables()).Location;
        Assert.StartsWith("H2:", moved, StringComparison.Ordinal);
        Assert.Equal(60d, sheet.GetPivotData("SalesPivot", "Revenue").Value);

        using var saved = new MemoryStream();
        document.Save(saved);
        XElement output = ReadSavedPivotXml(saved, partName);
        XElement wrapper = Assert.Single(output.Elements(PivotCompatibility + "AlternateContent"));
        XName locationName = output.Name.Namespace + "location";
        Assert.Equal(moved, (string?)wrapper.Element(PivotCompatibility + "Choice")!.Element(locationName)!.Attribute("ref"));
        Assert.Equal(before, (string?)wrapper.Element(PivotCompatibility + "Fallback")!.Element(locationName)!.Attribute("ref"));
    }

    [Fact]
    public void PivotProcessContentProjectsLocationAndPreservesBothVendorWrappers() {
        using var input = new MemoryStream();
        XNamespace vendor = "urn:example:content";
        string partName;
        using (var original = ExcelDocument.Create()) {
            ExcelPivotTable pivot = AddCompatibilityTestPivot(original);
            pivot.Sheet.MaterializePivotTable(pivot.Name);
            PivotTablePart part = original.OpenXmlDocument.WorkbookPart!.WorksheetParts.Single().PivotTableParts.Single();
            partName = part.Uri.OriginalString.TrimStart('/');
            XElement root = ReadPivotXml(part);
            XElement location = root.Element(root.Name.Namespace + "location")!;
            root.SetAttributeValue(XNamespace.Xmlns + "v", vendor.NamespaceName);
            root.SetAttributeValue(PivotCompatibility + "Ignorable", "v");
            root.SetAttributeValue(PivotCompatibility + "ProcessContent", "v:wrapper");
            var decoy = new XElement(location);
            decoy.SetAttributeValue("ref", "A40:B45");
            location.ReplaceWith(new XElement(vendor + "hidden", decoy), new XElement(vendor + "wrapper", new XElement(location)));
            WritePivotFixture(root, part);
            original.Save(input);
        }

        using var document = ExcelDocument.Load(input, PivotCompatibilityLoadOptions());
        ExcelSheet sheet = document["Sales"];
        Assert.Equal(60d, sheet.GetPivotData("SalesPivot", "Revenue").Value);
        PivotTablePart exposed = document.OpenXmlDocument.WorkbookPart!.WorksheetParts.Single().PivotTableParts.Single();
        Assert.StartsWith("F2:", exposed.PivotTableDefinition!.Location!.Reference!.Value, StringComparison.Ordinal);
        string range = sheet.MaterializePivotTable("SalesPivot").OutputRange;
        using var saved = new MemoryStream();
        document.Save(saved);
        XElement output = ReadSavedPivotXml(saved, partName);
        XName savedLocation = output.Name.Namespace + "location";
        Assert.Equal("A40:B45", (string?)output.Element(vendor + "hidden")!.Element(savedLocation)!.Attribute("ref"));
        Assert.Equal(range, (string?)output.Element(vendor + "wrapper")!.Element(savedLocation)!.Attribute("ref"));
    }

    [Theory]
    [InlineData("none")]
    [InlineData("inside")]
    [InlineData("outside")]
    public void PivotManualGroupingKeepsFieldGroupInTheSelectedCacheBranch(string trailingExtension) {
        using var input = new MemoryStream();
        string partName;
        using (var original = ExcelDocument.Create()) {
            AddCompatibilityTestPivot(original);
            PivotTableCacheDefinitionPart cache = original.OpenXmlDocument.WorkbookPart!.WorksheetParts.Single()
                .PivotTableParts.Single().PivotTableCacheDefinitionPart!;
            partName = cache.Uri.OriginalString.TrimStart('/');
            XElement root = ReadPivotXml(cache);
            XNamespace main = root.Name.Namespace;
            XElement field = root.Element(main + "cacheFields")!.Elements(main + "cacheField").First();
            XElement items = field.Element(main + "sharedItems")!;
            XElement wrapper = WrapCompatibilityChild(root, items);
            XElement originalFallback = wrapper.Element(PivotCompatibility + "Fallback")!;
            originalFallback.Element(main + "sharedItems")!.ReplaceNodes(new XElement(main + "s", new XAttribute("v", "Fallback")));
            originalFallback.Element(main + "sharedItems")!.SetAttributeValue("count", 1);
            if (trailingExtension == "inside") {
                wrapper.Element(PivotCompatibility + "Choice")!.Add(new XElement(main + "extLst"));
                originalFallback.Add(new XElement(main + "extLst"));
            }
            items.ReplaceWith(wrapper);
            if (trailingExtension == "outside") field.Add(new XElement(main + "extLst"));
            WritePivotFixture(root, cache);
            original.Save(input);
        }

        using var document = ExcelDocument.Load(input, PivotCompatibilityLoadOptions());
        document["Sales"].AddPivotManualGrouping("SalesPivot", "Region", "RegionGroup",
            new Dictionary<string, string[]> { ["Combined"] = new[] { "East", "West" } });
        using var saved = new MemoryStream();
        document.Save(saved);
        XElement output = ReadSavedPivotXml(saved, partName);
        XNamespace ns = output.Name.Namespace;
        XElement savedField = output.Element(ns + "cacheFields")!.Elements(ns + "cacheField").First();
        XElement alternate = Assert.Single(savedField.Elements(PivotCompatibility + "AlternateContent"));
        Assert.Equal(trailingExtension == "outside" ? new[] { "AlternateContent", "extLst" } : new[] { "AlternateContent" },
            savedField.Elements().Select(child => child.Name.LocalName));
        Assert.Equal(trailingExtension == "inside" ? new[] { "sharedItems", "fieldGroup", "extLst" } : new[] { "sharedItems", "fieldGroup" },
            alternate.Element(PivotCompatibility + "Choice")!.Elements().Select(child => child.Name.LocalName));
        XElement fallback = alternate.Element(PivotCompatibility + "Fallback")!;
        Assert.Equal(trailingExtension == "inside" ? new[] { "sharedItems", "extLst" } : new[] { "sharedItems" },
            fallback.Elements().Select(child => child.Name.LocalName));
        Assert.Equal("Fallback", (string?)fallback.Element(ns + "sharedItems")!.Element(ns + "s")!.Attribute("v"));
        using var reopened = ExcelDocument.Load(saved, PivotCompatibilityLoadOptions());
        Assert.Equal("SalesPivot", Assert.Single(reopened.GetPivotTables()).Name);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ExposedPivotViewDeletionPersistsInTheSelectedBranch(bool timeline) {
        using var input = new MemoryStream();
        XNamespace vendor = "urn:example:pivot-view";
        string partName;
        XName viewName;
        using (var original = ExcelDocument.Create()) {
            ExcelSheet sheet = original.AddSheet("Sales");
            WritePivotSource(sheet, "Region", "OrderDate", "Sales", 3);
            for (int row = 2; row <= 4; row++) sheet.Cell(row, 2).SetValue(new DateTime(2026, 1, row));
            sheet.AddPivotTable("A1:C4", "F2", new ExcelPivotTableOptions {
                Name = "SalesPivot",
                RowFields = new[] { "Region" },
                DataFields = new[] { new ExcelPivotDataField("Sales", ExcelPivotDataFunction.Sum) }
            });
            foreach (string name in new[] { "First", "Second" }) {
                if (timeline) original.AddPivotTimeline("SalesPivot", "OrderDate", "Sales", new ExcelTimelineViewOptions { Name = name });
                else original.AddPivotSlicer("SalesPivot", "Region", "Sales", new ExcelSlicerViewOptions { Name = name });
            }

            OpenXmlPart part = PivotViewPart(original, timeline);
            partName = part.Uri.OriginalString.TrimStart('/');
            XElement root = ReadPivotXml(part);
            XElement[] views = root.Elements().ToArray();
            Assert.Equal(2, views.Length);
            viewName = views[0].Name;
            XElement alternate = WrapCompatibilityChild(root, views[0]);
            XElement originalChoice = alternate.Element(PivotCompatibility + "Choice")!;
            XElement wrappedView = originalChoice.Element(viewName)!;
            wrappedView.Add(new XElement(vendor + "payload", new XAttribute("owner", "First")));
            views[1].Add(new XElement(vendor + "payload", new XAttribute("owner", "Second")));
            root.SetAttributeValue(XNamespace.Xmlns + "vendor", vendor.NamespaceName);
            root.SetAttributeValue(PivotCompatibility + "Ignorable", "vendor");
            alternate.Element(PivotCompatibility + "Choice")!.Add(new XElement(vendor + "preserved"));
            alternate.Element(PivotCompatibility + "Fallback")!.Element(viewName)!
                .Add(new XElement(vendor + "text", "A\rB"));
            views[0].ReplaceWith(alternate);
            WritePivotFixture(root, part);
            original.Save(input);
        }

        ExcelLoadOptions options = PivotCompatibilityLoadOptions();
        options.OpenSettings!.MarkupCompatibilityTargetVersion = OfficeOpenXmlFileFormatVersion.Office2013;
        using var document = ExcelDocument.Load(input, options);
        OpenXmlPart exposed = PivotViewPart(document, timeline);
        var selected = exposed.RootElement!.ChildElements.ToArray();
        Assert.Equal(2, selected.Length);
        Assert.All(selected, view => Assert.Equal(viewName.LocalName, view.LocalName));
        selected[0].Remove();
        using var saved = new MemoryStream();
        document.Save(saved, new ExcelSaveOptions { SafePreflight = true });

        XElement output = ReadSavedPivotXml(saved, partName);
        XElement wrapper = Assert.Single(output.Elements(PivotCompatibility + "AlternateContent"));
        XElement choice = wrapper.Element(PivotCompatibility + "Choice")!;
        Assert.Empty(choice.Elements(viewName));
        XElement survivor = Assert.Single(output.Elements(viewName));
        Assert.Equal("Second", (string?)survivor.Attribute("name"));
        Assert.Equal("Second", (string?)survivor.Element(vendor + "payload")!.Attribute("owner"));
        Assert.Single(choice.Elements(vendor + "preserved"));
        XElement fallback = Assert.Single(wrapper.Element(PivotCompatibility + "Fallback")!.Elements(viewName));
        Assert.Equal("A\rB", fallback.Element(vendor + "text")!.Value);
        using var reopened = ExcelDocument.Load(saved, options);
        Assert.Single(PivotViewPart(reopened, timeline).RootElement!.ChildElements,
            child => child.NamespaceUri == viewName.NamespaceName && child.LocalName == viewName.LocalName);
    }

    private static OpenXmlPart PivotViewPart(ExcelDocument document, bool timeline) {
        WorksheetPart part = document.OpenXmlDocument.WorkbookPart!.WorksheetParts.Single();
        return timeline ? part.TimeLineParts.Single() : part.SlicersParts.Single();
    }

    private static XElement ReadPivotXml(OpenXmlPart part) {
        using Stream source = part.GetStream(FileMode.Open, FileAccess.Read);
        return XElement.Load(source);
    }

    private static XElement ReadSavedPivotXml(Stream stream, string name) {
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
        using Stream source = archive.GetEntry(name)!.Open();
        return XElement.Load(source);
    }
}

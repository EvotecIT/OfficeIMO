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
    public void PivotManualGroupingInsertsFieldGroupBetweenWrappedCacheChildren() {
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
            wrapper.Element(PivotCompatibility + "Choice")!.Add(new XElement(main + "extLst"));
            wrapper.Element(PivotCompatibility + "Fallback")!.Add(new XElement(main + "extLst"));
            items.ReplaceWith(wrapper);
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
        XElement alternate = Assert.Single(savedField.Elements());
        Assert.Equal(PivotCompatibility + "AlternateContent", alternate.Name);
        Assert.Equal(new[] { "sharedItems", "fieldGroup", "extLst" },
            alternate.Element(PivotCompatibility + "Choice")!.Elements().Select(child => child.Name.LocalName));
        Assert.Equal(new[] { "sharedItems", "extLst" },
            alternate.Element(PivotCompatibility + "Fallback")!.Elements().Select(child => child.Name.LocalName));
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
            if (timeline) original.AddPivotTimeline("SalesPivot", "OrderDate", "Sales");
            else original.AddPivotSlicer("SalesPivot", "Region", "Sales");

            OpenXmlPart part = PivotViewPart(original, timeline);
            partName = part.Uri.OriginalString.TrimStart('/');
            XElement root = ReadPivotXml(part);
            XElement view = Assert.Single(root.Elements());
            viewName = view.Name;
            XElement alternate = WrapCompatibilityChild(root, view);
            root.SetAttributeValue(XNamespace.Xmlns + "vendor", vendor.NamespaceName);
            root.SetAttributeValue(PivotCompatibility + "Ignorable", "vendor");
            alternate.Element(PivotCompatibility + "Choice")!.Add(new XElement(vendor + "preserved"));
            view.ReplaceWith(alternate);
            WritePivotFixture(root, part);
            original.Save(input);
        }

        ExcelLoadOptions options = PivotCompatibilityLoadOptions();
        options.OpenSettings!.MarkupCompatibilityTargetVersion = OfficeOpenXmlFileFormatVersion.Office2013;
        using var document = ExcelDocument.Load(input, options);
        OpenXmlPart exposed = PivotViewPart(document, timeline);
        var selected = Assert.Single(exposed.RootElement!.ChildElements);
        Assert.Equal(viewName.LocalName, selected.LocalName);
        selected.Remove();
        using var saved = new MemoryStream();
        document.Save(saved, new ExcelSaveOptions { SafePreflight = true });

        XElement output = ReadSavedPivotXml(saved, partName);
        XElement wrapper = Assert.Single(output.Elements(PivotCompatibility + "AlternateContent"));
        XElement choice = wrapper.Element(PivotCompatibility + "Choice")!;
        Assert.Empty(choice.Elements(viewName));
        Assert.Single(choice.Elements(vendor + "preserved"));
        Assert.Single(wrapper.Element(PivotCompatibility + "Fallback")!.Elements(viewName));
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

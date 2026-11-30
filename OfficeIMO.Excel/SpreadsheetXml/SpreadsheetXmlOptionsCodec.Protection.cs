using System.Xml.Linq;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.SpreadsheetXml.SpreadsheetXmlContext;

namespace OfficeIMO.Excel.SpreadsheetXml;

internal static partial class SpreadsheetXmlOptionsCodec {
    private static readonly IReadOnlyDictionary<string, string> ProtectionPermissions = new Dictionary<string, string> {
        ["AllowDeleteCols"] = "deleteColumns", ["AllowDeleteRows"] = "deleteRows", ["AllowInsertCols"] = "insertColumns",
        ["AllowInsertRows"] = "insertRows", ["AllowSizeCols"] = "formatColumns", ["AllowSizeRows"] = "formatRows",
        ["AllowFormatCells"] = "formatCells", ["AllowInsertHyperlinks"] = "insertHyperlinks", ["AllowFilter"] = "autoFilter",
        ["AllowSort"] = "sort", ["AllowUsePivotTables"] = "pivotTables"
    };

    private static void ReadProtection(XElement worksheetSource, XElement source, object worksheetElement) {
        if (worksheetSource.Attribute(Ss + "Protected") is not XAttribute protect || !SpreadsheetXmlGeometry.Flag(protect.Value)) return;
        string? selection = source.Element(X + "EnableSelection")?.Value;
        if (selection is not null and not "UnlockedCells" and not "NoSelection") throw new InvalidDataException("Invalid worksheet selection permission.");
        OfficeXmlNode worksheet = OfficeXmlNode.FromSdk(worksheetElement);
        OfficeXmlNode value = worksheet.Child(Ns, "sheetProtection");
        if (value.IsNone) value = ExcelSheet.InsertWorksheetMarkupInOrder(worksheet, "sheetProtection");
        value.SetBooleanAttribute("sheet", true);
        value.SetBooleanAttribute("objects", source.Element(X + "ProtectObjects") is XElement objects && SpreadsheetXmlGeometry.Flag(objects.Value));
        value.SetBooleanAttribute("scenarios", source.Element(X + "ProtectScenarios") is XElement scenarios && SpreadsheetXmlGeometry.Flag(scenarios.Value));
        foreach (var permission in ProtectionPermissions)
            value.SetAttribute(permission.Value, source.Element(X + permission.Key) != null ? "0" : "1");
        value.SetBooleanAttribute("selectLockedCells", selection is "UnlockedCells" or "NoSelection");
        value.SetBooleanAttribute("selectUnlockedCells", selection == "NoSelection");
    }

    private static void WriteProtection(XElement target, OfficeXmlNode protection, SpreadsheetXmlContext context) {
        target.Add(new XElement(X + "ProtectObjects", protection.BooleanAttribute("objects") == true ? "True" : "False"),
            new XElement(X + "ProtectScenarios", protection.BooleanAttribute("scenarios") == true ? "True" : "False"));
        foreach (var permission in ProtectionPermissions) {
            if (protection.Attribute(permission.Value) is "0" or "false") target.Add(new XElement(X + permission.Key));
        }
        if (protection.BooleanAttribute("selectLockedCells") == true) {
            target.Add(new XElement(X + "EnableSelection", protection.BooleanAttribute("selectUnlockedCells") == true ? "NoSelection" : "UnlockedCells"));
        } else if (protection.BooleanAttribute("selectUnlockedCells") == true) context.Omitted("selecting only locked cells");
        context.InspectAttributes(protection, new[] { "sheet", "objects", "scenarios", "selectLockedCells", "selectUnlockedCells" }.Concat(ProtectionPermissions.Values).ToArray());
    }

    internal static void InspectNested(OfficeXmlNode worksheet, SpreadsheetXmlContext context) {
        if (worksheet.Child(Ns, "sheetPr") is { Exists: true } properties) {
            context.InspectAttributes(properties);
            foreach (OfficeXmlNode child in properties.Children()) {
                if (child.Is(Ns, "pageSetUpPr")) context.InspectAttributes(child, "fitToPage");
                else context.Omitted("sheetPr/" + child.LocalName);
            }
        }
        if (worksheet.Child(Ns, "sheetFormatPr") is { Exists: true } format)
            context.InspectAttributes(format, "baseColWidth", "defaultColWidth", "defaultRowHeight", "customHeight");
        if (worksheet.Child(Ns, "pageSetup") is { Exists: true } setup)
            context.InspectAttributes(setup, "paperSize", "orientation", "firstPageNumber", "useFirstPageNumber", "scale", "fitToWidth", "fitToHeight", "horizontalDpi", "verticalDpi", "blackAndWhite", "draft", "pageOrder");
        if (worksheet.Child(Ns, "printOptions") is { Exists: true } print) context.InspectAttributes(print, "gridLines", "headings", "horizontalCentered", "verticalCentered");
        if (worksheet.Child(Ns, "pageMargins") is { Exists: true } margins) context.InspectAttributes(margins, "left", "right", "top", "bottom", "header", "footer");
        if (worksheet.Child(Ns, "headerFooter") is { Exists: true } headerFooter) {
            context.InspectAttributes(headerFooter);
            foreach (OfficeXmlNode child in headerFooter.Children())
                if (child.NamespaceId != Ns || child.LocalName is not ("oddHeader" or "oddFooter")) context.Omitted("headerFooter/" + child.LocalName);
        }
        foreach (OfficeXmlNode view in worksheet.Child(Ns, "sheetViews").Children(Ns, "sheetView")) {
            foreach (OfficeXmlNode child in view.Children())
                if (!child.Is(Ns, "pane")) context.Omitted("sheetView/" + child.LocalName);
        }
    }
}

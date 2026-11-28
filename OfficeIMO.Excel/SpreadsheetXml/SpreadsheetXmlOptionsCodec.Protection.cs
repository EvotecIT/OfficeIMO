using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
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

    private static void ReadProtection(XElement worksheetSource, XElement source, Worksheet worksheet) {
        if (worksheetSource.Attribute(Ss + "Protected") is not XAttribute protect || !SpreadsheetXmlGeometry.Flag(protect.Value)) return;
        var value = new SheetProtection { Sheet = true,
            Objects = source.Element(X + "ProtectObjects") is XElement objects && SpreadsheetXmlGeometry.Flag(objects.Value),
            Scenarios = source.Element(X + "ProtectScenarios") is XElement scenarios && SpreadsheetXmlGeometry.Flag(scenarios.Value) };
        foreach (var permission in ProtectionPermissions)
            value.SetAttribute(new OpenXmlAttribute(permission.Value, "", source.Element(X + permission.Key) != null ? "0" : "1"));
        string? selection = source.Element(X + "EnableSelection")?.Value;
        if (selection is not null and not "UnlockedCells" and not "NoSelection") throw new InvalidDataException("Invalid worksheet selection permission.");
        value.SelectLockedCells = selection is "UnlockedCells" or "NoSelection";
        value.SelectUnlockedCells = selection == "NoSelection";
        worksheet.AddChild(value, true);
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
        InspectOpenXml(protection, context, new[] { "sheet", "objects", "scenarios", "selectLockedCells", "selectUnlockedCells" }.Concat(ProtectionPermissions.Values).ToArray());
    }

    private static void InspectOpenXml(OfficeXmlNode element, SpreadsheetXmlContext context, params string[] attributes) {
        foreach (OfficeXmlAttribute attribute in element.Attributes())
            if (attribute.NamespaceUri.Length != 0 || !attributes.Contains(attribute.LocalName)) context.Omitted(element.LocalName + " attribute " + attribute.LocalName);
    }

    internal static void InspectNested(OfficeXmlNode worksheet, SpreadsheetXmlContext context) {
        if (worksheet.Child(Ns, "sheetPr") is { Exists: true } properties) {
            InspectOpenXml(properties, context);
            foreach (OfficeXmlNode child in properties.Children()) {
                if (child.Is(Ns, "pageSetUpPr")) InspectOpenXml(child, context, "fitToPage");
                else context.Omitted("sheetPr/" + child.LocalName);
            }
        }
        if (worksheet.Child(Ns, "sheetFormatPr") is { Exists: true } format)
            InspectOpenXml(format, context, "baseColWidth", "defaultColWidth", "defaultRowHeight", "customHeight");
        if (worksheet.Child(Ns, "pageSetup") is { Exists: true } setup)
            InspectOpenXml(setup, context, "paperSize", "orientation", "firstPageNumber", "useFirstPageNumber", "scale", "fitToWidth", "fitToHeight", "horizontalDpi", "verticalDpi", "blackAndWhite", "draft", "pageOrder");
        if (worksheet.Child(Ns, "printOptions") is { Exists: true } print) InspectOpenXml(print, context, "gridLines", "headings", "horizontalCentered", "verticalCentered");
        if (worksheet.Child(Ns, "pageMargins") is { Exists: true } margins) InspectOpenXml(margins, context, "left", "right", "top", "bottom", "header", "footer");
        if (worksheet.Child(Ns, "headerFooter") is { Exists: true } headerFooter) {
            InspectOpenXml(headerFooter, context);
            foreach (OfficeXmlNode child in headerFooter.Children())
                if (child.NamespaceId != Ns || child.LocalName is not ("oddHeader" or "oddFooter")) context.Omitted("headerFooter/" + child.LocalName);
        }
        foreach (OfficeXmlNode view in worksheet.Child(Ns, "sheetViews").Children(Ns, "sheetView")) {
            foreach (OfficeXmlNode child in view.Children())
                if (!child.Is(Ns, "pane")) context.Omitted("sheetView/" + child.LocalName);
        }
    }
}

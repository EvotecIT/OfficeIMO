using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel.Utilities;

/// <summary>Compares projections using stable sheet names without changing the live package.</summary>
internal static class ExcelPackageReferenceNormalizer {
    private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
    private const string ExcelExtension = "http://schemas.microsoft.com/office/excel/2006/main";
    private const string Excel2010 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";

    internal static OfficeXmlNode Copy(OfficeXmlNode root, IReadOnlyDictionary<string, string>? names) {
        OfficeXmlNode clone = root.Clone(preserveMarkup: true);
        if (names == null || names.Count == 0) return clone;
        ReplaceFormula(clone, names);
        foreach (OfficeXmlNode node in Descendants(clone)) {
            ReplaceFormula(node, names);
            if (node.Is(Spreadsheet, "hyperlink") && node.Parent.Is(Spreadsheet, "hyperlinks")
                && node.Attribute("location") is string location) {
                string normalized = ExcelDocument.ReplaceSheetNameReferences(location, names);
                if (normalized != location) node.SetAttribute("location", normalized);
            } else if (node.Is(Spreadsheet, "worksheetSource") && node.Parent.Is(Spreadsheet, "cacheSource")
                && node.Attribute("sheet") is string name && names.TryGetValue(name, out string? original)) {
                node.SetAttribute("sheet", original);
            }
        }
        return clone;
    }

    internal static bool RewriteFormulas(OfficeXmlNode root, IReadOnlyDictionary<string, string> names) {
        bool changed = ReplaceFormula(root, names);
        foreach (OfficeXmlNode child in Descendants(root)) changed |= ReplaceFormula(child, names);
        return changed;
    }

    private static bool ReplaceFormula(OfficeXmlNode node, IReadOnlyDictionary<string, string> names) {
        if (!IsFormula(node) || node.FirstChild.Exists) return false;
        string text = node.InnerText;
        string normalized = ExcelDocument.ReplaceSheetNameReferences(text, names);
        if (normalized == text) return false;
        node.SetInnerText(normalized);
        return true;
    }

    private static bool IsFormula(OfficeXmlNode node) {
        OfficeXmlNode parent = node.Parent;
        if (node.NamespaceId == Spreadsheet) {
            if (parent.Exists && parent.NamespaceId != Spreadsheet) return false;
            return node.LocalName switch {
                "f" => parent.IsNone || parent.LocalName == "c",
                "formula" => parent.IsNone || parent.LocalName is "cfRule" or "rdn",
                "formula1" or "formula2" => parent.IsNone || parent.LocalName == "dataValidation",
                "definedName" => parent.IsNone || parent.LocalName == "definedNames",
                "calculatedColumnFormula" or "totalsRowFormula" => parent.IsNone || parent.LocalName == "tableColumn",
                _ => false
            };
        }
        if (node.Is(OfficeXmlNamespaces.Chart, "f"))
            return parent.IsNone || parent.NamespaceId == OfficeXmlNamespaces.Chart
                && parent.LocalName is "numRef" or "strRef" or "multiLvlStrRef"
                && IsKnownChartFormulaLocation(parent);
        return node.Is(ExcelExtension, "f") && (parent.IsNone || parent.NamespaceUri == ExcelExtension
            || parent.NamespaceUri == Excel2010 && (parent.LocalName is "formula1" or "formula2" or "cfRule" or "sparkline"
                || parent.LocalName == "cfvo" && IsKnownConditionalThreshold(parent.Parent)));
    }

    private static bool IsKnownConditionalThreshold(OfficeXmlNode parent) =>
        parent.NamespaceUri == Excel2010 && parent.LocalName is "dataBar" or "colorScale" or "iconSet"
        && parent.Parent.Is(Excel2010, "cfRule");

    private static bool IsKnownChartFormulaLocation(OfficeXmlNode node) {
        for (OfficeXmlNode ancestor = node.Parent; ancestor.Exists; ancestor = ancestor.Parent) {
            if (ancestor.NamespaceId == OfficeXmlNamespaces.Chart && ancestor.LocalName is not ("extLst" or "ext")) continue;
            if (ancestor.NamespaceId == OfficeXmlNamespaces.MarkupCompatibility) {
                if (ancestor.LocalName is "Choice" or "Fallback"
                    && ancestor.Parent.Is(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent")) continue;
                if (ancestor.LocalName == "AlternateContent" && ancestor.Parent.Exists) continue;
            }
            return false;
        }
        return true;
    }

    private static IEnumerable<OfficeXmlNode> Descendants(OfficeXmlNode root) {
        OfficeXmlNode node = root.FirstChild;
        while (node.Exists) {
            yield return node;
            if (node.FirstChild.Exists) {
                node = node.FirstChild;
            } else {
                while (node != root && node.NextSibling.IsNone) node = node.Parent;
                if (node == root) yield break;
                node = node.NextSibling;
            }
        }
    }
}

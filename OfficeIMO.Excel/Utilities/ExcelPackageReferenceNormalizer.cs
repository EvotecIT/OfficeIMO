using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel.Utilities;

/// <summary>Compares projections using stable sheet names without changing the live package.</summary>
internal static class ExcelPackageReferenceNormalizer {
    private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
    private const string ExcelExtension = "http://schemas.microsoft.com/office/excel/2006/main";
    private const string Excel2010 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
    private const string Excel2013 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";
    private const string WebExtensions = "{F7C9EE02-42E1-4005-9D12-6889AFFD525C}";
    private const string Chart2013 = "http://schemas.microsoft.com/office/drawing/2012/chart";
    private const string DataLabelTextExtension = "{CE6537A1-D6FC-4F65-9D91-7224C49458BB}";
    private const string FilteringExtension = "{02D57815-91ED-43CB-92C2-25804820EDAC}";

    internal static OfficeXmlNode Copy(OfficeXmlNode root, IReadOnlyDictionary<string, string>? names, bool normalizeChartNames = false) {
        OfficeXmlNode clone = root.Clone(preserveMarkup: true);
        if (names == null || names.Count == 0) return clone;
        ReplaceFormula(clone, names, normalizeChartNames);
        foreach (OfficeXmlNode node in Descendants(clone)) {
            ReplaceFormula(node, names, normalizeChartNames);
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

    private static bool ReplaceFormula(OfficeXmlNode node, IReadOnlyDictionary<string, string> names, bool normalizeChartNames = false) {
        if (!IsFormula(node) || node.FirstChild.Exists) return false;
        string text = node.InnerText;
        string normalized = ExcelDocument.ReplaceSheetNameReferences(text, names,
            normalizeMappedNames: normalizeChartNames && (node.Is(OfficeXmlNamespaces.Chart, "f") || node.Is(Chart2013, "sqref")));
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
        if (node.Is(OfficeXmlNamespaces.Chart, "f") || node.Is(Chart2013, "sqref")) {
            return IsChartReferenceFormula(node);
        }

        if (!node.Is(ExcelExtension, "f")) return false;
        if (parent.NamespaceUri == Excel2010) return IsWorksheet2010Formula(parent);
        if (parent.Is(Excel2013, "webExtension")) {
            OfficeXmlNode extensions = parent.Parent;
            return IsWorksheetExtensionGroup(extensions, Excel2013, "webExtensions", WebExtensions);
        }
        return parent.IsNone;
    }

    /// <summary>Reads references from recognized chart extensions, including nested full references in filtered series.</summary>
    internal static IEnumerable<OfficeXmlNode> ReadChartExtensionFormulas(
        OfficeXmlNode extensions, bool allCompatibilityBranches) {
        const int chart = OfficeXmlNamespaces.Chart;
        foreach (OfficeXmlNode node in Descendants(extensions, VisitChildren)) {
            if (node.FirstChild.Exists) continue;
            if (IsChartReferenceFormula(node)
                || (node.Is(Chart2013, "f") && node.Parent.Is(Chart2013, "datalabelsRange")
                    && GetExtensionList(node.Parent, chart, FilteringExtension).Exists)) {
                yield return node;
            }
        }

        bool VisitChildren(OfficeXmlNode node) {
            if (node.Is(chart, "ext")) {
                string? uri = node.Attribute("uri");
                return node.Parent.Is(chart, "extLst")
                    && (string.Equals(uri, FilteringExtension, StringComparison.OrdinalIgnoreCase)
                        || string.Equals(uri, DataLabelTextExtension, StringComparison.OrdinalIgnoreCase));
            }
            if (node.NamespaceId == OfficeXmlNamespaces.MarkupCompatibility) {
                if (node.LocalName == "AlternateContent") return true;
                return node.LocalName is ("Choice" or "Fallback")
                    && node.Parent.Is(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent")
                    && (allCompatibilityBranches || node == ExcelSheet.GetWorksheetCompatibilityBranch(node.Parent));
            }
            return node.NamespaceId == chart || node.NamespaceUri == Chart2013;
        }
    }

    private static bool IsChartReferenceFormula(OfficeXmlNode node) {
        OfficeXmlNode parent = node.Parent;
        if (node.Is(OfficeXmlNamespaces.Chart, "f")) {
            return parent.IsNone || IsChartReference(parent) && IsKnownChartFormulaLocation(parent);
        }
        if (!node.Is(Chart2013, "sqref") || parent.NamespaceUri != Chart2013
            || parent.LocalName is not ("fullRef" or "levelRef" or "formulaRef")) return false;
        OfficeXmlNode reference = GetExtensionOwner(parent, OfficeXmlNamespaces.Chart, FilteringExtension);
        return IsChartReference(reference) && IsKnownChartFormulaLocation(reference);
    }

    private static bool IsWorksheet2010Formula(OfficeXmlNode parent) {
        if (parent.LocalName is "sparkline" or "sparklineGroup") {
            OfficeXmlNode group = parent;
            if (parent.LocalName == "sparkline") {
                if (!parent.Parent.Is(Excel2010, "sparklines")) return false;
                group = parent.Parent.Parent;
                if (!group.Is(Excel2010, "sparklineGroup")) return false;
            }
            return IsWorksheetExtensionGroup(group.Parent, Excel2010, "sparklineGroups", ExcelSheet.SparklineExtensionUri);
        }

        if (parent.LocalName is "formula1" or "formula2") {
            OfficeXmlNode validation = parent.Parent;
            return validation.Is(Excel2010, "dataValidation") && IsWorksheetExtensionGroup(
                validation.Parent, Excel2010, "dataValidations", ExcelSheet.Validation2010Extension);
        }

        OfficeXmlNode rule = parent;
        if (parent.LocalName == "cfvo") {
            OfficeXmlNode format = parent.Parent;
            if (format.NamespaceUri != Excel2010 || format.LocalName is not ("dataBar" or "colorScale" or "iconSet"))
                return false;
            rule = format.Parent;
        }

        return rule.Is(Excel2010, "cfRule") && rule.Parent.Is(Excel2010, "conditionalFormatting")
            && IsWorksheetExtensionGroup(rule.Parent.Parent, Excel2010, "conditionalFormattings",
                ExcelSheet.Office2010ConditionalFormattingExtensionUri);
    }

    private static bool IsWorksheetExtensionGroup(OfficeXmlNode group, string ns, string name, string uri) {
        if (!group.Is(ns, name)) return false;
        OfficeXmlNode list = GetExtensionList(group, Spreadsheet, uri);
        // The legacy XLS fingerprint copies the worksheet extension list separately from the cell grid.
        return list.Exists && (list.Parent.IsNone || list.Parent.Is(Spreadsheet, "worksheet"));
    }

    private static bool IsChartReference(OfficeXmlNode node) =>
        node.NamespaceId == OfficeXmlNamespaces.Chart && node.LocalName is "numRef" or "strRef" or "multiLvlStrRef";

    private static bool IsKnownChartFormulaLocation(OfficeXmlNode reference) {
        const int chart = OfficeXmlNamespaces.Chart;
        OfficeXmlNode ancestor = reference.Parent;
        if (reference.Is(chart, "strRef") && ancestor.Is(Chart2013, "tx")) {
            OfficeXmlNode title = ancestor.Parent;
            if (title.Is(Chart2013, "filteredSeriesTitle")) {
                ancestor = GetExtensionOwner(title, chart, FilteringExtension);
                if (!IsChartSeries(ancestor)) return false;
            } else {
                ancestor = GetExtensionOwner(ancestor, chart, DataLabelTextExtension);
                if (!ancestor.Is(chart, "dLbls")) return false;
            }
        } else if (ancestor.Is(Chart2013, "cat") && ancestor.Parent.Is(Chart2013, "filteredCategoryTitle")) {
            ancestor = GetExtensionOwner(ancestor.Parent, chart, FilteringExtension);
            if (!IsChartSeries(ancestor)) return false;
        }

        for (; ancestor.Exists; ancestor = ancestor.Parent) {
            if (ancestor.NamespaceId == chart && ancestor.LocalName is not ("extLst" or "ext")) continue;
            if (ancestor.Is(Chart2013, "ser")) {
                ancestor = GetFilteredSeriesChart(ancestor.Parent);
                if (ancestor.IsNone) return false;
                continue;
            }
            if (ancestor.NamespaceId == OfficeXmlNamespaces.MarkupCompatibility) {
                if (ancestor.LocalName is "Choice" or "Fallback"
                    && ancestor.Parent.Is(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent")) continue;
                if (ancestor.LocalName == "AlternateContent" && ancestor.Parent.Exists) continue;
            }
            return false;
        }
        return true;
    }

    private static bool IsChartSeries(OfficeXmlNode node) =>
        node.Is(OfficeXmlNamespaces.Chart, "ser") || node.Is(Chart2013, "ser");

    private static OfficeXmlNode GetFilteredSeriesChart(OfficeXmlNode filter) {
        const int chart = OfficeXmlNamespaces.Chart;
        if (filter.NamespaceUri != Chart2013) return default;
        OfficeXmlNode owner = GetExtensionOwner(filter, chart, FilteringExtension);
        if (owner.NamespaceId != chart) return default;

        // Each filtered payload is defined for particular chart groups, including the 3-D variants.
        bool matches = filter.LocalName switch {
            "filteredAreaSeries" => owner.LocalName is "areaChart" or "area3DChart",
            "filteredBarSeries" => owner.LocalName is "barChart" or "bar3DChart",
            "filteredBubbleSeries" => owner.LocalName == "bubbleChart",
            "filteredLineSeries" => owner.LocalName is "lineChart" or "line3DChart" or "stockChart",
            "filteredPieSeries" => owner.LocalName is "pieChart" or "pie3DChart",
            "filteredRadarSeries" => owner.LocalName == "radarChart",
            "filteredScatterSeries" => owner.LocalName == "scatterChart",
            "filteredSurfaceSeries" => owner.LocalName is "surfaceChart" or "surface3DChart",
            _ => false
        };
        return matches ? owner : default;
    }

    private static OfficeXmlNode GetExtensionOwner(OfficeXmlNode payload, int ns, string uri) =>
        GetExtensionList(payload, ns, uri).Parent;

    private static OfficeXmlNode GetExtensionList(OfficeXmlNode payload, int ns, string uri) {
        OfficeXmlNode extension = payload.Parent;
        OfficeXmlNode list = extension.Parent;
        return extension.Is(ns, "ext") && list.Is(ns, "extLst")
            && string.Equals(extension.Attribute("uri"), uri, StringComparison.OrdinalIgnoreCase)
            ? list : default;
    }

    private static IEnumerable<OfficeXmlNode> Descendants(OfficeXmlNode root, Func<OfficeXmlNode, bool>? visitChildren = null) {
        OfficeXmlNode node = root.FirstChild;
        while (node.Exists) {
            yield return node;
            if (node.FirstChild.Exists && (visitChildren == null || visitChildren(node))) {
                node = node.FirstChild;
            } else {
                while (node != root && node.NextSibling.IsNone) node = node.Parent;
                if (node == root) yield break;
                node = node.NextSibling;
            }
        }
    }
}

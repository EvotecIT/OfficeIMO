#if !OFFICEIMO_OWNED_CHARTS
using DocumentFormat.OpenXml.Packaging;
#endif
using OfficeIMO.Core.Internal.OpenXml;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;
#if !OFFICEIMO_OWNED_CHARTS
using C = DocumentFormat.OpenXml.Drawing.Charts;
#endif
using static OfficeIMO.OpenXml.Internal.OfficeOpenXmlChartWorkbookSecurity;

namespace OfficeIMO.OpenXml.Internal;

/// <summary>Qualifies the small source-linked workbook format subset that chart snapshots can render exactly.</summary>
internal static class OfficeOpenXmlChartAxisNumberFormats {
    /// <param name="chartPart">The chart part.</param>
    /// <param name="axis">The linked axis; its own values decide, such as the X values of a scatter X axis. None checks
    /// every series' values.</param>
    internal static string ResolveSourceLinkedGeneral(IOfficeChartPart chartPart, OfficeXmlNode axis = default) {
        // A source-linked value axis takes the number format of the plotted cells, which the
        // chart caches beside every value. General caches need no workbook projection.
        if (!axis.IsNone ? HasOnlyGeneralCodes(OfficeOpenXmlChartSecondaryAxis.ReadCachedValueFormats(axis).ToArray())
                : HasOnlyGeneralValueCaches(chartPart)) return "General";
        IOfficeChartEmbeddedPackage? embedded = OfficeOpenXmlChartWriter.GetSharedEmbeddedWorkbook(chartPart);
        if (embedded == null)
            throw new NotSupportedException("The source-linked chart axis has no qualified embedded workbook.");
        using OfficeOpcPackage workbook = OpenWorkbook(embedded);
        string? main = GetWorkbookPart(workbook);
        if (main == null || !HasGeneralWorksheetStyles(workbook, main))
            throw new NotSupportedException("The source-linked chart axis requires workbook number-format projection.");
        return "General";
    }

    private static bool HasGeneralWorksheetStyles(OfficeOpcPackage workbook, string main) {
        const int s = SpreadsheetNamespace;
        OfficeXmlNode root = ReadRoot(workbook, main, out OfficePooledBytes mainBytes);
        using (mainBytes) {
            if (!root.Is(s, "workbook")) return false;
        }
        string? styles = workbook.GetRelatedPartName(main, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "styles");
        if (styles != null) {
            workbook.RequireContentType(styles, "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml");
            OfficeXmlNode styleSheet = ReadRoot(workbook, styles, out OfficePooledBytes styleBytes);
            using (styleBytes) {
                if (!styleSheet.Is(s, "styleSheet") ||
                    styleSheet.Child(s, "cellXfs").Child(s, "xf").UInt32Attribute("numFmtId") is uint format && format != 0) return false;
            }
        }
        foreach (OfficeOpcRelationship relationship in workbook.GetRelationships(main)) {
            if (relationship.Type != WorksheetRelationship || relationship.TargetPartName is not { } worksheet) continue;
            workbook.RequireContentType(worksheet, WorksheetContentType);
            OfficeXmlNode sheet = ReadRoot(workbook, worksheet, out OfficePooledBytes sheetBytes);
            using (sheetBytes) {
                if (!sheet.Is(s, "worksheet") || sheet.DescendantsWhere(HasNonDefaultStyle, limit: 1).Count != 0) return false;
            }
        }
        return true;
    }

    private static bool HasNonDefaultStyle(OfficeXmlNode node) {
        if (node.NamespaceId != SpreadsheetNamespace) return false;
        return node.LocalName switch {
            "c" or "row" => node.UInt32Attribute("s") is uint index && index != 0,
            "col" => node.UInt32Attribute("style") is uint index && index != 0,
            _ => false
        };
    }

    private static bool HasOnlyGeneralCodes(string?[] codes) =>
        codes.Length > 0 && codes.All(code => string.IsNullOrWhiteSpace(code) || string.Equals(code, "General", StringComparison.OrdinalIgnoreCase));

    private static bool HasOnlyGeneralValueCaches(IOfficeChartPart chartPart) {
        OfficeXmlNode plot = chartPart.ChartSpace.Child(NsC, "chart").Child(NsC, "plotArea");
        if (plot.IsNone) return false;
        OfficeXmlNode[] caches = plot.ContentDescendants(NsC, "numCache")
            .Where(cache => cache.Parent.Parent is var owner && (owner.IsChart("val") || owner.IsChart("yVal"))).ToArray();
        return caches.Length > 0 && caches.All(cache =>
            cache.Child(NsC, "formatCode") is var format && (format.IsNone || string.IsNullOrWhiteSpace(format.InnerText) ||
            string.Equals(format.InnerText, "General", StringComparison.OrdinalIgnoreCase)));
    }

#if !OFFICEIMO_OWNED_CHARTS
    // SDK callers
    internal static string ResolveSourceLinkedGeneral(ChartPart chartPart, C.ValueAxis? axis = null) =>
        ResolveSourceLinkedGeneral(new OfficeSdkChartPart(chartPart), OfficeXmlNode.FromSdk(axis));
#endif
}

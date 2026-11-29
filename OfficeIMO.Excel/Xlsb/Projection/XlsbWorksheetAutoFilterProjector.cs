using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Model;

namespace OfficeIMO.Excel.Xlsb.Projection {
    /// <summary>Projects and compares XLSB worksheet AutoFilters: equality lists, custom, top 10, dynamic and icon criteria.</summary>
    internal static class XlsbWorksheetAutoFilterProjector {
        internal static void Apply(ExcelSheet sheet, XlsbAutoFilter? source) {
            ArgumentNullException.ThrowIfNull(sheet);
            if (source != null) Append(XlsbWorksheetMarkup.Root(sheet), source);
        }

        internal static bool Matches(ExcelSheet sheet, XlsbAutoFilter? expected) {
            OfficeXmlNode filter = default;
            if (expected != null) {
                var tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), OfficeXmlNamespaces.SpreadsheetML, "autoFilter");
                filter = new OfficeXmlNode(tree, tree.Root);
                WriteFilter(filter, expected);
            }
            return XlsbWorksheetMarkup.MatchesChild(XlsbWorksheetMarkup.Root(sheet), "autoFilter", filter);
        }

        internal static void Append(OfficeXmlNode parent, XlsbAutoFilter source) =>
            WriteFilter(XlsbWorksheetMarkup.Append(parent, "autoFilter"), source);

        private static void WriteFilter(OfficeXmlNode filter, XlsbAutoFilter source) {
            filter.SetAttribute("ref", source.Range.ToA1Reference());
            foreach (XlsbAutoFilterColumn sourceColumn in source.Columns) {
                if (sourceColumn.HasUnsupportedContent) continue;
                OfficeXmlNode column = XlsbWorksheetMarkup.Append(filter, "filterColumn");
                column.SetUInt32Attribute("colId", sourceColumn.ColumnId);
                if (sourceColumn.CriterionMarkup.Exists) {
                    column.Append(sourceColumn.CriterionMarkup);
                } else {
                    OfficeXmlNode values = XlsbWorksheetMarkup.Append(column, "filters");
                    values.SetBooleanAttribute("blank", sourceColumn.IncludeBlank);
                    foreach (string value in sourceColumn.Values) {
                        XlsbWorksheetMarkup.Append(values, "filter").SetAttribute("val", value);
                    }
                }
            }
        }
    }
}

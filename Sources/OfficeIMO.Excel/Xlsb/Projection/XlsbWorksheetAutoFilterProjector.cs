using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Model;

namespace OfficeIMO.Excel.Xlsb.Projection {
    /// <summary>Projects and compares XLSB worksheet AutoFilters: equality lists, date groups, custom, top 10, dynamic, color and icon criteria.</summary>
    internal static class XlsbWorksheetAutoFilterProjector {
        internal static void Apply(ExcelSheet sheet, XlsbAutoFilter? source) {
            ArgumentNullException.ThrowIfNull(sheet);
            if (source != null) Append(XlsbWorksheetMarkup.Root(sheet), source);
        }

        internal static bool Matches(ExcelSheet sheet, XlsbAutoFilter? expected) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode worksheet = XlsbWorksheetMarkup.Root(sheet);
            OfficeXmlNode actual = worksheet.Child(spreadsheet, "autoFilter");
            if (expected == null) return actual.IsNone;
            if (actual.IsNone || actual.NextSiblingNamed(spreadsheet, "autoFilter").Exists
                || !HasMatchingFilterColumns(actual, expected)) return false;

            var tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), spreadsheet, "autoFilter");
            var expectedFilter = new OfficeXmlNode(tree, tree.Root);
            WriteFilter(expectedFilter, expected);
            return XlsbProjectionXmlComparer.SameContent(actual, expectedFilter);
        }

        private static bool HasMatchingFilterColumns(OfficeXmlNode actual, XlsbAutoFilter expected) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            var columns = actual.Children(spreadsheet, "filterColumn").GetEnumerator();
            foreach (XlsbAutoFilterColumn column in expected.Columns) {
                if (column.HasUnsupportedContent) continue;
                if (!columns.MoveNext()) return false;

                // A changed value count makes the filters different without serializing either tree.
                if (column.HasValueList && column.CriterionMarkup.IsNone) {
                    OfficeXmlNode values = columns.Current.Child(spreadsheet, "filters");
                    if (values.IsNone || values.Children(spreadsheet, "filter").Count != column.Values.Count) return false;
                }
            }
            return !columns.MoveNext();
        }

        internal static void Append(OfficeXmlNode parent, XlsbAutoFilter source) =>
            WriteFilter(XlsbWorksheetMarkup.Append(parent, "autoFilter"), source);

        private static void WriteFilter(OfficeXmlNode filter, XlsbAutoFilter source) {
            filter.SetAttribute("ref", source.Range.ToA1Reference());
            foreach (XlsbAutoFilterColumn sourceColumn in source.Columns) {
                if (sourceColumn.HasUnsupportedContent) continue;
                OfficeXmlNode column = XlsbWorksheetMarkup.Append(filter, "filterColumn");
                column.SetUInt32Attribute("colId", sourceColumn.ColumnId);
                if (sourceColumn.HiddenButton) column.SetBooleanAttribute("hiddenButton", true);
                if (sourceColumn.HasNoButton) column.SetBooleanAttribute("showButton", false);
                if (sourceColumn.CriterionMarkup.Exists) {
                    column.Append(sourceColumn.CriterionMarkup);
                } else if (sourceColumn.HasValueList) {
                    OfficeXmlNode values = XlsbWorksheetMarkup.Append(column, "filters");
                    values.SetBooleanAttribute("blank", sourceColumn.IncludeBlank);
                    foreach (string value in sourceColumn.Values) {
                        XlsbWorksheetMarkup.Append(values, "filter").SetAttribute("val", value);
                    }
                    foreach (uint[] group in sourceColumn.DateGroups) WriteDateGroup(XlsbWorksheetMarkup.Append(values, "dateGroupItem"), group);
                }
            }
            if (source.SortState.Exists) filter.Append(source.SortState);
        }

        private static void WriteDateGroup(OfficeXmlNode item, uint[] group) {
            string[] parts = Biff12.XlsbAutoFilterCriteria.DateParts;
            uint level = group[parts.Length];
            for (int index = 0; index <= level; index++) item.SetUInt32Attribute(parts[index], group[index]);
            item.SetAttribute("dateTimeGrouping", parts[level]);
        }
    }
}

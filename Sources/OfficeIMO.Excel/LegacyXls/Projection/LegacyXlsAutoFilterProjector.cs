using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.LegacyXls.Model;

namespace OfficeIMO.Excel.LegacyXls.Projection {
    internal static class LegacyXlsAutoFilterProjector {
        internal static void Project(ExcelSheet sheet, string range, IReadOnlyList<LegacyXlsAutoFilterCriteria> criteria) {
            if (criteria.Count == 0 || string.IsNullOrWhiteSpace(range)) {
                return;
            }

            var equalityFilters = new Dictionary<uint, IEnumerable<string>>();
            var blankFilters = new List<LegacyXlsAutoFilterCriteria>();
            var blankOrValueFilters = new List<LegacyXlsAutoFilterCriteria>();
            var customFilters = new List<LegacyXlsAutoFilterCriteria>();
            var top10Filters = new List<LegacyXlsAutoFilterCriteria>();
            foreach (LegacyXlsAutoFilterCriteria columnCriteria in criteria) {
                if (CanProjectAsBlankOrValueList(columnCriteria)) {
                    blankOrValueFilters.Add(columnCriteria);
                } else if (CanProjectAsEqualityList(columnCriteria)) {
                    equalityFilters[columnCriteria.ColumnId] = columnCriteria.Conditions.Select(condition => condition.Value).ToArray();
                } else if (columnCriteria.Kind == LegacyXlsAutoFilterKind.Blanks) {
                    blankFilters.Add(columnCriteria);
                } else if (columnCriteria.Kind == LegacyXlsAutoFilterKind.NonBlanks) {
                    customFilters.Add(columnCriteria);
                } else if (columnCriteria.IsTop10) {
                    top10Filters.Add(columnCriteria);
                } else {
                    customFilters.Add(columnCriteria);
                }
            }

            sheet.AddAutoFilterCore(range, equalityFilters.Count == 0 ? null : equalityFilters);

            foreach (LegacyXlsAutoFilterCriteria columnCriteria in blankFilters) {
                sheet.ApplyAutoFilterBlankCriteria(range, columnCriteria.ColumnId);
            }

            foreach (LegacyXlsAutoFilterCriteria columnCriteria in blankOrValueFilters) {
                ProjectBlankOrValueList(sheet, range, columnCriteria);
            }

            foreach (LegacyXlsAutoFilterCriteria columnCriteria in customFilters) {
                sheet.ApplyAutoFilterCustomCriteria(
                    range,
                    columnCriteria.ColumnId,
                    columnCriteria.MatchAll,
                    columnCriteria.Conditions.Select(condition => (ToOperator(condition.Operator), ToValue(columnCriteria, condition))).ToArray());
            }

            foreach (LegacyXlsAutoFilterCriteria columnCriteria in top10Filters) {
                sheet.ApplyAutoFilterTop10Criteria(
                    range,
                    columnCriteria.ColumnId,
                    columnCriteria.Top10Value!.Value,
                    columnCriteria.Top10IsTop,
                    columnCriteria.Top10IsPercent);
            }
        }

        private static bool CanProjectAsEqualityList(LegacyXlsAutoFilterCriteria criteria) {
            return criteria.Kind == LegacyXlsAutoFilterKind.Custom
                && criteria.Conditions.Count > 0
                && (criteria.Conditions.Count == 1 || !criteria.MatchAll)
                && criteria.Conditions.All(condition =>
                    condition.ValueKind != LegacyXlsAutoFilterValueKind.Blank
                    && condition.Operator == LegacyXlsAutoFilterOperator.Equal
                    && !condition.HasTextWildcardPattern);
        }

        private static bool CanProjectAsBlankOrValueList(LegacyXlsAutoFilterCriteria criteria) {
            return criteria.Kind == LegacyXlsAutoFilterKind.Custom
                && criteria.Conditions.Count == 2
                && !criteria.MatchAll
                && criteria.Conditions.Count(condition => condition.ValueKind == LegacyXlsAutoFilterValueKind.Blank) == 1
                && criteria.Conditions.Count(condition =>
                    condition.ValueKind != LegacyXlsAutoFilterValueKind.Blank
                    && condition.Operator == LegacyXlsAutoFilterOperator.Equal
                    && !condition.HasTextWildcardPattern) == 1;
        }

        private static void ProjectBlankOrValueList(ExcelSheet sheet, string range, LegacyXlsAutoFilterCriteria criteria) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode worksheet = sheet.WorksheetMetadataRoot;
            OfficeXmlNode filter = worksheet.Child(ns, "autoFilter");
            if (filter.IsNone || !string.Equals(filter.Attribute("ref"), range, StringComparison.OrdinalIgnoreCase)) {
                sheet.AddAutoFilterCore(range);
                filter = sheet.WorksheetMetadataRoot.Child(ns, "autoFilter");
            }
            if (filter.IsNone) return;

            foreach (OfficeXmlNode column in filter.Children(ns, "filterColumn")) {
                if (column.UInt32Attribute("colId") == criteria.ColumnId) {
                    column.Remove();
                    break;
                }
            }

            LegacyXlsAutoFilterCondition valueCondition = criteria.Conditions.Single(condition => condition.ValueKind != LegacyXlsAutoFilterValueKind.Blank);
            OfficeXmlNode filterColumn = filter.Append(filter.CreateElement(ns, "filterColumn"));
            filterColumn.SetUInt32Attribute("colId", criteria.ColumnId);
            OfficeXmlNode values = filterColumn.Append(filterColumn.CreateElement(ns, "filters"));
            values.SetBooleanAttribute("blank", true);
            values.Append(values.CreateElement(ns, "filter")).SetAttribute("val", valueCondition.Value);
        }

        private static string ToOperator(LegacyXlsAutoFilterOperator @operator) {
            return @operator switch {
                LegacyXlsAutoFilterOperator.LessThan => "lessThan",
                LegacyXlsAutoFilterOperator.Equal => "equal",
                LegacyXlsAutoFilterOperator.LessThanOrEqual => "lessThanOrEqual",
                LegacyXlsAutoFilterOperator.GreaterThan => "greaterThan",
                LegacyXlsAutoFilterOperator.NotEqual => "notEqual",
                _ => "greaterThanOrEqual"
            };
        }

        private static string ToValue(LegacyXlsAutoFilterCriteria criteria, LegacyXlsAutoFilterCondition condition) {
            return criteria.Kind == LegacyXlsAutoFilterKind.NonBlanks ? " " : condition.Value;
        }
    }
}

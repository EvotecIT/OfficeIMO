namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static readonly string[] MaterializedPivotRelativeDateTypes = {
            PivotXml.PivotFilterValues.Yesterday, PivotXml.PivotFilterValues.Today, PivotXml.PivotFilterValues.Tomorrow,
            PivotXml.PivotFilterValues.LastWeek, PivotXml.PivotFilterValues.ThisWeek, PivotXml.PivotFilterValues.NextWeek,
            PivotXml.PivotFilterValues.LastMonth, PivotXml.PivotFilterValues.ThisMonth, PivotXml.PivotFilterValues.NextMonth,
            PivotXml.PivotFilterValues.LastQuarter, PivotXml.PivotFilterValues.ThisQuarter, PivotXml.PivotFilterValues.NextQuarter,
            PivotXml.PivotFilterValues.LastYear, PivotXml.PivotFilterValues.ThisYear, PivotXml.PivotFilterValues.NextYear,
            PivotXml.PivotFilterValues.YearToDate
        };

        private static bool IsMaterializedPivotRelativeDateFilter(PivotXml.PivotFilter filter)
            => filter.Type != null && Array.IndexOf(MaterializedPivotRelativeDateTypes, filter.Type) >= 0;

        private static PivotXml.DynamicFilter QualifiedMaterializedPivotRelativeDateFilter(PivotXml.PivotFilter filter) {
            if (filter.MeasureField != null || filter.StringValue1 != null || filter.StringValue2 != null)
                throw new NotSupportedException("The relative-date filter has no qualified saved predicate.");
            var columns = filter.AutoFilter?.Elements<PivotXml.FilterColumn>().ToArray() ?? Array.Empty<PivotXml.FilterColumn>();
            if (filter.AutoFilter?.ChildElements.Count != 1 || columns.Length != 1
                || columns[0].ColumnId != 0 || columns[0].ChildElements.Count != 1
                || columns[0].GetFirstChild<PivotXml.DynamicFilter>() is not PivotXml.DynamicFilter dynamic
                || dynamic.ChildElements.Count != 0 || dynamic.Type != ResolveDynamicFilterType(filter.Type!)
                || dynamic.GetAttributes().Count is not (1 or 3)
                || (dynamic.Val == null) != (dynamic.MaxVal == null)
                || (dynamic.Val != null && (double.IsNaN(dynamic.Val.Value) || double.IsInfinity(dynamic.Val.Value)
                    || double.IsNaN(dynamic.MaxVal!.Value) || double.IsInfinity(dynamic.MaxVal.Value))))
                throw new NotSupportedException("The relative-date filter has no qualified saved dynamic predicate.");
            return dynamic;
        }

        private static bool TryMaterializedPivotRelativeDateBounds(string type, DateTime today,
            out DateTime start, out DateTime end) {
            DateTime week = today.AddDays(-(int)today.DayOfWeek);
            DateTime month = new(today.Year, today.Month, 1);
            DateTime quarter = new(today.Year, ((today.Month - 1) / 3) * 3 + 1, 1);
            DateTime year = new(today.Year, 1, 1);
            if (type == PivotXml.PivotFilterValues.Yesterday) { start = today.AddDays(-1); end = today; }
            else if (type == PivotXml.PivotFilterValues.Today) { start = today; end = today.AddDays(1); }
            else if (type == PivotXml.PivotFilterValues.Tomorrow) { start = today.AddDays(1); end = today.AddDays(2); }
            else if (type == PivotXml.PivotFilterValues.LastWeek) { start = week.AddDays(-7); end = week; }
            else if (type == PivotXml.PivotFilterValues.ThisWeek) { start = week; end = week.AddDays(7); }
            else if (type == PivotXml.PivotFilterValues.NextWeek) { start = week.AddDays(7); end = week.AddDays(14); }
            else if (type == PivotXml.PivotFilterValues.LastMonth) { start = month.AddMonths(-1); end = month; }
            else if (type == PivotXml.PivotFilterValues.ThisMonth) { start = month; end = month.AddMonths(1); }
            else if (type == PivotXml.PivotFilterValues.NextMonth) { start = month.AddMonths(1); end = month.AddMonths(2); }
            else if (type == PivotXml.PivotFilterValues.LastQuarter) { start = quarter.AddMonths(-3); end = quarter; }
            else if (type == PivotXml.PivotFilterValues.ThisQuarter) { start = quarter; end = quarter.AddMonths(3); }
            else if (type == PivotXml.PivotFilterValues.NextQuarter) { start = quarter.AddMonths(3); end = quarter.AddMonths(6); }
            else if (type == PivotXml.PivotFilterValues.LastYear) { start = year.AddYears(-1); end = year; }
            else if (type == PivotXml.PivotFilterValues.ThisYear) { start = year; end = year.AddYears(1); }
            else if (type == PivotXml.PivotFilterValues.NextYear) { start = year.AddYears(1); end = year.AddYears(2); }
            else if (type == PivotXml.PivotFilterValues.YearToDate) { start = year; end = today.AddDays(1); }
            else { start = end = default; return false; }
            return true;
        }

        private static void UpdateMaterializedPivotRelativeDateBounds(PivotXml.PivotTableDefinition definition,
            DateTime referenceDate, ExcelDateSystem dateSystem) {
            foreach (PivotXml.PivotFilter filter in definition.PivotFilters?.Elements<PivotXml.PivotFilter>()
                .Where(IsMaterializedPivotRelativeDateFilter) ?? Enumerable.Empty<PivotXml.PivotFilter>()) {
                if (!TryMaterializedPivotRelativeDateBounds(filter.Type!, referenceDate,
                    out DateTime start, out DateTime end)) continue;
                PivotXml.DynamicFilter dynamic = QualifiedMaterializedPivotRelativeDateFilter(filter);
                dynamic.Val = ExcelPivotCacheDateCodec.ToSerial(start, dateSystem);
                dynamic.MaxVal = ExcelPivotCacheDateCodec.ToSerial(end, dateSystem);
            }
        }
    }
}

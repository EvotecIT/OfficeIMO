using System.Globalization;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private void ApplyMaterializedPivotFilters(
            ExcelSheet source, PivotXml.PivotTableDefinition definition, PivotXml.CacheField[] cacheFields,
            IReadOnlyList<PivotFieldValues> maps,
            IReadOnlyDictionary<int, Dictionary<PivotFieldValue, string>> captions,
            PivotXml.DataField[] measures, IReadOnlyList<int> axisFields,
            int[] rowAxisFields, int[] columnAxisFields, bool qualifiedValuesPlacement,
            bool valuesBeforeInnerRowField,
            IReadOnlyDictionary<int, PivotNumericGrouping> groupings,
            IReadOnlyDictionary<int, PivotDateGrouping> dateGroupings,
            IReadOnlyDictionary<int, PivotManualGrouping> manualGroupings,
            PivotMaterializationVisibility visibility,
            int firstRow, int lastRow, int firstColumn, int limit,
            DateTime referenceDate, CancellationToken token) {
            if (definition.PivotFilters == null) return;
            var filters = definition.PivotFilters.Elements<PivotXml.PivotFilter>().ToArray();
            if (filters.Length != definition.PivotFilters.ChildElements.Count || filters.Length > 256
                || (long)(lastRow - firstRow) * filters.Length > limit)
                throw new NotSupportedException("The pivot filters exceed the qualified materialization budget or shape.");

            foreach (PivotXml.PivotFilter filter in filters.Where(IsMaterializedPivotFixedDateFilter)) {
                int field = QualifiedPivotFilterField(filter, cacheFields, axisFields);
                if (!maps[field].Items.Any(key => key.Kind == PivotFieldValueKind.Date)
                    || maps[field].Items.Any(key => key.Kind != PivotFieldValueKind.Date && key.Kind != PivotFieldValueKind.Blank))
                    throw new NotSupportedException("Fixed-date filter materialization requires a date-valued pivot field.");
                string type = filter.Type!;
                bool wholeDay = QualifiedPivotWholeDay(filter);
                double first, second = 0;
                if (type == PivotXml.PivotFilterValues.DateBetween || type == PivotXml.PivotFilterValues.DateNotBetween) {
                    (first, second) = QualifiedPivotValueRange(filter);
                } else {
                    var predicate = QualifiedPivotCustomFilter(filter);
                    if ((predicate.Operator ?? PivotXml.FilterOperatorValues.Equal) != ResolveSingleFilterOperator(type)
                        || !TryFinitePivotThreshold(predicate.Val, out first)
                        || (filter.StringValue1 != null && (!TryFinitePivotThreshold(filter.StringValue1, out double savedFirst)
                            || savedFirst != first)) || filter.StringValue2 != null)
                        throw new NotSupportedException("The fixed-date filter has no qualified saved predicate.");
                }
                double lower = wholeDay ? Math.Floor(first) : first;
                double upper = wholeDay ? Math.Floor(second) : second;
                var included = new HashSet<PivotFieldValue>(maps[field].Items.Where(key => {
                    if (key.Kind != PivotFieldValueKind.Date) return false;
                    double serial = ExcelPivotCacheDateCodec.ToSerial(key.Date!.Value, _excelDocument.DateSystem);
                    if (wholeDay) {
                        serial = Math.Floor(serial);
                    }
                    return type == PivotXml.PivotFilterValues.DateBetween ? serial >= lower && serial <= upper
                        : type == PivotXml.PivotFilterValues.DateNotBetween ? serial < lower || serial > upper
                        : MatchesMaterializedPivotValueComparison(serial, lower, ResolveSingleFilterOperator(type));
                }));
                FilterMaterializedSourceRows(source, visibility.IncludedRows, included, field,
                    groupings, dateGroupings, manualGroupings, firstRow, lastRow, firstColumn, token);
            }

            foreach (PivotXml.PivotFilter filter in filters.Where(IsMaterializedPivotCalendarFilter)) {
                int field = QualifiedPivotFilterField(filter, cacheFields, axisFields);
                if (!maps[field].Items.Any(key => key.Kind == PivotFieldValueKind.Date)
                    || maps[field].Items.Any(key => key.Kind != PivotFieldValueKind.Date && key.Kind != PivotFieldValueKind.Blank))
                    throw new NotSupportedException("Calendar-period filter materialization requires a date-valued pivot field.");
                string type = filter.Type!;
                if (!TryMaterializedPivotCalendarMonths(type, out int firstMonth, out int lastMonth)
                    || filter.MeasureField != null || filter.StringValue1 != null || filter.StringValue2 != null)
                    throw new NotSupportedException("The calendar-period filter has no qualified saved predicate.");
                var columns = filter.AutoFilter?.Elements<PivotXml.FilterColumn>().ToArray() ?? Array.Empty<PivotXml.FilterColumn>();
                if (filter.AutoFilter?.ChildElements.Count != 1 || columns.Length != 1
                    || columns[0].ColumnId != 0 || columns[0].ChildElements.Count != 1
                    || columns[0].GetFirstChild<PivotXml.DynamicFilter>() is not PivotXml.DynamicFilter dynamic
                    || dynamic.ChildElements.Count != 0 || dynamic.GetAttributes().Count != 1
                    || dynamic.Type != ResolveDynamicFilterType(type))
                    throw new NotSupportedException("The calendar-period filter has no qualified saved dynamic predicate.");
                var included = new HashSet<PivotFieldValue>(maps[field].Items.Where(key =>
                    key.Kind == PivotFieldValueKind.Date
                    && key.Date!.Value.Month >= firstMonth && key.Date.Value.Month <= lastMonth));
                FilterMaterializedSourceRows(source, visibility.IncludedRows, included, field,
                    groupings, dateGroupings, manualGroupings, firstRow, lastRow, firstColumn, token);
            }

            foreach (PivotXml.PivotFilter filter in filters.Where(IsMaterializedPivotRelativeDateFilter)) {
                int field = QualifiedPivotFilterField(filter, cacheFields, axisFields);
                if (!maps[field].Items.Any(key => key.Kind == PivotFieldValueKind.Date)
                    || maps[field].Items.Any(key => key.Kind != PivotFieldValueKind.Date && key.Kind != PivotFieldValueKind.Blank))
                    throw new NotSupportedException("Relative-date filter materialization requires a date-valued pivot field.");
                QualifiedMaterializedPivotRelativeDateFilter(filter);
                if (!TryMaterializedPivotRelativeDateBounds(filter.Type!, referenceDate,
                    out DateTime start, out DateTime end))
                    throw new NotSupportedException("The relative-date filter has no qualified calendar interval.");
                var included = new HashSet<PivotFieldValue>(maps[field].Items.Where(key =>
                    key.Kind == PivotFieldValueKind.Date && key.Date!.Value >= start && key.Date.Value < end));
                FilterMaterializedSourceRows(source, visibility.IncludedRows, included, field,
                    groupings, dateGroupings, manualGroupings, firstRow, lastRow, firstColumn, token);
            }

            foreach (PivotXml.PivotFilter filter in filters.Where(IsMaterializedPivotLabelComparison)) {
                int field = QualifiedPivotFilterField(filter, cacheFields, axisFields);
                bool numericItems = maps[field].Items.Any(key => key.Kind == PivotFieldValueKind.Number);
                if (maps[field].Items.Any(key => key.Kind == PivotFieldValueKind.Date))
                    throw new NotSupportedException("Label-filter materialization has not qualified formatted date captions.");
                uint numberFormatId = 0;
                string? numberFormatCode = null;
                if (numericItems) {
                    var pivotFields = definition.PivotFields?.Elements<PivotXml.PivotField>().ToArray() ?? Array.Empty<PivotXml.PivotField>();
                    if (field >= pivotFields.Length)
                        throw new NotSupportedException("The numeric label field has no saved pivot format.");
                    numberFormatId = pivotFields[field].NumberFormatId ?? 0;
                    if (numberFormatId != 0) {
                        var workbook = ExcelPartRef.Workbook(_excelDocument);
                        if (!BuildNumberFormatCodeMap(ExcelDocument.ReadWorkbookStyles(workbook)).TryGetValue(numberFormatId, out numberFormatCode)
                            || numberFormatCode is not ("#,##0" or "#,##0.00" or "#,##0.000" or "0.00" or "0.0" or "0.0%" or "0.00%" or "0.000"
                                or "$#,##0" or "\\$#,##0" or "$#,##0.00" or "\\$#,##0.00"
                                or "#,##0.00;(#,##0.00)" or "#,##0.00;\\(#,##0.00\\)"))
                            throw new NotSupportedException("The numeric label format is not qualified for materialization.");
                    }
                }
                string DisplayCaption(PivotFieldValue key) {
                    if (captions.TryGetValue(field, out var names) && names.TryGetValue(key, out string? renamed))
                        return renamed;
                    return PivotMaterializedCaption(key, _excelDocument.DateSystem, numberFormatId, numberFormatCode);
                }
                string needle = filter.StringValue1
                    ?? throw new NotSupportedException("The label filter has no saved criterion.");
                var type = filter.Type!;
                HashSet<PivotFieldValue> included;
                if (IsMaterializedPivotLabelRange(type)) {
                    string? second = filter.StringValue2;
                    ValidateMaterializedPivotLabelRangePredicate(filter, needle, second);
                    if (numericItems) {
                        if (maps[field].Items.Any(key => key.Kind != PivotFieldValueKind.Number)
                            || !IsQualifiedPivotNumericLabelOrderingText(needle, numberFormatId, numberFormatCode)
                            || (second != null && !IsQualifiedPivotNumericLabelOrderingText(second, numberFormatId, numberFormatCode))
                            || maps[field].Items.Any(key => !IsQualifiedPivotNumericLabelOrderingText(DisplayCaption(key), numberFormatId, numberFormatCode)))
                            throw new NotSupportedException("Numeric label range materialization requires qualified General, grouped integer, or two-decimal captions and criteria.");
                    } else if (!IsQualifiedPivotLabelOrderingText(needle)
                        || (second != null && !IsQualifiedPivotLabelOrderingText(second))
                        || maps[field].Items.Any(key => !IsQualifiedPivotLabelOrderingText(DisplayCaption(key))))
                        throw new NotSupportedException("Label range materialization requires ASCII alphabetic captions and criteria; localized text ordering is not qualified.");
                    CompareInfo compareInfo = CultureInfo.CurrentCulture.CompareInfo;
                    included = new HashSet<PivotFieldValue>(maps[field].Items.Where(key => {
                        return MatchesMaterializedPivotLabelRange(DisplayCaption(key), needle, second, type, compareInfo, numericItems);
                    }));
                } else {
                    string savedPattern = NormalizePivotFilterAutoFilterValue(type, needle);
                    var comparison = ResolveSingleFilterOperator(type);
                    ValidateMaterializedPivotLabelPredicate(filter, savedPattern, comparison);
                    bool negate = comparison == PivotXml.FilterOperatorValues.NotEqual;
                    included = new HashSet<PivotFieldValue>(maps[field].Items.Where(key => {
                        return MatchesFormulaWildcard(savedPattern, DisplayCaption(key)) != negate;
                    }));
                }
                FilterMaterializedSourceRows(source, visibility.IncludedRows, included, field,
                    groupings, dateGroupings, manualGroupings, firstRow, lastRow, firstColumn, token);
            }

            foreach (PivotXml.PivotFilter filter in filters.Where(IsMaterializedPivotValueFilter)) {
                int field = QualifiedPivotFilterField(filter, cacheFields, axisFields);
                if (filter.MeasureField == null || filter.MeasureField.Value >= measures.Length)
                    throw new NotSupportedException("Value-filter materialization requires a saved measure.");
                int rowPosition = Array.IndexOf(rowAxisFields, field);
                int[] fieldPrefix = rowPosition >= 0
                    ? rowAxisFields.Take(rowPosition + 1).ToArray()
                    : columnAxisFields.Take(Array.IndexOf(columnAxisFields, field) + 1).ToArray();
                var type = filter.Type!;
                double first = 0, second = 0;
                PivotXml.Top10? ranking = null;
                if (IsMaterializedPivotValueRanking(type)) {
                    ranking = QualifiedPivotRankingFilter(filter);
                } else if (type == PivotXml.PivotFilterValues.ValueBetween || type == PivotXml.PivotFilterValues.ValueNotBetween) {
                    (first, second) = QualifiedPivotValueRange(filter);
                } else {
                    var custom = QualifiedPivotCustomFilter(filter);
                    var comparison = ResolveSingleFilterOperator(type);
                    if ((custom.Operator ?? PivotXml.FilterOperatorValues.Equal) != comparison
                        || !TryFinitePivotThreshold(custom.Val, out first))
                        throw new NotSupportedException("The value filter does not have a qualified finite comparison threshold.");
                }
                bool qualifiedThreeLevelValueFilter = axisFields.Count == 3
                    && rowAxisFields.Length == 3 && columnAxisFields.Length == 0
                    && fieldPrefix.Length == 3 && measures.Length == 1
                    && (type == PivotXml.PivotFilterValues.ValueGreaterThan
                        || type == PivotXml.PivotFilterValues.ValueBetween
                        || (type == PivotXml.PivotFilterValues.Count && ranking != null
                            && (ranking.Top == false
                                ? ranking.Val == 1d
                                : ranking.Val is >= 1d and <= 2d)));
                bool qualifiedThreeLevelMixedValueFilter = axisFields.Count == 3
                    && rowAxisFields.Length == 2 && columnAxisFields.Length == 1
                    && measures.Length == 1
                    && ((rowPosition == 1 && fieldPrefix.Length == 2
                            && (type == PivotXml.PivotFilterValues.ValueGreaterThan
                                || type == PivotXml.PivotFilterValues.ValueBetween
                                || (type == PivotXml.PivotFilterValues.Count && ranking?.Val == 1d)))
                        || (rowPosition < 0 && fieldPrefix.Length == 1
                            && (type == PivotXml.PivotFilterValues.ValueGreaterThan
                                || (type == PivotXml.PivotFilterValues.Count && ranking?.Val == 1d))));
                bool qualifiedTwoMeasureMixedTopCount = axisFields.Count == 3
                    && rowAxisFields.Length == 2 && columnAxisFields.Length == 1
                    && measures.Length == 2 && rowPosition == 1 && fieldPrefix.Length == 2
                    && qualifiedValuesPlacement && filters.Length == 1
                    && measures.All(measure => (measure.Subtotal ?? PivotXml.DataConsolidateFunctionValues.Sum)
                        == PivotXml.DataConsolidateFunctionValues.Sum)
                    && type == PivotXml.PivotFilterValues.Count && ranking?.Top != false
                    && ranking?.Val == 1d;
                if (axisFields.Count > 1 && !qualifiedThreeLevelValueFilter && !qualifiedThreeLevelMixedValueFilter
                    && !qualifiedTwoMeasureMixedTopCount
                    && (axisFields.Count != 2 || measures.Length != 1))
                    throw new NotSupportedException("The multi-field value filter has no qualified axis rule.");
                var measure = measures[filter.MeasureField.Value];
                if (valuesBeforeInnerRowField && qualifiedTwoMeasureMixedTopCount) {
                    var measureRows = new bool[measures.Length][];
                    for (int index = 0; index < measureRows.Length; index++)
                        measureRows[index] = (bool[])visibility.IncludedRows.Clone();
                    ApplyMaterializedPivotValueFilter(source, measureRows[filter.MeasureField.Value], fieldPrefix, measure,
                        type, first, second, ranking, groupings, dateGroupings, manualGroupings,
                        firstRow, lastRow, firstColumn, limit, token);
                    if (!measureRows[filter.MeasureField.Value].Any(include => include))
                        throw new NotSupportedException("The selected pivot measure has no source records after filtering.");
                    visibility.MeasureIncludedRows = measureRows;
                } else {
                    ApplyMaterializedPivotValueFilter(source, visibility.IncludedRows, fieldPrefix, measure,
                        type, first, second, ranking, groupings, dateGroupings, manualGroupings,
                        firstRow, lastRow, firstColumn, limit, token);
                }
            }

            if (filters.Any(filter => !IsMaterializedPivotFixedDateFilter(filter)
                && !IsMaterializedPivotCalendarFilter(filter)
                && !IsMaterializedPivotRelativeDateFilter(filter)
                && !IsMaterializedPivotLabelComparison(filter)
                && !IsMaterializedPivotValueFilter(filter)))
                throw new NotSupportedException("This pivot label or value filter is not qualified for materialization.");
            if (!visibility.IncludedRows.Any(include => include))
                throw new NotSupportedException("The pivot filters select no source records for materialization.");
        }

        private static bool IsMaterializedPivotLabelComparison(PivotXml.PivotFilter filter) {
            var type = filter.Type;
            return type == PivotXml.PivotFilterValues.CaptionEqual || type == PivotXml.PivotFilterValues.CaptionNotEqual
                || type == PivotXml.PivotFilterValues.CaptionBeginsWith || type == PivotXml.PivotFilterValues.CaptionNotBeginsWith
                || type == PivotXml.PivotFilterValues.CaptionEndsWith || type == PivotXml.PivotFilterValues.CaptionNotEndsWith
                || type == PivotXml.PivotFilterValues.CaptionContains || type == PivotXml.PivotFilterValues.CaptionNotContains
                || type == PivotXml.PivotFilterValues.CaptionGreaterThan || type == PivotXml.PivotFilterValues.CaptionGreaterThanOrEqual
                || type == PivotXml.PivotFilterValues.CaptionLessThan || type == PivotXml.PivotFilterValues.CaptionLessThanOrEqual
                || type == PivotXml.PivotFilterValues.CaptionBetween || type == PivotXml.PivotFilterValues.CaptionNotBetween;
        }

        private static bool IsMaterializedPivotFixedDateFilter(PivotXml.PivotFilter filter) =>
            filter.Type is { } type && ExcelOpenXmlValueTypeExtensions.TryParseOpenXmlValue(type, out ExcelPivotFilterType value)
                && IsMaterializedPivotFixedDateFilter(value);

        private static bool IsMaterializedPivotFixedDateFilter(ExcelPivotFilterType? type) => type is
            ExcelPivotFilterType.DateEqual or ExcelPivotFilterType.DateNotEqual
            or ExcelPivotFilterType.DateNewerThan or ExcelPivotFilterType.DateNewerThanOrEqual
            or ExcelPivotFilterType.DateOlderThan or ExcelPivotFilterType.DateOlderThanOrEqual
            or ExcelPivotFilterType.DateBetween or ExcelPivotFilterType.DateNotBetween;

        private static bool QualifiedPivotWholeDay(PivotXml.PivotFilter filter) {
            byte[] bytes = Encoding.UTF8.GetBytes(filter.OuterXml);
            var tree = OfficeIMO.Core.Internal.OpenXml.OfficeXmlTree.Parse(bytes, bytes.Length,
                new OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.Table());
            return QualifiedPivotWholeDay(new OfficeXmlNode(tree, tree.Root));
        }

        private static bool QualifiedPivotWholeDay(OfficeXmlNode filter) {
            const string x15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";
            OfficeXmlNode list = filter.Child(WorksheetMarkup, "extLst");
            if (list.IsNone) return false;
            OfficeXmlNode extension = list.FirstChild;
            OfficeXmlNode setting = extension.FirstChild;
            if (!extension.Is(WorksheetMarkup, "ext") || extension.NextSibling.Exists
                || !string.Equals(extension.Attribute("uri"), ExcelExtensionUris.PivotFilterWholeDay, StringComparison.OrdinalIgnoreCase)
                || !setting.Is(x15, "pivotFilter") || setting.NextSibling.Exists
                || setting.BooleanAttribute("useWholeDay") is not bool useWholeDay) {
                throw new NotSupportedException("The fixed-date filter has an unsupported whole-day extension.");
            }
            return useWholeDay;
        }

        private static readonly string[] MaterializedPivotCalendarMonthTypes = {
            PivotXml.PivotFilterValues.January, PivotXml.PivotFilterValues.February, PivotXml.PivotFilterValues.March,
            PivotXml.PivotFilterValues.April, PivotXml.PivotFilterValues.May, PivotXml.PivotFilterValues.June,
            PivotXml.PivotFilterValues.July, PivotXml.PivotFilterValues.August, PivotXml.PivotFilterValues.September,
            PivotXml.PivotFilterValues.October, PivotXml.PivotFilterValues.November, PivotXml.PivotFilterValues.December
        };

        private static readonly string[] MaterializedPivotCalendarQuarterTypes = {
            PivotXml.PivotFilterValues.Quarter1, PivotXml.PivotFilterValues.Quarter2,
            PivotXml.PivotFilterValues.Quarter3, PivotXml.PivotFilterValues.Quarter4
        };

        private static bool IsMaterializedPivotCalendarFilter(PivotXml.PivotFilter filter)
            => filter.Type != null && TryMaterializedPivotCalendarMonths(filter.Type, out _, out _);

        private static bool TryMaterializedPivotCalendarMonths(string type, out int first, out int last) {
            int month = Array.FindIndex(MaterializedPivotCalendarMonthTypes, candidate => candidate == type);
            if (month >= 0) {
                first = last = month + 1;
                return true;
            }
            int quarter = Array.FindIndex(MaterializedPivotCalendarQuarterTypes, candidate => candidate == type);
            if (quarter >= 0) {
                first = quarter * 3 + 1;
                last = first + 2;
                return true;
            }
            first = last = 0;
            return false;
        }

        private static bool IsMaterializedPivotLabelRange(string type)
            => type == PivotXml.PivotFilterValues.CaptionGreaterThan || type == PivotXml.PivotFilterValues.CaptionGreaterThanOrEqual
                || type == PivotXml.PivotFilterValues.CaptionLessThan || type == PivotXml.PivotFilterValues.CaptionLessThanOrEqual
                || type == PivotXml.PivotFilterValues.CaptionBetween || type == PivotXml.PivotFilterValues.CaptionNotBetween;

        private static bool IsQualifiedPivotLabelOrderingText(string text)
            => text.Length > 0 && text.All(character => character is >= 'A' and <= 'Z' or >= 'a' and <= 'z');

        private static bool IsQualifiedPivotNumericLabelOrderingText(string text, uint numberFormatId, string? formatCode) {
            if (text.Length is < 1 or > 64) return false;
            int start = text[0] == '-' ? 1 : 0;
            if (start == text.Length) return false;
            bool Digits(int first, int end) {
                if (first >= end) return false;
                for (int index = first; index < end; index++)
                    if (text[index] is < '0' or > '9') return false;
                return true;
            }
            if (numberFormatId == 0) return Digits(start, text.Length);
            if (formatCode == "0.00")
                return text.Length - start >= 4 && text[text.Length - 3] == '.'
                    && Digits(start, text.Length - 3) && Digits(text.Length - 2, text.Length);
            if (formatCode != "#,##0" || start != 0) return false;
            int firstComma = text.IndexOf(',');
            if (firstComma < 0) return Digits(0, text.Length);
            if (firstComma is < 1 or > 3 || !Digits(0, firstComma)) return false;
            for (int index = firstComma; index < text.Length; index += 4) {
                if (text[index] != ',' || index + 4 > text.Length || !Digits(index + 1, index + 4)) return false;
            }
            return true;
        }

        private static void ValidateMaterializedPivotLabelRangePredicate(PivotXml.PivotFilter filter, string first, string? second) {
            string type = filter.Type!;
            if (!TryResolveBetweenFilter(type, out string firstOperator, out string secondOperator, out bool matchAll)) {
                ValidateMaterializedPivotLabelPredicate(filter, first, ResolveSingleFilterOperator(type));
                return;
            }
            if (second == null)
                throw new NotSupportedException("The label range filter has no saved second criterion.");
            var columns = filter.AutoFilter?.Elements<PivotXml.FilterColumn>().ToArray() ?? Array.Empty<PivotXml.FilterColumn>();
            if (columns.Length != 1 || columns[0].ColumnId != 0
                || columns[0].ChildElements.Count != 1
                || columns[0].GetFirstChild<PivotXml.CustomFilters>() is not PivotXml.CustomFilters custom
                || (custom.And == true) != matchAll
                || custom.ChildElements.Count != 2)
                throw new NotSupportedException("The label range filter does not have a qualified saved predicate.");
            var predicates = custom.Elements<PivotXml.CustomFilter>().ToArray();
            if (predicates.Length != 2 || (predicates[0].Operator ?? PivotXml.FilterOperatorValues.Equal) != firstOperator
                || predicates[0].Val != first || (predicates[1].Operator ?? PivotXml.FilterOperatorValues.Equal) != secondOperator
                || predicates[1].Val != second)
                throw new NotSupportedException("The label range filter does not have a qualified saved predicate.");
        }

        private static int CompareMaterializedPivotNumericLabels(string left, string right, CompareInfo compareInfo) {
            bool leftNegative = left[0] == '-';
            bool rightNegative = right[0] == '-';
            int leftStart = leftNegative ? 1 : 0;
            int rightStart = rightNegative ? 1 : 0;
            int comparison = compareInfo.Compare(left, leftStart, left.Length - leftStart,
                right, rightStart, right.Length - rightStart, CompareOptions.IgnoreCase);
            // Excel sorts the sign after the remaining caption: 2 precedes -2, while -20 follows both.
            return comparison != 0 ? comparison : leftNegative.CompareTo(rightNegative);
        }

        private static bool MatchesMaterializedPivotLabelRange(string label, string first, string? second,
            string type, CompareInfo compareInfo, bool numericCaption) {
            int Compare(string left, string right) => numericCaption
                ? CompareMaterializedPivotNumericLabels(left, right, compareInfo)
                : compareInfo.Compare(left, right, CompareOptions.IgnoreCase);
            int firstComparison = Compare(label, first);
            if (type == PivotXml.PivotFilterValues.CaptionGreaterThan) return firstComparison > 0;
            if (type == PivotXml.PivotFilterValues.CaptionGreaterThanOrEqual) return firstComparison >= 0;
            if (type == PivotXml.PivotFilterValues.CaptionLessThan) return firstComparison < 0;
            if (type == PivotXml.PivotFilterValues.CaptionLessThanOrEqual) return firstComparison <= 0;
            int secondComparison = Compare(label, second
                ?? throw new NotSupportedException("The label range filter has no saved second criterion."));
            if (type == PivotXml.PivotFilterValues.CaptionBetween) return firstComparison >= 0 && secondComparison <= 0;
            return firstComparison < 0 || secondComparison > 0;
        }

        private static void ValidateMaterializedPivotLabelPredicate(PivotXml.PivotFilter filter, string pattern,
            string comparison) {
            var columns = filter.AutoFilter?.Elements<PivotXml.FilterColumn>().ToArray() ?? Array.Empty<PivotXml.FilterColumn>();
            if (comparison == PivotXml.FilterOperatorValues.Equal && filter.Type == PivotXml.PivotFilterValues.CaptionEqual
                && columns.Length == 1 && columns[0].ColumnId == 0
                && columns[0].ChildElements.Count == 1
                && columns[0].GetFirstChild<PivotXml.Filters>() is PivotXml.Filters values
                && values.ChildElements.Count == 1 && values.GetFirstChild<PivotXml.Filter>()?.Val == pattern)
                return;
            var custom = QualifiedPivotCustomFilter(filter);
            if ((custom.Operator ?? PivotXml.FilterOperatorValues.Equal) != comparison
                || !string.Equals(custom.Val, pattern, StringComparison.Ordinal))
                throw new NotSupportedException("The label filter does not have a qualified saved predicate.");
        }

        private static bool IsMaterializedPivotValueFilter(PivotXml.PivotFilter filter) {
            var type = filter.Type;
            return type == PivotXml.PivotFilterValues.ValueEqual || type == PivotXml.PivotFilterValues.ValueNotEqual
                || type == PivotXml.PivotFilterValues.ValueGreaterThan || type == PivotXml.PivotFilterValues.ValueGreaterThanOrEqual
                || type == PivotXml.PivotFilterValues.ValueLessThan || type == PivotXml.PivotFilterValues.ValueLessThanOrEqual
                || type == PivotXml.PivotFilterValues.ValueBetween || type == PivotXml.PivotFilterValues.ValueNotBetween
                || type == PivotXml.PivotFilterValues.Count || type == PivotXml.PivotFilterValues.Percent || type == PivotXml.PivotFilterValues.Sum;
        }

        private static bool IsMaterializedPivotValueRanking(string type)
            => type == PivotXml.PivotFilterValues.Count || type == PivotXml.PivotFilterValues.Percent || type == PivotXml.PivotFilterValues.Sum;

        private static bool TryFinitePivotThreshold(string? text, out double value)
            => OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out value)
                && !double.IsNaN(value) && !double.IsInfinity(value);

        private static (double First, double Second) QualifiedPivotValueRange(PivotXml.PivotFilter filter) {
            string type = filter.Type!;
            TryResolveBetweenFilter(type, out string firstOperator, out string secondOperator, out bool matchAll);
            var columns = filter.AutoFilter?.Elements<PivotXml.FilterColumn>().ToArray() ?? Array.Empty<PivotXml.FilterColumn>();
            if (columns.Length != 1 || columns[0].ColumnId != 0 || columns[0].ChildElements.Count != 1
                || columns[0].GetFirstChild<PivotXml.CustomFilters>() is not PivotXml.CustomFilters custom
                || (custom.And == true) != matchAll || custom.ChildElements.Count != 2)
                throw new NotSupportedException("The value range filter has no qualified saved predicates.");
            var predicates = custom.Elements<PivotXml.CustomFilter>().ToArray();
            if (predicates.Length != 2 || (predicates[0].Operator ?? PivotXml.FilterOperatorValues.Equal) != firstOperator
                || (predicates[1].Operator ?? PivotXml.FilterOperatorValues.Equal) != secondOperator
                || !TryFinitePivotThreshold(predicates[0].Val, out double first)
                || !TryFinitePivotThreshold(predicates[1].Val, out double second)
                || first > second
                || (filter.StringValue1 != null && (!TryFinitePivotThreshold(filter.StringValue1, out double savedFirst) || savedFirst != first))
                || (filter.StringValue2 != null && (!TryFinitePivotThreshold(filter.StringValue2, out double savedSecond) || savedSecond != second)))
                throw new NotSupportedException("The value range filter has no qualified finite bounds.");
            return (first, second);
        }

        private static PivotXml.Top10 QualifiedPivotRankingFilter(PivotXml.PivotFilter filter) {
            var columns = filter.AutoFilter?.Elements<PivotXml.FilterColumn>().ToArray() ?? Array.Empty<PivotXml.FilterColumn>();
            if (columns.Length != 1 || columns[0].ColumnId != 0 || columns[0].ChildElements.Count != 1
                || columns[0].GetFirstChild<PivotXml.Top10>() is not PivotXml.Top10 ranking
                || ranking.Val is not double threshold || double.IsInfinity(threshold) || double.IsNaN(threshold)
                || threshold <= 0 || (filter.Type! == PivotXml.PivotFilterValues.Count && (threshold != Math.Truncate(threshold) || threshold > 100_000))
                || (filter.Type == PivotXml.PivotFilterValues.Percent && (threshold > 100 || ranking.Percent != true))
                || (filter.Type != PivotXml.PivotFilterValues.Percent && ranking.Percent == true)
                || (filter.StringValue1 != null && (!TryFinitePivotThreshold(filter.StringValue1, out double saved) || saved != threshold)))
                throw new NotSupportedException("The top/bottom value filter has no qualified saved ranking rule.");
            return ranking;
        }

        private static HashSet<PivotFieldValue> RankMaterializedPivotValues(
            (PivotFieldValue Key, double Value)[] values, string type, PivotXml.Top10 ranking) {
            if (values.Length == 0) return new HashSet<PivotFieldValue>();
            bool top = ranking.Top != false;
            Array.Sort(values, (left, right) => top
                ? right.Value.CompareTo(left.Value) : left.Value.CompareTo(right.Value));
            double requested = ranking.Val!.Value;
            double target = type == PivotXml.PivotFilterValues.Percent
                ? values.Sum(pair => pair.Value) * (requested / 100d) : requested;
            if (double.IsNaN(target) || double.IsInfinity(target))
                throw new NotSupportedException("The top/bottom percent total exceeds the qualified numeric range.");
            if (type == PivotXml.PivotFilterValues.Percent && target == 0)
                return new HashSet<PivotFieldValue>(values.Select(pair => pair.Key));
            int cutoffIndex = 0;
            if (type == PivotXml.PivotFilterValues.Count) {
                cutoffIndex = Math.Min(values.Length, (int)requested) - 1;
            } else {
                double accumulated = 0;
                for (; cutoffIndex < values.Length - 1; cutoffIndex++) {
                    accumulated += values[cutoffIndex].Value;
                    if (double.IsNaN(accumulated) || double.IsInfinity(accumulated))
                        throw new NotSupportedException("The top/bottom ranking total exceeds the qualified numeric range.");
                    if (target < 0 ? accumulated <= target : accumulated >= target) break;
                }
            }
            double cutoff = values[cutoffIndex].Value;
            if (type != PivotXml.PivotFilterValues.Count && cutoffIndex + 1 < values.Length
                && values[cutoffIndex + 1].Value == cutoff)
                throw new NotSupportedException(
                    "Top/bottom percent and sum ranking with a tied cutoff has no qualified Excel item order.");
            return new HashSet<PivotFieldValue>(values.Where(pair => top
                ? pair.Value >= cutoff : pair.Value <= cutoff).Select(pair => pair.Key));
        }

        private static HashSet<PivotFieldValue> RankMaterializedPivotErrorValues(
            (PivotFieldValue Key, ExcelCellData Result)[] results, PivotXml.Top10 ranking) {
            var values = new (PivotFieldValue Key, byte Code)[results.Length];
            for (int index = 0; index < results.Length; index++) {
                string error = (string)results[index].Result.Value!;
                if (!ExcelErrorCode.TryGetCode(error, out byte code) || code > 0x2a)
                    throw new NotSupportedException("The pivot error ranking contains an unqualified error value.");
                values[index] = (results[index].Key, code);
            }
            bool top = ranking.Top != false;
            Array.Sort(values, (left, right) => top
                ? left.Code.CompareTo(right.Code) : right.Code.CompareTo(left.Code));
            byte cutoff = values[Math.Min(values.Length, (int)ranking.Val!.Value) - 1].Code;
            return new HashSet<PivotFieldValue>(values.Where(pair => top
                ? pair.Code <= cutoff : pair.Code >= cutoff).Select(pair => pair.Key));
        }

        private static bool MatchesMaterializedPivotValueComparison(double value, double threshold,
            string comparison) {
            if (comparison == PivotXml.FilterOperatorValues.Equal) return value == threshold;
            if (comparison == PivotXml.FilterOperatorValues.NotEqual) return value != threshold;
            if (comparison == PivotXml.FilterOperatorValues.GreaterThan) return value > threshold;
            if (comparison == PivotXml.FilterOperatorValues.GreaterThanOrEqual) return value >= threshold;
            if (comparison == PivotXml.FilterOperatorValues.LessThan) return value < threshold;
            if (comparison == PivotXml.FilterOperatorValues.LessThanOrEqual) return value <= threshold;
            return false;
        }

        private static int QualifiedPivotFilterField(PivotXml.PivotFilter filter, PivotXml.CacheField[] fields, IReadOnlyList<int> axisFields) {
            if (filter.Field == null || filter.Field.Value >= fields.Length
                || !axisFields.Contains((int)filter.Field.Value)
                || fields[filter.Field.Value].DatabaseField == false
                || fields[filter.Field.Value].FieldGroup != null)
                throw new NotSupportedException("The pivot filter requires an ordinary row or column source field.");
            return (int)filter.Field.Value;
        }

        private static PivotXml.CustomFilter QualifiedPivotCustomFilter(PivotXml.PivotFilter filter) {
            var columns = filter.AutoFilter?.Elements<PivotXml.FilterColumn>().ToArray() ?? Array.Empty<PivotXml.FilterColumn>();
            if (columns.Length != 1 || columns[0].ColumnId != 0
                || columns[0].ChildElements.Count != 1
                || columns[0].GetFirstChild<PivotXml.CustomFilters>() is not PivotXml.CustomFilters customFilters
                || customFilters.Elements<PivotXml.CustomFilter>().Count() != 1)
                throw new NotSupportedException("The pivot filter requires one saved custom-filter predicate.");
            return customFilters.Elements<PivotXml.CustomFilter>().Single();
        }

        private static void FilterMaterializedSourceRows(
            ExcelSheet source, bool[] includedRows, HashSet<PivotFieldValue> includedKeys, int field,
            IReadOnlyDictionary<int, PivotNumericGrouping> groupings,
            IReadOnlyDictionary<int, PivotDateGrouping> dateGroupings,
            IReadOnlyDictionary<int, PivotManualGrouping> manualGroupings,
            int firstRow, int lastRow, int firstColumn, CancellationToken token) {
            for (int row = firstRow + 1; row <= lastRow; row++) {
                token.ThrowIfCancellationRequested();
                int index = row - firstRow - 1;
                if (!includedRows[index]) continue;
                var key = MaterializedPivotAxisKey(source, row, firstColumn + field, field,
                    groupings, dateGroupings, manualGroupings);
                if (!includedKeys.Contains(key)) includedRows[index] = false;
            }
        }
    }
}

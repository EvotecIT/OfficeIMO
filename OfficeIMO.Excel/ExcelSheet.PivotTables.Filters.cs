using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using System.Diagnostics;
using System.Globalization;
using System.Text;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {

        private const string WholeDayPivotFilterExtensionUri = "{0605FD5F-26C8-4aeb-8148-2DB25E43C511}";

        private static void EnsurePivotAxisItems(PivotXml.PivotField field, PivotXml.CacheField cache) {
            if (field.Axis == null || field.Items != null) return;
            PivotXml.GroupItems? groupItems = cache.FieldGroup?.GetFirstChild<PivotXml.GroupItems>();
            if (cache.DatabaseField == false && groupItems == null) return;
            int count = groupItems?.ChildElements.Count ?? cache.SharedItems?.ChildElements.Count ?? 0;
            bool subtotal = field.DefaultSubtotal != false;
            var items = new PivotXml.Items { Count = (uint)(count + (subtotal ? 1 : 0)) };
            for (int index = 0; index < count; index++) items.Append(new PivotXml.Item { Index = (uint)index });
            if (subtotal) items.Append(new PivotXml.Item { ItemType = PivotXml.ItemValues.Default });
            field.Items = items;
        }

        private static PivotXml.PageField CreatePageField(int fieldIndex, ExcelPivotFieldOptions? options, IReadOnlyList<string> values) {
            var pageField = new PivotXml.PageField { Field = fieldIndex };
            if (options == null || options.SelectedItem == null) {
                return pageField;
            }

            int selectedIndex = FindPivotItemIndex(options.SelectedItem!, values, options.FieldName, nameof(options.SelectedItem));
            pageField.Item = (uint)selectedIndex;
            return pageField;
        }

        private static void ApplyPivotFieldOptions(PivotXml.PivotField pivotField, ExcelPivotFieldOptions? options, WorkbookPart workbookPart,
            IReadOnlyList<string> values) {
            if (options == null) return;

            if (options.SortType.HasValue) pivotField.SortType = options.SortType.Value.ToOpenXmlToken();
            if (options.DefaultSubtotal.HasValue) pivotField.DefaultSubtotal = options.DefaultSubtotal.Value;
            if (options.SubtotalTop.HasValue) pivotField.SubtotalTop = options.SubtotalTop.Value;
            if (options.InsertBlankRow.HasValue) pivotField.InsertBlankRow = options.InsertBlankRow.Value;
            if (options.InsertPageBreak.HasValue) pivotField.InsertPageBreak = options.InsertPageBreak.Value;
            if (options.Compact.HasValue) pivotField.Compact = options.Compact.Value;
            if (options.Outline.HasValue) pivotField.Outline = options.Outline.Value;
            if (options.ShowDropDowns.HasValue) pivotField.ShowDropDowns = options.ShowDropDowns.Value;
            if (options.MultipleItemSelectionAllowed.HasValue) pivotField.MultipleItemSelectionAllowed = options.MultipleItemSelectionAllowed.Value;
            if (options.IncludeNewItemsInFilter.HasValue) pivotField.IncludeNewItemsInFilter = options.IncludeNewItemsInFilter.Value;
            if (!string.IsNullOrWhiteSpace(options.SubtotalCaption)) pivotField.SubtotalCaption = options.SubtotalCaption;

            uint? numberFormatId = ResolveNumberFormatId(workbookPart, options.NumberFormatId, options.NumberFormat);
            if (numberFormatId.HasValue) pivotField.NumberFormatId = numberFormatId.Value;

            ApplyPivotFieldItemFilters(pivotField, options, values);
        }

        private static void ApplyPivotFieldItemFilters(PivotXml.PivotField pivotField, ExcelPivotFieldOptions options, IReadOnlyList<string> values) {
            if (options.HiddenItems.Count == 0 && options.VisibleItems.Count == 0 && options.SelectedItem == null) return;
            if (values.Count == 0) {
                throw new ArgumentException($"Field '{options.FieldName}' has no cache items to filter.", nameof(options));
            }

            var hidden = new HashSet<int>();
            if (options.HiddenItems.Count > 0) {
                foreach (string item in options.HiddenItems) {
                    hidden.Add(FindPivotItemIndex(item, values, options.FieldName, nameof(options.HiddenItems)));
                }
            } else if (options.VisibleItems.Count > 0) {
                var visible = new HashSet<int>();
                foreach (string item in options.VisibleItems) {
                    visible.Add(FindPivotItemIndex(item, values, options.FieldName, nameof(options.VisibleItems)));
                }

                for (int i = 0; i < values.Count; i++) {
                    if (!visible.Contains(i)) hidden.Add(i);
                }
            }

            var items = new PivotXml.Items { Count = (uint)(values.Count + 1) };
            for (int i = 0; i < values.Count; i++) {
                var item = new PivotXml.Item { Index = (uint)i };
                if (hidden.Contains(i)) item.Hidden = true;
                items.Append(item);
            }
            items.Append(new PivotXml.Item { ItemType = PivotXml.ItemValues.Default });

            pivotField.Items = items;
            if (options.ShowAll == null) {
                pivotField.ShowAll = false;
            }
        }

        private static PivotXml.PivotFilters? CreatePivotFilters(IReadOnlyList<ExcelPivotFilter> filters,
            IDictionary<string, int> headerIndex,
            IReadOnlyList<ExcelPivotDataField> dataFields,
            ExcelDateSystem dateSystem) {
            if (filters.Count == 0) return null;

            var pivotFilters = new PivotXml.PivotFilters { Count = (uint)filters.Count };
            for (int i = 0; i < filters.Count; i++) {
                var filter = filters[i];
                int fieldIndex = ResolveFieldIndex(filter.FieldName, headerIndex, nameof(filters));
                var pivotFilter = new PivotXml.PivotFilter {
                    Field = (uint)fieldIndex,
                    Type = filter.Type.ToOpenXmlToken(),
                    EvaluationOrder = i,
                    Id = (uint)(i + 1)
                };

                string? value1 = GetPivotFilterValue1(filter, dateSystem);
                string? value2 = GetPivotFilterValue2(filter, dateSystem);
                if (!string.IsNullOrWhiteSpace(value1)) pivotFilter.StringValue1 = value1;
                if (!string.IsNullOrWhiteSpace(value2)) pivotFilter.StringValue2 = value2;
                if (!string.IsNullOrWhiteSpace(filter.Name)) pivotFilter.Name = filter.Name;
                if (!string.IsNullOrWhiteSpace(filter.Description)) pivotFilter.Description = filter.Description;
                if (!string.IsNullOrWhiteSpace(filter.DataFieldName)) {
                    pivotFilter.MeasureField = (uint)ResolvePivotDataFieldIndex(filter.DataFieldName!, dataFields);
                }

                pivotFilter.AutoFilter = CreatePivotFilterAutoFilter(filter, dateSystem);
                if (filter.WholeDay) {
                    pivotFilter.Append(new PivotXml.PivotFilterExtensionList(
                        new PivotXml.PivotFilterExtension(new PivotXml.PivotFilter2013 { UseWholeDay = true }) {
                            Uri = WholeDayPivotFilterExtensionUri
                        }));
                }
                pivotFilters.Append(pivotFilter);
            }

            return pivotFilters;
        }

        private static PivotXml.AutoFilter CreatePivotFilterAutoFilter(ExcelPivotFilter filter, ExcelDateSystem dateSystem) {
            var autoFilter = new PivotXml.AutoFilter { Reference = "A1" };
            var filterColumn = new PivotXml.FilterColumn { ColumnId = 0U };

            if (TryCreateTop10Filter(filter, out PivotXml.Top10 top10)) {
                filterColumn.Append(top10);
                autoFilter.Append(filterColumn);
                return autoFilter;
            }

            if (TryCreateDynamicFilter(filter, out PivotXml.DynamicFilter dynamicFilter)) {
                filterColumn.Append(dynamicFilter);
                autoFilter.Append(filterColumn);
                return autoFilter;
            }

            // Excel persists a plain caption equality as a value selection. A custom
            // equality can stop matching rounded numeric captions after refresh.
            if (filter.Type.ToOpenXmlToken() == PivotXml.PivotFilterValues.CaptionEqual
                && filter.Value1 is string exactCaption
                && exactCaption.IndexOfAny(new[] { '*', '?', '~' }) < 0) {
                var values = new PivotXml.Filters();
                values.Append(new PivotXml.Filter { Val = exactCaption });
                filterColumn.Append(values);
                autoFilter.Append(filterColumn);
                return autoFilter;
            }

            PivotXml.CustomFilters customFilters;

            if (TryResolveBetweenFilter(filter.Type.ToOpenXmlToken(), out string firstOperator, out string secondOperator, out bool matchAll)) {
                string? value1 = GetPivotFilterValue1(filter, dateSystem);
                string? value2 = GetPivotFilterValue2(filter, dateSystem);
                if (value1 == null || value2 == null) {
                    throw new ArgumentException($"Pivot filter '{filter.Type}' requires two values.", nameof(filter));
                }

                customFilters = new PivotXml.CustomFilters { And = matchAll };
                customFilters.Append(new PivotXml.CustomFilter {
                    Operator = firstOperator,
                    Val = value1
                });
                customFilters.Append(new PivotXml.CustomFilter {
                    Operator = secondOperator,
                    Val = value2
                });
            } else {
                string? value1 = GetPivotFilterValue1(filter, dateSystem);
                if (value1 == null) {
                    throw new ArgumentException($"Pivot filter '{filter.Type}' requires a value.", nameof(filter));
                }

                customFilters = new PivotXml.CustomFilters();
                customFilters.Append(new PivotXml.CustomFilter {
                    Operator = ResolveSingleFilterOperator(filter.Type.ToOpenXmlToken()),
                    Val = NormalizePivotFilterAutoFilterValue(filter.Type.ToOpenXmlToken(), value1)
                });
            }

            filterColumn.Append(customFilters);
            autoFilter.Append(filterColumn);
            return autoFilter;
        }

        private static string? GetPivotFilterValue1(ExcelPivotFilter filter, ExcelDateSystem dateSystem)
            => filter.DateValue1.HasValue
                ? InvariantNumberText.Get(ExcelDateSystemConverter.ToSerial(filter.DateValue1.Value, dateSystem))
                : filter.Value1;

        private static string? GetPivotFilterValue2(ExcelPivotFilter filter, ExcelDateSystem dateSystem)
            => filter.DateValue2.HasValue
                ? InvariantNumberText.Get(ExcelDateSystemConverter.ToSerial(filter.DateValue2.Value, dateSystem))
                : filter.Value2;

        private static bool TryCreateTop10Filter(ExcelPivotFilter filter, out PivotXml.Top10 top10) {
            var filterType = filter.Type.ToOpenXmlToken();
            if (filterType != PivotXml.PivotFilterValues.Count && filterType != PivotXml.PivotFilterValues.Percent && filterType != PivotXml.PivotFilterValues.Sum) {
                top10 = new PivotXml.Top10();
                return false;
            }

            if (filter.Value1 == null) {
                throw new ArgumentException($"Pivot filter '{filter.Type}' requires a value.", nameof(filter));
            }

            if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(filter.Value1, NumberStyles.Float, CultureInfo.InvariantCulture, out double value)) {
                throw new ArgumentException($"Pivot filter '{filter.Type}' value '{filter.Value1}' is not numeric.", nameof(filter));
            }

            top10 = new PivotXml.Top10 {
                Top = filter.IsTop ?? true,
                Percent = filter.IsPercent ?? filterType == PivotXml.PivotFilterValues.Percent,
                Val = value
            };

            if (!string.IsNullOrWhiteSpace(filter.FilterValue)) {
                if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(filter.FilterValue, NumberStyles.Float, CultureInfo.InvariantCulture, out double filterValue)) {
                    throw new ArgumentException($"Pivot filter '{filter.Type}' filter value '{filter.FilterValue}' is not numeric.", nameof(filter));
                }

                top10.FilterValue = filterValue;
            }

            return true;
        }

        private static bool TryCreateDynamicFilter(ExcelPivotFilter filter, out PivotXml.DynamicFilter dynamicFilter) {
            string? dynamicType = ResolveDynamicFilterType(filter.Type.ToOpenXmlToken());
            if (dynamicType == null) {
                dynamicFilter = new PivotXml.DynamicFilter();
                return false;
            }

            dynamicFilter = new PivotXml.DynamicFilter { Type = dynamicType };
            return true;
        }

        private static string? ResolveDynamicFilterType(string type) {
            if (type == PivotXml.PivotFilterValues.Today) return PivotXml.DynamicFilterValues.Today;
            if (type == PivotXml.PivotFilterValues.Yesterday) return PivotXml.DynamicFilterValues.Yesterday;
            if (type == PivotXml.PivotFilterValues.Tomorrow) return PivotXml.DynamicFilterValues.Tomorrow;
            if (type == PivotXml.PivotFilterValues.ThisWeek) return PivotXml.DynamicFilterValues.ThisWeek;
            if (type == PivotXml.PivotFilterValues.LastWeek) return PivotXml.DynamicFilterValues.LastWeek;
            if (type == PivotXml.PivotFilterValues.NextWeek) return PivotXml.DynamicFilterValues.NextWeek;
            if (type == PivotXml.PivotFilterValues.ThisMonth) return PivotXml.DynamicFilterValues.ThisMonth;
            if (type == PivotXml.PivotFilterValues.LastMonth) return PivotXml.DynamicFilterValues.LastMonth;
            if (type == PivotXml.PivotFilterValues.NextMonth) return PivotXml.DynamicFilterValues.NextMonth;
            if (type == PivotXml.PivotFilterValues.ThisQuarter) return PivotXml.DynamicFilterValues.ThisQuarter;
            if (type == PivotXml.PivotFilterValues.LastQuarter) return PivotXml.DynamicFilterValues.LastQuarter;
            if (type == PivotXml.PivotFilterValues.NextQuarter) return PivotXml.DynamicFilterValues.NextQuarter;
            if (type == PivotXml.PivotFilterValues.ThisYear) return PivotXml.DynamicFilterValues.ThisYear;
            if (type == PivotXml.PivotFilterValues.LastYear) return PivotXml.DynamicFilterValues.LastYear;
            if (type == PivotXml.PivotFilterValues.NextYear) return PivotXml.DynamicFilterValues.NextYear;
            if (type == PivotXml.PivotFilterValues.YearToDate) return PivotXml.DynamicFilterValues.YearToDate;
            if (type == PivotXml.PivotFilterValues.January) return PivotXml.DynamicFilterValues.January;
            if (type == PivotXml.PivotFilterValues.February) return PivotXml.DynamicFilterValues.February;
            if (type == PivotXml.PivotFilterValues.March) return PivotXml.DynamicFilterValues.March;
            if (type == PivotXml.PivotFilterValues.April) return PivotXml.DynamicFilterValues.April;
            if (type == PivotXml.PivotFilterValues.May) return PivotXml.DynamicFilterValues.May;
            if (type == PivotXml.PivotFilterValues.June) return PivotXml.DynamicFilterValues.June;
            if (type == PivotXml.PivotFilterValues.July) return PivotXml.DynamicFilterValues.July;
            if (type == PivotXml.PivotFilterValues.August) return PivotXml.DynamicFilterValues.August;
            if (type == PivotXml.PivotFilterValues.September) return PivotXml.DynamicFilterValues.September;
            if (type == PivotXml.PivotFilterValues.October) return PivotXml.DynamicFilterValues.October;
            if (type == PivotXml.PivotFilterValues.November) return PivotXml.DynamicFilterValues.November;
            if (type == PivotXml.PivotFilterValues.December) return PivotXml.DynamicFilterValues.December;
            if (type == PivotXml.PivotFilterValues.Quarter1) return PivotXml.DynamicFilterValues.Quarter1;
            if (type == PivotXml.PivotFilterValues.Quarter2) return PivotXml.DynamicFilterValues.Quarter2;
            if (type == PivotXml.PivotFilterValues.Quarter3) return PivotXml.DynamicFilterValues.Quarter3;
            if (type == PivotXml.PivotFilterValues.Quarter4) return PivotXml.DynamicFilterValues.Quarter4;

            return null;
        }

        private static bool TryResolveBetweenFilter(string type,
            out string firstOperator,
            out string secondOperator,
            out bool matchAll) {
            if (type == PivotXml.PivotFilterValues.CaptionBetween || type == PivotXml.PivotFilterValues.ValueBetween || type == PivotXml.PivotFilterValues.DateBetween) {
                firstOperator = PivotXml.FilterOperatorValues.GreaterThanOrEqual;
                secondOperator = PivotXml.FilterOperatorValues.LessThanOrEqual;
                matchAll = true;
                return true;
            }

            if (type == PivotXml.PivotFilterValues.CaptionNotBetween || type == PivotXml.PivotFilterValues.ValueNotBetween || type == PivotXml.PivotFilterValues.DateNotBetween) {
                firstOperator = PivotXml.FilterOperatorValues.LessThan;
                secondOperator = PivotXml.FilterOperatorValues.GreaterThan;
                matchAll = false;
                return true;
            }

            firstOperator = PivotXml.FilterOperatorValues.Equal;
            secondOperator = PivotXml.FilterOperatorValues.Equal;
            matchAll = true;
            return false;
        }

        private static string ResolveSingleFilterOperator(string type) {
            if (type == PivotXml.PivotFilterValues.CaptionNotEqual || type == PivotXml.PivotFilterValues.CaptionNotContains
                || type == PivotXml.PivotFilterValues.CaptionNotBeginsWith || type == PivotXml.PivotFilterValues.CaptionNotEndsWith
                || type == PivotXml.PivotFilterValues.ValueNotEqual || type == PivotXml.PivotFilterValues.DateNotEqual) {
                return PivotXml.FilterOperatorValues.NotEqual;
            }

            if (type == PivotXml.PivotFilterValues.CaptionGreaterThan || type == PivotXml.PivotFilterValues.ValueGreaterThan || type == PivotXml.PivotFilterValues.DateNewerThan) {
                return PivotXml.FilterOperatorValues.GreaterThan;
            }

            if (type == PivotXml.PivotFilterValues.CaptionGreaterThanOrEqual || type == PivotXml.PivotFilterValues.ValueGreaterThanOrEqual || type == PivotXml.PivotFilterValues.DateNewerThanOrEqual) {
                return PivotXml.FilterOperatorValues.GreaterThanOrEqual;
            }

            if (type == PivotXml.PivotFilterValues.CaptionLessThan || type == PivotXml.PivotFilterValues.ValueLessThan || type == PivotXml.PivotFilterValues.DateOlderThan) {
                return PivotXml.FilterOperatorValues.LessThan;
            }

            if (type == PivotXml.PivotFilterValues.CaptionLessThanOrEqual || type == PivotXml.PivotFilterValues.ValueLessThanOrEqual || type == PivotXml.PivotFilterValues.DateOlderThanOrEqual) {
                return PivotXml.FilterOperatorValues.LessThanOrEqual;
            }

            return PivotXml.FilterOperatorValues.Equal;
        }

        private static string NormalizePivotFilterAutoFilterValue(string type, string value) {
            if (type == PivotXml.PivotFilterValues.CaptionContains || type == PivotXml.PivotFilterValues.CaptionNotContains) {
                return "*" + value + "*";
            }

            if (type == PivotXml.PivotFilterValues.CaptionBeginsWith || type == PivotXml.PivotFilterValues.CaptionNotBeginsWith) {
                return value + "*";
            }

            if (type == PivotXml.PivotFilterValues.CaptionEndsWith || type == PivotXml.PivotFilterValues.CaptionNotEndsWith) {
                return "*" + value;
            }

            return value;
        }

        private static int ResolvePivotDataFieldIndex(string dataFieldName, IReadOnlyList<ExcelPivotDataField> dataFields) {
            for (int i = 0; i < dataFields.Count; i++) {
                var dataField = dataFields[i];
                if (string.Equals(dataField.FieldName, dataFieldName, StringComparison.OrdinalIgnoreCase)
                    || string.Equals(dataField.DisplayName, dataFieldName, StringComparison.OrdinalIgnoreCase)) {
                    return i;
                }
            }

            throw new ArgumentException($"Data field '{dataFieldName}' was not found in pivot data fields.", nameof(dataFieldName));
        }

        private static int FindPivotItemIndex(string item, IReadOnlyList<string> values, string fieldName, string paramName) {
            for (int i = 0; i < values.Count; i++) {
                if (string.Equals(values[i], item, StringComparison.OrdinalIgnoreCase)) {
                    return i;
                }
            }

            throw new ArgumentException($"Item '{item}' was not found in pivot field '{fieldName}'.", paramName);
        }

        private static uint? ResolveNumberFormatId(WorkbookPart workbookPart, uint? numberFormatId, string? numberFormat) {
            if (numberFormatId.HasValue) return numberFormatId.Value;
            if (string.IsNullOrWhiteSpace(numberFormat)) return null;
            return GetOrCreateNumberFormatId(workbookPart, numberFormat!.Trim());
        }

        private static uint GetOrCreateNumberFormatId(WorkbookPart workbookPart, string numberFormat) {
            WorkbookStylesPart? stylesPart = workbookPart.WorkbookStylesPart;
            if (stylesPart == null) {
                stylesPart = workbookPart.AddNewPart<WorkbookStylesPart>();
            }

            Stylesheet stylesheet = stylesPart.Stylesheet ??= new Stylesheet();
            EnsureDefaultStylePrimitives(stylesheet);

            uint formatId = GetOrCreateNumberFormatId(stylesheet, numberFormat);
            SaveStylesheet(stylesPart);
            return formatId;
        }
    }
}

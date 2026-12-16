using System.Collections.ObjectModel;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>Format-neutral AutoFilter criterion family.</summary>
    public enum ExcelAutoFilterCriteriaKind {
        /// <summary>Explicit values, blanks, or date groups.</summary>
        Values,
        /// <summary>One or two comparison criteria.</summary>
        Custom,
        /// <summary>Top/bottom count or percentage.</summary>
        TopBottom,
        /// <summary>Dynamic date or average criterion.</summary>
        Dynamic,
        /// <summary>Cell or font color criterion.</summary>
        Color,
        /// <summary>Conditional-format icon criterion.</summary>
        Icon,
        /// <summary>Unrecognized preserved criterion.</summary>
        Unsupported
    }

    /// <summary>One format-neutral custom AutoFilter comparison.</summary>
    public sealed class ExcelAutoFilterConditionInfo {
        internal ExcelAutoFilterConditionInfo(string? @operator, string? value) {
            Operator = @operator;
            Value = value;
        }
        /// <summary>Comparison operator name.</summary>
        public string? Operator { get; }
        /// <summary>Authored criterion value.</summary>
        public string? Value { get; }
    }

    /// <summary>One date grouping entry in an AutoFilter value criterion.</summary>
    public sealed class ExcelAutoFilterDateGroupInfo {
        internal ExcelAutoFilterDateGroupInfo(OfficeXmlNode item) {
            Grouping = item.Attribute("dateTimeGrouping");
            Year = GetComponent(item, "year");
            Month = GetComponent(item, "month");
            Day = GetComponent(item, "day");
            Hour = GetComponent(item, "hour");
            Minute = GetComponent(item, "minute");
            Second = GetComponent(item, "second");
        }

        private static ushort? GetComponent(OfficeXmlNode item, string name) =>
            item.Attribute(name) is string text ? XmlConvert.ToUInt16(text) : null;

        /// <summary>Date grouping precision.</summary>
        public string? Grouping { get; }
        /// <summary>Year component.</summary>
        public ushort? Year { get; }
        /// <summary>Month component.</summary>
        public ushort? Month { get; }
        /// <summary>Day component.</summary>
        public ushort? Day { get; }
        /// <summary>Hour component.</summary>
        public ushort? Hour { get; }
        /// <summary>Minute component.</summary>
        public ushort? Minute { get; }
        /// <summary>Second component.</summary>
        public ushort? Second { get; }
    }

    /// <summary>Complete public state for one AutoFilter column.</summary>
    public sealed class ExcelAutoFilterColumnInfo {
        internal ExcelAutoFilterColumnInfo(
            uint columnOffset,
            ExcelAutoFilterCriteriaKind kind,
            IReadOnlyList<string> values,
            IReadOnlyList<ExcelAutoFilterConditionInfo> conditions,
            IReadOnlyList<ExcelAutoFilterDateGroupInfo> dateGroups,
            bool matchAll,
            bool includeBlank,
            bool hiddenButton,
            bool showButton,
            bool? top,
            bool? percent,
            double? topValue,
            string? dynamicType,
            double? dynamicValue,
            double? dynamicMaximum,
            uint? differentialFormatId,
            bool? cellColor,
            string? iconSet,
            uint? iconId) {
            ColumnOffset = columnOffset;
            Kind = kind;
            Values = values;
            Conditions = conditions;
            DateGroups = dateGroups;
            MatchAll = matchAll;
            IncludeBlank = includeBlank;
            HiddenButton = hiddenButton;
            ShowButton = showButton;
            Top = top;
            Percent = percent;
            TopValue = topValue;
            DynamicType = dynamicType;
            DynamicValue = dynamicValue;
            DynamicMaximum = dynamicMaximum;
            DifferentialFormatId = differentialFormatId;
            CellColor = cellColor;
            IconSet = iconSet;
            IconId = iconId;
        }

        /// <summary>Zero-based offset inside the AutoFilter range.</summary>
        public uint ColumnOffset { get; }
        /// <summary>Criterion family.</summary>
        public ExcelAutoFilterCriteriaKind Kind { get; }
        /// <summary>Explicit values.</summary>
        public IReadOnlyList<string> Values { get; }
        /// <summary>Custom comparisons.</summary>
        public IReadOnlyList<ExcelAutoFilterConditionInfo> Conditions { get; }
        /// <summary>Date-group values.</summary>
        public IReadOnlyList<ExcelAutoFilterDateGroupInfo> DateGroups { get; }
        /// <summary>Whether all custom comparisons must match.</summary>
        public bool MatchAll { get; }
        /// <summary>Whether blank values are included.</summary>
        public bool IncludeBlank { get; }
        /// <summary>Whether the filter button is hidden.</summary>
        public bool HiddenButton { get; }
        /// <summary>Whether the filter button is shown.</summary>
        public bool ShowButton { get; }
        /// <summary>Top rather than bottom criterion.</summary>
        public bool? Top { get; }
        /// <summary>Percentage rather than item count criterion.</summary>
        public bool? Percent { get; }
        /// <summary>Top/bottom threshold.</summary>
        public double? TopValue { get; }
        /// <summary>Dynamic criterion type.</summary>
        public string? DynamicType { get; }
        /// <summary>Dynamic criterion value.</summary>
        public double? DynamicValue { get; }
        /// <summary>Dynamic criterion maximum.</summary>
        public double? DynamicMaximum { get; }
        /// <summary>Color differential-format index.</summary>
        public uint? DifferentialFormatId { get; }
        /// <summary>Whether a color filter targets the cell color.</summary>
        public bool? CellColor { get; }
        /// <summary>Icon set name.</summary>
        public string? IconSet { get; }
        /// <summary>Icon index.</summary>
        public uint? IconId { get; }
    }

    /// <summary>Worksheet or table AutoFilter state.</summary>
    public sealed class ExcelAutoFilterInfo {
        internal ExcelAutoFilterInfo(string range, string? tableName, IReadOnlyList<ExcelAutoFilterColumnInfo> columns) {
            Range = range;
            TableName = tableName;
            Columns = columns;
            if (ExcelA1.TryParseRange(range, out int startRow, out int startColumn, out int endRow, out int endColumn)) {
                StartRow = startRow;
                StartColumn = startColumn;
                EndRow = endRow;
                EndColumn = endColumn;
            }
        }
        /// <summary>A1 filter range.</summary>
        public string Range { get; }
        /// <summary>1-based first row of <see cref="Range"/>, or 0 when the range cannot be read.</summary>
        public int StartRow { get; }
        /// <summary>1-based last row of <see cref="Range"/>, or 0 when the range cannot be read.</summary>
        public int EndRow { get; }
        /// <summary>1-based first column of <see cref="Range"/>, or 0 when the range cannot be read.</summary>
        public int StartColumn { get; }
        /// <summary>1-based last column of <see cref="Range"/>, or 0 when the range cannot be read.</summary>
        public int EndColumn { get; }
        /// <summary>Owning table name, or null for a worksheet filter.</summary>
        public string? TableName { get; }
        /// <summary>Configured filter columns.</summary>
        public IReadOnlyList<ExcelAutoFilterColumnInfo> Columns { get; }
        /// <summary>Whether this filter is owned by a table.</summary>
        public bool IsTableFilter => TableName != null;
    }

    public partial class ExcelSheet {
        /// <summary>Reads worksheet and table AutoFilter criteria/state.</summary>
        public IReadOnlyList<ExcelAutoFilterInfo> GetAutoFilters() =>
            Locking.ExecuteRead(_excelDocument.EnsureLock(), () => {
                if (_excelDocument.TryReadDeferredAutoFilters(this, out IReadOnlyList<ExcelAutoFilterInfo> filters)) return filters;

                var result = new List<ExcelAutoFilterInfo>();
                ExcelPartRef worksheet = ExcelPartRef.WorksheetForMetadata(this);
                AddAutoFilter(WorksheetMetadataRoot, null, result);
                foreach (ExcelPartRef part in worksheet.PartsOfKind(ExcelPartKind.Table)) {
                    OfficeXmlNode table = part.Root;
                    AddAutoFilter(table, table.Attribute("displayName") ?? table.Attribute("name"), result);
                }
                return result.AsReadOnly();
            });

        internal static void AddAutoFilter(OfficeXmlNode owner, string? tableName, List<ExcelAutoFilterInfo> result) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode filter = owner.Child(spreadsheet, "autoFilter");
            if (filter.IsNone) return;

            var columns = new List<ExcelAutoFilterColumnInfo>();
            foreach (OfficeXmlNode column in filter.Children(spreadsheet, "filterColumn")) columns.Add(ReadAutoFilterColumn(column));
            result.Add(new ExcelAutoFilterInfo(filter.Attribute("ref") ?? string.Empty, tableName,
                new ReadOnlyCollection<ExcelAutoFilterColumnInfo>(columns.OrderBy(column => column.ColumnOffset).ToArray())));
        }

        private static ExcelAutoFilterColumnInfo ReadAutoFilterColumn(OfficeXmlNode column) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode values = column.Child(spreadsheet, "filters");
            OfficeXmlNode custom = column.Child(spreadsheet, "customFilters");
            OfficeXmlNode top = column.Child(spreadsheet, "top10");
            OfficeXmlNode dynamic = column.Child(spreadsheet, "dynamicFilter");
            OfficeXmlNode color = column.Child(spreadsheet, "colorFilter");
            OfficeXmlNode icon = column.Child(spreadsheet, "iconFilter");
            ExcelAutoFilterCriteriaKind kind = values.Exists ? ExcelAutoFilterCriteriaKind.Values
                : custom.Exists ? ExcelAutoFilterCriteriaKind.Custom
                : top.Exists ? ExcelAutoFilterCriteriaKind.TopBottom
                : dynamic.Exists ? ExcelAutoFilterCriteriaKind.Dynamic
                : color.Exists ? ExcelAutoFilterCriteriaKind.Color
                : icon.Exists ? ExcelAutoFilterCriteriaKind.Icon
                : ExcelAutoFilterCriteriaKind.Unsupported;

            var literals = new List<string>();
            foreach (OfficeXmlNode item in values.Children(spreadsheet, "filter")) literals.Add(item.Attribute("val") ?? string.Empty);
            var conditions = new List<ExcelAutoFilterConditionInfo>();
            foreach (OfficeXmlNode item in custom.Children(spreadsheet, "customFilter")) {
                conditions.Add(new ExcelAutoFilterConditionInfo(item.Attribute("operator"), item.Attribute("val")));
            }
            var dates = new List<ExcelAutoFilterDateGroupInfo>();
            foreach (OfficeXmlNode item in values.Children(spreadsheet, "dateGroupItem")) dates.Add(new ExcelAutoFilterDateGroupInfo(item));

            return new ExcelAutoFilterColumnInfo(
                ReadLayoutUInt32(column, "colId") ?? 0U,
                kind,
                literals.AsReadOnly(),
                conditions.AsReadOnly(),
                dates.AsReadOnly(),
                ReadLayoutBoolean(custom, "and"),
                ReadLayoutBoolean(values, "blank"),
                ReadLayoutBoolean(column, "hiddenButton"),
                ReadLayoutOptionalBoolean(column, "showButton") ?? true,
                top.IsNone ? (bool?)null : ReadLayoutOptionalBoolean(top, "top") ?? true,
                top.IsNone ? (bool?)null : ReadLayoutBoolean(top, "percent"),
                ReadLayoutDouble(top, "val"),
                dynamic.Attribute("type"),
                ReadLayoutDouble(dynamic, "val"),
                ReadLayoutDouble(dynamic, "maxVal"),
                ReadLayoutUInt32(color, "dxfId"),
                color.IsNone ? (bool?)null : ReadLayoutOptionalBoolean(color, "cellColor") ?? true,
                icon.Attribute("iconSet"),
                ReadLayoutUInt32(icon, "iconId"));
        }
    }
}

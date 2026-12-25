using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;
using static OfficeIMO.Excel.Xlsb.Biff12.XlsbAutoFilterCriteria;

namespace OfficeIMO.Excel.Xlsb.Read {
    /// <summary>Decodes worksheet AutoFilter columns: equality lists, custom, top 10, dynamic and icon criteria.</summary>
    internal static class XlsbWorksheetAutoFilterReader {
        /// <summary>The customFilter value SpreadsheetML uses to compare with blank cells.</summary>
        internal const string BlankText = " ";

        internal static XlsbAutoFilterColumn ReadColumn(XlsbRecord record, XlsbAutoFilter autoFilter) {
            if (record.Data.Length != 6) {
                throw new InvalidDataException($"The BrtBeginFilterColumn record at offset {record.Offset} has invalid payload length {record.Data.Length}.");
            }
            var cursor = new XlsbBinaryCursor(record.Data);
            uint columnId = cursor.ReadUInt32();
            ushort flags = cursor.ReadUInt16();
            uint width = checked((uint)(autoFilter.Range.LastColumn - autoFilter.Range.FirstColumn + 1));
            if (columnId >= width || autoFilter.Columns.Any(column => column.ColumnId == columnId) || (flags & 0xFFFC) != 0) {
                throw new InvalidDataException($"The BrtBeginFilterColumn record at offset {record.Offset} contains an invalid column or reserved flags.");
            }
            return new XlsbAutoFilterColumn(columnId) {
                HiddenButton = (flags & 0x0001) != 0,
                HasNoButton = (flags & 0x0002) != 0
            };
        }

        internal static void ReadBeginFilters(XlsbRecord record, XlsbAutoFilterColumn column) {
            if (record.Data.Length != 8) {
                throw new InvalidDataException($"The BrtBeginFilters record at offset {record.Offset} has invalid payload length {record.Data.Length}.");
            }
            var cursor = new XlsbBinaryCursor(record.Data);
            column.IncludeBlank = XlsbBinaryValueReader.ReadUInt32Boolean(cursor, record, "fBlank");
            cursor.ReadUInt32(); // unused
            if (column.HasValueList || column.CriterionMarkup.Exists) column.HasUnsupportedContent = true;
            column.HasValueList = true;
        }

        internal static string ReadValue(XlsbRecord record) {
            var cursor = new XlsbBinaryCursor(record.Data);
            string value = cursor.ReadWideString(255);
            if (value.Length == 0 || cursor.Remaining != 0) {
                throw new InvalidDataException($"The BrtFilter record at offset {record.Offset} contains an invalid value.");
            }
            return value;
        }

        /// <summary>Reads one BrtAFilterDateGroupItem (2.4.5), a checked year, month or other date group of an equality list.</summary>
        internal static void ReadDateGroup(XlsbRecord record, XlsbAutoFilterColumn column) {
            if (record.Data.Length != 24) Invalid(record);
            var cursor = new XlsbBinaryCursor(record.Data);
            uint year = cursor.ReadUInt16(), month = cursor.ReadUInt16(), day = cursor.ReadUInt32();
            uint hour = cursor.ReadUInt16(), minute = cursor.ReadUInt16(), second = cursor.ReadUInt16();
            cursor.Skip(6);
            uint level = cursor.ReadUInt32();
            if (level >= DateParts.Length) {
                column.HasUnsupportedContent = true;
                return;
            }
            column.DateGroups.Add(new[] { year, month, day, hour, minute, second, level });
        }

        /// <summary>
        /// Reads a custom (BrtBeginCustomFilters, BrtCustomFilter, BrtEndCustomFilters), top 10, dynamic or icon filter
        /// record into the column's criterion. Criteria that SpreadsheetML cannot state the same way mark the column
        /// unsupported, so its native records are preserved instead of projected.
        /// </summary>
        internal static void ReadCriterion(XlsbRecord record, XlsbAutoFilterColumn column) {
            switch (record.Type) {
                case BrtBeginCustomFilters: {
                    if (record.Data.Length != 4 || column.InCustomFilters) Invalid(record);
                    uint join = BitConverter.ToUInt32(record.Data, 0);
                    if (join > 1) Invalid(record);
                    OfficeXmlNode criterion = StartCriterion(column, "customFilters");
                    if (criterion.Exists && join == 1) criterion.SetBooleanAttribute("and", true);
                    column.InCustomFilters = true;
                    break;
                }
                case BrtCustomFilter:
                    if (!column.InCustomFilters) Invalid(record);
                    ReadCustomFilter(record, column);
                    break;
                case BrtEndCustomFilters:
                    if (record.Data.Length != 0 || !column.InCustomFilters) Invalid(record);
                    column.InCustomFilters = false;
                    if (column.CriterionMarkup.Is(OfficeXmlNamespaces.SpreadsheetML, "customFilters")
                        && column.CriterionMarkup.FirstChild.IsNone) column.HasUnsupportedContent = true;
                    break;
                case BrtTop10Filter:
                    if (record.Data.Length != 17 || column.InCustomFilters) Invalid(record);
                    ReadTop10(record, column);
                    break;
                case BrtDynamicFilter:
                    if (record.Data.Length != 21 || column.InCustomFilters) Invalid(record);
                    ReadDynamic(record, column);
                    break;
                case BrtColorFilter: {
                    if (record.Data.Length != 8 || column.InCustomFilters) Invalid(record);
                    OfficeXmlNode color = StartCriterion(column, "colorFilter");
                    if (color.IsNone) break;
                    color.SetUInt32Attribute("dxfId", BitConverter.ToUInt32(record.Data, 0));
                    if (BitConverter.ToUInt32(record.Data, 4) == 0U) color.SetBooleanAttribute("cellColor", false);
                    break;
                }
                case BrtIconFilter:
                    if (record.Data.Length != 8 || column.InCustomFilters) Invalid(record);
                    ReadIcon(record, column);
                    break;
                default:
                    throw new ArgumentOutOfRangeException(nameof(record), record.Type, "The record is not an AutoFilter criterion.");
            }
        }

        private static void ReadCustomFilter(XlsbRecord record, XlsbAutoFilterColumn column) {
            if (record.Data.Length < 10) Invalid(record);
            byte valueType = record.Data[0];
            byte comparison = record.Data[1];
            if (!TryGetOperator(comparison, out string filterOperator)) Invalid(record);
            string? value = null;
            if (valueType == NumberValue) {
                if (record.Data.Length != 10) Invalid(record);
                value = InvariantNumberText.Get(BitConverter.ToDouble(record.Data, 2));
            } else if (valueType == StringValue) {
                var cursor = new XlsbBinaryCursor(record.Data);
                cursor.ReadBytes(10);
                value = cursor.ReadWideString(32_767);
                if (cursor.Remaining != 0) Invalid(record);
                // A string comparison whose text reads as a number would be re-encoded as a numeric one; keep it native.
                if (OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double _)) value = null;
            } else if (valueType is not (0x08 or BlankValue or NonBlankValue) || record.Data.Length != 10) {
                Invalid(record);
            } else if (valueType == BlankValue && filterOperator == "equal" || valueType == NonBlankValue && filterOperator == "notEqual") {
                value = BlankText;
            }
            // Boolean comparisons have no single SpreadsheetML customFilter value.
            OfficeXmlNode custom = column.CriterionMarkup;
            if (value == null || !custom.Is(OfficeXmlNamespaces.SpreadsheetML, "customFilters")
                || custom.Children().Count >= 2) {
                column.HasUnsupportedContent = true;
                return;
            }
            OfficeXmlNode condition = XlsbWorksheetMarkup.Append(custom, "customFilter");
            condition.SetAttribute("operator", filterOperator);
            condition.SetAttribute("val", value);
        }

        private static void ReadTop10(XlsbRecord record, XlsbAutoFilterColumn column) {
            byte flags = record.Data[0];
            double value = BitConverter.ToDouble(record.Data, 1);
            double filterValue = BitConverter.ToDouble(record.Data, 9);
            bool applied = (flags & 0x04) != 0;
            OfficeXmlNode criterion = StartCriterion(column, "top10");
            if (criterion.IsNone) return;
            criterion.SetBooleanAttribute("top", (flags & 0x01) != 0);
            criterion.SetBooleanAttribute("percent", (flags & 0x02) != 0);
            criterion.SetDoubleAttribute("val", value);
            criterion.SetDoubleAttribute("filterVal", applied ? filterValue : null);
        }

        private static void ReadDynamic(XlsbRecord record, XlsbAutoFilterColumn column) {
            uint code = BitConverter.ToUInt32(record.Data, 0);
            bool applied = (record.Data[4] & 0x01) != 0;
            double value = BitConverter.ToDouble(record.Data, 5);
            double maximum = BitConverter.ToDouble(record.Data, 13);
            if (!TryGetDynamicType(code, out string type)) {
                column.HasUnsupportedContent = true;
                return;
            }
            bool carriesValue = applied && (IsAverage(code) || IsDateRange(code));
            OfficeXmlNode criterion = StartCriterion(column, "dynamicFilter");
            if (criterion.IsNone) return;
            criterion.SetAttribute("type", type);
            criterion.SetDoubleAttribute("val", carriesValue ? value : null);
            criterion.SetDoubleAttribute("maxVal", applied && IsDateRange(code) ? maximum : null);
        }

        private static void ReadIcon(XlsbRecord record, XlsbAutoFilterColumn column) {
            uint iconSet = BitConverter.ToUInt32(record.Data, 0);
            int icon = BitConverter.ToInt32(record.Data, 4);
            if (!TryGetIconSet(iconSet, out string set, out int iconCount) || icon < 0 || icon >= iconCount) {
                column.HasUnsupportedContent = true;
                return;
            }
            OfficeXmlNode criterion = StartCriterion(column, "iconFilter");
            if (criterion.IsNone) return;
            criterion.SetAttribute("iconSet", set);
            criterion.SetUInt32Attribute("iconId", (uint)icon);
        }

        private static OfficeXmlNode StartCriterion(XlsbAutoFilterColumn column, string name) {
            if (column.HasValueList || column.CriterionMarkup.Exists) {
                column.HasUnsupportedContent = true;
                return default;
            }
            var tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), OfficeXmlNamespaces.SpreadsheetML, name);
            column.CriterionMarkup = new OfficeXmlNode(tree, tree.Root);
            return column.CriterionMarkup;
        }

        private static void Invalid(XlsbRecord record) =>
            throw new InvalidDataException($"The AutoFilter criterion record {record.Type} at offset {record.Offset} is invalid or out of place.");
    }
}

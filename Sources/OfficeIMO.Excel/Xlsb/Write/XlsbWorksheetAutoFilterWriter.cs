using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;
using System.Globalization;
using System.Xml;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>Validates and writes worksheet AutoFilter ranges and their equality-list, date, custom, top 10, dynamic, color and icon criteria.</summary>
    internal static class XlsbWorksheetAutoFilterWriter {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private const int BrtBeginAFilter = 161;
        private const int BrtEndAFilter = 162;
        private const int BrtBeginFilterColumn = 163;
        private const int BrtEndFilterColumn = 164;
        private const int BrtBeginFilters = 165;
        private const int BrtEndFilters = 166;
        private const int BrtFilter = 167;

        internal static void Write(Stream output, OfficeXmlNode autoFilter, ExcelSheet sheet) {
            ArgumentNullException.ThrowIfNull(output);
            if (autoFilter.IsNone) return;
            IReadOnlyList<XlsbGeneratedRecord> records = CreateRecords(autoFilter, sheet);
            foreach (XlsbGeneratedRecord record in records) {
                XlsbRecordWriter.Write(output, record.Type, record.Payload);
            }
        }

        internal static bool TryGetRange(string? reference, out XlsbCellRange? range) {
            range = null;
            return reference != null && TryParseRange(reference, out range);
        }

        internal static IReadOnlyList<XlsbGeneratedRecord> CreateRecords(OfficeXmlNode autoFilter, ExcelSheet sheet) {
            string sheetName = sheet.Name;
            XlsbDifferentialFormats.Require(autoFilter, sheet);
            EnsureOnlyAttributes(autoFilter, sheetName, "ref");
            if (!TryGetRange(autoFilter.Attribute("ref"), out XlsbCellRange? range) || range == null) {
                throw new NotSupportedException($"Native XLSB generation cannot encode AutoFilter range '{autoFilter.Attribute("ref")}' on worksheet '{sheetName}'.");
            }

            var records = new List<XlsbGeneratedRecord> {
                new XlsbGeneratedRecord(BrtBeginAFilter, CreateRangePayload(range))
            };
            var seenColumns = new HashSet<uint>();
            uint width = checked((uint)(range.LastColumn - range.FirstColumn + 1));
            foreach (OfficeXmlNode column in autoFilter.Children()) {
                if (column.Is(Spreadsheet, XlsbSortStateCodec.ElementName)) continue; // written after the filter as its own collection
                if (!column.Is(Spreadsheet, "filterColumn")) {
                    throw new NotSupportedException($"Native XLSB generation supports filterColumn children only in the worksheet AutoFilter on worksheet '{sheetName}'.");
                }
                EnsureOnlyAttributes(column, sheetName, "colId", "hiddenButton", "showButton");
                if (XlsbWorkbookMarkup.ReadUInt32(column, "colId") is not uint columnId || columnId >= width || !seenColumns.Add(columnId)) {
                    throw new NotSupportedException($"Native XLSB generation requires unique AutoFilter column ids within the filtered range on worksheet '{sheetName}'.");
                }
                if (column.Children().Count > 1) {
                    throw new NotSupportedException($"Native XLSB generation supports one criterion per AutoFilter column on worksheet '{sheetName}'.");
                }

                records.Add(new XlsbGeneratedRecord(BrtBeginFilterColumn, CreateFilterColumnPayload(columnId,
                    XlsbWorkbookMarkup.ReadBoolean(column, "hiddenButton") == true, XlsbWorkbookMarkup.ReadBoolean(column, "showButton") == false)));
                OfficeXmlNode criterion = column.FirstChild;
                string? name = criterion.NamespaceId == Spreadsheet ? criterion.LocalName : null;
                switch (name) {
                    case null when criterion.IsNone:
                        break; // the column only changes its button
                    case "filters":
                        AppendFilters(records, criterion, sheetName);
                        break;
                    case "customFilters":
                        AppendCustomFilters(records, criterion, sheetName);
                        break;
                    case "top10":
                        records.Add(new XlsbGeneratedRecord(XlsbAutoFilterCriteria.BrtTop10Filter, CreateTop10Payload(criterion, sheetName)));
                        break;
                    case "dynamicFilter":
                        records.Add(new XlsbGeneratedRecord(XlsbAutoFilterCriteria.BrtDynamicFilter, CreateDynamicPayload(criterion, sheetName)));
                        break;
                    case "iconFilter":
                        records.Add(new XlsbGeneratedRecord(XlsbAutoFilterCriteria.BrtIconFilter, CreateIconPayload(criterion, sheetName)));
                        break;
                    case "colorFilter":
                        records.Add(new XlsbGeneratedRecord(XlsbAutoFilterCriteria.BrtColorFilter, CreateColorPayload(criterion, sheetName)));
                        break;
                    default:
                        throw new NotSupportedException($"Native XLSB generation does not support AutoFilter criterion '{criterion.LocalName}' on worksheet '{sheetName}'.");
                }
                records.Add(new XlsbGeneratedRecord(BrtEndFilterColumn, Array.Empty<byte>()));
            }
            records.Add(new XlsbGeneratedRecord(BrtEndAFilter, Array.Empty<byte>()));
            return records.AsReadOnly();
        }

        private static void AppendFilters(List<XlsbGeneratedRecord> records, OfficeXmlNode filters, string sheetName) {
            EnsureOnlyAttributes(filters, sheetName, "blank", "calendarType");
            if (filters.Attribute("calendarType") is not (null or "none" or "gregorian")) {
                throw new NotSupportedException($"Native XLSB generation supports Gregorian dates only in AutoFilters on worksheet '{sheetName}'.");
            }
            using var beginPayload = new MemoryStream(8);
            WriteUInt32(beginPayload, XlsbWorkbookMarkup.ReadBoolean(filters, "blank") == true ? 1U : 0U);
            WriteUInt32(beginPayload, 0U);
            records.Add(new XlsbGeneratedRecord(BrtBeginFilters, beginPayload.ToArray()));
            foreach (OfficeXmlNode filter in filters.Children()) {
                if (filter.Is(Spreadsheet, "dateGroupItem")) {
                    records.Add(new XlsbGeneratedRecord(XlsbAutoFilterCriteria.BrtAFilterDateGroupItem, CreateDateGroupPayload(filter, sheetName)));
                    continue;
                }
                if (!filter.Is(Spreadsheet, "filter")) {
                    throw new NotSupportedException($"Native XLSB generation supports text and date equality values only in worksheet AutoFilters on worksheet '{sheetName}'.");
                }
                EnsureOnlyAttributes(filter, sheetName, "val");
                if (filter.FirstChild.Exists) {
                    throw new NotSupportedException($"Native XLSB generation does not support child content in worksheet filter values on worksheet '{sheetName}'.");
                }
                string value = filter.Attribute("val") ?? string.Empty;
                if (value.Length == 0 || value.Length > 255) {
                    throw new NotSupportedException($"Native XLSB generation requires worksheet filter values between 1 and 255 characters on worksheet '{sheetName}'.");
                }
                records.Add(new XlsbGeneratedRecord(BrtFilter, CreateWideStringPayload(value)));
            }
            records.Add(new XlsbGeneratedRecord(BrtEndFilters, Array.Empty<byte>()));
        }

        private static void AppendCustomFilters(List<XlsbGeneratedRecord> records, OfficeXmlNode customFilters, string sheetName) {
            EnsureOnlyAttributes(customFilters, sheetName, "and");
            List<OfficeXmlNode> conditions = customFilters.Children(Spreadsheet, "customFilter").ToList();
            if (conditions.Count is < 1 or > 2 || customFilters.Children().Count != conditions.Count) {
                throw new NotSupportedException($"Native XLSB generation requires one or two custom AutoFilter conditions on worksheet '{sheetName}'.");
            }
            // fAnd (2.4.40) is 1 when the conditions are joined with AND. Desktop Excel reads it that way; the value
            // table in the specification lists 0 for AND, which Excel shows as an OR filter.
            records.Add(new XlsbGeneratedRecord(XlsbAutoFilterCriteria.BrtBeginCustomFilters,
                BitConverter.GetBytes(XlsbWorkbookMarkup.ReadBoolean(customFilters, "and") == true ? 1U : 0U)));
            foreach (OfficeXmlNode condition in conditions) {
                EnsureOnlyAttributes(condition, sheetName, "operator", "val");
                if (condition.FirstChild.Exists) {
                    throw new NotSupportedException($"Native XLSB generation does not support child content in custom AutoFilter conditions on worksheet '{sheetName}'.");
                }
                string value = condition.Attribute("val")
                    ?? throw new NotSupportedException($"Native XLSB generation requires a value for each custom AutoFilter condition on worksheet '{sheetName}'.");
                using var payload = new MemoryStream(10 + 4 + value.Length * 2);
                bool number = OfficeIMO.Core.Internal.OfficeRoundTripText.TryParseFinite(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double numeric);
                string comparisonName = condition.Attribute("operator") ?? "equal";
                byte blank = value != Read.XlsbWorksheetAutoFilterReader.BlankText ? (byte)0
                    : comparisonName == "equal" ? XlsbAutoFilterCriteria.BlankValue
                    : comparisonName == "notEqual" ? XlsbAutoFilterCriteria.NonBlankValue : (byte)0;
                payload.WriteByte(blank != 0 ? blank : number ? XlsbAutoFilterCriteria.NumberValue : XlsbAutoFilterCriteria.StringValue);
                byte comparison = XlsbAutoFilterCriteria.GetOperatorCode(comparisonName);
                if (comparison == 0) {
                    throw new NotSupportedException($"Native XLSB generation requires a known custom AutoFilter operator on worksheet '{sheetName}'.");
                }
                payload.WriteByte(comparison);
                payload.Write(BitConverter.GetBytes(number && numeric != 0D ? numeric : 0D), 0, 8); // an Xnum has no negative zero
                if (!number && blank == 0) {
                    if (value.Length > 255) {
                        throw new NotSupportedException($"Native XLSB generation requires custom AutoFilter text of up to 255 characters on worksheet '{sheetName}'.");
                    }
                    byte[] text = CreateWideStringPayload(value);
                    payload.Write(text, 0, text.Length);
                }
                records.Add(new XlsbGeneratedRecord(XlsbAutoFilterCriteria.BrtCustomFilter, payload.ToArray()));
            }
            records.Add(new XlsbGeneratedRecord(XlsbAutoFilterCriteria.BrtEndCustomFilters, Array.Empty<byte>()));
        }

        private static byte[] CreateColorPayload(OfficeXmlNode colorFilter, string sheetName) {
            EnsureOnlyAttributes(colorFilter, sheetName, "dxfId", "cellColor");
            if (colorFilter.FirstChild.Exists || XlsbWorkbookMarkup.ReadUInt32(colorFilter, "dxfId") is not uint format) {
                throw new NotSupportedException($"Native XLSB generation requires a color AutoFilter with a differential format on worksheet '{sheetName}'.");
            }
            using var payload = new MemoryStream(8);
            WriteUInt32(payload, format);
            WriteUInt32(payload, XlsbWorkbookMarkup.ReadBoolean(colorFilter, "cellColor") ?? true ? 1U : 0U);
            return payload.ToArray();
        }

        private static byte[] CreateDateGroupPayload(OfficeXmlNode item, string sheetName) {
            string[] parts = XlsbAutoFilterCriteria.DateParts;
            EnsureOnlyAttributes(item, sheetName, "year", "month", "day", "hour", "minute", "second", "dateTimeGrouping");
            int level = Array.IndexOf(parts, item.Attribute("dateTimeGrouping"));
            uint[] lowest = { 1000, 1, 1, 0, 0, 0 }, highest = { 9999, 12, 31, 23, 59, 59 };
            var values = new uint[parts.Length];
            bool valid = level >= 0 && item.FirstChild.IsNone;
            for (int index = 0; valid && index <= level; index++) {
                values[index] = XlsbWorkbookMarkup.ReadUInt32(item, parts[index]) ?? 0U;
                valid = values[index] >= lowest[index] && values[index] <= highest[index];
            }
            if (!valid) throw new NotSupportedException($"Native XLSB generation found an incomplete date group in the AutoFilter on worksheet '{sheetName}'.");
            using var payload = new MemoryStream(24);
            XlsbPayloadWriter.WriteUInt16(payload, (ushort)values[0]);
            XlsbPayloadWriter.WriteUInt16(payload, (ushort)values[1]);
            WriteUInt32(payload, values[2]);
            for (int index = 3; index < values.Length; index++) XlsbPayloadWriter.WriteUInt16(payload, (ushort)values[index]);
            XlsbPayloadWriter.WriteUInt16(payload, 0);
            WriteUInt32(payload, 0U);
            WriteUInt32(payload, (uint)level);
            return payload.ToArray();
        }

        private static byte[] CreateTop10Payload(OfficeXmlNode top10, string sheetName) {
            EnsureOnlyAttributes(top10, sheetName, "top", "percent", "val", "filterVal");
            double value = ReadDouble(top10, "val") ?? 0D;
            if (top10.FirstChild.Exists || value < 1D || value > 500D) {
                throw new NotSupportedException($"Native XLSB generation requires a top 10 AutoFilter value from 1 to 500 on worksheet '{sheetName}'.");
            }
            double? filterValue = ReadDouble(top10, "filterVal");
            var payload = new byte[17];
            payload[0] = (byte)((XlsbWorkbookMarkup.ReadBoolean(top10, "top") ?? true ? 0x01 : 0)
                | (XlsbWorkbookMarkup.ReadBoolean(top10, "percent") == true ? 0x02 : 0)
                | (filterValue.HasValue ? 0x04 : 0)); // fApplied: xNumFilter holds the computed threshold
            Buffer.BlockCopy(BitConverter.GetBytes(value), 0, payload, 1, 8);
            Buffer.BlockCopy(BitConverter.GetBytes(filterValue ?? 0D), 0, payload, 9, 8);
            return payload;
        }

        private static byte[] CreateDynamicPayload(OfficeXmlNode dynamicFilter, string sheetName) {
            EnsureOnlyAttributes(dynamicFilter, sheetName, "type", "val", "maxVal");
            if (dynamicFilter.FirstChild.Exists || dynamicFilter.Attribute("type") is not string type
                || !XlsbAutoFilterCriteria.TryGetDynamicCode(type, out uint code)) {
                throw new NotSupportedException($"Native XLSB generation requires a known dynamic AutoFilter type on worksheet '{sheetName}'.");
            }
            double? value = ReadDouble(dynamicFilter, "val");
            double? maximum = ReadDouble(dynamicFilter, "maxVal");
            // fApplied marks xNumValue (and for date ranges xNumValueMax) as computed; other types carry neither.
            bool valid = XlsbAutoFilterCriteria.IsDateRange(code)
                ? value.HasValue == maximum.HasValue
                : !maximum.HasValue && (!value.HasValue || XlsbAutoFilterCriteria.IsAverage(code));
            if (!valid) {
                throw new NotSupportedException($"Native XLSB generation cannot store the computed values of dynamic AutoFilter type '{type}' on worksheet '{sheetName}'.");
            }
            var payload = new byte[21];
            Buffer.BlockCopy(BitConverter.GetBytes(code), 0, payload, 0, 4);
            payload[4] = value.HasValue ? (byte)0x01 : (byte)0;
            Buffer.BlockCopy(BitConverter.GetBytes(value ?? 0D), 0, payload, 5, 8);
            Buffer.BlockCopy(BitConverter.GetBytes(maximum ?? 0D), 0, payload, 13, 8);
            return payload;
        }

        private static byte[] CreateIconPayload(OfficeXmlNode iconFilter, string sheetName) {
            EnsureOnlyAttributes(iconFilter, sheetName, "iconSet", "iconId");
            string iconSet = iconFilter.Attribute("iconSet") ?? "3Arrows";
            if (iconFilter.FirstChild.Exists || !XlsbAutoFilterCriteria.TryGetIconSetCode(iconSet, out uint code, out int iconCount)
                || XlsbWorkbookMarkup.ReadUInt32(iconFilter, "iconId") is not uint icon || icon >= iconCount) {
                throw new NotSupportedException($"Native XLSB generation requires an icon AutoFilter with an icon of its icon set on worksheet '{sheetName}'.");
            }
            var payload = new byte[8];
            Buffer.BlockCopy(BitConverter.GetBytes(code), 0, payload, 0, 4);
            Buffer.BlockCopy(BitConverter.GetBytes(icon), 0, payload, 4, 4);
            return payload;
        }

        private static bool TryParseRange(string reference, out XlsbCellRange? range) {
            range = null;
            if (ExcelA1.TryParseRange(reference, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
                range = new XlsbCellRange(firstRow, lastRow, firstColumn, lastColumn);
                return true;
            }
            if (ExcelA1.TryParseCellReferenceFast(reference, out int row, out int column)) {
                range = new XlsbCellRange(row, row, column, column);
                return true;
            }
            return false;
        }

        private static byte[] CreateRangePayload(XlsbCellRange range) {
            using var output = new MemoryStream(16);
            WriteUInt32(output, checked((uint)(range.FirstRow - 1)));
            WriteUInt32(output, checked((uint)(range.LastRow - 1)));
            WriteUInt32(output, checked((uint)(range.FirstColumn - 1)));
            WriteUInt32(output, checked((uint)(range.LastColumn - 1)));
            return output.ToArray();
        }

        private static byte[] CreateFilterColumnPayload(uint columnId, bool hiddenButton, bool noButton) {
            using var output = new MemoryStream(6);
            WriteUInt32(output, columnId);
            output.WriteByte((byte)((hiddenButton ? 0x01 : 0) | (noButton ? 0x02 : 0)));
            output.WriteByte(0);
            return output.ToArray();
        }

        private static byte[] CreateWideStringPayload(string value) {
            using var output = new MemoryStream(4 + value.Length * 2);
            WriteUInt32(output, checked((uint)value.Length));
            byte[] bytes = Encoding.Unicode.GetBytes(value);
            output.Write(bytes, 0, bytes.Length);
            return output.ToArray();
        }

        private static void EnsureOnlyAttributes(OfficeXmlNode element, string sheetName, params string[] allowedNames) {
            if (XlsbWorkbookMarkup.UnsupportedAttribute(element, allowedNames) is string unsupported) {
                throw new NotSupportedException($"Native XLSB generation does not yet support AutoFilter attribute '{unsupported}' on worksheet '{sheetName}'.");
            }
        }

        private static double? ReadDouble(OfficeXmlNode element, string name) =>
            element.Attribute(name) is string value ? XmlConvert.ToDouble(value) : null;

        private static void WriteUInt32(Stream output, uint value) {
            output.WriteByte((byte)value);
            output.WriteByte((byte)(value >> 8));
            output.WriteByte((byte)(value >> 16));
            output.WriteByte((byte)(value >> 24));
        }
    }
}

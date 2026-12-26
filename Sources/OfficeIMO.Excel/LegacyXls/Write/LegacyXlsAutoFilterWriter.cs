using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Xml;
using System.Globalization;
using System.Text;

namespace OfficeIMO.Excel.LegacyXls.Write {
    internal static class LegacyXlsAutoFilterWriter {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private const byte ComparisonLessThan = 0x01;
        private const byte ComparisonEqual = 0x02;
        private const byte ComparisonLessThanOrEqual = 0x03;
        private const byte ComparisonGreaterThan = 0x04;
        private const byte ComparisonNotEqual = 0x05;
        private const byte ComparisonGreaterThanOrEqual = 0x06;

        internal static bool HasWorksheetAutoFilters(IReadOnlyList<ExcelSheet> sheets) {
            foreach (ExcelSheet sheet in sheets) {
                if (TryGetWorksheetAutoFilter(sheet, out _)) {
                    return true;
                }
            }

            return false;
        }

        internal static bool SupportsWorksheetAutoFilter(ExcelSheet sheet, out string? reason) {
            reason = null;
            if (!TryGetWorksheetAutoFilter(sheet, out OfficeXmlNode filter)) {
                return true;
            }

            if (!TryGetAutoFilterRange(filter, out AutoFilterRange range, out reason)) {
                return false;
            }

            if (!SupportsAutoFilterMetadata(filter)) {
                reason = "AutoFilter metadata";
                return false;
            }

            if (filter.Child(Spreadsheet, "sortState").Exists) {
                reason = "AutoFilter sort metadata";
                return false;
            }

            if (HasExtensionMetadata(filter)) {
                reason = "AutoFilter extension metadata";
                return false;
            }

            foreach (OfficeXmlNode filterColumn in filter.Children(Spreadsheet, "filterColumn")) {
                if ((ReadUInt32(filterColumn, "colId") ?? 0U) >= range.DropDownCount) {
                    reason = "AutoFilter column IDs outside the filter range";
                    return false;
                }

                if (!SupportsFilterColumn(filterColumn, out reason)) {
                    return false;
                }
            }

            return true;
        }

        internal static byte[] CreateExternSheetPayload(IReadOnlyList<ExcelSheet> sheets) {
            using var stream = new MemoryStream();
            WriteUInt16(stream, checked((ushort)sheets.Count));
            for (int i = 0; i < sheets.Count; i++) {
                WriteUInt16(stream, 0);
                WriteUInt16(stream, checked((ushort)i));
                WriteUInt16(stream, checked((ushort)i));
            }

            return stream.ToArray();
        }

        internal static IReadOnlyList<byte[]> CreateDefinedNamePayloads(IReadOnlyList<ExcelSheet> sheets) {
            var payloads = new List<byte[]>();
            for (int i = 0; i < sheets.Count; i++) {
                if (!TryGetWorksheetAutoFilter(sheets[i], out OfficeXmlNode autoFilter)
                    || !TryGetAutoFilterRange(autoFilter, out AutoFilterRange range, out _)) {
                    continue;
                }

                byte[] formula = BuildNameArea3dFormula(
                    checked((ushort)i),
                    checked((ushort)(range.FirstRow - 1)),
                    checked((ushort)(range.FirstColumn - 1)),
                    checked((ushort)(range.LastRow - 1)),
                    checked((ushort)(range.LastColumn - 1)));
                payloads.Add(BuildDefinedNamePayload(((char)0x0d).ToString(), formula, checked((ushort)(i + 1))));
            }

            return payloads;
        }

        internal static bool TryCreateAutoFilterInfoPayload(ExcelSheet sheet, out byte[]? payload) {
            payload = null;
            if (!TryGetWorksheetAutoFilter(sheet, out OfficeXmlNode autoFilter)
                || !TryGetAutoFilterRange(autoFilter, out AutoFilterRange range, out _)) {
                return false;
            }

            using var stream = new MemoryStream();
            WriteUInt16(stream, range.DropDownCount);
            payload = stream.ToArray();
            return true;
        }

        internal static IReadOnlyList<byte[]> CreateCriteriaPayloads(ExcelSheet sheet, ExcelDateSystem dateSystem) {
            if (!TryGetWorksheetAutoFilter(sheet, out OfficeXmlNode autoFilter)
                || !TryGetAutoFilterRange(autoFilter, out AutoFilterRange range, out _)) {
                return Array.Empty<byte[]>();
            }

            var payloads = new List<byte[]>();
            foreach (OfficeXmlNode filterColumn in autoFilter.Children(Spreadsheet, "filterColumn")) {
                if (TryCreateCriteriaPayload(filterColumn, range.DropDownCount, dateSystem, out byte[]? payload)) {
                    payloads.Add(payload!);
                }
            }

            return payloads;
        }

        /// <summary>Whether the save writes an AutoFilter for the worksheet: it has one, and the save didn't leave it out.</summary>
        internal static bool WritesWorksheetAutoFilter(ExcelSheet sheet) => TryGetWorksheetAutoFilter(sheet, out _);

        private static bool TryGetWorksheetAutoFilter(ExcelSheet sheet, out OfficeXmlNode autoFilter) {
            autoFilter = sheet.WorksheetMetadataRoot.Child(Spreadsheet, "autoFilter");
            if (autoFilter.Exists && LegacyXlsWriter.Omits(sheet, LegacyXlsWritePreflight.Codes.AutoFilter)) autoFilter = default;
            return autoFilter.Exists;
        }

        private static bool TryGetAutoFilterRange(OfficeXmlNode autoFilter, out AutoFilterRange range, out string? reason) {
            range = default;
            reason = null;
            string? reference = autoFilter.Attribute("ref");
            if (string.IsNullOrWhiteSpace(reference)) {
                reason = "AutoFilter without a range";
                return false;
            }

            try {
                (int firstRow, int firstColumn, int lastRow, int lastColumn) = ExcelA1.ParseRange(reference!.Replace("$", string.Empty));
                if (firstRow < 1 || firstColumn < 1 || lastRow < firstRow || lastColumn < firstColumn) {
                    reason = "AutoFilter range";
                    return false;
                }

                if (lastRow > 65536 || lastColumn > 256) {
                    reason = "AutoFilter ranges outside BIFF8 worksheet limits";
                    return false;
                }

                int width = lastColumn - firstColumn + 1;
                if (width < 1 || width > 256) {
                    reason = "AutoFilter ranges wider than 256 columns";
                    return false;
                }

                range = new AutoFilterRange(firstRow, firstColumn, lastRow, lastColumn, checked((ushort)width));
                return true;
            } catch (Exception ex) when (ex is ArgumentException || ex is FormatException || ex is OverflowException) {
                reason = "AutoFilter range";
                return false;
            }
        }

        private static bool SupportsFilterColumn(OfficeXmlNode filterColumn, out string? reason) {
            reason = null;
            if (!SupportsFilterColumnMetadata(filterColumn)) {
                reason = "AutoFilter column metadata";
                return false;
            }

            if (ReadUInt32(filterColumn, "colId") is not uint columnId || columnId > 255U) {
                reason = "AutoFilter column IDs outside BIFF8 limits";
                return false;
            }

            if (ReadBoolean(filterColumn, "hiddenButton") == true || ReadBoolean(filterColumn, "showButton") == false) {
                reason = "AutoFilter dropdown control metadata";
                return false;
            }

            if (HasExtensionMetadata(filterColumn)) {
                reason = "AutoFilter extension metadata";
                return false;
            }

            int primaryChildCount = CountPrimaryFilterChildren(filterColumn);
            if (primaryChildCount == 0) {
                return true;
            }

            if (primaryChildCount > 1) {
                reason = "AutoFilter columns with multiple filter types";
                return false;
            }

            OfficeXmlNode filters = filterColumn.Child(Spreadsheet, "filters");
            if (filters.Exists) {
                return SupportsFilters(filters, out reason);
            }

            OfficeXmlNode customFilters = filterColumn.Child(Spreadsheet, "customFilters");
            if (customFilters.Exists) {
                return SupportsCustomFilters(customFilters, out reason);
            }

            OfficeXmlNode top10 = filterColumn.Child(Spreadsheet, "top10");
            if (top10.Exists) {
                return SupportsTop10(top10, out reason);
            }

            reason = "dynamic, color, icon, or extension AutoFilter criteria";
            return false;
        }

        private static bool HasExtensionMetadata(OfficeXmlNode element) {
            foreach (OfficeXmlNode list in element.Children(Spreadsheet, "extLst")) {
                if (list.Child(Spreadsheet, "ext").Exists) return true;
            }
            return false;
        }

        private static bool HasOnlyChildren(OfficeXmlNode element, params string[] names) {
            foreach (OfficeXmlNode child in element.Children()) {
                if (child.NamespaceId != Spreadsheet || Array.IndexOf(names, child.LocalName) < 0) return false;
            }
            return true;
        }

        private static List<string> GetFilterValues(OfficeXmlNode filters) {
            var values = new List<string>();
            foreach (OfficeXmlNode filter in filters.Children(Spreadsheet, "filter")) {
                if (filter.Attribute("val") is string value) values.Add(value);
            }
            return values;
        }

        private static bool? ReadBoolean(OfficeXmlNode element, string name) =>
            element.Attribute(name) is string value ? XmlConvert.ToBoolean(value) : null;

        private static uint? ReadUInt32(OfficeXmlNode element, string name) =>
            element.Attribute(name) is string value ? XmlConvert.ToUInt32(value) : null;

        private static double? ReadDouble(OfficeXmlNode element, string name) =>
            element.Attribute(name) is string value ? XmlConvert.ToDouble(value) : null;

        private static bool SupportsAutoFilterMetadata(OfficeXmlNode autoFilter) {
            if (!HasOnlyChildren(autoFilter, "filterColumn", "sortState", "extLst")) {
                return false;
            }

            foreach (OfficeXmlAttribute attribute in autoFilter.Attributes()) {
                if (LegacyXlsWritePreflight.IsRevisionIdentifier(attribute)) continue;
                if (!string.IsNullOrEmpty(attribute.NamespaceUri)) {
                    return false;
                }

                if (!string.Equals(attribute.LocalName, "ref", StringComparison.Ordinal)) {
                    return false;
                }
            }

            return true;
        }

        private static bool SupportsFilterColumnMetadata(OfficeXmlNode filterColumn) {
            if (!HasOnlyChildren(filterColumn, "filters", "customFilters", "top10", "dynamicFilter", "colorFilter", "iconFilter", "extLst")) {
                return false;
            }

            foreach (OfficeXmlAttribute attribute in filterColumn.Attributes()) {
                if (LegacyXlsWritePreflight.IsRevisionIdentifier(attribute)) continue;
                if (!string.IsNullOrEmpty(attribute.NamespaceUri)) {
                    return false;
                }

                switch (attribute.LocalName) {
                    case "colId":
                    case "hiddenButton":
                    case "showButton":
                        break;
                    default:
                        return false;
                }
            }

            return true;
        }

        private static bool SupportsFilters(OfficeXmlNode filters, out string? reason) {
            reason = null;
            if (!SupportsFiltersMetadata(filters)) {
                reason = "AutoFilter criteria metadata";
                return false;
            }

            List<string> values = GetFilterValues(filters);
            List<OfficeXmlNode> dateGroups = filters.Children(Spreadsheet, "dateGroupItem").ToList();
            if (dateGroups.Count > 0) {
                if (dateGroups.Count != 1
                    || ReadBoolean(filters, "blank") == true
                    || values.Count > 0
                    || !LegacyXlsAutoFilterDateGroupRange.TryCreate(dateGroups[0], out _, out _)) {
                    reason = "AutoFilter date-group criteria";
                    return false;
                }

                return true;
            }

            if (ReadBoolean(filters, "blank") == true && values.Count > 1) {
                reason = "AutoFilter blank criteria combined with more than one value";
                return false;
            }

            if (values.Count > 2) {
                reason = "AutoFilter equality lists with more than two values";
                return false;
            }

            foreach (string value in values) {
                if (!SupportsDoperString(value, out reason)) {
                    return false;
                }
            }

            return true;
        }

        private static bool SupportsFiltersMetadata(OfficeXmlNode filters) {
            if (!HasOnlyChildren(filters, "filter", "dateGroupItem")) {
                return false;
            }

            foreach (OfficeXmlAttribute attribute in filters.Attributes()) {
                if (!string.IsNullOrEmpty(attribute.NamespaceUri)) {
                    return false;
                }

                if (!string.Equals(attribute.LocalName, "blank", StringComparison.Ordinal)) {
                    return false;
                }
            }

            return true;
        }

        private static bool SupportsCustomFilters(OfficeXmlNode customFilters, out string? reason) {
            reason = null;
            if (!SupportsCustomFiltersMetadata(customFilters)) {
                reason = "AutoFilter criteria metadata";
                return false;
            }

            List<OfficeXmlNode> conditions = customFilters.Children(Spreadsheet, "customFilter").ToList();
            if (conditions.Count == 0) {
                return true;
            }

            if (conditions.Count > 2) {
                reason = "AutoFilter custom filters with more than two conditions";
                return false;
            }

            foreach (OfficeXmlNode condition in conditions) {
                if (!TryGetComparison(condition.Attribute("operator") ?? "equal", out _)) {
                    reason = "AutoFilter custom filter operators outside BIFF8 limits";
                    return false;
                }

                string value = condition.Attribute("val") ?? string.Empty;
                if (!IsProjectedNonBlankCondition(condition) && !SupportsDoperString(value, out reason)) {
                    return false;
                }
            }

            return true;
        }

        private static bool SupportsCustomFiltersMetadata(OfficeXmlNode customFilters) {
            if (!HasOnlyChildren(customFilters, "customFilter")) {
                return false;
            }

            foreach (OfficeXmlAttribute attribute in customFilters.Attributes()) {
                if (!string.IsNullOrEmpty(attribute.NamespaceUri)) {
                    return false;
                }

                if (!string.Equals(attribute.LocalName, "and", StringComparison.Ordinal)) {
                    return false;
                }
            }

            foreach (OfficeXmlNode condition in customFilters.Children(Spreadsheet, "customFilter")) {
                if (condition.FirstChild.Exists) {
                    return false;
                }

                foreach (OfficeXmlAttribute attribute in condition.Attributes()) {
                    if (!string.IsNullOrEmpty(attribute.NamespaceUri)) {
                        return false;
                    }

                    switch (attribute.LocalName) {
                        case "operator":
                        case "val":
                            break;
                        default:
                            return false;
                    }
                }
            }

            return true;
        }

        private static bool SupportsTop10(OfficeXmlNode top10, out string? reason) {
            reason = null;
            if (!SupportsTop10Metadata(top10)) {
                reason = "AutoFilter criteria metadata";
                return false;
            }

            double value = ReadDouble(top10, "val") ?? 10d;
            double rounded = Math.Round(value);
            if (Math.Abs(value - rounded) > double.Epsilon || rounded < 1d || rounded > 500d) {
                reason = "AutoFilter top/bottom values outside BIFF8 limits";
                return false;
            }

            return true;
        }

        private static bool SupportsTop10Metadata(OfficeXmlNode top10) {
            if (top10.FirstChild.Exists) {
                return false;
            }

            foreach (OfficeXmlAttribute attribute in top10.Attributes()) {
                if (!string.IsNullOrEmpty(attribute.NamespaceUri)) {
                    return false;
                }

                switch (attribute.LocalName) {
                    case "top":
                    case "percent":
                    case "val":
                        break;
                    default:
                        return false;
                }
            }

            return true;
        }

        private static bool TryCreateCriteriaPayload(OfficeXmlNode filterColumn, ushort dropDownCount, ExcelDateSystem dateSystem, out byte[]? payload) {
            payload = null;
            uint columnId = ReadUInt32(filterColumn, "colId") ?? 0U;
            if (columnId >= dropDownCount || columnId > 255U) {
                return false;
            }

            OfficeXmlNode filters = filterColumn.Child(Spreadsheet, "filters");
            if (filters.Exists) {
                payload = BuildFiltersPayload(checked((ushort)columnId), filters, dateSystem);
                return payload != null;
            }

            OfficeXmlNode customFilters = filterColumn.Child(Spreadsheet, "customFilters");
            if (customFilters.Exists) {
                payload = BuildCustomFiltersPayload(checked((ushort)columnId), customFilters);
                return payload != null;
            }

            OfficeXmlNode top10 = filterColumn.Child(Spreadsheet, "top10");
            if (top10.Exists) {
                payload = BuildTop10Payload(checked((ushort)columnId), top10);
                return payload != null;
            }

            return false;
        }

        private static byte[]? BuildFiltersPayload(ushort columnId, OfficeXmlNode filters, ExcelDateSystem dateSystem) {
            OfficeXmlNode dateGroup = filters.Child(Spreadsheet, "dateGroupItem");
            if (dateGroup.Exists) {
                if (dateGroup.NextSiblingNamed(Spreadsheet, "dateGroupItem").Exists
                    || ReadBoolean(filters, "blank") == true
                    || filters.Child(Spreadsheet, "filter").Exists
                    || !LegacyXlsAutoFilterDateGroupRange.TryCreate(dateGroup, out DateTime start, out DateTime end)) {
                    return null;
                }

                using var dateGroupStream = new MemoryStream();
                WriteUInt16(dateGroupStream, columnId);
                WriteUInt16(dateGroupStream, 0x0000);
                WriteNumberDoper(dateGroupStream, ExcelDateSystemConverter.ToSerial(start, dateSystem), ComparisonGreaterThanOrEqual);
                WriteNumberDoper(dateGroupStream, ExcelDateSystemConverter.ToSerial(end, dateSystem), ComparisonLessThan);
                return dateGroupStream.ToArray();
            }

            List<string> values = GetFilterValues(filters);

            if (ReadBoolean(filters, "blank") == true && values.Count == 0) {
                using var blankStream = new MemoryStream();
                WriteUInt16(blankStream, columnId);
                WriteUInt16(blankStream, 0x0004);
                WriteBlankDoper(blankStream, ComparisonEqual);
                WriteUnusedDoper(blankStream);
                return blankStream.ToArray();
            }

            if (ReadBoolean(filters, "blank") == true && values.Count == 1) {
                using var blankOrValueStream = new MemoryStream();
                WriteUInt16(blankOrValueStream, columnId);
                WriteUInt16(blankOrValueStream, 0x0005);
                WriteStringDoper(blankOrValueStream, values[0], ComparisonEqual);
                WriteBlankDoper(blankOrValueStream, ComparisonEqual);
                WriteUnicodeStringNoCch(blankOrValueStream, values[0]);
                return blankOrValueStream.ToArray();
            }

            if (values.Count == 0 || values.Count > 2) {
                return null;
            }

            using var stream = new MemoryStream();
            WriteUInt16(stream, columnId);
            WriteUInt16(stream, values.Count == 2 ? (ushort)0x0005 : (ushort)0x0004);
            WriteStringDoper(stream, values[0], ComparisonEqual);
            if (values.Count == 2) {
                WriteStringDoper(stream, values[1], ComparisonEqual);
            } else {
                WriteUnusedDoper(stream);
            }

            foreach (string value in values) {
                WriteUnicodeStringNoCch(stream, value);
            }

            return stream.ToArray();
        }

        private static byte[]? BuildCustomFiltersPayload(ushort columnId, OfficeXmlNode customFilters) {
            List<OfficeXmlNode> conditions = customFilters.Children(Spreadsheet, "customFilter").ToList();
            if (conditions.Count == 0 || conditions.Count > 2) {
                return null;
            }

            if (conditions.Count == 1 && IsProjectedNonBlankCondition(conditions[0])) {
                using var nonBlankStream = new MemoryStream();
                WriteUInt16(nonBlankStream, columnId);
                WriteUInt16(nonBlankStream, 0x0004);
                WriteNonBlankDoper(nonBlankStream, ComparisonNotEqual);
                WriteUnusedDoper(nonBlankStream);
                return nonBlankStream.ToArray();
            }

            var tailStrings = new List<string>();
            bool hasString = false;
            using var stream = new MemoryStream();
            WriteUInt16(stream, columnId);
            ushort flags = hasString ? (ushort)0x0004 : (ushort)0;
            if (conditions.Count == 2 && ReadBoolean(customFilters, "and") != true) {
                flags |= 0x0001;
            }

            long flagsPosition = stream.Position;
            WriteUInt16(stream, flags);
            foreach (OfficeXmlNode condition in conditions) {
                string value = condition.Attribute("val") ?? string.Empty;
                byte comparison = TryGetComparison(condition.Attribute("operator") ?? "equal", out byte mappedComparison)
                    ? mappedComparison
                    : ComparisonEqual;
                if (TryParseInvariantDouble(value, out double number)) {
                    WriteNumberDoper(stream, number, comparison);
                } else {
                    hasString = true;
                    WriteStringDoper(stream, value, comparison);
                    tailStrings.Add(value);
                }
            }

            if (conditions.Count == 1) {
                WriteUnusedDoper(stream);
            }

            long currentPosition = stream.Position;
            stream.Position = flagsPosition;
            WriteUInt16(stream, (ushort)(flags | (hasString ? 0x0004 : 0x0000)));
            stream.Position = currentPosition;

            foreach (string value in tailStrings) {
                WriteUnicodeStringNoCch(stream, value);
            }

            return stream.ToArray();
        }

        private static byte[]? BuildTop10Payload(ushort columnId, OfficeXmlNode top10) {
            double value = ReadDouble(top10, "val") ?? 10d;
            ushort rounded = checked((ushort)Math.Round(value));
            if (rounded < 1 || rounded > 500) {
                return null;
            }

            ushort flags = (ushort)(0x0010 | ((rounded & 0x01ff) << 7));
            if (ReadBoolean(top10, "top") != false) {
                flags |= 0x0020;
            }

            if (ReadBoolean(top10, "percent") == true) {
                flags |= 0x0040;
            }

            using var stream = new MemoryStream();
            WriteUInt16(stream, columnId);
            WriteUInt16(stream, flags);
            WriteUnusedDoper(stream);
            WriteUnusedDoper(stream);
            return stream.ToArray();
        }

        private static int CountPrimaryFilterChildren(OfficeXmlNode filterColumn) {
            int count = 0;
            count += filterColumn.Children(Spreadsheet, "filters").Count;
            count += filterColumn.Children(Spreadsheet, "customFilters").Count;
            count += filterColumn.Children(Spreadsheet, "top10").Count;
            count += filterColumn.Children(Spreadsheet, "dynamicFilter").Count;
            count += filterColumn.Children(Spreadsheet, "colorFilter").Count;
            count += filterColumn.Children(Spreadsheet, "iconFilter").Count;
            return count;
        }

        private static bool TryGetComparison(string value, out byte comparison) {
            if (value == "lessThan") {
                comparison = ComparisonLessThan;
                return true;
            }

            if (value == "equal") {
                comparison = ComparisonEqual;
                return true;
            }

            if (value == "lessThanOrEqual") {
                comparison = ComparisonLessThanOrEqual;
                return true;
            }

            if (value == "greaterThan") {
                comparison = ComparisonGreaterThan;
                return true;
            }

            if (value == "notEqual") {
                comparison = ComparisonNotEqual;
                return true;
            }

            if (value == "greaterThanOrEqual") {
                comparison = ComparisonGreaterThanOrEqual;
                return true;
            }

            comparison = 0;
            return false;
        }

        private static bool TryParseInvariantDouble(string value, out double number) {
            // An Xnum is finite and has no negative zero; other text stays a string criterion.
            if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParseFinite(value, NumberStyles.Float, CultureInfo.InvariantCulture, out number)) {
                return false;
            }
            if (number == 0D) {
                number = 0D;
            }
            return true;
        }

        private static bool IsProjectedNonBlankCondition(OfficeXmlNode condition) {
            return condition.Attribute("operator") == "notEqual"
                && string.Equals(condition.Attribute("val"), " ", StringComparison.Ordinal);
        }

        private static bool SupportsDoperString(string value, out string? reason) {
            reason = null;
            if (value.Length > byte.MaxValue) {
                reason = "AutoFilter text values longer than 255 characters";
                return false;
            }

            return true;
        }

        private static byte[] BuildDefinedNamePayload(string name, byte[] formula, ushort localSheetIndex) {
            byte[] nameBytes = Encoding.ASCII.GetBytes(name);
            using var stream = new MemoryStream();
            WriteUInt16(stream, 0x0021);
            stream.WriteByte(0);
            stream.WriteByte(checked((byte)name.Length));
            WriteUInt16(stream, checked((ushort)formula.Length));
            WriteUInt16(stream, 0);
            WriteUInt16(stream, localSheetIndex);
            stream.WriteByte(0);
            stream.WriteByte(0);
            stream.WriteByte(0);
            stream.WriteByte(0);
            stream.WriteByte(0);
            stream.Write(nameBytes, 0, nameBytes.Length);
            stream.Write(formula, 0, formula.Length);
            return stream.ToArray();
        }

        private static byte[] BuildNameArea3dFormula(ushort externSheetIndex, ushort firstRow, ushort firstColumn, ushort lastRow, ushort lastColumn) {
            using var stream = new MemoryStream();
            stream.WriteByte(0x3b);
            WriteUInt16(stream, externSheetIndex);
            WriteUInt16(stream, firstRow);
            WriteUInt16(stream, lastRow);
            WriteUInt16(stream, firstColumn);
            WriteUInt16(stream, lastColumn);
            return stream.ToArray();
        }

        private static void WriteUnusedDoper(Stream stream) {
            stream.Write(new byte[10], 0, 10);
        }

        private static void WriteStringDoper(Stream stream, string value, byte comparison) {
            stream.WriteByte(0x06);
            stream.WriteByte(comparison);
            WriteUInt32(stream, 0);
            stream.WriteByte(checked((byte)value.Length));
            stream.WriteByte(0);
            stream.WriteByte(0);
            stream.WriteByte(0);
        }

        private static void WriteNumberDoper(Stream stream, double value, byte comparison) {
            stream.WriteByte(0x04);
            stream.WriteByte(comparison);
            byte[] valueBytes = BitConverter.GetBytes(value);
            stream.Write(valueBytes, 0, valueBytes.Length);
        }

        private static void WriteBlankDoper(Stream stream, byte comparison) {
            stream.WriteByte(0x0c);
            stream.WriteByte(comparison);
            stream.Write(new byte[8], 0, 8);
        }

        private static void WriteNonBlankDoper(Stream stream, byte comparison) {
            stream.WriteByte(0x0e);
            stream.WriteByte(comparison);
            stream.Write(new byte[8], 0, 8);
        }

        private static void WriteUnicodeStringNoCch(Stream stream, string value) {
            byte[] bytes;
            if (CanUseCompressedString(value)) {
                stream.WriteByte(0);
                bytes = Encoding.ASCII.GetBytes(value);
            } else {
                stream.WriteByte(1);
                bytes = Encoding.Unicode.GetBytes(value);
            }

            stream.Write(bytes, 0, bytes.Length);
        }

        private static bool CanUseCompressedString(string text) {
            for (int i = 0; i < text.Length; i++) {
                if (text[i] > 0x7f) {
                    return false;
                }
            }

            return true;
        }

        private static void WriteUInt16(Stream stream, ushort value) {
            stream.WriteByte((byte)(value & 0xff));
            stream.WriteByte((byte)((value >> 8) & 0xff));
        }

        private static void WriteUInt32(Stream stream, uint value) {
            stream.WriteByte((byte)(value & 0xff));
            stream.WriteByte((byte)((value >> 8) & 0xff));
            stream.WriteByte((byte)((value >> 16) & 0xff));
            stream.WriteByte((byte)((value >> 24) & 0xff));
        }

        private readonly struct AutoFilterRange {
            internal AutoFilterRange(int firstRow, int firstColumn, int lastRow, int lastColumn, ushort dropDownCount) {
                FirstRow = firstRow;
                FirstColumn = firstColumn;
                LastRow = lastRow;
                LastColumn = lastColumn;
                DropDownCount = dropDownCount;
            }

            internal int FirstRow { get; }
            internal int FirstColumn { get; }
            internal int LastRow { get; }
            internal int LastColumn { get; }
            internal ushort DropDownCount { get; }
        }
    }
}

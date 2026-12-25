using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Read;
using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel.Xlsb.Biff12 {
    /// <summary>Maps CT_SortState to the SORTSTATE records of a worksheet or table (MS-XLSB 2.4.225, 2.4.227) and back.</summary>
    internal static class XlsbSortStateCodec {
        internal const string ElementName = "sortState";
        internal const int BrtBeginSortState = 530;
        internal const int BrtEndSortState = 531;
        internal const int BrtBeginSortCond = 532;
        internal const int BrtEndSortCond = 533;
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private const int MaximumConditions = 64;
        private const int MaximumListLength = 32_767;
        private static readonly string[] SortTargets = { "value", "cellColor", "fontColor", "icon" };

        /// <summary>
        /// The sort order of a worksheet or table. SpreadsheetML keeps the order of a filtered range inside autoFilter; the
        /// native parts have one place for both.
        /// </summary>
        internal static OfficeXmlNode Find(OfficeXmlNode owner) {
            OfficeXmlNode filtered = owner.Child(Spreadsheet, "autoFilter").Child(Spreadsheet, ElementName);
            return filtered.Exists ? filtered : owner.Child(Spreadsheet, ElementName);
        }

        internal static void Write(Stream output, OfficeXmlNode sortState, ExcelSheet sheet) {
            foreach (XlsbGeneratedRecord record in CreateRecords(sortState, sheet)) XlsbRecordWriter.Write(output, record.Type, record.Payload);
        }

        internal static IReadOnlyList<XlsbGeneratedRecord> CreateRecords(OfficeXmlNode sortState, ExcelSheet sheet) {
            var records = new List<XlsbGeneratedRecord>();
            if (sortState.IsNone) return records;
            string sheetName = sheet.Name;
            XlsbDifferentialFormats.Require(sortState, sheet);
            NotSupportedException Refuse(string detail) => new($"Native XLSB generation cannot encode the sort order on worksheet '{sheetName}': {detail}.");

            string? method = sortState.Attribute("sortMethod");
            if (XlsbWorkbookMarkup.UnsupportedAttribute(sortState, new[] { "ref", "columnSort", "caseSensitive", "sortMethod" }) != null
                || method is not (null or "none" or "pinYin")) throw Refuse("it uses unsupported sort settings");
            using (var payload = new MemoryStream(18)) {
                ushort flags = (ushort)((XlsbWorkbookMarkup.ReadBoolean(sortState, "columnSort") == true ? 0x01 : 0)
                    | (XlsbWorkbookMarkup.ReadBoolean(sortState, "caseSensitive") == true ? 0x02 : 0)
                    | (method == "pinYin" ? 0x04 : 0));
                XlsbPayloadWriter.WriteUInt16(payload, flags);
                WriteRange(payload, sortState, Refuse);
                records.Add(new XlsbGeneratedRecord(BrtBeginSortState, payload.ToArray()));
            }
            OfficeXmlNode[] conditions = sortState.Children().ToList().ToArray();
            if (conditions.Length > MaximumConditions) throw Refuse($"it has more than {MaximumConditions} conditions");
            foreach (OfficeXmlNode condition in conditions) {
                int target = Array.IndexOf(SortTargets, condition.Attribute("sortBy") ?? "value");
                string? list = condition.Attribute("customList") is string text ? Utilities.ExcelSanitizer.DecodeXString(text) : null;
                if (!condition.Is(Spreadsheet, "sortCondition") || condition.FirstChild.Exists || target < 0 || list?.Length > MaximumListLength
                    || XlsbWorkbookMarkup.UnsupportedAttribute(condition, new[] { "ref", "descending", "sortBy", "customList", "dxfId", "iconSet", "iconId" }) != null) {
                    throw Refuse("it has a condition outside the supported subset");
                }
                using var payload = new MemoryStream(30);
                XlsbPayloadWriter.WriteUInt16(payload, (ushort)((XlsbWorkbookMarkup.ReadBoolean(condition, "descending") == true ? 0x01 : 0) | target << 1));
                WriteRange(payload, condition, Refuse);
                switch (target) {
                    case 1:
                    case 2:
                        XlsbPayloadWriter.WriteUInt32(payload, XlsbWorkbookMarkup.ReadUInt32(condition, "dxfId") ?? throw Refuse("a color condition names no format"));
                        XlsbPayloadWriter.WriteUInt32(payload, 0U);
                        break;
                    case 3:
                        if (!XlsbAutoFilterCriteria.TryGetIconSetCode(condition.Attribute("iconSet") ?? "3Arrows", out uint set, out int count)
                            || XlsbWorkbookMarkup.ReadUInt32(condition, "iconId") is not uint icon || icon >= count) throw Refuse("an icon condition names no icon of its set");
                        XlsbPayloadWriter.WriteUInt32(payload, set);
                        XlsbPayloadWriter.WriteUInt32(payload, icon);
                        break;
                    default:
                        XlsbPayloadWriter.WriteUInt32(payload, 0U);
                        XlsbPayloadWriter.WriteUInt32(payload, 0U);
                        break;
                }
                XlsbPayloadWriter.WriteNullableWideString(payload, list);
                records.Add(new XlsbGeneratedRecord(BrtBeginSortCond, payload.ToArray()));
                records.Add(new XlsbGeneratedRecord(BrtEndSortCond, Array.Empty<byte>()));
            }
            records.Add(new XlsbGeneratedRecord(BrtEndSortState, Array.Empty<byte>()));
            return records;
        }

        /// <summary>Reads one SORTSTATE record into <paramref name="sortState"/>, creating it for the first one.</summary>
        /// <returns>False when the record holds a condition SpreadsheetML cannot state, which stays a native record.</returns>
        internal static bool TryRead(XlsbRecord record, ref OfficeXmlNode sortState, string partName, XlsbImportOptions? options = null) {
            var cursor = new XlsbBinaryCursor(record.Data);
            switch (record.Type) {
                case BrtBeginSortState: {
                    if (sortState.Exists || record.Data.Length != 18) throw Invalid(record, partName);
                    ushort flags = cursor.ReadUInt16();
                    int offset = 2;
                    XlsbCellRange range = XlsbWorksheetFeatureReader.ReadRfX(record.Data, ref offset, partName);
                    OfficeXmlTree tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), Spreadsheet, ElementName);
                    sortState = new OfficeXmlNode(tree, tree.Root);
                    if ((flags & 0x01) != 0) sortState.SetBooleanAttribute("columnSort", true);
                    if ((flags & 0x02) != 0) sortState.SetBooleanAttribute("caseSensitive", true);
                    if ((flags & 0x04) != 0) sortState.SetAttribute("sortMethod", "pinYin");
                    sortState.SetAttribute("ref", range.ToA1Reference());
                    return true;
                }
                case BrtBeginSortCond: {
                    if (sortState.IsNone || record.Data.Length < 30) throw Invalid(record, partName);
                    ushort flags = cursor.ReadUInt16();
                    int target = flags >> 1 & 0x0F;
                    int offset = 2;
                    XlsbCellRange range = XlsbWorksheetFeatureReader.ReadRfX(record.Data, ref offset, partName);
                    cursor.Skip(16);
                    uint first = cursor.ReadUInt32(), second = cursor.ReadUInt32();
                    uint length = cursor.ReadUInt32();
                    string? list = null;
                    if (length != uint.MaxValue) {
                        if (length > MaximumListLength) throw Invalid(record, partName);
                        if (options != null && length > options.MaxStringCharacters) {
                            throw XlsbBinaryCursor.StringLimit(length, options.MaxStringCharacters, nameof(options.MaxStringCharacters));
                        }
                        list = Encoding.Unicode.GetString(cursor.ReadBytes(checked((int)length * 2)));
                    }
                    string iconSet = string.Empty;
                    if (target >= SortTargets.Length
                        || target == 3 && (!XlsbAutoFilterCriteria.TryGetIconSet(first, out iconSet, out int count) || second >= count)) return false;
                    OfficeXmlNode condition = XlsbWorksheetMarkup.Append(sortState, "sortCondition");
                    if ((flags & 0x01) != 0) condition.SetBooleanAttribute("descending", true);
                    if (target != 0) condition.SetAttribute("sortBy", SortTargets[target]);
                    condition.SetAttribute("ref", range.ToA1Reference());
                    if (!string.IsNullOrEmpty(list)) condition.SetAttribute("customList", Utilities.ExcelSanitizer.EncodeAttributeXString(list!));
                    if (target is 1 or 2) condition.SetUInt32Attribute("dxfId", first);
                    if (target == 3) {
                        condition.SetAttribute("iconSet", iconSet);
                        condition.SetUInt32Attribute("iconId", second);
                    }
                    return true;
                }
                default:
                    if (sortState.IsNone || record.Data.Length != 0) throw Invalid(record, partName);
                    return true;
            }
        }

        private static void WriteRange(Stream output, OfficeXmlNode element, Func<string, NotSupportedException> refuse) {
            if (element.Attribute("ref") is not string reference
                || !XlsbPayloadWriter.TryParseRange(reference, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
                throw refuse($"the range '{element.Attribute("ref")}' is invalid");
            }
            XlsbPayloadWriter.WriteRfX(output, firstRow, firstColumn, lastRow, lastColumn);
        }

        private static InvalidDataException Invalid(XlsbRecord record, string partName) =>
            new($"The sort record {record.Type} at offset {record.Offset} in '{partName}' is invalid or out of place.");
    }
}

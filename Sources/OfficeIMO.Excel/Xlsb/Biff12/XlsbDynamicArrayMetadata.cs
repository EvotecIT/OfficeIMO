using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel.Xlsb.Biff12 {
    /// <summary>
    /// The Metadata part (MS-XLSB 2.1.7.34) as far as it says which array formulas are dynamic. BrtCellMeta names one of
    /// its cell-metadata blocks in front of a cell record.
    /// </summary>
    internal static class XlsbDynamicArrayMetadata {
        internal const string PartName = "xl/metadata.bin";
        internal const string ContentType = "application/vnd.ms-excel.sheetMetadata";
        internal const string RelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata";
        internal const int BrtCellMeta = 49;
        internal const int BrtValueMeta = 50;

        /// <summary>The one-based block a part from <see cref="Create"/> declares for a dynamic array.</summary>
        internal const uint CreatedIndex = 1;

        private const string TypeName = "XLDAPR";
        private const int BrtFrtBegin = 35;
        private const int BrtFrtEnd = 36;
        private const int BrtMdb = 51;
        private const int BrtBeginFmd = 52;
        private const int BrtEndFmd = 53;
        private const int BrtBeginMetadata = 332;
        private const int BrtEndMetadata = 333;
        private const int BrtBeginEsmdtinfo = 334;
        private const int BrtMdtinfo = 335;
        private const int BrtEndEsmdtinfo = 336;
        private const int BrtBeginEsmdb = 337;
        private const int BrtEndEsmdb = 338;
        private const int BrtBeginEsfmd = 339;
        private const int BrtEndEsfmd = 340;
        private const int BrtBeginDynamicArrayPr = 4096;
        private const int BrtEndDynamicArrayPr = 4097;

        // MdtFlags (MS-XLSB 2.5.95) copy, pasteAll, pasteValues, merge, splitFirst, rwColShift, clearFmts, clearComments,
        // assign, canCoerce and cellMeta: the flags SpreadsheetML declares for the same type.
        private const uint TypeFlags = 1U << 4 | 1U << 5 | 1U << 7 | 1U << 14 | 1U << 15 | 1U << 17 | 1U << 19 | 1U << 21 | 1U << 22 | 1U << 28 | 1U << 30;
        private const uint MinimumVersion = 120000;

        /// <summary>A Metadata part with one block, which marks an array formula as dynamic.</summary>
        internal static byte[] Create() {
            using var output = new MemoryStream();
            XlsbRecordWriter.Write(output, BrtBeginMetadata);
            XlsbRecordWriter.Write(output, BrtBeginEsmdtinfo, UInt32s(1U));
            XlsbRecordWriter.Write(output, BrtMdtinfo, UInt32s(TypeName, TypeFlags, MinimumVersion));
            XlsbRecordWriter.Write(output, BrtEndEsmdtinfo);
            XlsbRecordWriter.Write(output, BrtBeginEsfmd, UInt32s(TypeName, 1U));
            XlsbRecordWriter.Write(output, BrtBeginFmd);
            XlsbRecordWriter.Write(output, BrtFrtBegin, UInt32s(0U));
            XlsbRecordWriter.Write(output, BrtBeginDynamicArrayPr, UInt32s(0U));
            XlsbRecordWriter.Write(output, BrtEndDynamicArrayPr, new byte[] { 1, 0 }); // fDynamic, fCollapsed
            XlsbRecordWriter.Write(output, BrtFrtEnd);
            XlsbRecordWriter.Write(output, BrtEndFmd);
            XlsbRecordWriter.Write(output, BrtEndEsfmd);
            XlsbRecordWriter.Write(output, BrtBeginEsmdb, UInt32s(1U, 1U));
            XlsbRecordWriter.Write(output, BrtMdb, UInt32s(1U, 1U, 0U));
            XlsbRecordWriter.Write(output, BrtEndEsmdb);
            XlsbRecordWriter.Write(output, BrtEndMetadata);
            return output.ToArray();
        }

        /// <summary>The one-based cell-metadata blocks that mark an array formula as dynamic.</summary>
        internal static HashSet<uint> Read(IReadOnlyList<XlsbRecord> records, XlsbImportOptions options) {
            var typeNames = new List<string>();
            var dynamicValues = new HashSet<uint>();
            var result = new HashSet<uint>();
            bool inDynamicStore = false, inCellBlocks = false;
            uint futureCount = 0, blockCount = 0;
            foreach (XlsbRecord record in records) {
                var cursor = new XlsbBinaryCursor(record.Data);
                switch (record.Type) {
                    case BrtMdtinfo:
                        cursor.ReadUInt32();
                        cursor.ReadUInt32();
                        typeNames.Add(cursor.ReadWideString(options, 65_535));
                        break;
                    case BrtBeginEsfmd:
                        cursor.ReadUInt32();
                        inDynamicStore = cursor.ReadWideString(options, 65_535) == TypeName;
                        futureCount = 0;
                        break;
                    case BrtEndEsfmd:
                        inDynamicStore = false;
                        break;
                    case BrtBeginFmd:
                        futureCount++;
                        break;
                    case BrtEndDynamicArrayPr when inDynamicStore && record.Data.Length >= 2 && record.Data[0] == 1 && record.Data[1] == 0:
                        dynamicValues.Add(futureCount - 1U);
                        break;
                    case BrtBeginEsmdb:
                        cursor.ReadUInt32();
                        inCellBlocks = cursor.ReadUInt32() == 1U;
                        break;
                    case BrtMdb when inCellBlocks:
                        blockCount++;
                        uint references = cursor.ReadUInt32();
                        for (uint index = 0; index < references; index++) {
                            uint type = cursor.ReadUInt32();
                            uint value = cursor.ReadUInt32();
                            if (type >= 1U && type <= (uint)typeNames.Count && typeNames[(int)type - 1] == TypeName && dynamicValues.Contains(value)) result.Add(blockCount);
                        }
                        break;
                }
            }
            return result;
        }

        private static byte[] UInt32s(params uint[] values) => UInt32s(null, values);

        private static byte[] UInt32s(string? name, params uint[] values) {
            using var payload = new MemoryStream();
            foreach (uint value in values) XlsbPayloadWriter.WriteUInt32(payload, value);
            if (name != null) XlsbPayloadWriter.WriteWideString(payload, name);
            return payload.ToArray();
        }

        /// <summary>The BrtCellMeta payload that names <paramref name="oneBasedIndex"/>.</summary>
        internal static byte[] CellMetadata(uint oneBasedIndex) => UInt32s(oneBasedIndex);
    }
}

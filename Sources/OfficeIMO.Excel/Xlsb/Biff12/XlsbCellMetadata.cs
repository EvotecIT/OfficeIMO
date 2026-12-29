using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel.Xlsb.Biff12 {
    /// <summary>
    /// The Metadata part (MS-XLSB 2.1.7.34) as far as it says which array formulas are dynamic and which cells show an error
    /// such as #SPILL!. In front of a cell record, BrtCellMeta names one of its cell-metadata blocks and BrtValueMeta one of
    /// its value-metadata blocks. The rich value behind such an error is in the same XML parts as in an .xlsx file.
    /// </summary>
    internal static class XlsbCellMetadata {
        internal const string PartName = "xl/metadata.bin";
        internal const string ContentType = "application/vnd.ms-excel.sheetMetadata";
        internal const string RelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata";
        internal const int BrtCellMeta = 49;
        internal const int BrtValueMeta = 50;

        /// <summary>The one-based block a part from <see cref="Create"/> declares for a dynamic array.</summary>
        internal const uint CreatedIndex = 1;

        private const string TypeName = "XLDAPR";
        private const string RichTypeName = "XLRICHVALUE";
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
        private const int BrtBeginRichValueBlock = 5002;
        private const int BrtEndRichValueBlock = 5003;
        private const uint CellMetaFlag = 1U << 30;

        // MdtFlags (MS-XLSB 2.5.95) copy, pasteAll, pasteValues, merge, splitFirst, rwColShift, clearFmts, clearComments,
        // assign, canCoerce and cellMeta: the flags SpreadsheetML declares for the same type.
        private const uint TypeFlags = 1U << 4 | 1U << 5 | 1U << 7 | 1U << 14 | 1U << 15 | 1U << 17 | 1U << 19 | 1U << 21 | 1U << 22 | 1U << 28 | CellMetaFlag;
        private const uint MinimumVersion = 120000;

        /// <summary>
        /// A Metadata part with everything <paramref name="source"/> holds, the block of <see cref="CreatedIndex"/> when a new
        /// part has a <paramref name="dynamicArray"/>, and a value-metadata block for each of <paramref name="richValues"/>.
        /// </summary>
        internal static byte[] Create(bool dynamicArray, IReadOnlyList<uint> richValues, IReadOnlyList<XlsbRecord>? source = null) {
            var records = source?.Select(static record => (record.Type, Data: record.Data)).ToList()
                ?? new List<(int Type, byte[] Data)> { (BrtBeginMetadata, Array.Empty<byte>()), (BrtEndMetadata, Array.Empty<byte>()) };
            if (dynamicArray) AddBlocks(TypeName, TypeFlags, cell: true, new[] {
                new[] { (BrtBeginDynamicArrayPr, UInt32s(0U)), (BrtEndDynamicArrayPr, new byte[] { 1, 0 }) } }); // fDynamic, fCollapsed
            if (richValues.Count != 0) AddBlocks(RichTypeName, TypeFlags & ~CellMetaFlag, cell: false, richValues.Select(static richValue =>
                new[] { (BrtBeginRichValueBlock, UInt32s(0U, richValue)), (BrtEndRichValueBlock, Array.Empty<byte>()) }).ToArray());
            using var output = new MemoryStream();
            foreach (var record in records) XlsbRecordWriter.Write(output, record.Type, record.Data);
            return output.ToArray();

            void AddBlocks(string name, uint flags, bool cell, (int Type, byte[] Data)[][] contents) {
                int types = records.FindIndex(static record => record.Type == BrtBeginEsmdtinfo);
                if (types < 0) {
                    types = 1;
                    records.InsertRange(types, new[] { (BrtBeginEsmdtinfo, UInt32s(0U)), (BrtEndEsmdtinfo, Array.Empty<byte>()) });
                }
                int typesEnd = End(types, BrtEndEsmdtinfo);
                int type = records.FindIndex(types, typesEnd - types, record => record.Type == BrtMdtinfo && HasName(record.Data, 8, name));
                if (type < 0) {
                    type = typesEnd;
                    Append(types, typesEnd, 1, (BrtMdtinfo, UInt32s(name, flags, MinimumVersion)));
                }

                int blocks = records.FindIndex(static record => record.Type == BrtBeginEsmdb);
                int future = records.FindIndex(record => record.Type == BrtBeginEsfmd && HasName(record.Data, 4, name));
                if (future < 0) {
                    future = blocks < 0 ? records.Count - 1 : blocks;
                    records.InsertRange(future, new[] { (BrtBeginEsfmd, UInt32s(name, 0U)), (BrtEndEsfmd, Array.Empty<byte>()) });
                }
                uint value = Count(future);
                Append(future, End(future, BrtEndEsfmd), contents.Length, contents.SelectMany(static content => new[] { (BrtBeginFmd, Array.Empty<byte>()), (BrtFrtBegin, UInt32s(0U)) }
                    .Concat(content).Concat(new[] { (BrtFrtEnd, Array.Empty<byte>()), (BrtEndFmd, Array.Empty<byte>()) })).ToArray());

                uint kind = cell ? 1U : 0U;
                blocks = records.FindIndex(record => record.Type == BrtBeginEsmdb && BitConverter.ToUInt32(record.Data, 4) == kind);
                if (blocks < 0) {
                    blocks = records.FindLastIndex(static record => record.Type is BrtEndEsmdb or BrtEndEsfmd) + 1;
                    records.InsertRange(blocks, new[] { (BrtBeginEsmdb, UInt32s(0U, kind)), (BrtEndEsmdb, Array.Empty<byte>()) });
                }
                Append(blocks, End(blocks, BrtEndEsmdb), contents.Length, contents.Select((_, index) => (BrtMdb, UInt32s(1U, (uint)(type - types), value + (uint)index))).ToArray());
            }

            // Every collection starts with the number of its entries.
            uint Count(int begin) => BitConverter.ToUInt32(records[begin].Data, 0);

            void Append(int begin, int end, int count, params (int Type, byte[] Data)[] entries) {
                byte[] header = (byte[])records[begin].Data.Clone();
                UInt32s(Count(begin) + (uint)count).CopyTo(header, 0);
                records[begin] = (records[begin].Type, header);
                records.InsertRange(end, entries);
            }

            int End(int begin, int type) => records.FindIndex(begin, record => record.Type == type);
        }

        private static bool HasName(byte[] data, int offset, string name) => data.Skip(offset).SequenceEqual(UInt32s(name));

        /// <summary>
        /// The one-based cell-metadata blocks that mark an array formula as dynamic, and by value-metadata block, in order, the
        /// zero-based rich value it names, or null when it names none.
        /// </summary>
        internal static (HashSet<uint> DynamicArrays, List<uint?> RichValues) Read(IReadOnlyList<XlsbRecord> records, XlsbImportOptions options) {
            var typeNames = new List<string>();
            var dynamicValues = new HashSet<uint>();
            var richBlocks = new Dictionary<uint, uint>();
            var result = new HashSet<uint>();
            var richValues = new List<uint?>();
            string store = string.Empty;
            bool inCellBlocks = false;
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
                        store = cursor.ReadWideString(options, 65_535);
                        futureCount = 0;
                        break;
                    case BrtEndEsfmd:
                        store = string.Empty;
                        break;
                    case BrtBeginFmd:
                        futureCount++;
                        break;
                    case BrtEndDynamicArrayPr when store == TypeName && record.Data.Length >= 2 && record.Data[0] == 1 && record.Data[1] == 0:
                        dynamicValues.Add(futureCount - 1U);
                        break;
                    case BrtBeginRichValueBlock when store == RichTypeName && record.Data.Length >= 8 && futureCount != 0:
                        cursor.ReadUInt32();
                        richBlocks[futureCount - 1U] = cursor.ReadUInt32();
                        break;
                    case BrtBeginEsmdb:
                        cursor.ReadUInt32();
                        inCellBlocks = cursor.ReadUInt32() == 1U;
                        break;
                    case BrtMdb:
                        if (inCellBlocks) blockCount++;
                        else richValues.Add(null);
                        // The cells of a cut-off value block keep the error they store.
                        if (!inCellBlocks && (cursor.Remaining < 4 || (cursor.Remaining - 4) / 8 < BitConverter.ToUInt32(record.Data, 0))) break;
                        uint references = cursor.ReadUInt32();
                        for (uint index = 0; index < references; index++) {
                            uint type = cursor.ReadUInt32();
                            uint value = cursor.ReadUInt32();
                            string? name = type >= 1U && type <= (uint)typeNames.Count ? typeNames[(int)type - 1] : null;
                            if (inCellBlocks && name == TypeName && dynamicValues.Contains(value)) result.Add(blockCount);
                            else if (!inCellBlocks && name == RichTypeName && richBlocks.TryGetValue(value, out uint richValue)) richValues[richValues.Count - 1] = richValue;
                        }
                        break;
                }
            }
            return (result, richValues);
        }

        private static byte[] UInt32s(params uint[] values) => UInt32s(null, values);

        private static byte[] UInt32s(string? name, params uint[] values) {
            using var payload = new MemoryStream();
            foreach (uint value in values) XlsbPayloadWriter.WriteUInt32(payload, value);
            if (name != null) XlsbPayloadWriter.WriteWideString(payload, name);
            return payload.ToArray();
        }

        /// <summary>The BrtCellMeta or BrtValueMeta payload that names <paramref name="oneBasedIndex"/>.</summary>
        internal static byte[] CellMetadata(uint oneBasedIndex) => UInt32s(oneBasedIndex);
    }
}

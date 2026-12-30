using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel.Xlsb.Biff12 {
    /// <summary>
    /// The Metadata part (MS-XLSB 2.1.7.34) as far as it says which array formulas are dynamic and which cells have a rich
    /// value: an error such as #SPILL!, a picture or linked data. In front of a cell record, BrtCellMeta names one of its cell-metadata blocks and BrtValueMeta one of
    /// its value-metadata blocks. The rich values are in the same XML parts as in an .xlsx file.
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
        private const uint CellMetaFlag = 1U << 30, ReservedFlags = 1U << 27 | 1U << 31;

        // The future record versions Excel writes: a version, and 2 for the product.
        private const uint RichValueVersion = 0x00020001, DynamicArrayVersion = 0x00020002;

        // MdtFlags (MS-XLSB 2.5.95) copy, pasteAll, pasteValues, merge, splitFirst, rwColShift, clearFmts, clearComments,
        // assign, canCoerce and cellMeta: the flags SpreadsheetML declares for the same type.
        private const uint TypeFlags = 1U << 4 | 1U << 5 | 1U << 7 | 1U << 14 | 1U << 15 | 1U << 17 | 1U << 19 | 1U << 21 | 1U << 22 | 1U << 28 | CellMetaFlag | ReservedFlags;
        private const uint MinimumVersion = 120000;

        /// <summary>
        /// A Metadata part with everything <paramref name="source"/> holds, another cell-metadata block for a
        /// <paramref name="dynamicArray"/>, and a value-metadata block for each of <paramref name="richValues"/>.
        /// </summary>
        internal static byte[] Create(bool dynamicArray, IReadOnlyList<uint> richValues, IReadOnlyList<XlsbRecord>? source = null) {
            var records = source?.Select(static record => (record.Type, Data: record.Data)).ToList()
                ?? new List<(int Type, byte[] Data)> { (BrtBeginMetadata, Array.Empty<byte>()), (BrtEndMetadata, Array.Empty<byte>()) };
            if (dynamicArray) AddBlocks(TypeName, TypeFlags, DynamicArrayVersion, cell: true, new[] {
                new[] { (BrtBeginDynamicArrayPr, Array.Empty<byte>()), (BrtEndDynamicArrayPr, new byte[] { 1, 0 }) } }); // fDynamic, fCollapsed
            // Excel stores the rich value in the end record, although MS-XLSB 2.4.195 describes it for the one that begins the block.
            if (richValues.Count != 0) AddBlocks(RichTypeName, TypeFlags & ~CellMetaFlag, RichValueVersion, cell: false, richValues.Select(static richValue =>
                new[] { (BrtBeginRichValueBlock, Array.Empty<byte>()), (BrtEndRichValueBlock, UInt32s(0U, richValue)) }).ToArray());
            using var output = new MemoryStream();
            foreach (var record in records) XlsbRecordWriter.Write(output, record.Type, record.Data);
            return output.ToArray();

            void AddBlocks(string name, uint flags, uint version, bool cell, (int Type, byte[] Data)[][] contents) {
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
                Append(future, End(future, BrtEndEsfmd), contents.Length, contents.SelectMany(content => new[] { (BrtBeginFmd, Array.Empty<byte>()), (BrtFrtBegin, UInt32s(version)) }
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

        /// <summary>The records without the rich values and the value-metadata blocks, for a part whose value-metadata blocks name nothing but rich values.</summary>
        internal static IReadOnlyList<XlsbRecord> WithoutRichValues(IReadOnlyList<XlsbRecord> records) {
            var kept = new List<XlsbRecord>(records.Count);
            int skippedEnd = 0;
            foreach (XlsbRecord record in records) {
                if (skippedEnd == 0) {
                    if (record.Type == BrtBeginEsfmd && HasName(record.Data, 4, RichTypeName)) skippedEnd = BrtEndEsfmd;
                    else if (record.Type == BrtBeginEsmdb && BitConverter.ToUInt32(record.Data, 4) == 0U) skippedEnd = BrtEndEsmdb;
                    else kept.Add(record);
                } else if (record.Type == skippedEnd) skippedEnd = 0;
            }
            return kept;
        }

        private static bool HasName(byte[] data, int offset, string name) => data.Skip(offset).SequenceEqual(UInt32s(name));

        /// <summary>
        /// Adds the one-based cell-metadata blocks that mark an array formula as dynamic, and for each value-metadata block, in
        /// order, the zero-based rich value it names, or null when it names none. A part with missing boundaries, wrong counts or
        /// references to entries it doesn't have is damaged and throws; the blocks read before that stay added.
        /// </summary>
        /// <param name="records">The records of the part.</param>
        /// <param name="options">The limits for its strings.</param>
        /// <param name="dynamicArrays">Receives the blocks that mark a dynamic array.</param>
        /// <param name="richValues">Receives the rich values.</param>
        /// <param name="cellBlocks">The number of cell-metadata blocks.</param>
        /// <returns>Whether a value-metadata block names something besides a rich value, such as a cube value.</returns>
        internal static bool Read(IReadOnlyList<XlsbRecord> records, XlsbImportOptions options, ISet<uint> dynamicArrays, ICollection<uint?> richValues, out uint cellBlocks) {
            cellBlocks = 0U;
            if (records.Count < 2 || records[0].Type != BrtBeginMetadata || records[records.Count - 1].Type != BrtEndMetadata) throw Damaged("has no boundaries");
            var typeNames = new List<string>();
            var dynamicValues = new HashSet<uint>();
            var richBlocks = new Dictionary<uint, uint>();
            var futureCounts = new Dictionary<string, uint>(StringComparer.Ordinal);
            var kinds = new HashSet<uint>();
            string store = string.Empty;
            bool hasTypes = false, inCellBlocks = false, hasOtherValues = false;
            int end = 0;
            uint declared = 0, count = 0;
            foreach (XlsbRecord record in records) {
                var cursor = new XlsbBinaryCursor(record.Data);
                switch (record.Type) {
                    case BrtBeginEsmdtinfo:
                        if (hasTypes) throw Damaged("repeats a collection");
                        hasTypes = true;
                        Begin(BrtEndEsmdtinfo, cursor.ReadUInt32());
                        break;
                    case BrtMdtinfo:
                        CountEntry(BrtEndEsmdtinfo);
                        cursor.ReadUInt32();
                        cursor.ReadUInt32();
                        typeNames.Add(cursor.ReadWideString(options, 65_535));
                        break;
                    case BrtBeginEsfmd:
                        Begin(BrtEndEsfmd, cursor.ReadUInt32());
                        store = cursor.ReadWideString(options, 65_535);
                        if (futureCounts.ContainsKey(store)) throw Damaged("repeats a collection");
                        futureCounts.Add(store, declared);
                        break;
                    case BrtBeginFmd:
                        CountEntry(BrtEndEsfmd);
                        break;
                    case BrtEndDynamicArrayPr when store == TypeName && count != 0 && record.Data.Length >= 2 && record.Data[0] == 1 && record.Data[1] == 0:
                        dynamicValues.Add(count - 1U);
                        break;
                    // OfficeIMO 4.1.0 wrote the rich value into the record that begins the block.
                    case BrtBeginRichValueBlock or BrtEndRichValueBlock when store == RichTypeName && count != 0 && record.Data.Length >= 8:
                        cursor.ReadUInt32();
                        richBlocks[count - 1U] = cursor.ReadUInt32();
                        break;
                    case BrtBeginEsmdb:
                        Begin(BrtEndEsmdb, cursor.ReadUInt32());
                        uint kind = cursor.ReadUInt32();
                        if (!kinds.Add(kind)) throw Damaged("repeats a collection");
                        inCellBlocks = kind == 1U;
                        if (inCellBlocks) cellBlocks = declared;
                        break;
                    case BrtMdb:
                        CountEntry(BrtEndEsmdb);
                        uint? richValue = null;
                        uint references = cursor.ReadUInt32();
                        for (uint index = 0; index < references; index++) {
                            uint type = cursor.ReadUInt32();
                            uint value = cursor.ReadUInt32();
                            if (type < 1U || type > (uint)typeNames.Count) throw Damaged("names a type it doesn't have");
                            string name = typeNames[(int)type - 1];
                            if (name is TypeName or RichTypeName && (!futureCounts.TryGetValue(name, out uint entries) || value >= entries)) throw Damaged("names an entry it doesn't have");
                            if (inCellBlocks && name == TypeName && dynamicValues.Contains(value)) dynamicArrays.Add(count);
                            else if (!inCellBlocks && name == RichTypeName && richBlocks.TryGetValue(value, out uint named)) richValue = named;
                        }
                        if (!inCellBlocks) {
                            richValues.Add(richValue);
                            hasOtherValues |= richValue == null || references != 1U;
                        }
                        break;
                    case BrtEndEsmdtinfo or BrtEndEsfmd or BrtEndEsmdb:
                        if (end != record.Type || declared != count) throw Damaged("has a collection with a wrong count");
                        end = 0;
                        store = string.Empty;
                        break;
                }
            }
            if (end != 0) throw Damaged("has a collection without an end");
            return hasOtherValues;

            void Begin(int endType, uint entries) {
                if (end != 0) throw Damaged("has a collection without an end");
                (end, declared, count) = (endType, entries, 0U);
            }

            void CountEntry(int endType) {
                if (end != endType) throw Damaged("has an entry outside its collection");
                count++;
            }

            static InvalidDataException Damaged(string problem) => new($"The XLSB metadata part {problem}.");
        }

        private static byte[] UInt32s(params uint[] values) => UInt32s(null, values);

        private static byte[] UInt32s(string? name, params uint[] values) {
            using var payload = new MemoryStream();
            foreach (uint value in values) XlsbPayloadWriter.WriteUInt32(payload, value);
            if (name != null) XlsbPayloadWriter.WriteWideString(payload, name);
            return payload.ToArray();
        }

        /// <summary>The one-based block that a BrtCellMeta or BrtValueMeta payload names, or 0, which is no block, when it is cut off.</summary>
        internal static uint ReadBlock(byte[] data) => data.Length < sizeof(uint) ? 0U : BitConverter.ToUInt32(data, 0);

        /// <summary>The BrtCellMeta or BrtValueMeta payload that names <paramref name="oneBasedIndex"/>.</summary>
        internal static byte[] CellMetadata(uint oneBasedIndex) => UInt32s(oneBasedIndex);
    }
}

using OfficeIMO.Excel.Xlsb.Biff12;

namespace OfficeIMO.Excel.Xlsb.Write {
    internal sealed partial class XlsbStylesheetRewritePlan {
        private const int BrtFRTBegin = 35, BrtFRTEnd = 36, BrtACBegin = 37, BrtACEnd = 38, BrtFmt = 44, BrtStyle = 48;

        // The collections of the STYLESHEET rule (MS-XLSB 2.1.7.50) in order, by the record that opens them.
        private static readonly int[] GrammarOrder = {
            BrtBeginFmts, BrtBeginFonts, 603, 613, 626, BrtBeginCellXfs, BrtBeginStyles, BrtBeginDxfs,
            Styles.XlsbStyleExtrasCodec.BrtBeginTableStyles, Styles.XlsbStyleExtrasCodec.BrtBeginColorPalette
        };

        /// <param name="Source">The position (for a number format the id) of the source entry it stands for, or -1.</param>
        /// <param name="Record">The new record, or null to keep the source records.</param>
        private readonly record struct Entry(int Source, XlsbGeneratedRecord? Record);

        private sealed record Collection(int Begin, int End, int OriginalCount, IReadOnlyList<Entry> Entries);

        /// <summary>A collection that is written as a whole.</summary>
        /// <param name="Begin">The record that opens it.</param>
        /// <param name="End">The record that closes it.</param>
        /// <param name="Readable">Whether the source collection was read completely.</param>
        /// <param name="Write">Writes the collection with both records.</param>
        private sealed record Block(int Begin, int End, bool Readable, Action<Stream> Write);

        /// <summary>Adds differential formats behind the ones of a Styles part.</summary>
        internal static byte[] AppendDifferentialFormats(byte[] stylesheet, int existing, IReadOnlyList<XlsbGeneratedRecord> added, long maximumBytes) =>
            RewriteCollections(stylesheet, new[] { new Collection(BrtBeginDxfs, BrtEndDxfs, existing, Enumerable.Range(0, existing)
                .Select(static index => new Entry(index, null)).Concat(added.Select(static record => new Entry(-1, record))).ToArray()) }, Array.Empty<Block>(), maximumBytes);

        private static byte[] RewriteCollections(byte[] sourcePartBytes, IReadOnlyList<Collection> collections, IReadOnlyList<Block> blocks, long maximumBytes) {
            using var input = new MemoryStream(sourcePartBytes, writable: false);
            IReadOnlyList<XlsbRecord> records = XlsbRecordReader.ReadAll(input);
            var pending = new Dictionary<int, (int End, Action<Stream, IReadOnlyList<XlsbRecord>> Write)>();
            foreach (Collection collection in collections) pending.Add(collection.Begin, (collection.End, (output, source) => WriteCollection(output, collection, source)));
            foreach (Block block in blocks) pending.Add(block.Begin, (block.End, (output, source) => {
                if (source.Count != 0 && !block.Readable)
                    throw new NotSupportedException("Native XLSB rewriting cannot change a part of the style table that could only be read in part. Save as .xlsx.");
                block.Write(output);
            }));

            var types = new HashSet<int>(records.Select(static record => record.Type));
            using var output = new ExcelMemoryLimitStream(maximumBytes);
            for (int index = 0; index < records.Count; index++) {
                XlsbRecord record = records[index];
                int rank = Array.IndexOf(GrammarOrder, record.Type);
                // A collection the source doesn't have goes before the first later one, or before what follows them all.
                if (rank < 0 && index != 0) rank = GrammarOrder.Length;
                for (int missing = 0; missing < rank; missing++) {
                    if (!pending.TryGetValue(GrammarOrder[missing], out var added) || types.Contains(GrammarOrder[missing])) continue;
                    added.Write(output, Array.Empty<XlsbRecord>());
                    pending.Remove(GrammarOrder[missing]);
                }
                if (!pending.TryGetValue(record.Type, out var edit)) {
                    int last = SkipUnedited(records, index);
                    for (; index <= last; index++) XlsbRecordWriter.Write(output, records[index].Type, records[index].Data);
                    index = last;
                    continue;
                }
                int end = index + 1;
                while (end < records.Count && records[end].Type != edit.End) end++;
                if (end == records.Count) throw new InvalidDataException("The XLSB formatting collection has invalid framing.");
                edit.Write(output, records.Skip(index).Take(end - index + 1).ToArray());
                pending.Remove(record.Type);
                index = end;
            }
            return output.ToArray();
        }

        /// <summary>The last record of a collection that stays as it is.</summary>
        private static int SkipUnedited(IReadOnlyList<XlsbRecord> records, int index) {
            int end = records[index].Type switch {
                BrtBeginFmts => BrtEndFmts, BrtBeginStyles => BrtEndStyles, BrtBeginDxfs => BrtEndDxfs,
                Styles.XlsbStyleExtrasCodec.BrtBeginTableStyles => Styles.XlsbStyleExtrasCodec.BrtEndTableStyles,
                Styles.XlsbStyleExtrasCodec.BrtBeginColorPalette => Styles.XlsbStyleExtrasCodec.BrtEndColorPalette, _ => -1
            };
            if (end < 0) return index;
            for (int item = index; item < records.Count; item++) if (records[item].Type == end) return item;
            throw new InvalidDataException("The XLSB formatting collection has invalid framing.");
        }

        private static void WriteCollection(Stream output, Collection collection, IReadOnlyList<XlsbRecord> source) {
            if (source.Count == 0) {
                if (collection.OriginalCount != 0) throw new InvalidDataException("The source XLSB stylesheet is missing a required formatting collection.");
                if (collection.Entries.Count == 0) return;
            }
            Dictionary<int, List<XlsbRecord>> groups = GroupRecords(collection, source, out List<XlsbRecord> trailing);
            var kept = new HashSet<int>(collection.Entries.Where(static entry => entry.Record == null).Select(static entry => entry.Source));
            foreach (var group in groups) {
                if (!kept.Contains(group.Key) && group.Value.Any(static record => record.Type == BrtFRTBegin))
                    throw new NotSupportedException("Native XLSB rewriting cannot change a style that carries content of a newer Excel version. Save as .xlsx.");
            }
            XlsbRecordWriter.Write(output, collection.Begin, BitConverter.GetBytes(collection.Entries.Count));
            foreach (Entry entry in collection.Entries) {
                if (entry.Record != null) XlsbRecordWriter.Write(output, entry.Record.Type, entry.Record.Payload);
                else foreach (XlsbRecord record in groups[entry.Source]) XlsbRecordWriter.Write(output, record.Type, record.Data);
            }
            foreach (XlsbRecord record in trailing) XlsbRecordWriter.Write(output, record.Type, record.Data);
            XlsbRecordWriter.Write(output, collection.End, Array.Empty<byte>());
        }

        /// <summary>
        /// Splits a collection into its entries. An ACUID prefix belongs to the entry behind it, future records to the entry
        /// before them, and a differential format can be two alternate blocks.
        /// </summary>
        private static Dictionary<int, List<XlsbRecord>> GroupRecords(Collection collection, IReadOnlyList<XlsbRecord> source, out List<XlsbRecord> trailing) {
            var groups = new Dictionary<int, List<XlsbRecord>>();
            trailing = new List<XlsbRecord>();
            if (source.Count == 0) return groups;
            if (source[0].Data.Length != 4 || BitConverter.ToUInt32(source[0].Data, 0) != collection.OriginalCount)
                throw new NotSupportedException("Native XLSB rewriting cannot change a part of the style table that could only be read in part. Save as .xlsx.");
            int itemType = collection.Begin switch {
                BrtBeginFmts => BrtFmt, BrtBeginFonts => 43, 603 => 45, 613 => 46, BrtBeginStyles => BrtStyle, BrtBeginDxfs => Styles.XlsbDifferentialFormatCodec.BrtDXF, _ => 47
            };
            List<XlsbRecord>? current = null;
            bool awaitsAlternate = false;
            for (int index = 1; index < source.Count - 1; index++) {
                int first = index;
                int close = source[index].Type switch { BrtFRTBegin => BrtFRTEnd, BrtACBegin => BrtACEnd, _ => 0 };
                for (int depth = close == 0 ? 0 : 1; depth > 0;) {
                    if (++index >= source.Count - 1) throw new InvalidDataException("The XLSB formatting collection has invalid framing.");
                    if (source[index].Type == source[first].Type) depth++;
                    else if (source[index].Type == close) depth--;
                }
                XlsbRecord[] unit = source.Skip(first).Take(index - first + 1).ToArray();
                bool isItem = source[first].Type == itemType || source[first].Type == BrtACBegin && unit.Any(record => record.Type == itemType);
                if (isItem && awaitsAlternate) {
                    current!.AddRange(unit);
                    awaitsAlternate = false;
                } else if (isItem) {
                    current = trailing;
                    trailing = new List<XlsbRecord>();
                    int key = collection.Begin == BrtBeginFmts ? BitConverter.ToUInt16(source[first].Data, 0) : groups.Count;
                    current.AddRange(unit);
                    groups.Add(key, current);
                    awaitsAlternate = collection.Begin == BrtBeginDxfs && unit.Length > 1;
                } else if (source[first].Type == BrtACBegin || current == null) {
                    trailing.AddRange(unit);
                } else {
                    current.AddRange(unit);
                }
            }
            if (groups.Count != collection.OriginalCount)
                throw new NotSupportedException("Native XLSB rewriting cannot change a part of the style table that could only be read in part. Save as .xlsx.");
            return groups;
        }
    }
}

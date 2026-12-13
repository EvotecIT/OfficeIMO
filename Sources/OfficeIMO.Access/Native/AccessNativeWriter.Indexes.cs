namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        private void WriteIndex(Table table, Index index) {
            WriteIndex(table, index, table.Rows.Select((values, i) => (table.RowIds[i], values)));
        }
        private void WriteIndex(Table table, Index index, IEnumerable<(uint Id, object?[] Values)> rows,
            Action<int>? reserveMetadata = null) {
            var entries = new List<byte[]>();
            var keys = new HashSet<string>();
            foreach (var item in rows) {
                _cancellation.ThrowIfCancellationRequested();
                object?[] row = item.Values;
                bool nullKey = index.Columns.All(c => row[c] == null);
                if ((index.Flags & 8) != 0 && index.Columns.Any(c => row[c] == null)) throw new InvalidDataException("A native primary or required index cannot contain null fields.");
                if ((index.Flags & 2) != 0 && nullKey) continue;
                byte[] key = Key(table, index, row, reserveMetadata);
                reserveMetadata?.Invoke(key.Length + 4);
                if (!keys.Add(Convert.ToBase64String(key)) && (index.Flags & 1) != 0 && !nullKey) throw new InvalidDataException("Modeled rows violate a native unique index.");
                byte[] entry = new byte[key.Length + 4]; Buffer.BlockCopy(key, 0, entry, 0, key.Length);
                uint id = item.Id; entry[key.Length] = (byte)(id >> 24); entry[key.Length + 1] = (byte)(id >> 16); entry[key.Length + 2] = (byte)(id >> 8); entry[key.Length + 3] = (byte)id;
                entries.Add(entry);
            }
            index.UniqueCount = keys.Count; entries.Sort(CompareBytes);
            WriteIndexEntries(table, index, entries, reserveMetadata);
        }
        private void WriteIndexEntries(Table table, Index index, List<byte[]> entries, Action<int>? reserveMetadata = null) {
            List<List<byte[]>> groups = PackIndexEntries(entries);
            if (groups.Count == 1) { _pages[index.RootPage] = IndexPage(table.DefinitionPage, groups[0]); index.Pages.Add(index.RootPage); return; }
            List<(int Page, byte[] Last)> layer = new List<(int Page, byte[] Last)>();
            for (int g = 0; g < groups.Count; g++) { int number = Allocate(); index.Pages.Add(number); layer.Add((number, groups[g][groups[g].Count - 1])); }
            for (int g = 0; g < groups.Count; g++) _pages[layer[g].Page] = IndexPage(table.DefinitionPage, groups[g], previous: g == 0 ? 0 : layer[g - 1].Page, next: g + 1 < layer.Count ? layer[g + 1].Page : 0);
            byte level = 1;
            while (true) {
                _cancellation.ThrowIfCancellationRequested();
                List<byte[]> branches = new List<byte[]>();
                for (int i = 0; i < layer.Count - 1; i++) {
                    int length = layer[i].Last.Length + 4; reserveMetadata?.Invoke(length);
                    byte[] entry = new byte[length]; Buffer.BlockCopy(layer[i].Last, 0, entry, 0, layer[i].Last.Length);
                    BigEndian(entry, entry.Length - 4, (uint)layer[i].Page); branches.Add(entry);
                }
                if (branches.Sum(x => x.Length) <= PageSize - 480) {
                    _pages[index.RootPage] = IndexPage(table.DefinitionPage, branches, level, tail: layer[layer.Count - 1].Page); index.Pages.Add(index.RootPage); return;
                }
                List<(int Page, byte[] Last)> nextLayer = new List<(int Page, byte[] Last)>(); int position = 0;
                while (position < layer.Count) {
                    int begin = position, size = 0; List<byte[]> group = new List<byte[]>();
                    while (position < layer.Count - 1 && size + branches[position].Length <= PageSize - 480) { group.Add(branches[position]); size += branches[position].Length; position++; }
                    int tail = layer[position].Page; byte[] last = layer[position].Last; position++;
                    int page = Allocate(); index.Pages.Add(page); _pages[page] = IndexPage(table.DefinitionPage, group, level, tail: tail); nextLayer.Add((page, last));
                    if (position == begin) throw new InvalidDataException("Native index construction makes no progress.");
                }
                layer = nextLayer; level = checked((byte)(level + 1));
            }
        }
        private static List<List<byte[]>> PackIndexEntries(List<byte[]> entries) {
            List<List<byte[]>> groups = new List<List<byte[]>> { new List<byte[]>() }; int size = 0;
            foreach (byte[] entry in entries) {
                if (size + entry.Length > PageSize - 480) { groups.Add(new List<byte[]>()); size = 0; }
                groups[groups.Count - 1].Add(entry); size += entry.Length;
            }
            return groups;
        }
        private static byte[] IndexPage(int owner, List<byte[]> entries, byte level = 0, int previous = 0, int next = 0, int tail = 0) {
            byte[] page = new byte[PageSize]; page[0] = level == 0 ? (byte)4 : (byte)3; page[1] = 1; U32(page, 4, (uint)owner);
            U32(page, 12, (uint)previous); U32(page, 16, (uint)next); U32(page, 20, (uint)tail); page[26] = level;
            int end = 480;
            foreach (byte[] entry in entries) { Buffer.BlockCopy(entry, 0, page, end, entry.Length); end += entry.Length; int bit = end - 480; page[27 + bit / 8] |= (byte)(1 << (bit % 8)); }
            U16(page, 2, (ushort)(PageSize - end)); return page;
        }
        internal static int CompareBytes(byte[] a, byte[] b) {
            for (int i = 0; i < Math.Min(a.Length, b.Length); i++) { int result = a[i].CompareTo(b[i]); if (result != 0) return result; } return a.Length.CompareTo(b.Length);
        }
    }
}

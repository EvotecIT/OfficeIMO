namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        private void WriteMaps(Table table) {
            List<byte[]> maps = new List<byte[]> { UsageMap(table.DataPages), UsageMap(table.DataPages.Where(p => _pages[p][2] != 0 || _pages[p][3] != 0)) };
            foreach (Index index in PhysicalIndexes(table)) maps.Add(UsageMap(index.Pages));
            foreach (Column column in table.Columns.Where(c => c.Type == 11 || c.Type == 12)) { maps.Add(UsageMap(column.LongPages)); maps.Add(UsageMap(Array.Empty<int>())); }
            List<byte[]> rows = new List<byte[]>(); int number = table.MapPage, size = 14;
            foreach (byte[] map in maps) {
                if (size + map.Length + 2 > PageSize || rows.Count == 255) {
                    _pages[number] = DataPage(0, rows); number = Allocate(); rows.Clear(); size = 14;
                }
                table.MapPointers.Add((uint)((number << 8) | rows.Count)); rows.Add(map); size += map.Length + 2;
            }
            _pages[number] = DataPage(0, rows);
        }
        private byte[] UsageMap(IEnumerable<int> ownedPages) {
            int[] owned = ownedPages.ToArray(); int maximum = owned.Length == 0 ? 0 : owned.Max();
            if (maximum < 512) {
                byte[] map = new byte[69]; foreach (int page in owned) map[5 + page / 8] |= (byte)(1 << (page % 8)); return map;
            }
            byte[] references = new byte[69]; references[0] = 1;
            foreach (IGrouping<int, int> group in owned.GroupBy(p => p / 32736)) {
                int number = Allocate(); byte[] page = _pages[number]; page[0] = 5; page[1] = 1;
                foreach (int bit in group.Select(p => p % 32736)) page[4 + bit / 8] |= (byte)(1 << (bit % 8));
                U32(references, 1 + group.Key * 4, (uint)number);
            }
            return references;
        }
        // Each bitmap describes 32,736 pages, including one bitmap page per active row.
        internal static int GlobalMapGroups(int pages, int activeRows) {
            int capacity = 32736 - activeRows;
            int groups = checked((pages + capacity - 1) / capacity);
            if (groups > 16) throw new InvalidDataException("Native allocation maps exceed the qualified output capacity.");
            return groups;
        }

        private void WriteGlobalMap() {
            // Only row zero advertises space beyond EOF. Mirroring it into row one lets Access
            // reclaim live pages on the second save after native growth.
            if (_pages.Count < 512) {
                byte[] free = UsageMap(Enumerable.Range(0, _pages.Count));
                for (int i = 5; i < free.Length; i++) free[i] = (byte)~free[i];
                _pages[1] = DataPage(1, new[] { free, new byte[69] }); return;
            }
            int mapCount = GlobalMapGroups(_pages.Count, 1);
            int[] numbers = new int[mapCount]; for (int i = 0; i < mapCount; i++) numbers[i] = Allocate();
            byte[] references = new byte[69]; references[0] = 1;
            for (int i = 0; i < mapCount; i++) {
                byte[] page = _pages[numbers[i]]; page[0] = 5; page[1] = 1;
                for (int p = Math.Max(_pages.Count, i * 32736); p < (i + 1) * 32736; p++) { int bit = p % 32736; page[4 + bit / 8] |= (byte)(1 << (bit % 8)); }
                U32(references, 1 + i * 4, (uint)numbers[i]);
            }
            _pages[1] = DataPage(1, new[] { references, new byte[69] });
        }
    }
}

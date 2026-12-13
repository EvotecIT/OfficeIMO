namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        private static readonly string[] ApplicationGroups = { "Forms", "Reports", "Scripts", "Modules", "SysRel", "DataAccessPages" };

        private static IEnumerable<(int Id, int Sid, bool Inherited)> ApplicationGrants(int storage, int firstGroup) {
            yield return (storage, 0x103, false);
            yield return (storage, 0x102, false);
            for (int i = 0; i < ApplicationGroups.Length; i++)
                foreach (int sid in new[] { 0x102, 0x103, 0x402 }) yield return (firstGroup + i, sid, true);
        }

        internal void AddApplicationStorage(AccessNativeDatabase database) {
            var objects = database.Definition(2, "MSysObjects", _cancellation);
            var permissions = database.Definition(3, "MSysACEs", _cancellation);
            // Relationships and query definitions already occupy the low end of the negative ID range.
            int last = database.Document.Catalog.Where(e => e.NativeId < 0).Select(e => e.NativeId).DefaultIfEmpty().Max();
            int first = last == 0 ? int.MinValue : last + 1;
            if (first > -2 - ApplicationGroups.Length)
                throw new NotSupportedException("The catalog has exhausted the application identifier range.");
            int storage = Allocate();
            byte[] mask = SidMask(_pages[0], out double timestamp);
            byte[] Principal(int sid) => new[] { (byte)(mask[0] ^ (byte)sid), (byte)(mask[1] ^ (byte)(sid >> 8)) };
            CreateApplicationStorage(storage, DateTime.FromOADate(timestamp));
            WriteTable(_tables.Single());

            var records = new List<object?[]>();
            void Add(int id, int parent, string name, short type, int flags = 0) =>
                records.Add(CatalogValues(objects, new Dictionary<string, object?> {
                    ["Id"] = id, ["Name"] = name, ["ParentId"] = parent, ["Type"] = type,
                    ["Flags"] = flags, ["Owner"] = Principal(0x103), ["DateCreate"] = timestamp, ["DateUpdate"] = timestamp
                }));
            Add(storage, 0x0f000001, "MSysAccessStorage", 1, 10);
            Add(first, 0x0f000002, "SummaryInfo", -32757);
            Add(first + 1, 0x0f000002, "UserDefined", -32757);
            for (int i = 0; i < ApplicationGroups.Length; i++) Add(first + 2 + i, 0x0f000000, ApplicationGroups[i], 3);
            var grants = ApplicationGrants(storage, first + 2).Select(g =>
                CatalogValues(permissions, new Dictionary<string, object?> {
                    ["ObjectId"] = g.Id, ["SID"] = Principal(g.Sid), ["FInheritable"] = g.Inherited, ["ACM"] = 1048575
                })).ToList();
            MutateApplicationRows(database, objects, records, new HashSet<uint>());
            MutateApplicationRows(database, permissions, grants, new HashSet<uint>(), rowLimit: (long)database.MaxCatalogObjects * 16);
        }

        internal static byte[] EmptyApplicationProperties() {
            var properties = new byte[13];
            properties[4] = 2;
            properties[5] = 105;
            properties[9] = 4;
            return properties;
        }

        internal static byte[] EmptyDatabaseDirectory() =>
            AccessNativeDatabase.WriteObjectDirectory(new Dictionary<string, int> { ["MSysDb"] = 0 });

        private void CreateApplicationStorage(int definition, DateTime created) {
            var properties = EmptyApplicationProperties();
            var directory = EmptyDatabaseDirectory();
            var rows = new List<object?[]>();
            void Add(string name, int parent, byte[]? value = null) =>
                rows.Add(new object?[] { rows.Count + 1, name, parent, value == null ? 1 : 2, created.ToOADate(), created.ToOADate(), value });
            Add("MSysAccessStorage_ROOT", 1);
            Add("MSysAccessStorage_SCRATCH", 2);
            Add("PropData", 1, properties);
            foreach (string group in new[] { "Forms", "Reports", "Modules", "Scripts", "VBA", "Cmdbars", "DataAccessPages", "Databases" })
                Add(group, 1);
            int databases = rows.Count;
            Add("0", databases);
            Add("Blob", rows.Count, Array.Empty<byte>());
            Add("CustomGroups", 1);
            Add("ImExSpecs", 1);
            Add("\u0003DirData", databases, directory);
            var table = new Table(definition, "MSysAccessStorage", new[] {
                new Column("Id", 4, 4, true) { AutoNumber = true }, new Column("Name", 10, 256, true),
                new Column("ParentId", 4, 4, true), new Column("Type", 4, 4, true),
                new Column("DateCreate", 8, 8, true), new Column("DateUpdate", 8, 8, true), new Column("Lv", 11, 0, true)
            }, rows.ToArray()) { AutoNumberLast = rows.Count };
            AddSystem(table, new[] { new Index("Id", new[] { 0 }, 137, 1),
                new Index("ParentIdId", new[] { 2, 0 }, 129), new Index("ParentIdName", new[] { 2, 1 }, 129) });
        }
    }
}

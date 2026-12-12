namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        private static readonly string[] ApplicationGroups = { "Forms", "Reports", "Scripts", "Modules", "SysRel", "DataAccessPages" };

        private void CreateApplicationStorage(int definition, DateTime created) {
            var properties = new byte[13];
            properties[4] = 2;
            properties[5] = 105;
            properties[9] = 4;
            var directory = AccessNativeDatabase.WriteObjectDirectory(new Dictionary<string, int> { ["MSysDb"] = 0 });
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

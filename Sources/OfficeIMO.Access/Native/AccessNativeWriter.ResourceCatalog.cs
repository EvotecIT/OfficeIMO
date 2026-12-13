namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        private sealed class ResourceCatalog {
            internal ResourceCatalog(int type, int parent, int flat, string flatName) {
                Type = type;
                Parent = parent;
                Flat = flat;
                FlatName = flatName;
            }
            internal int Type { get; }
            internal int Parent { get; }
            internal int Flat { get; }
            internal string FlatName { get; }

            internal IEnumerable<(int Id, string Name, int Flags)> Entries() {
                yield return (Type, "MSysComplexType_Attachment", int.MinValue | 0x30000);
                yield return (Parent, "MSysResources", 0x4000a);
                yield return (Flat, FlatName, int.MinValue | 0xa0000);
            }
        }

        private ResourceCatalog CreateResourceCatalog(DateTime createdAt) {
            // Database-local identifiers stay stable for a fixed creation timestamp and page layout.
            string Identifier(int page) => new Guid(page, 0, 0, BitConverter.GetBytes(createdAt.Ticks)).ToString("N").ToUpperInvariant();
            int type = Allocate(), parent = Allocate(), flat = Allocate();
            var catalog = new ResourceCatalog(type, parent, flat, "f_" + Identifier(flat) + "_Data");
            Column Attribute(string name, byte code, int size = 0) =>
                new Column(name, code, size, code is 10 or 11 or 12) { ExtraFlags = 16 };
            var empty = Array.Empty<object?[]>();
            AddSystem(new Table(type, "MSysComplexType_Attachment", new[] {
                Attribute("FileURL", 12), Attribute("FileName", 10, 510), Attribute("FileType", 10, 510),
                Attribute("FileData", 11), Attribute("FileTimeStamp", 8, 8), Attribute("FileFlags", 4, 4)
            }, empty), Array.Empty<Index>());
            AddSystem(new Table(parent, "MSysResources", new[] {
                new Column("Id", 4, 4, true) { AutoNumber = true },
                new Column("Name", 10, 510, true), new Column("Type", 10, 510, true),
                new Column("Extension", 10, 510, true), new Column("Data", 18, 4) { AutoNumber = true, ComplexId = 1 }
            }, empty), new[] {
                new Index("Id", new[] { 0 }, 137, 1), new Index("Data_" + Identifier(parent), new[] { 4 }, 137)
            });
            AddSystem(new Table(flat, catalog.FlatName, new[] {
                Attribute("FileData", 11), Attribute("FileFlags", 4, 4), Attribute("FileName", 10, 510),
                Attribute("FileTimeStamp", 8, 8), Attribute("FileType", 10, 510), Attribute("FileURL", 12),
                new Column("MSysResources_Data", 4, 4, true) { AutoNumber = true, ExtraFlags = 4 },
                new Column("_Data", 4, 4, true) { ExtraFlags = 8 }
            }, empty), new[] {
                new Index("MSysComplexPKIndex", new[] { 6 }, 137, 1), new Index("_Data", new[] { 7 }, 136),
                new Index("IdxFKPrimaryScalar", new[] { 7, 2 }, 137)
            });
            return catalog;
        }
    }
}

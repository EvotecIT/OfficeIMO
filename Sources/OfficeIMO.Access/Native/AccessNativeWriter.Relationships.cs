namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        internal void ChangeRelationship(AccessNativeDatabase database, AccessRelationship relation, bool remove) {
            ValidateName(relation.Name);
            var document = database.Document;
            var parent = database.Definition(relation.Parent.Table.NativeDefinitionPage!.Value, relation.Parent.Table.Name, _cancellation);
            var child = database.Definition(relation.Child.Table.NativeDefinitionPage!.Value, relation.Child.Table.Name, _cancellation);
            var links = database.Definition(5, "MSysRelationships", _cancellation);
            AccessNativeColumn parentKey = parent.Columns.Single(c => c.Name == relation.Parent.Name);
            AccessNativeColumn childKey = child.Columns.Single(c => c.Name == relation.Child.Name);
            bool SingleKey(AccessNativeIndex i, AccessNativeColumn column) =>
                i.Columns.Length == 1 && i.Columns[0] == column && !i.Descending[0];
            var unique = parent.Indexes.FirstOrDefault(i => i.Type <= 1 && (i.Flags & 1) != 0 && SingleKey(i, parentKey));
            if (unique == null)
                throw new NotSupportedException("An enforced relationship requires a unique ascending parent index.");
            if (remove) {
                var foreign = child.Indexes.SingleOrDefault(i => i.Type == 2 && i.Name == relation.Name &&
                    i.RelatedTable == parent.DefinitionPage && SingleKey(i, childKey));
                var referenced = parent.Indexes.SingleOrDefault(i => i.Type == 2 && i.RelatedTable == child.DefinitionPage &&
                    SingleKey(i, parentKey) && i.Number == foreign?.RelatedIndex && i.RelatedIndex == foreign?.Number);
                unique = parent.Indexes.SingleOrDefault(i => i.Type <= 1 && (i.Flags & 1) != 0 &&
                    i.RootPage == referenced?.RootPage && SingleKey(i, parentKey));
                if (foreign == null || referenced == null || unique == null)
                    throw new NotSupportedException("The native relationship has unqualified index links.");
                EditIndexDirectory(parent, null, referenced, unique);
                EditIndexDirectory(child, null, foreign);
                MutateApplicationRows(database, links, Array.Empty<object?[]>(), MatchingRows(links, "szRelationship", relation.Name, 1));
                int id = document.Catalog.Single(e => e.Name == relation.Name && e.NativeType == 8).NativeId;
                ChangeCatalogEntry(database, id, null);
                return;
            }

            if (child.Indexes.Any(i => StringComparer.OrdinalIgnoreCase.Equals(i.Name, relation.Name)))
                throw new ArgumentException("The relationship name conflicts with a child index.");
            string name = Enumerable.Range(0, 33).Select(i => ".r" + i.ToString(System.Globalization.CultureInfo.InvariantCulture))
                .First(n => !parent.Indexes.Any(i => StringComparer.OrdinalIgnoreCase.Equals(i.Name, n)));
            var parentLink = new Index(name, new[] { parentKey.Number }, unique.Flags, 2) {
                RootPage = unique.RootPage, RelatedType = 1, RelatedTable = child.DefinitionPage, RelatedIndex = child.Indexes.Count
            };
            var childLink = new Index(relation.Name, new[] { childKey.Number }, 128, 2) {
                RootPage = Allocate(), RelatedType = 2, RelatedTable = parent.DefinitionPage, RelatedIndex = parent.Indexes.Count
            };
            parentLink.Cascade = childLink.Cascade = relation.Cascade;
            EditIndexDirectory(parent, parentLink, null, unique);
            EditIndexDirectory(child, childLink, null);
            var row = CatalogValues(links, new Dictionary<string, object?> {
                ["szRelationship"] = relation.Name, ["grbit"] = relation.NativeFlags, ["ccolumn"] = 1, ["icolumn"] = 0,
                ["szObject"] = child.Name, ["szColumn"] = childKey.Name,
                ["szReferencedObject"] = parent.Name, ["szReferencedColumn"] = parentKey.Name
            });
            MutateApplicationRows(database, links, new[] { row }, new HashSet<uint>());
            var ids = new HashSet<int>(document.Catalog.Select(e => e.NativeId));
            int next = int.MinValue;
            while (ids.Contains(next)) next++;
            AddCatalogEntries(database, new List<(int, string, byte[]?)> { (next, relation.Name, null) }, relationship: true);
        }
    }
}

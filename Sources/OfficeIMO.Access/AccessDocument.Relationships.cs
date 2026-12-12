namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        internal void ChangeNativeRelationship(AccessRelationship relation, bool remove) {
            EnsureMutationAllowed();
            AccessTable parent = relation.Parent.Table, child = relation.Child.Table;
            if (parent.IsSystem || child.IsSystem || parent.IsLinked || child.IsLinked ||
                !Tables.Items.Contains(parent) || !Tables.Items.Contains(child) ||
                parent == child || parent.NativeDefinitionPage == null || child.NativeDefinitionPage == null ||
                relation.Fields.Count != 1 || !relation.HasSupportedFlags ||
                relation.Parent.DataType is not (AccessDataType.Int32 or AccessDataType.AutoNumber) ||
                relation.Child.DataType != AccessDataType.Int32)
                throw new NotSupportedException("Editing requires separate, persisted tables and a single enforced Int32 relationship.");
            if (!remove && Relationships.Any(r => StringComparer.OrdinalIgnoreCase.Equals(r.Name, relation.Name)))
                throw new ArgumentException("A relationship with this name already exists.", nameof(relation));
            RequireKnownReferences();

            var previousRelations = Relationships.Items.ToArray();
            var previousCatalog = Catalog.Items.ToArray();
            var previousDependencies = Dependencies;
            var parentIndexes = parent.Indexes.Items.ToArray();
            var childIndexes = child.Indexes.Items.ToArray();
            void RestoreIndexes(AccessTable table, AccessIndex[] original) {
                foreach (var i in table.Indexes) i.Attached = false;
                table.Indexes.Items.Clear();
                foreach (var i in original) { i.Attached = true; table.Indexes.Items.Add(i); }
            }

            EditCatalog(relation.Id, remove ? "relationship.remove" : "relationship.add",
                (writer, source) => writer.ChangeRelationship(source, relation, remove),
                candidate => {
                    if (remove) {
                        if (candidate.Relationships.Any(r => r.Name == relation.Name))
                            throw new InvalidDataException("A removed relationship remains in the catalog.");
                    } else {
                        var stored = candidate.Relationships[relation.Name];
                        if (stored.Parent.Table.Name != parent.Name || stored.Child.Table.Name != child.Name ||
                            stored.Parent.Name != relation.Parent.Name || stored.Child.Name != relation.Child.Name || stored.NativeFlags != relation.NativeFlags)
                            throw new InvalidDataException("The stored relationship differs from the requested fields.");
                        ValidateRelationship(stored, default);
                    }

                    AccessIndex[] newParent = MatchIndexes(parent, candidate.Tables[parent.Name]);
                    AccessIndex[] newChild = MatchIndexes(child, candidate.Tables[child.Name]);
                    if (remove) {
                        Relationships.Items.Remove(relation);
                        relation.Attached = false;
                        Catalog.Items.RemoveAll(e => e.NativeType == 8 && e.Name == relation.Name);
                        Dependencies = Array.AsReadOnly(Dependencies.Where(d => d.SourceObjectId != relation.Id).ToArray());
                    } else {
                        var entry = candidate.Catalog.Single(e => e.NativeType == 8 && e.Name == relation.Name);
                        Catalog.Items.Add(CopyCatalogEntry(entry));
                        Relationships.Items.Add(relation);
                        Dependencies = Array.AsReadOnly(Dependencies.Concat(new[] {
                            new AccessDependency(relation.Id, "relationship-parent", relation.Parent.Name, relation.Parent.Id),
                            new AccessDependency(relation.Id, "relationship-child", relation.Child.Name, relation.Child.Id)
                        }).ToArray());
                    }
                    RestoreIndexes(parent, newParent);
                    RestoreIndexes(child, newChild);
                },
                () => {
                    Relationships.Items.Clear();
                    Relationships.Items.AddRange(previousRelations);
                    relation.Attached = remove;
                    Catalog.Items.Clear();
                    Catalog.Items.AddRange(previousCatalog);
                    Dependencies = previousDependencies;
                    RestoreIndexes(parent, parentIndexes);
                    RestoreIndexes(child, childIndexes);
                });
        }

        private static AccessIndex[] MatchIndexes(AccessTable table, AccessTable candidate) =>
            candidate.Indexes.Select(i => table.Indexes.FirstOrDefault(e => e.Name == i.Name) ??
                new AccessIndex(table, i.Name, i.Columns.Select(c => table.Columns[c.Name]).ToArray(),
                    i.IsPrimaryKey, i.IsUnique, i.IsForeignKey, i.Descending.ToArray())).ToArray();
    }
}

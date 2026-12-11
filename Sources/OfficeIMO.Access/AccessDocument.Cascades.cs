namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        // Work from the original records. Never retain derived edits after a failed commit.
        private Dictionary<AccessTable, Dictionary<int, AccessRowEdit>> PlanCascades(AccessNativeDatabase source, CancellationToken token) {
            if (!_pendingRows.Values.Any(batch => batch.Values.Any(edit => edit.Cascade))) return _pendingRows;
            var plan = _pendingRows.ToDictionary(item => item.Key, item => new Dictionary<int, AccessRowEdit>(item.Value));
            long derived = 0;
            foreach (var relation in Relationships) {
                token.ThrowIfCancellationRequested();
                AccessTable parent = relation.Parent.Table, child = relation.Child.Table;
                if (!relation.IsEnforced || !_pendingRows.TryGetValue(parent, out var changes)) continue;
                bool Applies(AccessRowEdit edit) => edit.Cascade && (edit.NewKey.HasValue ? relation.CascadeUpdates : relation.CascadeDeletes);
                if (!changes.Values.Any(Applies)) continue;
                if (!relation.HasSupportedFlags || relation.Fields.Count != 1 || parent == child ||
                    relation.Child.DataType != AccessDataType.Int32 || parent.IsLinked || child.IsLinked || parent.IsSystem || child.IsSystem)
                    throw new NotSupportedException("Cascading edits require a direct local Int32 relationship.");
                var nativeParent = ResolveNativeReadTable(parent, token)!;
                var nativeChild = ResolveNativeReadTable(child, token)!;
                int parentKey = AccessNativeWriter.ValidateUserTable(source, nativeParent);
                int childKey = AccessNativeWriter.ValidateUserTable(source, nativeChild);
                int foreignKey = child.Columns.Items.IndexOf(relation.Child);
                if (parent.Columns[parentKey] != relation.Parent || childKey == foreignKey)
                    throw new NotSupportedException("Cascades require a primary parent key and a separate child reference.");
                var link = nativeChild.Indexes.SingleOrDefault(index => index.Type == 2 && index.Name == relation.Name &&
                    index.RelatedTable == nativeParent.DefinitionPage && index.Columns.Length == 1 &&
                    index.Columns[0] == nativeChild.Columns[foreignKey]);
                var back = nativeParent.Indexes.SingleOrDefault(index => index.Type == 2 &&
                    index.Number == link?.RelatedIndex && index.RelatedTable == nativeChild.DefinitionPage &&
                    index.RelatedIndex == link.Number && index.Columns.Length == 1 && index.Columns[0] == nativeParent.Columns[parentKey]);
                if (link == null || back == null || link.CascadeUpdates != relation.CascadeUpdates ||
                    link.CascadeDeletes != relation.CascadeDeletes || back.CascadeUpdates != link.CascadeUpdates ||
                    back.CascadeDeletes != link.CascadeDeletes)
                    throw new InvalidDataException("The Access relationship and its native cascade links disagree.");

                using var rows = new AccessNativeRowCursor(nativeChild, token);
                while (rows.Read(token)) {
                    if (rows.GetValue(foreignKey, token) is not int key || !changes.TryGetValue(key, out var edit) || !Applies(edit))
                        continue;
                    if (rows.GetValue(childKey, token) is not int id)
                        throw new InvalidDataException("A cascading row has no primary key.");
                    if (!plan.TryGetValue(child, out var children))
                        plan.Add(child, children = new Dictionary<int, AccessRowEdit>());
                    if (children.TryGetValue(id, out var prior)) {
                        if (prior.Kind == AccessRowEdit.Operation.Delete && edit.NewKey == null) continue;
                        throw new InvalidOperationException("The same child row is targeted by conflicting edits.");
                    }
                    if (++derived > source.MaxRows || children.Count >= source.MaxRows)
                        throw new InvalidDataException("Cascading row edits exceed MaxRows.");
                    children.Add(id, edit.NewKey is int newKey
                        ? AccessRowEdit.Update(id, new AccessRowValues { [relation.Child.Name] = newKey })
                        : AccessRowEdit.Delete(id));
                }
            }
            return plan;
        }
    }
}

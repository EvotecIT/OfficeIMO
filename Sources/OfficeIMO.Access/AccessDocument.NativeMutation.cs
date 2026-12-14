using OfficeIMO.Core.Internal;

namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        private NativeMutation? _mutation;
        private string? _savedSourceIdentity;
        private readonly List<NativeMutation> _undoSnapshots = new List<NativeMutation>();
        private sealed class NativeMutation {
            internal AccessNativeWriter Plan = null!;
            internal byte[]? ProjectBytes;
            internal string Sha256 = null!;
            internal AccessNativeDatabase ReadProjection = null!;
        }

        // A live table holds a page identity, never an old document-sized snapshot.
        internal AccessNativeTable? ResolveNativeReadTable(AccessTable table, CancellationToken cancellation = default) {
            if (table.NativeDefinitionPage is not int page) return null;
            return (_mutation?.ReadProjection ?? NativeDatabase!).Definition(page, table.Name, cancellation);
        }

        private void CheckRecoveryBudget(long maximumBytes, long candidateBytes = 0) {
            long recovery = (NativeDatabase ?? throw new NotSupportedException("Native application mutation requires a decoded source.")).Snapshot().Length;
            foreach (NativeMutation state in _undoSnapshots.Concat(_mutation != null ? new[] { _mutation } : Array.Empty<NativeMutation>()))
                recovery = checked(recovery + state.Plan.Length * 2 + (state.ProjectBytes?.Length ?? 0));
            if (checked(recovery + candidateBytes) > maximumBytes) throw new OfficeLimitExceededException(OfficeLimitOwners.Access, nameof(AccessLoadOptions.MaxRecoveryBytes), maximumBytes, checked(recovery + candidateBytes), "Native Access recovery snapshots exceed MaxRecoveryBytes.");
        }

        internal void AddNativeColumn(AccessColumn field) {
            EnsureMutationAllowed();
            var table = field.Table;
            if (table.Columns.Any(c => StringComparer.OrdinalIgnoreCase.Equals(c.Name, field.Name)))
                throw new ArgumentException("A column with this name already exists.", nameof(field));
            ValidateEditableTable(table, updateOnly: true);
            if (Queries.Any(q => q.NativeRecords.Any(r => r.Attribute == 5 && r.Expression != null) &&
                    (q.NativeFlags != 0x80 || AccessNativeWriter.RequireCanonicalUnion(this, q).Sources.Contains(table))) ||
                Dependencies.Any(reference => reference.TargetObjectId == table.Id && reference.Kind == "query-table"))
                throw new NotSupportedException("A dependent saved query may change shape when this column is added.");
            EditTableDefinition(table, field.Id, "column.add",
                (writer, native) => writer.AddColumn(native, field),
                result => result.Columns.Count == table.Columns.Count + 1 &&
                    result.Columns[field.Name].DataType == field.DataType && result.Columns[field.Name].MaxLength == field.MaxLength,
                result => {
                    field.HasGeneralLegacySort = result.Columns[field.Name].HasGeneralLegacySort;
                    table.Columns.Items.Add(field);
                },
                () => { table.Columns.Items.Remove(field); field.Attached = false; });
        }

        internal void ChangeNativeIndex(AccessIndex index, bool remove) {
            EnsureMutationAllowed();
            var table = index.Table;
            if (index.IsPrimaryKey && _pendingRows.ContainsKey(table))
                throw new InvalidOperationException("Commit pending row edits before changing their primary key.");
            var items = table.Indexes.Items;
            int position = remove ? items.IndexOf(index) : items.Count;
            if (!remove && items.Any(i => StringComparer.OrdinalIgnoreCase.Equals(i.Name, index.Name)))
                throw new ArgumentException("An index with this name already exists.", nameof(index));
            // The native directory also rejects a shared physical tree.
            if (remove && index.IsForeignKey)
                throw new NotSupportedException("Remove the dependent relationship before dropping its index.");
            void SetPresent(bool present) {
                if (present) items.Insert(position, index);
                else items.RemoveAt(position);
                index.Attached = present;
            }
            EditTableDefinition(table, index.Id, remove ? "index.remove" : "index.add",
                (writer, native) => writer.ChangeIndex(native, index, remove),
                result => result.Indexes.Count == items.Count + (remove ? -1 : 1) &&
                    (remove ? result.Indexes.All(i => i.Name != index.Name)
                        : result.Indexes[index.Name].IsPrimaryKey == index.IsPrimaryKey &&
                          result.Indexes[index.Name].IsUnique == index.IsUnique &&
                          result.Indexes[index.Name].Columns.Select(c => c.Name).SequenceEqual(index.Columns.Select(c => c.Name))),
                _ => SetPresent(!remove), () => SetPresent(remove));
        }

        private void EditTableDefinition(AccessTable table, Guid id, string operation,
            Action<AccessNativeWriter, AccessNativeTable> edit, Func<AccessTable, bool> validate, Action<AccessTable> apply, Action undo) {
            AccessNativeDatabase source = _mutation?.ReadProjection ?? NativeDatabase!;
            if (Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12) || table.IsLinked || table.IsSystem ||
                source.SelectedTables != null || !source.DecodeApplicationObjects)
                throw new NotSupportedException("Schema changes require a fully loaded local Jet 4 or ACE 12 table.");
            long maximumBytes = new AccessSaveOptions().MaxOutputBytes;
            CheckRecoveryBudget(maximumBytes);
            using var allowance = source.PreserveMutationMetadataAllowance();
            AccessNativeWriter writer = AccessNativeWriter.StartTableEdit(source, maximumBytes, default);
            edit(writer, ResolveNativeReadTable(table)!);
            CheckRecoveryBudget(maximumBytes, checked(2 * writer.Length + (_mutation?.ProjectBytes?.Length ?? 0)));
            using var candidate = OpenCandidate(writer, maximumBytes, default);
            AccessTable result = candidate.Tables[table.Name];
            if (result.RowCount != table.RowCount || !validate(result))
                throw new InvalidDataException("The changed table did not retain the requested schema and row count.");

            InstallSchema(candidate, writer, id, operation, () => apply(result), undo);
        }

        private void EditCatalog(Guid id, string operation, Action<AccessNativeWriter, AccessNativeDatabase> edit,
            Action<AccessDocument> apply, Action undo) {
            var source = RequireCatalogEdit();
            long maximumBytes = new AccessSaveOptions().MaxOutputBytes;
            CheckRecoveryBudget(maximumBytes);
            using var allowance = source.PreserveMutationMetadataAllowance();
            AccessNativeWriter.RequireTableCatalog(this, source, default);
            var writer = AccessNativeWriter.StartTableEdit(source, maximumBytes, default);
            edit(writer, source);
            CheckRecoveryBudget(maximumBytes, checked(2 * writer.Length + (_mutation?.ProjectBytes?.Length ?? 0)));
            using var candidate = OpenCandidate(writer, maximumBytes, default);
            AccessNativeWriter.RequireTableCatalog(candidate, candidate.NativeDatabase!, default);
            InstallSchema(candidate, writer, id, operation, () => apply(candidate), undo);
        }

        private void InstallSchema(AccessDocument candidate, AccessNativeWriter writer, Guid id, string operation,
            Action apply, Action undo) {
            NativeMutation? previous = _mutation;
            apply();
            NativeMutation next;
            try { next = BindCandidate(candidate, writer, previous?.ProjectBytes); }
            catch { undo(); throw; }
            _mutation = next;
            if (HasActiveUpdate && previous != null) _undoSnapshots.Add(previous);
            Changed(() => {
                _mutation = previous;
                if (previous != null) _undoSnapshots.Remove(previous);
                undo();
                next.ReadProjection.Dispose();
            }, id, operation);
        }

        private AccessDocument OpenCandidate(AccessNativeWriter plan, long maximumBytes, CancellationToken cancellationToken) {
            AccessNativeDatabase native = NativeDatabase!;
            using var output = new OfficeBoundedContentStream(maximumBytes);
            plan.Write(output, cancellationToken);
            return FromBytes(output.ToArray(), new AccessLoadOptions {
                MaxInputBytes = maximumBytes, MaxPages = checked((int)(maximumBytes / 4096)),
                MaxCatalogObjects = native.MaxCatalogObjects, MaxMetadataBytes = native.MaxMetadataBytes,
                MaxValueBytes = native.MaxValueBytes, MaxRows = native.MaxRows, MaxChainLength = native.MaxChainLength,
                TableNames = native.SelectedTables?.ToArray(), DecodeApplicationObjects = native.DecodeApplicationObjects
            }, cancellationToken);
        }

        private NativeMutation BindCandidate(AccessDocument candidate, AccessNativeWriter plan, byte[]? projectBytes) {
            AccessNativeDatabase projection = candidate.NativeDatabase!;
            projection.BindReadProjection(this);
            candidate.NativeDatabase = null;
            return new NativeMutation { Plan = plan, ProjectBytes = projectBytes, Sha256 = candidate.Inspection!.Sha256, ReadProjection = projection };
        }
    }
}

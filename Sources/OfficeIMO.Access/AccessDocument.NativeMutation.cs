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

        internal AccessNativeTable? ResolveNativeReadTable(AccessNativeTable? original, CancellationToken cancellation = default) {
            if (original == null || _mutation == null) return original;
            return _mutation.ReadProjection.Definition(original.DefinitionPage, original.Name, cancellation);
        }

        private void CheckRecoveryBudget(long maximumBytes) {
            long recovery = (NativeDatabase ?? throw new NotSupportedException("Native application mutation requires a decoded source.")).Snapshot().Length;
            foreach (NativeMutation state in _undoSnapshots.Concat(_mutation != null ? new[] { _mutation } : Array.Empty<NativeMutation>()))
                recovery = checked(recovery + state.Plan.Length * 2 + (state.ProjectBytes?.Length ?? 0));
            if (recovery > maximumBytes) throw new InvalidDataException("Native Access recovery snapshots exceed MaximumRecoveryBytes.");
        }

        internal void AddNativeColumn(AccessColumn field) {
            EnsureMutationAllowed();
            AccessTable table = field.Table;
            AccessNativeDatabase source = _mutation?.ReadProjection ?? NativeDatabase!;
            if (Profile is not (AccessFormatProfile.Jet4 or AccessFormatProfile.Ace12) || table.IsLinked || table.IsSystem ||
                source.SelectedTables != null || !source.DecodeApplicationObjects)
                throw new NotSupportedException("Adding columns requires a fully loaded local Jet 4 or ACE 12 table.");
            if (table.Columns.Any(c => StringComparer.OrdinalIgnoreCase.Equals(c.Name, field.Name)))
                throw new ArgumentException("A column with this name already exists.", nameof(field));
            ValidateEditableTable(table, updateOnly: true);
            if (Dependencies.Any(reference => reference.TargetObjectId == table.Id && reference.Kind == "query-table"))
                throw new NotSupportedException("A dependent saved query may change shape when this column is added.");
            long maximumBytes = new AccessSaveOptions().MaxOutputBytes;
            CheckRecoveryBudget(maximumBytes);
            using var allowance = source.PreserveMutationMetadataAllowance();
            AccessNativeWriter writer = AccessNativeWriter.StartRowEdits(source, maximumBytes, default);
            writer.AddColumn(ResolveNativeReadTable(table.NativeTable)!, field);
            using var candidate = OpenCandidate(writer, maximumBytes, default);
            AccessTable result = candidate.Tables[table.Name];
            if (result.RowCount != table.RowCount || result.Columns.Count != table.Columns.Count + 1 ||
                result.Columns[field.Name].DataType != field.DataType || result.Columns[field.Name].MaxLength != field.MaxLength)
                throw new InvalidDataException("The enlarged table did not retain the requested schema and row count.");

            NativeMutation? previous = _mutation;
            table.Columns.Items.Add(field);
            NativeMutation next = BindCandidate(candidate, writer, previous?.ProjectBytes);
            _mutation = next;
            if (previous != null) {
                if (HasActiveUpdate) _undoSnapshots.Add(previous);
                else previous.ReadProjection.Dispose();
            }
            Changed(() => {
                _mutation = previous;
                if (previous != null) _undoSnapshots.Remove(previous);
                table.Columns.Items.Remove(field);
                field.Attached = false;
                next.ReadProjection.Dispose();
            }, field.Id, "column.add");
        }

        private AccessDocument OpenCandidate(AccessNativeWriter plan, long maximumBytes, CancellationToken cancellationToken) {
            AccessNativeDatabase native = NativeDatabase!;
            using var output = new OfficeBoundedMemoryStream(maximumBytes);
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

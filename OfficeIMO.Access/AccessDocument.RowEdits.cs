using System.Security.Cryptography;
using OfficeIMO.Core.Internal;
using OfficeIMO.Internal;

namespace OfficeIMO.Access {
    public sealed partial class AccessDocument {
        /// <summary>Applies an offline batch to one qualified native table and atomically saves a new file in the same format.</summary>
        /// <remarks>
        /// Load an unmodified Jet 4 or ACE 12 source path in read/write mode with the complete catalog.
        /// The table must have one ascending Int32 primary key and only qualified Int32 and Short Text fields.
        /// Use at most one edit per key. Primary keys are supplied separately and updates leave them intact.
        /// The destination must be absent. The source and the loaded document stay unchanged.
        /// </remarks>
        public AccessOperationReport SaveEditedTableCopy(string destinationPath, string tableName,
            IEnumerable<AccessRowEdit> edits, CancellationToken cancellationToken = default) {
            EnsureMutationAllowed();
            ArgumentNullException.ThrowIfNull(edits);
            cancellationToken.ThrowIfCancellationRequested();

            if (_path == null || Inspection == null || NativeDatabase == null || CatalogStatus != AccessCatalogStatus.Decoded ||
                NativeDatabase.SelectedTables != null || IsModified || HasActiveUpdate ||
                (Profile != AccessFormatProfile.Jet4 && Profile != AccessFormatProfile.Ace12))
                throw new NotSupportedException("Offline row edits require a fully loaded, unchanged Jet 4 or ACE 12 source path.");

            ArgumentException.ThrowIfNullOrWhiteSpace(destinationPath);
            string destination = Path.GetFullPath(destinationPath);
            ValidateSourcePath(destination, Inspection);
            if (SameSourcePath(_path, destination) || File.Exists(destination))
                throw new IOException("An edited Access copy requires a new destination file.");

            AccessTable table = Tables[tableName];
            AccessNativeTable nativeTable = ValidateEditableTable(table);
            int keyOrdinal = nativeTable.Columns.IndexOf(nativeTable.Indexes[0].Columns[0]);
            Dictionary<int, AccessRowEdit> pending = ReadRowEdits(edits, NativeDatabase.MaxRows, cancellationToken);

            // The Access sidecar is independent of .NET file sharing. Check it before
            // and after taking an exclusive source handle and again before publication.
            EnsureOfflineAccessSource(_path);
            using FileStream source = new FileStream(_path, FileMode.Open, FileAccess.Read, FileShare.None, 81920, FileOptions.SequentialScan);
            EnsureOfflineAccessSource(_path);
            ValidateRowEditSnapshot(_path, source, Inspection, cancellationToken);

            var additions = new List<object?[]>();
            var updates = new Dictionary<uint, object?[]>();
            var removals = new HashSet<uint>();
            PlanTableRowChanges(table, nativeTable, keyOrdinal, pending, additions, updates, removals, cancellationToken);

            AccessNativeWriter writer = AccessNativeWriter.BuildUserRowEdits(NativeDatabase, nativeTable, additions, removals, updates,
                new AccessSaveOptions().MaxOutputBytes, cancellationToken);
            OfficeFileCommit.WriteAtomically(destination, stream => {
                writer.Write(stream, cancellationToken);
                EnsureOfflineAccessSource(_path);
                ValidateRowEditSnapshot(_path, source, Inspection, cancellationToken);
            }, cancellationToken, OfficeFileCommit.ConflictPolicy.FailIfExists);

            return new AccessOperationReport(Id, Revision, Format, Profile, Array.AsReadOnly(new[] {
                new AccessDiagnostic("access.edit.table-copy", "The offline row edits were saved to a new file in the source profile.", table.Id)
            }), AccessOperationStatus.Supported);
        }

        private AccessNativeTable ValidateEditableTable(AccessTable table) {
            AccessNativeTable? native = table.NativeTable;
            if (native == null || table.IsSystem || table.IsLinked)
                throw new NotSupportedException("Offline row edits require a local user table.");

            if (Relationships.Any(relationship => relationship.Parent.Table == table || relationship.Child.Table == table) ||
                Catalog.Any(entry => entry.NativeType == 1 && StringComparer.OrdinalIgnoreCase.Equals(entry.Name, table.Name) &&
                    entry.NativePayloads.ContainsKey("LvExtra")))
                throw new NotSupportedException("Offline row edits do not qualify tables with relationships or data-macro storage.");

            if (native.Indexes.Count != 1)
                throw new NotSupportedException("Offline row edits require a single primary index.");

            AccessNativeIndex index = native.Indexes[0];
            if (index.Type != 1 || (index.Flags & 1) == 0 || index.Columns.Length != 1 || index.Descending[0] || index.Columns[0].Type != 4 ||
                native.Columns.Any(column => column.Calculated || (column.Type != 4 && column.Type != 10) ||
                    ((column.Flags & 0x44) != 0 && !ReferenceEquals(column, index.Columns[0])) || (column.Flags & 0xc0) != 0))
                throw new NotSupportedException("Offline row edits require an ascending Int32 primary key and Int32 or nonindexed Short Text columns.");

            if (table.Diagnostics.Count != 0 || table.Columns.Any(column => column.Diagnostics.Count != 0) ||
                HasUnqualifiedRowProperties(table.Properties) || table.Columns.Any(column => HasUnqualifiedRowProperties(column.Properties)))
                throw new NotSupportedException("The selected table has unqualified row properties, defaults, or validation rules.");
            return native;
        }

        private static bool HasUnqualifiedRowProperties(IReadOnlyDictionary<string, object?> properties) {
            foreach (var property in properties) {
                if (property.Value is AccessOpaqueValue) return true;
                switch (property.Key.ToUpperInvariant()) {
                    case "DEFAULTVALUE":
                    case "VALIDATIONRULE":
                    case "INPUTMASK":
                    case "ROWSOURCE":
                        if (property.Value != null && !(property.Value is string text && string.IsNullOrEmpty(text))) return true;
                        break;
                    case "ALLOWZEROLENGTH":
                    case "REQUIRED":
                        if (!(property.Value is bool)) return true;
                        break;
                    case "DESCRIPTION":
                    case "CAPTION":
                    case "FORMAT":
                    case "VALIDATIONTEXT":
                    case "UNICODECOMPRESSION":
                    case "DECIMALPLACES":
                    case "DISPLAYCONTROL":
                    case "IMEMODE":
                    case "IMESENTENCEMODE":
                    case "COLUMNWIDTH":
                    case "COLUMNORDER":
                    case "COLUMNHIDDEN":
                    case "ORDINALPOSITION":
                        break;
                    case "NEWVALUES":
                        if (property.Value is not (0 or (byte)0 or (short)0)) return true;
                        break;
                    default:
                        return true;
                }
            }
            return false;
        }

        private static Dictionary<int, AccessRowEdit> ReadRowEdits(IEnumerable<AccessRowEdit> edits, long maximumRows,
            CancellationToken cancellationToken) {
            var pending = new Dictionary<int, AccessRowEdit>();
            foreach (AccessRowEdit edit in edits) {
                cancellationToken.ThrowIfCancellationRequested();
                if (edit == null) throw new ArgumentException("An Access row edit cannot be null.", nameof(edits));
                if (pending.Count >= maximumRows) throw new InvalidDataException("The Access row edit batch exceeds MaxRows.");
                if (pending.ContainsKey(edit.Key)) throw new ArgumentException("Specify at most one Access row edit per primary key.", nameof(edits));
                pending.Add(edit.Key, edit);
            }
            if (pending.Count == 0) throw new ArgumentException("Specify at least one Access row edit.", nameof(edits));
            return pending;
        }

        private static void PlanTableRowChanges(AccessTable table, AccessNativeTable native, int keyOrdinal,
            Dictionary<int, AccessRowEdit> pending, List<object?[]> additions, Dictionary<uint, object?[]> updates, HashSet<uint> removals,
            CancellationToken cancellationToken) {
            var keys = new HashSet<int>();
            using var reader = new AccessNativeRowCursor(native, cancellationToken);
            while (reader.Read(cancellationToken)) {
                if (!(reader.GetValue(keyOrdinal, cancellationToken) is int key) || !keys.Add(key))
                    throw new InvalidDataException("The native Access primary key is null, repeated, or invalid.");
                if (!pending.TryGetValue(key, out AccessRowEdit? edit)) continue;

                if (edit.Kind == AccessRowEdit.Operation.Insert)
                    throw new ArgumentException($"Cannot insert a row with an existing primary key {key}.");
                pending.Remove(key);
                if (edit.Kind == AccessRowEdit.Operation.Delete) {
                    removals.Add(reader.CurrentPointer);
                    continue;
                }

                var values = new object?[native.Columns.Count];
                for (int ordinal = 0; ordinal < values.Length; ordinal++) values[ordinal] = reader.GetValue(ordinal, cancellationToken);
                ApplyRowEditValues(table, keyOrdinal, edit, values);
                updates.Add(reader.CurrentPointer, values);
            }

            foreach (AccessRowEdit edit in pending.Values) {
                cancellationToken.ThrowIfCancellationRequested();
                if (edit.Kind != AccessRowEdit.Operation.Insert)
                    throw new ArgumentException($"No native Access row has primary key {edit.Key}.");
                if (table.Columns.Items[keyOrdinal].IsAutoNumber && (edit.Key < 1 || edit.Key == int.MaxValue))
                    throw new ArgumentException("An inserted sequential AutoNumber key must be positive and leave space for the next key.");
                var values = new object?[native.Columns.Count];
                values[keyOrdinal] = edit.Key;
                ApplyRowEditValues(table, keyOrdinal, edit, values);
                additions.Add(values);
            }
        }

        private static void ApplyRowEditValues(AccessTable table, int keyOrdinal, AccessRowEdit edit, object?[] values) {
            IReadOnlyDictionary<string, object?> changes = edit.Values!;
            if (edit.Kind == AccessRowEdit.Operation.Update && changes.Count == 0)
                throw new ArgumentException("An Access row update requires at least one field value.");
            foreach (var change in changes) {
                AccessColumn column = table.Columns[change.Key];
                int ordinal = table.Columns.Items.IndexOf(column);
                if (ordinal == keyOrdinal) throw new ArgumentException("Supply the primary key as the edit key, outside the field values.");
                values[ordinal] = change.Value;
            }

            for (int ordinal = 0; ordinal < values.Length; ordinal++) {
                AccessColumn column = table.Columns.Items[ordinal];
                object? value = values[ordinal];
                column.ValidateValue(value);
                if (value == null && column.Properties.TryGetValue("Required", out object? required) && required is true)
                    throw new ArgumentException($"Access field '{column.Name}' requires a value.");
                if (value is string text && (text.IndexOf('\0') >= 0 || text.StartsWith("\uFEFF", StringComparison.Ordinal) ||
                    (text.Length == 0 && (!column.Properties.TryGetValue("AllowZeroLength", out object? allowEmpty) || allowEmpty is not true))))
                    throw new ArgumentException($"Access field '{column.Name}' does not accept that text value.");
            }
        }

        private static void EnsureOfflineAccessSource(string path) {
            string sidecar = Path.ChangeExtension(path, Path.GetExtension(path).Equals(".mdb", StringComparison.OrdinalIgnoreCase) ? ".ldb" : ".laccdb");
            if (File.Exists(sidecar)) throw new IOException("The Access source has a database lock file. Close the database before editing a copy.");
        }

        private static void ValidateRowEditSnapshot(string path, FileStream source, AccessInspection expected, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            if (source.Length != expected.Length) throw new IOException("The Access source changed after loading.");
            source.Position = 0;
            using var hash = SHA256.Create();
            string fingerprint = BitConverter.ToString(hash.ComputeHash(source)).Replace("-", string.Empty);
            cancellationToken.ThrowIfCancellationRequested();
            if (!string.Equals(fingerprint, expected.Sha256, StringComparison.OrdinalIgnoreCase) ||
                (OfficePathIdentity.SupportsPhysicalIdentity && !OfficePathIdentity.AreIdentitiesEquivalent(
                    OfficePathIdentity.GetMetadata(path).Identity, OfficePathIdentity.GetMetadata(path, source.SafeFileHandle).Identity)))
                throw new IOException("The Access source changed after loading.");
        }
    }
}

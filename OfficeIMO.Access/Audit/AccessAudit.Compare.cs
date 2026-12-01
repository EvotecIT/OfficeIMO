using System.Globalization;
using System.Security.Cryptography;
using System.Text;

namespace OfficeIMO.Access {
    public static partial class AccessAudit {
        /// <summary>
        /// Compares the decoded inventories and observed dependencies, with optional changes in one
        /// selected table. Row comparison requires a single compatible primary key and scalar or binary fields.
        /// </summary>
        public static AccessAuditComparison Compare(AccessDocument before, AccessDocument after, string? tableName = null,
            long maxRows = 1_000_000, CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(before);
            ArgumentNullException.ThrowIfNull(after);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxRows);
            RequireCompleteCatalog(before);
            RequireCompleteCatalog(after);

            AccessAuditSnapshot left = Inspect(before, cancellationToken);
            AccessAuditSnapshot right = Inspect(after, cancellationToken);
            var changes = new List<AccessAuditObjectChange>();
            var leftObjects = left.Objects.ToDictionary(item => (item.Kind, item.Name));
            var rightObjects = right.Objects.ToDictionary(item => (item.Kind, item.Name));
            foreach (var key in leftObjects.Keys.Union(rightObjects.Keys).OrderBy(key => key.Kind, StringComparer.Ordinal).ThenBy(key => key.Name, StringComparer.Ordinal)) {
                cancellationToken.ThrowIfCancellationRequested();
                leftObjects.TryGetValue(key, out AccessAuditObject? original);
                rightObjects.TryGetValue(key, out AccessAuditObject? updated);
                if (original == null || updated == null) {
                    changes.Add(new AccessAuditObjectChange(key.Kind, key.Name, original == null ? "added" : "removed", Array.Empty<string>()));
                    continue;
                }

                string[] differences = ChangedProperties(original, updated);
                if (differences.Length != 0) changes.Add(new AccessAuditObjectChange(key.Kind, key.Name, "modified", differences));
            }

            AccessAuditRowChange[] rowChanges = tableName == null
                ? Array.Empty<AccessAuditRowChange>()
                : CompareRows(before.Tables[tableName], after.Tables[tableName], maxRows, cancellationToken);
            return new AccessAuditComparison(ReportSchemaVersion, left.Profile, right.Profile, left.SourceSha256, right.SourceSha256,
                InventoryCoverage(left), InventoryCoverage(right), changes.ToArray(),
                SortReferences(right.References.Except(left.References)), SortReferences(left.References.Except(right.References)),
                tableName, rowChanges);
        }

        private static AccessAuditCoverage InventoryCoverage(AccessAuditSnapshot snapshot) =>
            new AccessAuditCoverage(snapshot.CatalogStatus, snapshot.FormsStatus, snapshot.ReportsStatus, snapshot.MacrosStatus,
                snapshot.VbaStatus, snapshot.DiagnosticCodes);

        private static void RequireCompleteCatalog(AccessDocument document) {
            document.EnsureNotDisposed();
            if (document.CatalogStatus != AccessCatalogStatus.Decoded || document.NativeDatabase == null
                || document.NativeDatabase.SelectedTables != null || !document.NativeDatabase.DecodeApplicationObjects)
                throw new NotSupportedException("Access comparison requires the complete native catalog and application inspection.");
        }

        private static string[] ChangedProperties(AccessAuditObject before, AccessAuditObject after) {
            var left = before.Properties.ToDictionary(item => item.Name, item => item.Value, StringComparer.Ordinal);
            var right = after.Properties.ToDictionary(item => item.Name, item => item.Value, StringComparer.Ordinal);
            var names = new List<string>();
            if (before.Availability != after.Availability) names.Add("availability");
            foreach (string name in left.Keys.Union(right.Keys, StringComparer.Ordinal).OrderBy(name => name, StringComparer.Ordinal)) {
                bool hadValue = left.TryGetValue(name, out string? original);
                bool hasValue = right.TryGetValue(name, out string? updated);
                if (hadValue != hasValue || !string.Equals(original, updated, StringComparison.Ordinal)) names.Add(name);
            }
            return names.ToArray();
        }

        private static AccessAuditRowChange[] CompareRows(AccessTable before, AccessTable after, long maxRows, CancellationToken cancellationToken) {
            AccessColumn leftKey = GetComparisonKey(before);
            AccessColumn rightKey = GetComparisonKey(after);
            if (!StringComparer.OrdinalIgnoreCase.Equals(leftKey.Name, rightKey.Name) || leftKey.DataType != rightKey.DataType)
                throw new NotSupportedException("The selected Access tables have different comparison keys.");

            Dictionary<string, string> left = ReadRowFingerprints(before, leftKey, maxRows, cancellationToken);
            Dictionary<string, string> right = ReadRowFingerprints(after, rightKey, maxRows, cancellationToken);
            var changes = new List<AccessAuditRowChange>();
            foreach (string key in left.Keys.Union(right.Keys, StringComparer.Ordinal).OrderBy(item => item, StringComparer.Ordinal)) {
                cancellationToken.ThrowIfCancellationRequested();
                left.TryGetValue(key, out string? original);
                right.TryGetValue(key, out string? updated);
                if (original == updated) continue;
                changes.Add(new AccessAuditRowChange(key, original == null ? "added" : updated == null ? "removed" : "modified"));
            }
            return changes.ToArray();
        }

        private static AccessColumn GetComparisonKey(AccessTable table) {
            if (table.IsLinked || table.Columns.Any(column => column.DataType == AccessDataType.Complex))
                throw new NotSupportedException("Access row comparison requires a local table without structured fields. Compare the inventory or export attachments separately.");
            AccessIndex[] primary = table.Indexes.Where(index => index.IsPrimaryKey).ToArray();
            if (primary.Length != 1 || primary[0].Columns.Count != 1)
                throw new NotSupportedException("Access row comparison requires a single-column primary key.");
            AccessColumn key = primary[0].Columns[0];
            if (key.DataType is not (AccessDataType.AutoNumber or AccessDataType.Byte or AccessDataType.Int16 or AccessDataType.Int32
                or AccessDataType.Int64 or AccessDataType.Guid or AccessDataType.ShortText))
                throw new NotSupportedException("Access row comparison requires an integer, GUID, or Short Text primary key.");
            return key;
        }

        private static Dictionary<string, string> ReadRowFingerprints(AccessTable table, AccessColumn key, long maxRows, CancellationToken cancellationToken) {
            if (table.RowCount > maxRows) throw new InvalidDataException("Access row comparison exceeds the selected table row limit.");
            using AccessDataReader reader = table.OpenDataReader(cancellationToken);
            int keyOrdinal = reader.GetOrdinal(key.Name);
            var fields = table.Columns.OrderBy(column => column.Name, StringComparer.Ordinal)
                .Select(column => (Name: column.Name, Ordinal: reader.GetOrdinal(column.Name), Type: column.DataType)).ToArray();
            var results = new Dictionary<string, string>(StringComparer.Ordinal);
            byte[] binaryBuffer = new byte[81920];
            while (reader.Read()) {
                cancellationToken.ThrowIfCancellationRequested();
                if (results.Count >= maxRows) throw new InvalidDataException("Access row comparison exceeds the selected table row limit.");
                object rawKey = reader.GetValue(keyOrdinal);
                if (rawKey is not (string or Guid or int or short or byte or long))
                    throw new InvalidDataException("The selected table contains a null or opaque primary key.");
                string rowKey = Convert.ToString(rawKey, CultureInfo.InvariantCulture)!;
                if (results.ContainsKey(rowKey)) throw new InvalidDataException("The selected table contains a repeated primary key.");

                using var hash = SHA256.Create();
                using var hashed = new CryptoStream(Stream.Null, hash, CryptoStreamMode.Write);
                using (var serialized = new BinaryWriter(hashed, Encoding.UTF8, leaveOpen: true)) {
                    foreach (var field in fields) {
                        cancellationToken.ThrowIfCancellationRequested();
                        serialized.Write(field.Name);
                        serialized.Write((int)field.Type);
                        if (!reader.IsDBNull(field.Ordinal) && field.Type == AccessDataType.Binary) {
                            serialized.Write((byte)2);
                            using Stream binary = reader.GetStream(field.Ordinal);
                            serialized.Write(binary.Length);
                            int read;
                            while ((read = binary.Read(binaryBuffer, 0, binaryBuffer.Length)) != 0) {
                                cancellationToken.ThrowIfCancellationRequested();
                                serialized.Write(binaryBuffer, 0, read);
                            }
                        } else WriteValue(serialized, reader.GetValue(field.Ordinal));
                    }
                }
                hashed.FlushFinalBlock();
                results.Add(rowKey, FormatHash(hash.Hash!));
            }
            return results;
        }

        private static void WriteValue(BinaryWriter writer, object value) {
            switch (value) {
                case DBNull:
                    writer.Write((byte)0);
                    break;
                case AccessOpaqueValue opaque:
                    writer.Write((byte)3);
                    writer.Write(opaque.NativeType);
                    writer.Write(DigestOpaque(opaque)!);
                    break;
                default:
                    writer.Write((byte)1);
                    writer.Write(ScalarText(value));
                    break;
            }
        }

        private static string ScalarText(object value) => value switch {
            DateTime date => date.ToString("O", CultureInfo.InvariantCulture),
            decimal number => number.ToString("G29", CultureInfo.InvariantCulture),
            double number => number.ToString("R", CultureInfo.InvariantCulture),
            float number => number.ToString("R", CultureInfo.InvariantCulture),
            bool or byte or short or int or long or Guid or string => Convert.ToString(value, CultureInfo.InvariantCulture)!,
            _ => throw new NotSupportedException("The selected table contains an unqualified value for Access row comparison.")
        };
    }
}

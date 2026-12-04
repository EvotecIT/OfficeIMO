using System.Globalization;
using System.Security.Cryptography;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Access {
    /// <summary>Bounded exports from the native typed model.</summary>
    public static class AccessExtraction {
        private const int MaximumAttachmentFiles = 10_000;

        /// <summary>
        /// Exports one attachment column to a new directory. Output names are generated, original file
        /// names are returned as metadata, and the total decoded bytes and number of output files are bounded.
        /// </summary>
        public static AccessAttachmentExportReport ExportAttachments(AccessDocument document, string tableName,
            string columnName, string outputDirectory, long maxRows = 1_000_000, long maxAttachmentBytes = 268_435_456,
            CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(document);
            ArgumentException.ThrowIfNullOrWhiteSpace(outputDirectory);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxRows);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxAttachmentBytes);
            cancellationToken.ThrowIfCancellationRequested();
            AccessTable table = document.Tables[tableName];
            AccessColumn column = table.Columns[columnName];
            if (column.ComplexDefinition is not { Kind: AccessComplexKind.Attachment } definition)
                throw new NotSupportedException("Select a local, qualified Access attachment column.");
            if (table.RowCount > maxRows) throw new InvalidDataException("Access attachment export exceeds the selected table row limit.");
            Dictionary<int, ParentRow> keys = ReadParentKeys(table, columnName, maxRows, cancellationToken);

            string destination = Path.GetFullPath(outputDirectory);
            if (destination.Length > Path.GetPathRoot(destination)!.Length)
                destination = destination.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            if (Directory.Exists(destination) || File.Exists(destination)) throw new IOException("The attachment export destination already exists.");
            string parent = Path.GetDirectoryName(destination) ?? throw new ArgumentException("The export directory must have a parent.", nameof(outputDirectory));
            string staging = OfficeTemporaryDirectory.Create(".access-attachments-", parent);
            try {
                var files = new List<AccessAttachmentExportFile>();
                long totalBytes = WriteAttachments(definition, keys, staging, maxAttachmentBytes, files, cancellationToken);
                cancellationToken.ThrowIfCancellationRequested();
                OfficeFileCommit.CommitTemporaryDirectory(staging, destination);
                return new AccessAttachmentExportReport(1, table.Name, column.Name, files.ToArray(), totalBytes);
            } finally {
                if (Directory.Exists(staging)) Directory.Delete(staging, recursive: true);
            }
        }

        private static Dictionary<int, ParentRow> ReadParentKeys(AccessTable table, string columnName, long maxRows,
            CancellationToken cancellationToken) {
            var keys = new Dictionary<int, ParentRow>();
            using AccessDataReader reader = table.OpenDataReader(cancellationToken);
            int ordinal = reader.GetOrdinal(columnName);
            long rowNumber = 0;
            while (reader.Read()) {
                cancellationToken.ThrowIfCancellationRequested();
                if (++rowNumber > maxRows) throw new InvalidDataException("Access attachment export exceeds the selected table row limit.");
                if (reader.IsDBNull(ordinal)) continue;
                if (reader.GetValue(ordinal) is not AccessComplexValue value)
                    throw new InvalidDataException("The selected Access attachment reference is opaque.");
                if (keys.ContainsKey(value.ForeignKey))
                    throw new NotSupportedException("Several Access rows refer to the same attachment value.");
                keys.Add(value.ForeignKey, new ParentRow(rowNumber));
            }
            return keys;
        }

        private static long WriteAttachments(AccessComplexDefinition definition, Dictionary<int, ParentRow> keys,
            string staging, long maximumBytes, List<AccessAttachmentExportFile> files, CancellationToken cancellationToken) {
            if (keys.Count == 0) return 0;
            long totalBytes = 0;
            using var rows = new AccessNativeRowCursor(definition.Table, cancellationToken);
            while (rows.Read(cancellationToken)) {
                if (rows.GetValue(definition.ForeignOrdinal, cancellationToken) is not int foreignKey)
                    throw new InvalidDataException("Access attachment backing storage contains an invalid parent reference.");
                if (!keys.TryGetValue(foreignKey, out ParentRow? parent)) continue;
                if (files.Count == MaximumAttachmentFiles)
                    throw new InvalidDataException("Access attachment export exceeds the 10,000-file limit.");

                var attachment = new AccessAttachment(definition.Table, rows.Current, cancellationToken);
                byte[] content = attachment.GetBytes(cancellationToken);
                if (content.LongLength > maximumBytes - totalBytes)
                    throw new InvalidDataException("Access attachment export exceeds the aggregate decoded byte limit.");
                totalBytes += content.LongLength;
                string fileName = "attachment-" + (files.Count + 1).ToString("D8", CultureInfo.InvariantCulture) + ".bin";
                string filePath = Path.Combine(staging, fileName);
                using (var output = new FileStream(filePath, FileMode.CreateNew, FileAccess.Write, FileShare.None)) {
                    output.Write(content, 0, content.Length);
                }
                using var hash = SHA256.Create();
                string sha256 = BitConverter.ToString(hash.ComputeHash(content)).Replace("-", string.Empty).ToLowerInvariant();
                files.Add(new AccessAttachmentExportFile(parent.RowNumber, ++parent.AttachmentCount, fileName,
                    SafeOriginalName(attachment.FileName), content.LongLength, sha256));
            }
            return totalBytes;
        }

        private static string? SafeOriginalName(string? name) {
            if (name == null) return null;
            int separator = name.LastIndexOfAny(new[] { '/', '\\' });
            return name.Substring(separator + 1).Replace("\0", string.Empty);
        }

        private sealed class ParentRow {
            internal ParentRow(long rowNumber) { RowNumber = rowNumber; }
            internal long RowNumber { get; }
            internal int AttachmentCount { get; set; }
        }
    }

    /// <summary>A completed attachment export and its deterministic file manifest.</summary>
    public sealed record AccessAttachmentExportReport(int SchemaVersion, string Table, string Column,
        IReadOnlyList<AccessAttachmentExportFile> Files, long TotalBytes);

    /// <summary>One verified output file and its source row, without any source URL or absolute path.</summary>
    public sealed record AccessAttachmentExportFile(long RowNumber, int AttachmentNumber, string FileName,
        string? OriginalName, long Bytes, string Sha256);
}

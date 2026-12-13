using System.Globalization;
using System.Security.Cryptography;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Access {
    public sealed partial class AccessTable {
        /// <summary>
        /// Exports an attachment column to a new directory. Files get generated names; the stored names are returned in the
        /// report. The export stops before it passes the row, file or decoded byte limit.
        /// </summary>
        public AccessAttachmentExportReport ExportAttachments(string column, string directory, long maxRows = 1_000_000,
            long maxBytes = 268_435_456, CancellationToken cancellationToken = default) =>
            AccessExtraction.ExportAttachments(this, column, directory, maxRows, maxBytes, cancellationToken);
    }

    internal static class AccessExtraction {
        private const int MaximumAttachmentFiles = 10_000;

        internal static AccessAttachmentExportReport ExportAttachments(AccessTable table, string columnName, string outputDirectory,
            long maxRows, long maxAttachmentBytes, CancellationToken cancellationToken) {
            table.EnsureAttached();
            ArgumentException.ThrowIfNullOrWhiteSpace(outputDirectory);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxRows);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxAttachmentBytes);
            cancellationToken.ThrowIfCancellationRequested();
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

    /// <summary>A completed attachment export and the files it wrote.</summary>
    public sealed class AccessAttachmentExportReport {
        internal AccessAttachmentExportReport(int schemaVersion, string table, string column, IReadOnlyList<AccessAttachmentExportFile> files,
            long totalBytes) {
            SchemaVersion = schemaVersion;
            Table = table;
            Column = column;
            Files = files;
            TotalBytes = totalBytes;
        }
        /// <summary>Version of this report layout.</summary>
        public int SchemaVersion { get; }
        /// <summary>Exported table.</summary>
        public string Table { get; }
        /// <summary>Exported attachment column.</summary>
        public string Column { get; }
        /// <summary>Written files in export order.</summary>
        public IReadOnlyList<AccessAttachmentExportFile> Files { get; }
        /// <summary>Total bytes written.</summary>
        public long TotalBytes { get; }
    }

    /// <summary>One written file and the row it came from, without its source URL or an absolute path.</summary>
    public sealed class AccessAttachmentExportFile {
        internal AccessAttachmentExportFile(long rowNumber, int attachmentNumber, string fileName, string? originalName, long bytes, string sha256) {
            RowNumber = rowNumber;
            AttachmentNumber = attachmentNumber;
            FileName = fileName;
            OriginalName = originalName;
            Bytes = bytes;
            Sha256 = sha256;
        }
        /// <summary>One-based row position in the table.</summary>
        public long RowNumber { get; }
        /// <summary>One-based position within the row.</summary>
        public int AttachmentNumber { get; }
        /// <summary>Generated file name inside the output directory.</summary>
        public string FileName { get; }
        /// <summary>Stored attachment name, without any folder.</summary>
        public string? OriginalName { get; }
        /// <summary>File size.</summary>
        public long Bytes { get; }
        /// <summary>SHA-256 of the written file.</summary>
        public string Sha256 { get; }
    }
}

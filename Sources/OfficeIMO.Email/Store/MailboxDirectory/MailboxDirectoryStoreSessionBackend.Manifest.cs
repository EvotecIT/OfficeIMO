using System.Security.Cryptography;
using System.Text;

namespace OfficeIMO.Email.Store;

internal sealed partial class MailboxDirectoryStoreSessionBackend {
    internal const string ExportManifestName = "officeimo-email-store-export.tsv";
    internal const string ExportedMaildirExtension = ".officeimo";
    // The manifest also lists messages that failed or were deleted since, so its limits do not follow the message count.
    private const long MaxManifestBytes = 1024L * 1024 * 1024;
    private const int MaxManifestRowLength = 64 * 1024;

    /// <summary>
    /// Reads message state from the manifest of a Maildir export made where file names cannot hold the ':2,' suffix.
    /// Only messages still under the exported name in 'new' are looked up, so state another program wrote later wins.
    /// The manifest is untrusted: it is streamed, and nothing but the state of messages found by the scan is kept.
    /// </summary>
    private Dictionary<string, string> ReadMaildirManifestFlags(List<MailboxCandidate> candidates,
        CancellationToken cancellationToken) {
        var result = new Dictionary<string, string>(StringComparer.Ordinal);
        var waiting = new HashSet<string>(candidates
            .Where(item => item.MaildirFlags == null &&
                item.RelativePath.EndsWith(ExportedMaildirExtension, StringComparison.Ordinal) &&
                string.Equals(Path.GetFileName(Path.GetDirectoryName(item.Path)), "new", StringComparison.OrdinalIgnoreCase))
            .Select(item => item.RelativePath), StringComparer.Ordinal);
        string path = Path.Combine(_root, ExportManifestName);
        if (waiting.Count == 0 || !File.Exists(path)) return result;
        try {
            using FileStream stream = OpenRegularMailboxFile(path);
            if (stream.Length > MaxManifestBytes) throw new InvalidDataException("The export manifest is larger than 1 GiB.");
            using var reader = new StreamReader(stream, Encoding.UTF8);
            string[] header = (ReadManifestRow(reader) ?? string.Empty).Split('\t');
            int pathColumn = Array.IndexOf(header, "RelativePath"), flagsColumn = Array.IndexOf(header, "MaildirFlags");
            if (pathColumn < 0 || flagsColumn < 0) {
                throw new InvalidDataException("The export manifest has no RelativePath or MaildirFlags column.");
            }
            while (ReadManifestRow(reader) is string line) {
                cancellationToken.ThrowIfCancellationRequested();
                string[] values = line.Split('\t');
                if (values.Length != header.Length || values[flagsColumn].Length > 26 ||
                    !values[flagsColumn].All(value => value is >= 'A' and <= 'Z')) continue;
                string item = values[pathColumn].Replace('\\', '/');
                if (waiting.Contains(item)) result[item] = values[flagsColumn];
            }
        } catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException ||
                                             exception is InvalidDataException) {
            AddDiagnostic(new EmailStoreDiagnostic("EMAIL_STORE_MAILDIR_MANIFEST_UNREADABLE",
                "Read, flagged, answered and other message state could not be fully restored from the export manifest: " + exception.Message,
                EmailStoreDiagnosticSeverity.Warning, ExportManifestName));
        }
        return result;
    }

    private static string? ReadManifestRow(StreamReader reader) {
        var row = new StringBuilder();
        for (int value = reader.Read(); value != '\n'; value = reader.Read()) {
            if (value < 0) return row.Length == 0 ? null : row.ToString();
            if (row.Length == MaxManifestRowLength) throw new InvalidDataException("The export manifest contains an oversized row.");
            row.Append((char)value);
        }
        if (row.Length > 0 && row[row.Length - 1] == '\r') row.Length--;
        return row.ToString();
    }

    /// <summary>State read from a file name is part of the fingerprinted path. State read from the manifest is added here.</summary>
    private static void AppendManifestState(IncrementalHash fingerprint, MailboxFile file) {
        if (file.MaildirFlags != null && file.RelativePath.EndsWith(ExportedMaildirExtension, StringComparison.Ordinal)) {
            AppendFingerprint(fingerprint, "maildir-flags:" + file.MaildirFlags);
        }
    }
}

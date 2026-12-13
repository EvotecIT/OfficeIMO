using System.Text;

namespace OfficeIMO.Email.Store;

internal sealed partial class MailboxDirectoryStoreSessionBackend {
    internal const string ExportManifestName = "officeimo-email-store-export.tsv";
    internal const string ExportedMaildirExtension = ".officeimo";

    /// <summary>
    /// Reads message state from the manifest of a Maildir export made where file names cannot hold the ':2,' suffix.
    /// Only messages still under the exported name in 'new' are looked up, so state another program wrote later wins.
    /// </summary>
    private Dictionary<string, string> ReadMaildirManifestFlags(List<MailboxCandidate> candidates) {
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
            // A row holds two identifiers, a path and a few short values, so a file far beyond that is not our manifest.
            if (stream.Length > 64L * 1024 + candidates.Count * 16L * 1024) {
                throw new InvalidDataException("The export manifest is too large for the messages in this directory.");
            }
            using var reader = new StreamReader(stream, Encoding.UTF8);
            string[] header = (reader.ReadLine() ?? string.Empty).Split('\t');
            int pathColumn = Array.IndexOf(header, "RelativePath"), flagsColumn = Array.IndexOf(header, "MaildirFlags");
            if (pathColumn < 0 || flagsColumn < 0) {
                throw new InvalidDataException("The export manifest has no RelativePath or MaildirFlags column.");
            }
            while (reader.ReadLine() is string line) {
                string[] values = line.Split('\t');
                if (values.Length != header.Length || !values[flagsColumn].All(value => value is >= 'A' and <= 'Z')) continue;
                string item = values[pathColumn].Replace('\\', '/');
                if (waiting.Contains(item)) result[item] = values[flagsColumn];
            }
        } catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException ||
                                             exception is InvalidDataException) {
            AddDiagnostic(new EmailStoreDiagnostic("EMAIL_STORE_MAILDIR_MANIFEST_UNREADABLE",
                "Read, flagged, answered and other message state could not be restored from the export manifest: " + exception.Message,
                EmailStoreDiagnosticSeverity.Warning, ExportManifestName));
        }
        return result;
    }
}

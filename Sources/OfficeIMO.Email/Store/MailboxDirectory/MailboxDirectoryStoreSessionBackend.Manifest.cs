using System.Security.Cryptography;
using System.Text;

namespace OfficeIMO.Email.Store;

internal sealed partial class MailboxDirectoryStoreSessionBackend {
    internal const string ExportManifestName = "officeimo-email-store-export.tsv";
    internal const string FolderManifestName = "officeimo-email-store-folders.tsv";
    internal const string ExportedMaildirExtension = ".officeimo";
    // The manifest also lists messages that failed or were deleted since, so its limits do not follow the message count.
    private const long MaxManifestBytes = 1024L * 1024 * 1024;
    internal const int MaxManifestRowLength = 64 * 1024;
    private readonly Dictionary<string, FolderManifestEntry> _folderManifest =
        new Dictionary<string, FolderManifestEntry>(StringComparer.Ordinal);

    /// <summary>
    /// Reads message state and received times from the manifest of a Maildir export. Only messages still under the exported
    /// name are looked up, so state another program wrote later wins. The manifest is untrusted: it is streamed, and
    /// nothing but the state of messages found by the scan is kept.
    /// </summary>
    private Dictionary<string, MaildirManifestState> ReadMaildirManifest(List<MailboxCandidate> candidates,
        CancellationToken cancellationToken) {
        var result = new Dictionary<string, MaildirManifestState>(StringComparer.Ordinal);
        // The value tells whether the file name cannot say which flags the message has.
        var waiting = new Dictionary<string, bool>(StringComparer.Ordinal);
        foreach (MailboxCandidate item in candidates) {
            string directory = Path.GetFileName(Path.GetDirectoryName(item.Path)) ?? string.Empty;
            bool isNew = string.Equals(directory, "new", StringComparison.OrdinalIgnoreCase);
            if (!isNew && !string.Equals(directory, "cur", StringComparison.OrdinalIgnoreCase)) continue;
            int info = item.RelativePath.LastIndexOf(":2,", StringComparison.Ordinal);
            string name = info < 0 ? item.RelativePath : item.RelativePath.Substring(0, info);
            if (name.EndsWith(ExportedMaildirExtension, StringComparison.Ordinal)) {
                waiting[item.RelativePath] = isNew && item.MaildirFlags == null;
            }
        }
        if (waiting.Count == 0) return result;
        ReadManifest(ExportManifestName, new[] { "RelativePath", "MaildirFlags" }, "ReceivedAtUtc", values => {
            string item = values[0].Replace('\\', '/');
            if (!waiting.TryGetValue(item, out bool needsFlags) || values[1].Length > 26 ||
                !values[1].All(value => value is >= 'A' and <= 'Z')) return;
            bool hasTime = values.Length > 2;
            DateTimeOffset? received = null;
            if (hasTime && values[2].Length > 0) {
                hasTime = DateTimeOffset.TryParseExact(values[2], "O", CultureInfo.InvariantCulture,
                    DateTimeStyles.RoundtripKind, out DateTimeOffset parsed);
                if (hasTime) received = parsed;
            }
            result[item] = new MaildirManifestState(needsFlags ? values[1] : null, hasTime, received);
        }, exception => EmailDiagnostic.ForStore("EMAIL_STORE_MAILDIR_MANIFEST_UNREADABLE",
            "Message state or exact received times could not be fully restored from the export manifest: " + exception.Message,
            waiting.ContainsValue(true) ? OfficeDiagnosticSeverity.Warning : OfficeDiagnosticSeverity.Information, ExportManifestName),
            cancellationToken);
        return result;
    }

    /// <summary>Reads the original folder names and roles that an export wrote beside its directories.</summary>
    private void ReadFolderManifest(HashSet<string> folders, List<MailboxCandidate> candidates, CancellationToken cancellationToken) {
        var waiting = new HashSet<string>(StringComparer.Ordinal);
        foreach (string path in folders.Concat(candidates.Select(item => item.FolderPath))) {
            for (string? current = path; current != null && waiting.Add(current); current = GetParentPath(current)) { }
        }
        if (waiting.Count == 0) return;
        ReadManifest(FolderManifestName, new[] { "RelativePath", "Name", "Role", "RoleSource" }, optional: null, values => {
            string path = GetLogicalFolderPath(values[0]);
            if (!waiting.Contains(path)) return;
            // The evidence for the role comes back too, so a PST made from this tree gets the roles its source declared and
            // none that was only guessed from a name.
            if (!TryParseName(values[2], out EmailStoreSpecialFolderKind role) ||
                !TryParseName(values[3], out EmailStoreFolderClassificationSource roleSource)) {
                role = EmailStoreSpecialFolderKind.Unknown;
                roleSource = EmailStoreFolderClassificationSource.None;
            }
            _folderManifest[path] = new FolderManifestEntry(UnescapeManifestText(values[1]), role, roleSource);
        }, exception => EmailDiagnostic.ForStore("EMAIL_STORE_FOLDER_MANIFEST_UNREADABLE",
            "Original folder names and roles could not be fully restored from the folder manifest: " + exception.Message,
            OfficeDiagnosticSeverity.Warning, FolderManifestName), cancellationToken);
    }

    // Numbers also parse, and a value from a newer version is not known here.
    private static bool TryParseName<T>(string value, out T result) where T : struct, Enum =>
        Enum.TryParse(value, out result) && Enum.IsDefined(typeof(T), result) &&
        string.Equals(result.ToString(), value, StringComparison.Ordinal);

    /// <summary>Writes the characters that end a manifest field as <c>\t</c>, <c>\r</c> and <c>\n</c>, and a backslash as two.</summary>
    internal static string EscapeManifestText(string value) =>
        value.Replace("\\", "\\\\").Replace("\t", "\\t").Replace("\r", "\\r").Replace("\n", "\\n");

    private static string UnescapeManifestText(string value) {
        if (value.IndexOf('\\') < 0) return value;
        var result = new StringBuilder(value.Length);
        for (int index = 0; index < value.Length; index++) {
            char next = value[index] == '\\' && index + 1 < value.Length ? value[index + 1] : '\0';
            char? original = next switch { 't' => '\t', 'r' => '\r', 'n' => '\n', '\\' => '\\', _ => null };
            result.Append(original ?? value[index]);
            if (original.HasValue) index++;
        }
        return result.ToString();
    }

    /// <summary>
    /// Whether a file time only says that none is known: the start of the Windows and Unix time scales, and of the FAT scale,
    /// which ZIP archives keep in local time.
    /// </summary>
    internal static bool IsPlaceholderFileTime(DateTime utc) => utc.Year <= 1601 ||
        utc == new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc) || utc == new DateTime(1980, 1, 1, 0, 0, 0, DateTimeKind.Utc) ||
        utc.ToLocalTime() == new DateTime(1980, 1, 1, 0, 0, 0, DateTimeKind.Local);

    /// <summary>Streams the named columns of a manifest in the root of the tree. Rows of another width are skipped.</summary>
    private void ReadManifest(string name, string[] required, string? optional, Action<string[]> addRow,
        Func<Exception, EmailDiagnostic> describeFailure, CancellationToken cancellationToken) {
        string path = Path.Combine(_root, name);
        if (!File.Exists(path)) return;
        try {
            using FileStream stream = OpenRegularMailboxFile(path);
            if (stream.Length > MaxManifestBytes) throw new InvalidDataException("The export manifest is larger than 1 GiB.");
            using var reader = new StreamReader(stream, Encoding.UTF8);
            string firstRow = ReadManifestRow(reader, out bool oversizedHeader, cancellationToken) ?? string.Empty;
            if (oversizedHeader) throw new InvalidDataException("The header of the export manifest is too long.");
            string[] header = firstRow.Split('\t');
            int[] columns = required.Select(column => Array.IndexOf(header, column)).ToArray();
            if (columns.Any(column => column < 0)) {
                throw new InvalidDataException(string.Concat("The export manifest has no ", string.Join(" or ", required), " column."));
            }
            int optionalColumn = optional == null ? -1 : Array.IndexOf(header, optional);
            if (optionalColumn >= 0) columns = columns.Concat(new[] { optionalColumn }).ToArray();
            long oversizedRows = 0;
            while (ReadManifestRow(reader, out bool oversized, cancellationToken) is string line) {
                cancellationToken.ThrowIfCancellationRequested();
                if (oversized) { oversizedRows++; continue; }
                string[] values = line.Split('\t');
                if (values.Length == header.Length) addRow(columns.Select(column => values[column]).ToArray());
            }
            if (oversizedRows > 0) {
                AddDiagnostic(describeFailure(new InvalidDataException(string.Concat("Rows that are too long and were skipped: ",
                    oversizedRows.ToString(CultureInfo.InvariantCulture), "."))));
            }
        } catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException ||
                                             exception is InvalidDataException) {
            AddDiagnostic(describeFailure(exception));
        }
    }

    /// <summary>Tells whether a file is in the new or cur directory of a Maildir.</summary>
    private static bool IsMaildirFile(string path, Dictionary<string, bool> maildirs) {
        string directory = Path.GetDirectoryName(path)!;
        if (!maildirs.TryGetValue(directory, out bool isMaildir)) {
            string? parent = Path.GetDirectoryName(directory);
            string name = Path.GetFileName(directory);
            isMaildir = parent != null && (string.Equals(name, "cur", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(name, "new", StringComparison.OrdinalIgnoreCase)) &&
                Directory.Exists(Path.Combine(parent, "cur")) && Directory.Exists(Path.Combine(parent, "new"));
            maildirs.Add(directory, isMaildir);
        }
        return isMaildir;
    }

    /// <summary>Reads the file time again, which a mail program can set while the session is open.</summary>
    private static void RefreshReceivedTime(MailboxFile file) {
        if (!file.UsesFileTime) return;
        MaildirReceivedTime current = ReadMaildirFileTime(file.Path);
        if (current.Value == file.ReceivedTime.Value) return;
        file.ReceivedTime = current;
        file.Summary = null;
    }

    /// <summary>
    /// The received time that a Maildir program keeps as the time of the file. A copy that did not keep file times has a
    /// later one, so the delivery time at the start of the usual file name is the upper bound.
    /// </summary>
    private static MaildirReceivedTime ReadMaildirFileTime(string path) {
        DateTime written = File.GetLastWriteTimeUtc(path);
        DateTimeOffset? received = IsPlaceholderFileTime(written) ? null : new DateTimeOffset(written, TimeSpan.Zero);
        string file = Path.GetFileName(path);
        int dot = file.IndexOf('.');
        if (dot is 9 or 10 && !file.Contains(ExportedMaildirExtension) &&
            long.TryParse(file.Substring(0, dot), NumberStyles.None, CultureInfo.InvariantCulture, out long seconds)) {
            DateTimeOffset delivered = DateTimeOffset.FromUnixTimeSeconds(seconds);
            // The name has whole seconds.
            if (received == null || received.Value >= delivered.AddSeconds(1)) received = delivered;
        }
        return new MaildirReceivedTime(received, isExact: false);
    }

    private readonly struct MaildirManifestState {
        internal MaildirManifestState(string? flags, bool hasReceivedTime, DateTimeOffset? receivedAt) {
            Flags = flags; HasReceivedTime = hasReceivedTime; ReceivedAt = receivedAt;
        }
        internal string? Flags { get; }
        internal bool HasReceivedTime { get; }
        internal DateTimeOffset? ReceivedAt { get; }
    }

    private readonly struct MaildirReceivedTime {
        internal MaildirReceivedTime(DateTimeOffset? value, bool isExact) { Value = value; IsExact = isExact; }
        internal DateTimeOffset? Value { get; }
        /// <summary>Whether the value, or its absence, was written by the export that made the file.</summary>
        internal bool IsExact { get; }
    }

    private readonly struct FolderManifestEntry {
        internal FolderManifestEntry(string name, EmailStoreSpecialFolderKind role, EmailStoreFolderClassificationSource roleSource) {
            Name = name; Role = role; RoleSource = roleSource;
        }
        internal string Name { get; }
        internal EmailStoreSpecialFolderKind Role { get; }
        internal EmailStoreFolderClassificationSource RoleSource { get; }
    }

    /// <summary>Reads one row, or null at the end. A row over the limit is passed over, so the rows after it can still be read.</summary>
    private static string? ReadManifestRow(StreamReader reader, out bool oversized, CancellationToken cancellationToken) {
        oversized = false;
        var row = new StringBuilder();
        for (int value = reader.Read(); value != '\n'; value = reader.Read()) {
            if (value < 0) return row.Length == 0 && !oversized ? null : row.ToString();
            if (row.Length == MaxManifestRowLength) {
                cancellationToken.ThrowIfCancellationRequested();
                oversized = true;
                row.Clear();
            }
            row.Append((char)value);
        }
        if (row.Length > 0 && row[row.Length - 1] == '\r') row.Length--;
        return row.ToString();
    }

    /// <summary>State read from a file name is part of the fingerprinted path. State read from the manifest is added here.</summary>
    private static void AppendManifestState(IncrementalHash fingerprint, MailboxFile file) {
        RefreshReceivedTime(file);
        if (file.MaildirFlags != null && file.RelativePath.EndsWith(ExportedMaildirExtension, StringComparison.Ordinal)) {
            AppendFingerprint(fingerprint, "maildir-flags:" + file.MaildirFlags);
        }
        if (file.ReceivedTime.IsExact || file.ReceivedTime.Value.HasValue) {
            // An exact time replaces the Received header of the message, and a file time does not.
            AppendFingerprint(fingerprint, (file.ReceivedTime.IsExact ? "received-exact:" : "received:") +
                (file.ReceivedTime.Value?.UtcTicks ?? 0).ToString(CultureInfo.InvariantCulture));
        }
    }
}

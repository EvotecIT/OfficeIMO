using OfficeIMO.Core.Internal;
using OfficeIMO.Email;
using System.Security.Cryptography;

namespace OfficeIMO.Email.Store;

internal sealed class ThunderbirdMigrationBundle {
    private const int MaximumFolders = 100_000;
    private readonly string _root;
    private readonly long? _committedJournalLength;
    private readonly CancellationToken _cancellationToken;
    private readonly List<Folder> _folders = new List<Folder>();
    private string _journalHash = ThunderbirdMigrationJournal.InitialHash;
    private int _completedFolders;
    private int _activeFolderItems;
    private bool _budgetStopped;
    private bool _hasFooter;

    private ThunderbirdMigrationBundle(string root, long? committedJournalLength, CancellationToken cancellationToken) {
        _root = root;
        _committedJournalLength = committedJournalLength;
        _cancellationToken = cancellationToken;
    }

    internal string SourceFingerprint { get; private set; } = string.Empty;
    internal string RequestFingerprint { get; private set; } = string.Empty;
    internal int ItemsScanned { get; private set; }
    internal int ItemCount { get; private set; }
    internal int AttachmentCount { get; private set; }
    internal int FolderCount => _folders.Count;
    internal bool HasLoss { get; private set; }
    internal bool HasItemLoss { get; private set; }
    internal bool HasRemovedSignatures { get; private set; }

    internal static ThunderbirdMigrationBundle Inspect(string root, CancellationToken cancellationToken,
        ThunderbirdMigrationCheckpoint? checkpoint = null) {
        var bundle = new ThunderbirdMigrationBundle(root, checkpoint?.JournalLength, cancellationToken);
        bundle.Read(checkpoint);
        return bundle;
    }

    private void Read(ThunderbirdMigrationCheckpoint? checkpoint) {
        ThunderbirdMigrationPaths.RequireDirectory(_root);
        string manifest = Path.Combine(_root, ThunderbirdMigrationJournal.FileName);
        ThunderbirdMigrationPaths.RequireFile(manifest);
        using var journal = File.OpenRead(manifest);
        long limit = _committedJournalLength ?? journal.Length;
        if (limit > journal.Length) throw Invalid("The committed mailbox manifest is shorter than its checkpoint.");
        using var window = new SeekableReadWindowStream(journal, 0, limit, cancellationToken: _cancellationToken);
        using var reader = new StreamReader(window, ThunderbirdMigrationJournal.Encoding, detectEncodingFromByteOrderMarks: false);
        ReadFolders(reader);
        ValidateTree();
        ReadItems(reader, verifyMessages: checkpoint == null);
        if (checkpoint == null) {
            if (!_hasFooter) throw Invalid("The mailbox manifest has no completion record.");
        } else {
            ValidateCheckpoint(checkpoint);
        }
        ValidateLengths(checkpoint?.FolderIndex);
    }

    private void ReadFolders(StreamReader reader) {
        string[] header = RequireRow(ReadRow(reader), 4, ThunderbirdMigrationJournal.Version);
        SourceFingerprint = RequireDigest(header[1]);
        RequestFingerprint = RequireDigest(header[2]);
        int count = ThunderbirdMigrationJournal.ParseCount(header[3]);
        if (count > MaximumFolders) throw Invalid("The mailbox manifest exceeds the supported folder count.");
        var ids = new Dictionary<string, string>(StringComparer.Ordinal);
        var paths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (int index = 0; index < count; index++) {
            _cancellationToken.ThrowIfCancellationRequested();
            string[] row = RequireRow(ReadRow(reader), 6, "folder");
            string id = ThunderbirdMigrationJournal.Decode(row[1]) ?? throw Invalid("A mailbox folder identifier is missing.");
            string relative = ThunderbirdMigrationJournal.Decode(row[3]) ?? throw Invalid("A mailbox folder path is missing.");
            if (ids.ContainsKey(id) || !paths.Add(relative.Normalize(NormalizationForm.FormC)))
                throw Invalid("The mailbox manifest contains a duplicate folder.");
            ids.Add(id, relative);
            int? declared = row[4] != "-" ? ThunderbirdMigrationJournal.ParseCount(row[4]) : (int?)null;
            if (ThunderbirdMigrationJournal.Decode(row[5]) == null) throw Invalid("A mailbox source folder name is missing.");
            string file = ThunderbirdMigrationPaths.ResolveMailbox(_root, relative);
            _folders.Add(new Folder(id, ThunderbirdMigrationJournal.Decode(row[2]), relative, file, declared));
        }
        foreach (Folder folder in _folders) {
            int separator = folder.RelativePath.LastIndexOf('/');
            if (separator < 0 && folder.ParentId != null || separator >= 0 &&
                (folder.ParentId == null || !ids.TryGetValue(folder.ParentId, out string? parent) ||
                    folder.RelativePath.Substring(0, separator) != parent + ".sbd")) {
                throw Invalid("The mailbox manifest contains an inconsistent folder parent.");
            }
        }
    }

    private void ReadItems(StreamReader reader, bool verifyMessages) {
        FolderInspection? current = null;
        try {
            for (string[]? row = ReadRow(reader); row != null; row = ReadRow(reader)) {
                _cancellationToken.ThrowIfCancellationRequested();
                if (row[0] == "complete") {
                    ReadFooter(row);
                    if (ReadRow(reader) != null) throw Invalid("The mailbox manifest has data after its completion record.");
                    return;
                }
                if (row[0] == "note") {
                    RequireRow(row, 4, "note");
                    if ((row[1] != "-" && ThunderbirdMigrationJournal.ParseCount(row[1]) >= _folders.Count) ||
                        row[2].Length == 0 || (row[3] != "0" && row[3] != "1"))
                        throw Invalid("The mailbox manifest contains an invalid coverage note.");
                    HasItemLoss |= row[3] == "1";
                    continue;
                }
                if (_budgetStopped) throw Invalid("The mailbox manifest continues processing after its budget stop.");
                if (row[0] == "folder-complete" || row[0] == "budget-stop") {
                    RecordFolderBoundary(row);
                    current?.Complete();
                    current?.Dispose();
                    current = null;
                    continue;
                }
                bool isItem = row[0] == "item";
                if (isItem) {
                    if (row.Length is < 9 or > 11) throw Invalid("The mailbox manifest item row has an invalid width.");
                } else {
                    RequireRow(row, 4, "skip");
                }
                int folderIndex = ThunderbirdMigrationJournal.ParseCount(row[1]);
                if (folderIndex >= _folders.Count || folderIndex != _completedFolders ||
                    string.IsNullOrEmpty(ThunderbirdMigrationJournal.Decode(row[2])))
                    throw Invalid("The mailbox manifest item order or identity is invalid.");
                _activeFolderItems = checked(_activeFolderItems + 1);
                ItemsScanned = checked(ItemsScanned + 1);
                if (!isItem) {
                    HasItemLoss = true;
                    continue;
                }

                Folder folder = _folders[folderIndex];
                current ??= new FolderInspection(folder.File, verifyMessages, _cancellationToken);
                long length = ThunderbirdMigrationJournal.ParseLength(row[3]);
                string rawDigest = RequireDigest(row[4]);
                int flags = ThunderbirdMigrationJournal.ParseCount(row[5]);
                int attachments = ThunderbirdMigrationJournal.ParseCount(row[6]);
                string contentDigest = RequireDigest(row[7]);
                int? bodyFields = row.Length >= 10 ? ThunderbirdMigrationContentEvidence.ParseBodyFields(row[9]) : null;
                DateTimeOffset? sourceReceivedDate = row.Length == 11 ? ParseSourceReceivedDate(row[10]) : null;
                current.Check(length, rawDigest, flags, attachments, contentDigest, bodyFields, sourceReceivedDate);
                folder.Bytes = checked(folder.Bytes + length);
                ItemCount = checked(ItemCount + 1);
                AttachmentCount = checked(AttachmentCount + attachments);
                foreach (string code in row[8].Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries)) {
                    // Whether this one counts as a loss depends on the policy, and the footer has the answer.
                    if (code == EmailTransportIntegrity.Code) HasRemovedSignatures = true;
                    else HasItemLoss = true;
                }
            }
        } finally {
            if (current != null) {
                try {
                    // A manifest inspection checks EOF only after consuming its verified completion record.
                    if (_hasFooter) current.Complete();
                } finally {
                    current.Dispose();
                }
            }
        }
    }

    private static DateTimeOffset? ParseSourceReceivedDate(string value) {
        if (value.Length == 0) return null;
        if (!DateTimeOffset.TryParseExact(value, "O", CultureInfo.InvariantCulture, DateTimeStyles.None,
                out DateTimeOffset receivedDate) || receivedDate.Offset != TimeSpan.Zero)
            throw Invalid("The mailbox manifest received time is invalid.");
        return receivedDate;
    }

    private void RecordFolderBoundary(string[] row) {
        if (row.Length != 3 || _completedFolders >= _folders.Count ||
            ThunderbirdMigrationJournal.ParseCount(row[1]) != _completedFolders ||
            ThunderbirdMigrationJournal.ParseCount(row[2]) != _activeFolderItems)
            throw Invalid("The mailbox manifest folder completion is inconsistent.");
        _budgetStopped = row[0] == "budget-stop";
        int? declared = _folders[_completedFolders].DeclaredItems;
        HasItemLoss |= _budgetStopped || declared.HasValue && declared != _activeFolderItems;
        _activeFolderItems = 0;
        _completedFolders++;
    }

    private void ReadFooter(string[] row) {
        RequireRow(row, 5, "complete");
        if (!_budgetStopped && _completedFolders != _folders.Count ||
            ThunderbirdMigrationJournal.ParseCount(row[1]) != ItemsScanned ||
            ThunderbirdMigrationJournal.ParseCount(row[2]) != ItemCount ||
            ThunderbirdMigrationJournal.ParseCount(row[3]) != ItemsScanned - ItemCount ||
            (row[4] != "0" && row[4] != "1") || HasItemLoss && row[4] != "1")
            throw Invalid("The mailbox manifest totals do not reconcile.");
        HasLoss = row[4] == "1";
        _hasFooter = true;
    }

    private void ValidateCheckpoint(ThunderbirdMigrationCheckpoint checkpoint) {
        int expectedFolder = _budgetStopped ? _folders.Count : _completedFolders;
        if (_hasFooter || _journalHash != checkpoint.JournalHash ||
            ItemsScanned != checkpoint.ItemsScanned || ItemCount != checkpoint.ItemsWritten ||
            checkpoint.FolderIndex != expectedFolder || checkpoint.FolderItems != _activeFolderItems ||
            HasItemLoss && !checkpoint.HasLoss)
            throw Invalid("The mailbox manifest no longer matches its checkpoint.");
    }

    internal void MatchPlan(IReadOnlyList<ThunderbirdMailboxFolder> folders) {
        if (folders.Count != _folders.Count) throw Invalid("The mailbox source folder plan changed.");
        for (int index = 0; index < folders.Count; index++) {
            if (folders[index].Info.Id.Value != _folders[index].Id || folders[index].RelativePath != _folders[index].RelativePath)
                throw Invalid("The mailbox source folder plan changed.");
        }
    }

    internal void TrimUncommittedTail(ThunderbirdMigrationCheckpoint checkpoint) {
        string journal = Path.Combine(_root, ThunderbirdMigrationJournal.FileName);
        SetLength(journal, checkpoint.JournalLength);
        if (checkpoint.FolderIndex < _folders.Count) {
            Folder active = _folders[checkpoint.FolderIndex];
            SetLength(active.File, active.Bytes);
        }
    }

    private static void SetLength(string path, long length) {
        ThunderbirdMigrationPaths.RequireFile(path);
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Write, FileShare.Read);
        if (stream.Length < length) throw Invalid("A committed mailbox prefix was shortened.");
        if (stream.Length != length) {
            stream.SetLength(length);
            stream.Flush(flushToDisk: true);
        }
    }

    private void ValidateLengths(int? activeFolder) {
        for (int index = 0; index < _folders.Count; index++) {
            _cancellationToken.ThrowIfCancellationRequested();
            Folder folder = _folders[index];
            long size = new FileInfo(folder.File).Length;
            if (size < folder.Bytes || index != activeFolder && size != folder.Bytes)
                throw Invalid("A mailbox length does not match the recorded message frames.");
        }
    }

    private void ValidateTree() {
        string local = Path.Combine(_root, ThunderbirdMigrationPaths.LocalFolders);
        string manifest = Path.Combine(_root, ThunderbirdMigrationJournal.FileName);
        var expectedFiles = new HashSet<string>(_folders.Select(static folder => folder.File), StringComparer.Ordinal);
        var expectedDirectories = new HashSet<string>(StringComparer.Ordinal) { local };
        foreach (Folder folder in _folders) {
            string parent = Path.GetDirectoryName(folder.File)!;
            while (expectedDirectories.Add(parent)) parent = Path.GetDirectoryName(parent)!;
        }
        foreach (string entry in Directory.EnumerateFileSystemEntries(_root)) {
            if (entry != local && entry != manifest) throw Invalid("Unexpected entry in the mailbox bundle.");
        }
        var directories = new Stack<string>();
        directories.Push(local);
        while (directories.Count != 0) {
            _cancellationToken.ThrowIfCancellationRequested();
            string directory = directories.Pop();
            ThunderbirdMigrationPaths.RequireDirectory(directory);
            foreach (string entry in Directory.EnumerateFileSystemEntries(directory)) {
                if (expectedDirectories.Contains(entry)) {
                    directories.Push(entry);
                } else if (expectedFiles.Remove(entry)) {
                    ThunderbirdMigrationPaths.RequireFile(entry);
                } else {
                    throw Invalid("Unexpected entry in the Thunderbird folder tree.");
                }
            }
        }
        if (expectedFiles.Count != 0) throw Invalid("A mailbox file is missing from the Thunderbird folder tree.");
    }

    private string[]? ReadRow(StreamReader reader) {
        string? line = ThunderbirdMigrationJournal.ReadLine(reader);
        if (line == null) return null;
        if (_committedJournalLength.HasValue) _journalHash = ThunderbirdMigrationJournal.Extend(_journalHash, line);
        return line.Split('\t');
    }

    private static string[] RequireRow(string[]? row, int width, string kind) =>
        row != null && row.Length == width && row[0] == kind
            ? row : throw Invalid("The mailbox manifest contains an invalid " + kind + " record.");

    private static string RequireDigest(string value) =>
        ThunderbirdMigrationJournal.IsDigest(value) ? value : throw Invalid("The mailbox manifest digest is invalid.");

    private static InvalidDataException Invalid(string message) => new InvalidDataException(message);

    private sealed class Folder {
        internal Folder(string id, string? parentId, string relativePath, string file, int? declaredItems) {
            Id = id;
            ParentId = parentId;
            RelativePath = relativePath;
            File = file;
            DeclaredItems = declaredItems;
        }

        internal string Id { get; }
        internal string? ParentId { get; }
        internal string RelativePath { get; }
        internal string File { get; }
        internal int? DeclaredItems { get; }
        internal long Bytes { get; set; }
    }

    private sealed class FolderInspection : IDisposable {
        private readonly FileStream _raw;
        private readonly IEnumerator<EmailMailboxEntryReadResult>? _messages;
        private readonly CancellationToken _cancellationToken;
        private readonly byte[] _buffer = new byte[64 * 1024];

        internal FolderInspection(string path, bool verifyMessages, CancellationToken cancellationToken) {
            _cancellationToken = cancellationToken;
            _raw = File.OpenRead(path);
            if (verifyMessages) {
                var reader = new EmailMailboxReader(new EmailMailboxLoadOptions {
                    MaxInputBytes = Math.Max(1L, _raw.Length),
                    MboxVariant = MboxVariant.Mboxrd,
                    MaxItems = int.MaxValue
                });
                _messages = reader.ReadEntries(path, cancellationToken).GetEnumerator();
            }
        }

        internal void Check(long length, string rawDigest, int flags, int attachments, string contentDigest, int? bodyFields,
            DateTimeOffset? sourceReceivedDate) {
            if (length <= 0 || !string.Equals(HashFrame(length), rawDigest, StringComparison.Ordinal))
                throw Invalid("A staged mailbox message frame does not match its recorded bytes.");
            if (_messages == null) return;
            if (!_messages.MoveNext() || _messages.Current.HasErrors || _messages.Current.BytesRead != length)
                throw Invalid("A mailbox message could not be reopened at its expected frame.");
            EmailDocument document = _messages.Current.Entry.Document;
            if (!ThunderbirdMboxStatus.TryReadFromHeaders(document, out int actual) || actual != flags)
                throw Invalid("Reopened Thunderbird flags do not match the source evidence.");
            ThunderbirdMigrationContentEvidence evidence = ThunderbirdMigrationContentEvidence.ReadReopened(document, bodyFields,
                sourceReceivedDate, _cancellationToken);
            if (evidence.AttachmentCount != attachments || evidence.Digest != contentDigest)
                throw Invalid("The reopened message or decoded attachment evidence does not match the source.");
        }

        internal void Complete() {
            if (_messages?.MoveNext() == true) throw Invalid("A mailbox contains a message absent from its manifest.");
        }

        private string HashFrame(long length) {
            using IncrementalHash hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
            while (length > 0) {
                _cancellationToken.ThrowIfCancellationRequested();
                int read = _raw.Read(_buffer, 0, (int)Math.Min(_buffer.Length, length));
                if (read == 0) throw Invalid("A staged mailbox message frame is truncated.");
                hash.AppendData(_buffer, 0, read);
                length -= read;
            }
            return EmailHashing.ToHexLower(hash.GetHashAndReset());
        }

        public void Dispose() {
            try { _messages?.Dispose(); } finally { _raw.Dispose(); }
        }
    }
}

using OfficeIMO.Archives.Rar5;

namespace OfficeIMO.Archives;

public sealed partial class ArchiveReader {
    private const string Rar5StructuralDiagnostic = "RAR5_STRUCTURE";
    private Rar5VolumeSnapshots? _rar5VolumeSnapshots;
    private Rar5ArchiveInfo? _rar5Info;

    /// <summary>The verified archive comment as text, when the format stores one (RAR5 and legacy RAR); otherwise null. A legacy
    /// RAR comment is also null when it is damaged, uses an unsupported compression, or is not ASCII and does not record its encoding.</summary>
    /// <exception cref="Rar5CompressionNotSupportedException">The RAR5 comment is compressed.</exception>
    public string? Comment => _rar5Info?.Comment ?? _rarLegacyComment;

    internal ArchiveReader(Rar5VolumeSnapshots snapshots, ArchiveLimits limits, CancellationToken token) {
        _limits = limits;
        _rar5VolumeSnapshots = snapshots;
        Kind = ArchiveFormatKind.Rar5;
        InputLength = snapshots.Length;
        VolumeCount = snapshots.Volumes.Count;
        StorageStreams = Array.Empty<ArchiveStorageStream>();
        try {
            _rar5 = Rar5Archive.Open(snapshots.Volumes, limits, token);
            Entries = ReadRar5Inventory(_rar5, token);
            token.ThrowIfCancellationRequested();
        } catch { Dispose(); throw; }
    }

    private static void ThrowIfRar5StructureInvalid(ArchiveEntry entry) {
        if (entry.Diagnostic is { Code: Rar5StructuralDiagnostic } issue) throw ArchiveCorruption.Create(issue.Message);
    }

    private IReadOnlyList<ArchiveEntry> ReadRar5Inventory(Rar5Archive archive, CancellationToken token) {
        var entries = new List<ArchiveEntry>();
        long total = 0;
        _rar5Info = archive.Describe(VolumeCount);
        foreach (Rar5ArchiveEntry member in _rar5Info.Entries) {
            token.ThrowIfCancellationRequested();
            if (!_limits.DeferRar5EntrySizeLimitUntilRead) _limits.CheckEntry(member.Length);
            ArchiveLimits.Add(ref total, member.Length, _limits.Expanded, nameof(ArchiveReaderOptions.MaxExpandedBytes));
            ArchiveInspectionDiagnostic? diagnostic = null;
            if (archive.StructuralIssue(member.Ordinal) is { } problem)
                diagnostic = new ArchiveInspectionDiagnostic(Rar5StructuralDiagnostic, problem + " " + member.Name);
            else if (archive.MemberNeedsPassword(member.Ordinal))
                diagnostic = new ArchiveInspectionDiagnostic(Rar5EncryptionRecord.PasswordRequired, Rar5EncryptionRecord.CredentialMessage);
            else if (!member.CanRead && member.Kind != ArchiveEntryKind.Directory)
                diagnostic = new ArchiveInspectionDiagnostic("RAR5_MEMBER", archive.CompressionIssue(member.Ordinal) ?? "This RAR5 member requires an unsupported codec, member kind or integrity profile.");
            ArchiveCompression compression = member.CompressionMethod == 0 ? ArchiveCompression.Stored
                : member.CanRead || diagnostic?.Code == Rar5EncryptionRecord.PasswordRequired ? ArchiveCompression.Rar5 : ArchiveCompression.Unknown;
            entries.Add(new ArchiveEntry(member.Ordinal, member.Name, null, member.RelativePath, member.Length,
                null, null, null, compression,
                (ushort)member.CompressionMethod, null, null, null, null, null, diagnostic, compressedLength: member.PackedLength,
                lastWriteTime: member.LastWriteTime, kind: member.Kind, linkTarget: member.Redirection?.Target,
                rar5SolidGroupOrdinal: archive.SharedSolidGroup(member.Ordinal)) {
                CreationTime = member.Times.Created?.UtcTime,
                LastAccessTime = member.Times.Accessed?.UtcTime,
                Owner = member.UnixOwner is { } owner ? new ArchiveOwner(Utf8(owner.UserName), Utf8(owner.GroupName), owner.UserId, owner.GroupId) : null,
                LinkKind = member.Redirection is { } link ? LinkKind(link.Kind) : null,
                LinkTargetIsDirectory = member.Redirection?.TargetIsDirectory ?? false,
                DictionarySize = member.CompressionMethod == 0 ? null : member.DictionarySize
            });
        }
        return entries.AsReadOnly();
    }

    private static string? Utf8(IReadOnlyList<byte>? bytes) =>
        bytes == null ? null : System.Text.Encoding.UTF8.GetString(bytes as byte[] ?? bytes.ToArray());

    private static ArchiveLinkKind LinkKind(Rar5RedirectionKind kind) => kind switch {
        Rar5RedirectionKind.UnixSymbolicLink => ArchiveLinkKind.SymbolicLink,
        Rar5RedirectionKind.WindowsSymbolicLink => ArchiveLinkKind.WindowsSymbolicLink,
        Rar5RedirectionKind.WindowsJunction => ArchiveLinkKind.WindowsJunction,
        Rar5RedirectionKind.HardLink => ArchiveLinkKind.HardLink,
        _ => ArchiveLinkKind.FileCopy
    };

    private Stream OpenRar5Member(int ordinal, CancellationToken token) {
        ArchiveEntry entry = Entries[ordinal];
        if (entry.IsDirectory) return new MemoryStream(Array.Empty<byte>(), writable: false);
        Rar5Archive.ReadSelection selection = _rar5!.PlanSelection(new[] { ordinal }, token);
        byte[]? payload = null;
        ReadRar5Payloads(selection, (_, bytes) => payload = bytes, token);
        return new MemoryStream(payload!, writable: false);
    }

    private void CopyRar5Member(ArchiveEntry entry, Stream sink, CancellationToken token) {
        if (entry.IsDirectory) return;
        CopyRar5Selection(new[] { entry.Ordinal }, sink, token);
    }

    private void CopyRar5Selection(IReadOnlyList<int> ordinals, Stream sink, CancellationToken token, Action<int>? verified = null) {
        Rar5Archive archive = _rar5!;
        Rar5Archive.ReadSelection selection = archive.PlanSelection(ordinals, token);
        archive.AdmitSelection(selection, token);
        long before = archive.Expanded;
        try {
            archive.CopySelectedPayloads(selection, (ordinal, copy) => {
                copy(sink);
                verified?.Invoke(ordinal);
            }, token);
        } finally {
            _readBytes += archive.Expanded - before;
        }
    }

    private ArchiveReadBatch ReadRar5Batch(IReadOnlyList<int> ordinals, long maximum, CancellationToken token) {
        ArgumentOutOfRangeException.ThrowIfNegative(maximum);
        ArchiveReadPlan plan = PlanRead(ordinals, token, out Rar5Archive.ReadSelection? selection, out _);
        ArchiveLimits.Check(plan.SelectedBytes, maximum, "maxSelectedBytes");
        Rar5Archive archive = _rar5!;
        long before = archive.Expanded, workBefore = archive.Work;
        var members = new List<ArchiveReadMember>(ordinals.Count);
        try {
            var payloads = new Dictionary<int, byte[]>(ordinals.Count);
            ReadRar5Payloads(selection!, payloads.Add, token);
            foreach (ArchiveEntry entry in plan.Entries) {
                token.ThrowIfCancellationRequested();
                members.Add(new ArchiveReadMember(entry, new MemoryStream(payloads[entry.Ordinal], writable: false)));
            }
            token.ThrowIfCancellationRequested();
            return new ArchiveReadBatch(members, plan.SelectedBytes, archive.Expanded - before, archive.Work - workBefore);
        } catch {
            foreach (ArchiveReadMember member in members) member.Content.Dispose();
            throw;
        }
    }

    /// <summary>Delivers each verified solid member to the Reader in source order. A later corrupt member can fail
    /// without discarding payloads already verified by this call.</summary>
    internal void ReadRar5MembersForIngestion(IReadOnlyList<int> ordinals, Action<int, byte[]> consume, CancellationToken token) {
        lock (_gate) {
            PlanRead(ordinals, token, out Rar5Archive.ReadSelection? selection, out _);
            ReadRar5Payloads(selection!, consume, token);
        }
    }

    private void ReadRar5Payloads(Rar5Archive.ReadSelection selection, Action<int, byte[]> consume, CancellationToken token) {
        Rar5Archive archive = _rar5!;
        archive.AdmitSelection(selection, token, buffered: true);
        long before = archive.Expanded;
        try {
            archive.ReadSelectedPayloads(selection, consume, token);
        } finally {
            _readBytes += archive.Expanded - before;
        }
    }
}

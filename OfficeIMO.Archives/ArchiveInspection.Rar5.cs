using OfficeIMO.Archives.Rar5;

namespace OfficeIMO.Archives;

public sealed partial class ArchiveInspection {
    private const string Rar5StructuralDiagnostic = "RAR5_STRUCTURE";
    private Rar5VolumeSnapshots? _rar5VolumeSnapshots;

    internal ArchiveInspection(Rar5VolumeSnapshots snapshots, ArchiveLimits limits, CancellationToken token) {
        _limits = limits;
        _rar5VolumeSnapshots = snapshots;
        Format = ArchiveFormat.Rar5;
        InputLength = snapshots.Length;
        VolumeCount = snapshots.Volumes.Count;
        StorageStreams = Array.Empty<ArchiveStorageStream>();
        try {
            _rar5 = Rar5Archive.Open(snapshots.Volumes, limits, token);
            Entries = ReadRar5Inventory(_rar5, token);
            token.ThrowIfCancellationRequested();
        } catch { Dispose(); throw; }
    }

    private static void ThrowIfRar5StructureInvalid(ArchiveInspectionEntry entry) {
        if (entry.Diagnostic is { Code: Rar5StructuralDiagnostic } issue) throw new InvalidDataException(issue.Message);
    }

    private IReadOnlyList<ArchiveInspectionEntry> ReadRar5Inventory(Rar5Archive archive, CancellationToken token) {
        var entries = new List<ArchiveInspectionEntry>();
        long total = 0;
        foreach (Rar5ArchiveEntry member in archive.Describe(VolumeCount).Entries) {
            token.ThrowIfCancellationRequested();
            if (!_limits.DeferRar5EntrySizeLimitUntilRead) _limits.CheckEntry(member.Length);
            ArchiveLimits.Add(ref total, member.Length, _limits.Expanded, nameof(ArchiveInspectionOptions.MaxExpandedBytes));
            ArchiveInspectionDiagnostic? diagnostic = null;
            if (archive.StructuralIssue(member.Ordinal) is { } problem)
                diagnostic = new ArchiveInspectionDiagnostic(Rar5StructuralDiagnostic, problem + " " + member.Name);
            else if (archive.MemberNeedsPassword(member.Ordinal))
                diagnostic = new ArchiveInspectionDiagnostic(Rar5EncryptionRecord.PasswordRequired, Rar5EncryptionRecord.CredentialMessage);
            else if (!member.CanRead && member.Kind != ArchiveEntryKind.Directory)
                diagnostic = new ArchiveInspectionDiagnostic("RAR5_MEMBER", "This RAR5 member requires an unsupported codec, member kind or integrity profile.");
            ArchiveCompression compression = member.CompressionMethod == 0 ? ArchiveCompression.Store
                : member.CanRead || diagnostic?.Code == Rar5EncryptionRecord.PasswordRequired ? ArchiveCompression.Rar5 : ArchiveCompression.Unknown;
            entries.Add(new ArchiveInspectionEntry(member.Ordinal, member.Name, null, member.RelativePath, member.Length,
                null, null, null, compression,
                (ushort)member.CompressionMethod, null, null, null, null, null, diagnostic, compressedLength: member.PackedLength,
                lastWriteTime: member.LastWriteTime, kind: member.Kind, linkTarget: member.Redirection?.Target,
                rar5SolidGroupOrdinal: archive.SharedSolidGroup(member.Ordinal)));
        }
        return entries.AsReadOnly();
    }

    private Stream OpenRar5Member(int ordinal, CancellationToken token) {
        ArchiveInspectionEntry entry = Entries[ordinal];
        if (entry.IsDirectory) return new MemoryStream(Array.Empty<byte>(), writable: false);
        Rar5Archive.ReadSelection selection = _rar5!.PlanSelection(new[] { ordinal }, token);
        byte[]? payload = null;
        ReadRar5Payloads(selection, (_, bytes) => payload = bytes, token);
        return new MemoryStream(payload!, writable: false);
    }

    private void CopyRar5Member(ArchiveInspectionEntry entry, Stream sink, CancellationToken token) {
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
            foreach (ArchiveInspectionEntry entry in plan.Entries) {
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

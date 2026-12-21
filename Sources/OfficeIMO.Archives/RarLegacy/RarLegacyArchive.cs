using OfficeIMO.Drawing;

namespace OfficeIMO.Archives.RarLegacy;

/// <summary>Indexes legacy RAR headers across ordered volumes and verifies qualified payloads into private destinations.</summary>
internal sealed partial class RarLegacyArchive {
    internal const int MaxVolumeCount = 1024;
    internal const byte Stored = 0x30;
    private const byte VerifiedStoredVersion = 20;
    private const string InvalidFooterChecksum = "The legacy RAR whole-volume checksum does not match.";
    private readonly ArchiveLimits _limits;
    private readonly ArchiveBlockBudget _budget;
    private readonly Volume[] _volumes;
    private readonly List<Member> _members = new();
    private ArchivePaths? _paths;
    private long _footerWork;
    private FooterCheck _footerCheck;

    private RarLegacyArchive(IReadOnlyList<Stream> sources, ArchiveLimits limits, bool validatePaths) {
        _limits = limits;
        _budget = new ArchiveBlockBudget(limits);
        _volumes = new Volume[sources.Count];
        if (validatePaths && limits.UnsupportedMembers == ArchiveUnsupportedMember.Fail) _paths = new ArchivePaths(limits, limits.Metadata);
        for (int i = 0; i < _volumes.Length; i++) _volumes[i] = new Volume(sources[i]);
    }

    internal static RarLegacyArchive Open(IReadOnlyList<Stream> sources, ArchiveLimits limits,
        CancellationToken token, bool validatePaths = true, bool? expectedNewNaming = null) {
        if (sources.Count == 0) throw new ArgumentException("Supply at least one legacy RAR volume.", nameof(sources));
        ArchiveLimits.Check(sources.Count, MaxVolumeCount, "MaxVolumeCount");
        var archive = new RarLegacyArchive(sources, limits, validatePaths);
        archive.Index(token, expectedNewNaming);
        return archive;
    }

    internal IReadOnlyList<Member> Members => _members;
    internal long Expanded => _budget.Expanded;
    internal long Work => _budget.Work;
    internal long PendingFooterWork => _footerCheck == FooterCheck.Pending ? _footerWork : 0;

    internal long MemberWork(int ordinal) => _members[ordinal].ReadWork;

    private void Index(CancellationToken token, bool? expectedNewNaming) {
        Member? pending = null;
        int firstFlags = 0;
        for (int index = 0; index < _volumes.Length; index++) {
            token.ThrowIfCancellationRequested();
            Volume volume = _volumes[index];
            int flags = ReadMain(volume.Source, token);
            if (index == 0) firstFlags = flags;
            bool volumeFlag = (flags & VolumeFlag) != 0;
            bool newNaming = (flags & NewNaming) != 0;
            bool first = (flags & FirstVolume) != 0;
            if (volumeFlag && expectedNewNaming is bool expected && expected != newNaming)
                throw Invalid("The legacy RAR volume names disagree with its declared naming scheme.");
            if (!volumeFlag && (first || newNaming || _volumes.Length != 1) ||
                index != 0 && (first || !volumeFlag || (flags & (NewNaming | SolidArchive)) != (firstFlags & (NewNaming | SolidArchive))) ||
                index == 0 && newNaming && !first)
                throw Invalid("The legacy RAR main headers do not describe an ordered volume set.");
            bool needsSuccessor = IndexVolume(volume, index, volumeFlag, ref pending, token);
            // End-less old sets predate the first-volume flag. The qualified footer-bearing sets use it.
            if (volumeFlag && volume.Trailer != null && (firstFlags & FirstVolume) == 0)
                throw Invalid("The legacy RAR set does not begin with a marked first volume.");
            if (volume.Trailer is Footer footer && footer.Crc.HasValue)
                ArchiveLimits.Add(ref _footerWork, footer.Offset, _limits.Input, nameof(ArchiveExtractionOptions.MaxInputBytes));
            if (volumeFlag && volume.Trailer == null && (newNaming || (firstFlags & FirstVolume) != 0))
                throw Invalid("The legacy RAR volume is missing its end header.");
            if (needsSuccessor != (index + 1 < _volumes.Length))
                throw Invalid(needsSuccessor ? "A required legacy RAR successor volume is missing." :
                    "An unexpected volume follows the end of the legacy RAR set.");
        }
        ProbeVersion29Members(firstFlags, token);
        _paths = null;
        token.ThrowIfCancellationRequested();
    }

    private bool IndexVolume(Volume volume, int volumeIndex, bool volumeFlag, ref Member? pending, CancellationToken token) {
        Stream source = volume.Source;
        bool awaitingInitialPart = pending != null;
        bool containsOpenPart = false;
        while (source.Position < source.Length) {
            token.ThrowIfCancellationRequested();
            long offset = source.Position;
            byte[] header = ReadHeader(source, token);
            if (header[2] == EndHeader) {
                if (source.Position != source.Length) throw Invalid("Bytes follow the legacy RAR end header.");
                volume.Trailer = ReadFooter(header, offset, volumeIndex);
                break;
            }
            if (header[2] != FileHeader)
                throw new NotSupportedException($"Legacy RAR block type 0x{header[2]:x2} is unsupported.");
            if (containsOpenPart)
                throw Invalid("A split legacy RAR part is followed by another file in the same volume.");
            FileRecord file = ReadFile(header, source);
            if (!volumeFlag && (file.StartsContinuation || file.HasContinuation))
                throw Invalid("A legacy RAR split member was declared outside a volume set.");
            if (file.StartsContinuation != (pending != null))
                throw Invalid("The legacy RAR continuation flag disagrees with the previous volume.");
            if (pending == null) {
                ArchiveLimits.Check(_members.Count + 1L, _limits.Entries, nameof(ArchiveExtractionOptions.MaxEntryCount));
                _limits.Operation.AdmitEntries(1);
                string relative = file.Name.Replace('\\', '/');
                if (_paths != null) relative = file.IsDirectory ? _paths.AddDirectory(file.Name) : _paths.Add(file.Name);
                pending = new Member(file, relative);
                _members.Add(pending);
            } else if (!pending.Identity.Matches(file)) {
                throw Invalid("A legacy RAR continuation does not match the initial file header.");
            }
            pending.AddPart(new Part(volumeIndex, source.Position, file.Packed, file.Crc, file.HasContinuation));
            source.Position += file.Packed;
            containsOpenPart = file.HasContinuation;
            awaitingInitialPart = false;
            if (!containsOpenPart) {
                if (pending.Method == Stored && pending.PackedLength != pending.Length)
                    throw Invalid("A stored legacy RAR member has inconsistent packed and decoded lengths.");
                pending = null;
            }
        }
        if (awaitingInitialPart)
            throw Invalid("A legacy RAR volume lacks the expected first continuation record.");
        bool hasNext = volume.Trailer?.HasNext ?? containsOpenPart;
        if (hasNext && !volumeFlag || containsOpenPart && !hasNext)
            throw Invalid("The legacy RAR end header contradicts its volume or split flags.");
        return hasNext;
    }

    internal void EnsureFooterChecks(CancellationToken token) {
        token.ThrowIfCancellationRequested();
        RejectInvalidFooter();
        if (_footerCheck == FooterCheck.Valid) return;
        _budget.Charge(0, _footerWork);
        CheckFooters(token);
    }

    private void CheckFooters(CancellationToken token) {
        if (_footerCheck == FooterCheck.Valid) return;
        byte[]? buffer = null;
        foreach (Volume volume in _volumes) {
            token.ThrowIfCancellationRequested();
            if (volume.Trailer is not Footer footer || footer.Crc is not uint expected) continue;
            uint actual = OfficeCrc32.Begin();
            buffer ??= new byte[65536];
            ReadPart(volume.Source, 0, footer.Offset, buffer, ref actual, token);
            token.ThrowIfCancellationRequested();
            if (OfficeCrc32.Complete(actual) != expected) {
                _footerCheck = FooterCheck.Invalid;
                throw Invalid(InvalidFooterChecksum);
            }
        }
        token.ThrowIfCancellationRequested();
        _footerCheck = FooterCheck.Valid;
    }

    private void RejectInvalidFooter() {
        if (_footerCheck == FooterCheck.Invalid) throw Invalid(InvalidFooterChecksum);
    }

    internal byte[] ReadMember(int ordinal, CancellationToken token) {
        if (HasSolidGroups) return ReadSelectedPayloads(PlanSelection(new[] { ordinal }, token), token)[ordinal];
        Member member = _members[ordinal];
        ArchiveLimits.Check(member.Length, int.MaxValue, nameof(ArchiveDecompressionOptions.MaxEntryBytes));
        PrepareRead(member, token);
        var bytes = new byte[(int)member.Length];
        using var output = new MemoryStream(bytes, writable: true);
        Transfer(member, output, token);
        return bytes;
    }

    internal void CopyMember(int ordinal, Stream privateOutput, CancellationToken token) {
        if (HasSolidGroups) {
            CopySelectedPayloads(PlanSelection(new[] { ordinal }, token), (_, copy) => copy(privateOutput), token);
            return;
        }
        Member member = _members[ordinal];
        PrepareRead(member, token);
        Transfer(member, privateOutput, token);
    }

    private void PrepareRead(Member member, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        member.EnsureReadable();
        _limits.CheckEntry(member.Length);
        RejectInvalidFooter();
        ArchiveLimits.Check(member.Length, _limits.Expanded - _budget.Expanded, nameof(ArchiveExtractionOptions.MaxExpandedBytes));
        long work = PendingFooterWork;
        ArchiveLimits.Add(ref work, member.ReadWork, _limits.DecompressionWork.MaxBytes - _budget.Work,
            nameof(ArchiveExtractionOptions.MaxDecompressionWorkBytes));
        _budget.Charge(member.Length, work, selected: member.Length);
        CheckFooters(token);
    }

    private void Transfer(Member member, Stream output, CancellationToken token) {
        if (member.Version29Decoder is { } decoder) {
            CopyVersion29Member(member, decoder, output, token);
            return;
        }
        uint fileCrc = OfficeCrc32.Begin();
        var buffer = new byte[(int)Math.Min(65536, Math.Max(1, member.Length))];
        foreach (Part part in member.Parts) {
            token.ThrowIfCancellationRequested();
            uint partCrc = OfficeCrc32.Begin();
            Stream source = _volumes[part.Volume].Source;
            source.Position = part.Offset;
            long remaining = part.Length;
            while (remaining > 0) {
                int count = (int)Math.Min(buffer.Length, remaining);
                Fill(source, buffer, 0, count, token);
                fileCrc = OfficeCrc32.Append(fileCrc, buffer, 0, count);
                if (part.FollowedByPart) partCrc = OfficeCrc32.Append(partCrc, buffer, 0, count);
                output.Write(buffer, 0, count);
                remaining -= count;
            }
            uint actual = OfficeCrc32.Complete(part.FollowedByPart ? partCrc : fileCrc);
            if (part.Crc != actual)
                throw Invalid(part.FollowedByPart ? "The legacy RAR split part checksum does not match." :
                    "The legacy RAR member checksum does not match.");
        }
        token.ThrowIfCancellationRequested();
    }

    private static void ReadPart(Stream source, long offset, long length, byte[] buffer,
        ref uint crc, CancellationToken token) {
        source.Position = offset;
        while (length > 0) {
            int count = (int)Math.Min(length, buffer.Length);
            Fill(source, buffer, 0, count, token);
            crc = OfficeCrc32.Append(crc, buffer, 0, count);
            length -= count;
        }
    }

    private sealed class Volume {
        internal Volume(Stream source) => Source = source;
        internal Stream Source { get; }
        internal Footer? Trailer { get; set; }
    }

    internal sealed class Member {
        private readonly List<Part> _parts = new();
        internal FileRecord Identity { get; }

        internal Member(FileRecord identity, string relativePath) {
            Identity = identity;
            RelativePath = relativePath;
        }

        internal string Name => Identity.Name;
        internal string RelativePath { get; }
        internal long Length => Identity.Unpacked;
        internal long PackedLength { get; private set; }
        internal byte Method => Identity.Method;
        internal int? UnixMode => Identity.Host == 3 ? (int)(Identity.Attributes & 0x0fff) : null;
        internal bool IsDirectory => Identity.IsDirectory;
        internal bool CanRead => StructuralIssue == null && (Version29Decoder != null || SolidContinuation ||
            !IsDirectory && Method == Stored && Identity.Version == VerifiedStoredVersion);
        internal Rar29Decoder? Version29Decoder { get; set; }
        internal int SolidGroupOrdinal { get; set; } = -1;
        internal int SolidPreviousOrdinal { get; set; } = -1;
        internal bool SolidContinuation { get; set; }
        internal string? UnsupportedReason { get; set; }
        internal string? StructuralIssue { get; set; }
        private long IntermediatePackedBytes => PackedLength - _parts[_parts.Count - 1].Length;
        internal long ReadWork => Version29Decoder is { } decoder
            ? checked(PackedLength - decoder.PrefixBits / 8 + Length + IntermediatePackedBytes)
            : SolidContinuation ? checked(PackedLength + Length + IntermediatePackedBytes) : PackedLength;
        internal IReadOnlyList<Part> Parts => _parts;

        internal void EnsureReadable() {
            if (StructuralIssue is { } issue) throw Invalid(issue);
            if (!CanRead) throw new NotSupportedException(UnsupportedReason ?? $"The legacy RAR method or unpack version is unsupported for member '{Name}'.");
        }

        internal void AddPart(Part part) {
            if (part.Length > long.MaxValue - PackedLength) throw Invalid("The legacy RAR packed size overflows.");
            PackedLength += part.Length;
            if (Method == Stored && PackedLength > Length)
                throw Invalid("A stored legacy RAR member exceeds its declared decoded size.");
            _parts.Add(part);
        }
    }

    internal readonly record struct Part(int Volume, long Offset, long Length, uint Crc, bool FollowedByPart);

    private enum FooterCheck { Pending, Valid, Invalid }
}

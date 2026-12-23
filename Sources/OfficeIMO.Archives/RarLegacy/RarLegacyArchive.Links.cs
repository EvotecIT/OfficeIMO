namespace OfficeIMO.Archives.RarLegacy;

internal sealed partial class RarLegacyArchive {
    /// <summary>The target of a symbolic link for the listing, or null when it would need a solid predecessor or is longer
    /// than a path can be. Extraction reads those with their group and applies the limits.</summary>
    internal string? ReadListedLinkTarget(int ordinal, CancellationToken token) {
        Member member = _members[ordinal];
        if (member.SolidPreviousOrdinal >= 0 || member.Length == 0 || member.Length > MaximumTargetBytes
            || member.Length > _limits.Expanded - _budget.Expanded) return null;
        long work = member.ReadWork + KeyWork(ordinal, new HashSet<string>(StringComparer.Ordinal));
        if (!_budget.Allows(member.Length, work)) return null;
        // The listing leaves out a target that needs more than a limit allows. Extracting the link still reports the limit.
        try { return ReadLinkTarget(member, CopyListed); }
        catch (OfficeLimitExceededException) { return null; }

        void CopyListed(Stream output) {
            _budget.Charge(member.Length, member.ReadWork);
            if (member.SolidGroupOrdinal < 0) Transfer(member, output, token);
            else CopySolidVersion29Member(member, new Rar29Decoder.SolidState(member.Identity.DictionaryBytes, member.Length, _budget.MaximumWindow), output, token);
        }
    }

    /// <summary>Reads a verified link target. Its bytes have no recorded encoding, and a backslash is an ordinary character.</summary>
    internal string ReadLinkTarget(Member member, Action<Stream> copy) {
        ArchiveLimits.Check(member.Length, MaximumTargetBytes, nameof(ArchiveExtractionOptions.MaxPathLength));
        var target = new MemoryStream();
        copy(target);
        return RarLegacyNames.DecodeBytes(target.GetBuffer(), 0, (int)target.Length, _limits.ZipLegacyCodePage, "link target");
    }

    // A character takes at most four bytes.
    private long MaximumTargetBytes => 4L * _limits.PathLength;
}

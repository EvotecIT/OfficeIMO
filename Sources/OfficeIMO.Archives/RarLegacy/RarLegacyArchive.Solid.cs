namespace OfficeIMO.Archives.RarLegacy;

internal sealed partial class RarLegacyArchive {
    internal bool HasSolidGroups { get; private set; }

    /// <summary>Identifies the data group needed to read the member. Interleaved Store remains independent.</summary>
    internal int ReadGroup(int ordinal) {
        int group = _members[ordinal].SolidGroupOrdinal;
        return group < 0 ? ordinal : group;
    }

    private void IndexSolidVersion29Groups(CancellationToken token) {
        HasSolidGroups = true;
        int group = -1, previous = -1;
        // The first member of the group that can't be read. Every later message names it.
        Member? stop = null;
        for (int ordinal = 0; ordinal < _members.Count; ordinal++) {
            token.ThrowIfCancellationRequested();
            Member member = _members[ordinal];
            // Directories, links and stored files stay outside the chain, whether or not they carry the solid flag.
            if (member.IsDirectory || member.Method == Stored) continue;
            if (!member.Identity.HasSolidDependency) {
                member.SolidGroupOrdinal = group = previous = ordinal;
                stop = null;
                if (HasVersion29Envelope(member)) ProbeVersion29Member(member, token);
                continue;
            }
            if (previous < 0) {
                member.StructuralIssue = "The first compressed legacy RAR member declares a solid dependency without a group start.";
                continue;
            }

            member.SolidGroupOrdinal = group;
            member.SolidPreviousOrdinal = previous;
            Member predecessor = _members[previous];
            member.RequiresPassword |= predecessor.RequiresPassword;
            if (predecessor.StructuralIssue != null)
                member.StructuralIssue = "A required legacy RAR solid predecessor has invalid compressed metadata.";
            else if (predecessor.CanRead)
                member.SolidContinuation = HasVersion29Envelope(member);
            else {
                stop ??= predecessor;
                member.UnsupportedReason = SolidDependency(member, stop,
                    stop.UnsupportedReason ?? "That member's compression is not supported.");
            }
            previous = ordinal;
        }
    }

    private static string SolidDependency(Member member, Member predecessor, string reason) =>
        $"The legacy RAR member '{member.Name}' can't be read, because it continues the solid group of '{predecessor.Name}'. {reason}";
}

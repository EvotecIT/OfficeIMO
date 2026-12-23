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
        for (int ordinal = 0; ordinal < _members.Count; ordinal++) {
            token.ThrowIfCancellationRequested();
            Member member = _members[ordinal];
            if (member.IsDirectory || !member.Identity.HasSolidDependency) {
                group = previous = -1;
                if (member.IsDirectory || member.Method == Stored) continue;
                member.SolidGroupOrdinal = group = previous = ordinal;
                if (HasVersion29Envelope(member)) ProbeVersion29Member(member, token);
                continue;
            }
            if (previous < 0) {
                if (ordinal == 0) member.StructuralIssue = "The first legacy RAR member declares a solid dependency without a group start.";
                continue;
            }
            if (member.Method == Stored) {
                // Only the ordinary checked Store record has verified continuation semantics.
                if (!member.CanRead || (member.Identity.Flags & ~NeutralFileFlags) != (LongBlock | SolidFile)) group = previous = -1;
                continue;
            }

            member.SolidGroupOrdinal = group;
            member.SolidPreviousOrdinal = previous;
            Member predecessor = _members[previous];
            member.RequiresPassword |= predecessor.RequiresPassword;
            if (predecessor.StructuralIssue != null)
                member.StructuralIssue = "A required legacy RAR solid predecessor has invalid compressed metadata.";
            else
                member.SolidContinuation = predecessor.CanRead && HasVersion29Envelope(member);
            previous = ordinal;
        }
    }
}

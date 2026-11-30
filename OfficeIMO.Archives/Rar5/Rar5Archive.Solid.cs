namespace OfficeIMO.Archives.Rar5;

internal sealed partial class Rar5Archive {
    private Member? _solidPrevious;
    private string? _solidBarrier;

    private void TrackSolidContext(Member member) {
        if (member.Fields.Method == 0) {
            if (!member.ContinuesSolid)
                BreakSolidContext("The RAR5 solid continuation crosses a stored file with a clear solid bit.");
            return;
        }

        if (!member.ContinuesSolid) {
            _solidPrevious = member;
            _solidBarrier = null;
            return;
        }

        Member? previous = _solidPrevious;
        _solidPrevious = member;
        if (previous == null) {
            member.MissingSolidPredecessor = _solidBarrier == null;
            member.SolidIssue = _solidBarrier ?? "The RAR5 solid member has no preceding compressed group.";
            return;
        }
        if (previous.MissingSolidPredecessor) {
            member.MissingSolidPredecessor = true;
            member.SolidIssue = previous.SolidIssue;
            return;
        }
        if (previous.UnsupportedReason != null) {
            member.SolidIssue = "The RAR5 solid continuation depends on an unsupported preceding member.";
            return;
        }
        Member starter = previous.SolidStart ?? previous;
        if (member.Fields.Dictionary > starter.Fields.Dictionary) {
            member.SolidIssue = "The RAR5 solid continuation declares a dictionary larger than its group starter.";
            return;
        }
        member.SolidStart = starter;
        member.SolidPrevious = previous;
        starter.HasSolidDependents = true;
    }

    private void BreakSolidContext(string reason) {
        if (_solidPrevious == null) return;
        _solidPrevious = null;
        _solidBarrier = reason;
    }

    internal int ReadGroup(int ordinal) => _members[ordinal].SolidStart?.Ordinal ?? ordinal;

    internal string? StructuralIssue(int ordinal) {
        Member member = _members[ordinal];
        return member.MissingSolidPredecessor ? member.SolidIssue : null;
    }

    internal int? SharedSolidGroup(int ordinal) {
        Member member = _members[ordinal];
        return member.SolidStart?.Ordinal ?? (member.HasSolidDependents ? ordinal : null);
    }
}

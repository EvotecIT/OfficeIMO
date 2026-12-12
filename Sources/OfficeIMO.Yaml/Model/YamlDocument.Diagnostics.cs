namespace OfficeIMO.Yaml;

public sealed partial class YamlDocument {
    // Defer formatting the first merge and shared-edit notes until requested. Capture
    // the original name and offsets, since an edit can rename or detach the anchor.
    private sealed class PendingNotes {
        public int MergeOffset = -1;
        public string? Anchor;
        public int AnchorOffset = -1;
        public bool Shared;
    }

    private PendingNotes? _pendingNotes;

    internal void NoteMergeKey(int offset) {
        if (_diagnostics is null && _pendingNotes is null) {
            _pendingNotes = new PendingNotes { MergeOffset = offset };
        } else {
            AddDiagnostic(MergeNote(offset));
        }
    }

    internal void NoteSharedEdit(YamlNode anchored) {
        bool first = _firstSharedEdit is null;
        if (first) _firstSharedEdit = anchored;
        else if (ReferenceEquals(_firstSharedEdit, anchored) ||
            !(_additionalSharedEdits ??= new HashSet<YamlNode>()).Add(anchored)) return;
        int offset = anchored.HasSourceSpan ? anchored._start : -1;
        if (first && _diagnostics is null) {
            PendingNotes notes = _pendingNotes ??= new PendingNotes();
            notes.Shared = true;
            notes.Anchor = anchored.Anchor;
            notes.AnchorOffset = offset;
        } else {
            AddDiagnostic(SharedNote(anchored.Anchor, offset, first));
        }
    }

    internal void AddDiagnostic(OfficeDiagnostic diagnostic) {
        FlushNotes();
        (_diagnostics ??= new List<OfficeDiagnostic>()).Add(diagnostic);
    }

    // Reading a document concurrently is supported. Publish the entire list before
    // clearing the pending reference. Once exposed, the list receives edits in order.
    private void FlushNotes() {
        PendingNotes? notes = Volatile.Read(ref _pendingNotes);
        if (notes is null) return;
        lock (notes) {
            if (_pendingNotes is null) return;
            var list = new List<OfficeDiagnostic>();
            if (notes.MergeOffset >= 0) list.Add(MergeNote(notes.MergeOffset));
            if (notes.Shared) list.Add(SharedNote(notes.Anchor, notes.AnchorOffset, true));
            _diagnostics = list;
            Volatile.Write(ref _pendingNotes, null);
        }
    }

    private OfficeDiagnostic MergeNote(int offset) {
        string position = FindPosition(offset).ToString();
        return new OfficeDiagnostic(OfficeDiagnosticCodes.YamlMergeKeyWithoutDirective, OfficeDiagnosticSeverity.Information,
            "The document uses '<<' merge keys, such as the one at " + position + ", without a %YAML 1.1 directive; they were resolved as YAML 1.1 and common tools resolve them. Load with Strict to read '<<' as an ordinary key.",
            position, "YAML");
    }

    private OfficeDiagnostic SharedNote(string? anchor, int offset, bool first) {
        string? location = offset < 0 ? null : (first ? FindPosition(offset) : GetPosition(offset)).ToString();
        string message = "The edit changes the node anchored as &" + anchor
            + (location is null ? string.Empty : " at " + location)
            + ", which aliases share; every alias sees the change.";
        return new OfficeDiagnostic(OfficeDiagnosticCodes.YamlAliasedNodeEdited, OfficeDiagnosticSeverity.Information, message, location, "YAML");
    }
}

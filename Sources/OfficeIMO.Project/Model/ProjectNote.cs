namespace OfficeIMO.Project;

internal interface IProjectNoteOwner {
    int Uid { get; }
    string? Notes { get; set; }
    ref ProjectNote Note { get; }
}

internal struct ProjectNote {
    internal string? Text;
    internal ProjectNativeNotes? Native;
    internal bool Unreadable;
    internal long Revision;

    internal void SetText(ProjectEntity owner, string? value) {
        bool reusingClearedText = Text == null && value != null && Native?.Text == value;
        owner.Set(ref Text, value);
        // Keep the imported paragraph layout until a deletion commits, but never revive cleared formatting.
        if (reusingClearedText || (value == null && Native != null && Revision > 0)) {
            Native = null;
            Revision++;
        }
    }

    internal void SetRich(ProjectEntity owner, OfficeIMO.Rtf.RtfDocument notes, CancellationToken token) {
        owner.EnsureAttached();
        ArgumentNullException.ThrowIfNull(notes);
        if (Unreadable) throw new NotSupportedException("An unreadable native note cannot be replaced.");
        var replacement = ProjectNativeNotes.FromRichText(notes, token);
        Text = replacement.Text;
        Native = replacement;
        Revision++;
        owner.Document.Touch(false);
    }

    internal readonly OfficeIMO.Rtf.RtfDocument? ReadRich(CancellationToken token) =>
        Native is { } native && StringComparer.Ordinal.Equals(Text, native.Text) ? native.ReadDocument(token) : null;

    internal readonly object? Snapshot => Revision == 0 || Text == null ? (object?)Text : (Text, Revision);
}

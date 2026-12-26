namespace OfficeIMO.Email.Store;

/// <summary>Kinds of documents in a mail file or address book.</summary>
internal enum NsfNoteKind { Other, Message, Appointment, Task, Contact, Group }

/// <summary>Joins the notes of each repeating calendar entry and leaves out those that Notes does not show.</summary>
/// <remarks>
/// A repeating entry has a parent with the dates it was created with, and a note for each group of occurrences that are the
/// same. They share the value of <c>ApptUNID</c>. Only entries with <c>CalendarDateTime</c> are in the calendar: a parent, a
/// declined and a deleted entry have none.
/// </remarks>
internal sealed class NsfCalendarIndex {
    private const int MaximumFieldBytes = 256 * 1024;
    // More notes than an entry can have occurrences are damage, and all of them would be opened together.
    private const int MaximumNotes = NsfCalendarProjection.MaximumOccurrences;

    private readonly Dictionary<string, List<uint>> _series = new Dictionary<string, List<uint>>(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<uint, List<uint>> _notes = new Dictionary<uint, List<uint>>();
    private readonly Dictionary<uint, uint> _items = new Dictionary<uint, uint>();
    private readonly Dictionary<string, uint> _parents = new Dictionary<string, uint>(StringComparer.OrdinalIgnoreCase);

    /// <summary>Number of entries that are not in the calendar.</summary>
    internal long HiddenCount { get; private set; }

    /// <summary>Adds a calendar note. Returns true for the first one of an entry, under which the entry is listed.</summary>
    internal bool Add(NsfNote note, NsfNoteKind kind, CancellationToken cancellationToken) {
        var fields = new NsfFields(note, MaximumFieldBytes, cancellationToken);
        bool isRepeating;
        string? identity;
        try {
            isRepeating = NsfCalendarProjection.IsRepeating(fields);
            identity = isRepeating ? fields.Text("ApptUNID") : null;
        } catch (OfficeLimitExceededException) {
            // Reading the entry reports the limit.
            isRepeating = false;
            identity = null;
        }
        if (kind == NsfNoteKind.Task) {
            // Occurrences of a task that differ are separate tasks, because each has its own state.
            if (!isRepeating || HasValue(note, "RepeatInstanceDates") || !HasValue(note, "RepeatDates")) return true;
            HiddenCount++;
            return false;
        }
        if (!HasValue(note, "CalendarDateTime")) {
            if (identity == null || _parents.ContainsKey(identity)) HiddenCount++;
            else _parents.Add(identity, note.Identifier);
            return false;
        }
        if (identity == null) return true;
        if (_series.TryGetValue(identity, out List<uint>? notes)) {
            notes.Add(note.Identifier);
            _items.Add(note.Identifier, notes[0]);
            return false;
        }
        _series.Add(identity, notes = new List<uint>(1) { note.Identifier });
        _notes.Add(note.Identifier, notes);
        return true;
    }

    /// <summary>Adds the parent to the notes of each entry, and counts those without an occurrence in the calendar.</summary>
    internal void Complete() {
        foreach (KeyValuePair<string, uint> parent in _parents) {
            if (!_series.TryGetValue(parent.Key, out List<uint>? notes)) {
                HiddenCount++;
                continue;
            }
            notes.Add(parent.Value);
            _items.Add(parent.Value, notes[0]);
        }
    }

    /// <summary>All notes of the entry that is listed under this one. The parent is the last one.</summary>
    internal IReadOnlyList<uint> NotesOf(uint identifier) {
        if (!_notes.TryGetValue(identifier, out List<uint>? notes)) return new[] { identifier };
        return notes.Count <= MaximumNotes + 1 ? notes : throw NsfSource.Invalid("A calendar entry has too many occurrences.");
    }

    /// <summary>The note under which the entry of this note is listed.</summary>
    internal uint ItemOf(uint identifier) => _items.TryGetValue(identifier, out uint item) ? item : identifier;

    internal static bool HasValue(NsfNote note, string name) => note.Items.Any(item => item.Is(name) && !item.IsPlaceholder && item.HasContent);
}

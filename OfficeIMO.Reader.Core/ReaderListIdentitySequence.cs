using System.Globalization;

namespace OfficeIMO.Reader;

/// <summary>
/// Assigns <see cref="OfficeDocumentBlock.ListId"/> values for sources that have list items but no list object.
/// Consecutive items form one list until <see cref="Break"/>; an item deeper than the open list starts a nested list,
/// and a shallower one returns to the list it closes back to.
/// </summary>
internal sealed class ReaderListIdentitySequence {
    private readonly string _prefix;
    private readonly List<(int Level, string Id)> _open = new();
    private int _count;

    internal ReaderListIdentitySequence(string prefix) {
        _prefix = prefix;
    }

    /// <summary>Ends the open lists, so the next item starts a new one.</summary>
    internal void Break() => _open.Clear();

    /// <summary>Returns the list identity for the next item.</summary>
    /// <param name="level">Item nesting level; null keeps the current level.</param>
    /// <param name="restart">True when the item explicitly starts a new list at its level.</param>
    internal string Next(int? level, bool restart = false) {
        int itemLevel = level ?? (_open.Count > 0 ? _open[_open.Count - 1].Level : 0);
        while (_open.Count > 1 && _open[_open.Count - 1].Level > itemLevel) _open.RemoveAt(_open.Count - 1);
        if (_open.Count == 1 && itemLevel < _open[0].Level) {
            // The first item of a list sets its level; a shallower item still belongs to the same list.
            _open[0] = (itemLevel, _open[0].Id);
        }
        if (restart && _open.Count > 0 && _open[_open.Count - 1].Level == itemLevel) _open.RemoveAt(_open.Count - 1);
        if (_open.Count == 0 || itemLevel > _open[_open.Count - 1].Level) {
            _open.Add((itemLevel, _prefix + "list-" + (_count++).ToString("D4", CultureInfo.InvariantCulture)));
        }
        return _open[_open.Count - 1].Id;
    }
}

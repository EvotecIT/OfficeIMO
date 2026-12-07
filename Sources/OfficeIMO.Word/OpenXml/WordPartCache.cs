using System.Runtime.CompilerServices;

namespace OfficeIMO.Word.OpenXml;

/// <summary>
/// A value read from a part, kept with the part's view until the part is replaced or its markup edited. A document keeps
/// one package view for its lifetime, so a value keyed by the view alone would outlive edits such as a style import.
/// </summary>
internal sealed class WordPartCache<T> {
    private readonly ConditionalWeakTable<WordPartView, Holder> _byPart = new();
    private readonly Func<WordPartView, T> _read;

    internal WordPartCache(Func<WordPartView, T> read) => _read = read;

    internal T Get(WordPartView part) {
        Holder holder = _byPart.GetValue(part, static _ => new Holder());
        Entry? entry = Volatile.Read(ref holder.Current);
        object? state = part.ContentState(out int version);
        if (entry != null && ReferenceEquals(entry.State, state) && entry.Version == version) return entry.Value;

        T value = _read(part);
        // Reading can parse the part, which changes how it is held; the entry records the state after the read.
        state = part.ContentState(out version);
        Volatile.Write(ref holder.Current, new Entry(state, version, value));
        return value;
    }

    private sealed class Holder {
        internal Entry? Current;
    }

    private sealed class Entry {
        internal Entry(object? state, int version, T value) {
            State = state;
            Version = version;
            Value = value;
        }

        internal object? State { get; }
        internal int Version { get; }
        internal T Value { get; }
    }
}

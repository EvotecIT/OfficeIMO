using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// Bounded reuse of successful default ASCII plans for one immutable font, shared by every document that uses it.
/// Results never include custom providers, diagnostic runs, or explicit features.
/// Callers replay usage and coverage callbacks outside the cache lock.
/// </summary>
/// <remarks>
/// A document's tables and paragraphs measure and draw thousands of distinct words, so the cache holds two
/// generations sized for that vocabulary. When the current generation fills it becomes the previous one, and a hit
/// there moves the entry forward. Both dictionaries are made once, at full size, on first use and only cleared
/// afterwards, so turnover allocates nothing.
/// </remarks>
internal sealed class PdfShortTextCache<T> where T : class {
    private const int MaxEntries = 4096;
    private const int MaximumGlyphs = 32_768;
    private readonly object _lock = new();
    private Generation? _current;
    private Generation? _previous;

    internal static bool IsEligible(string text, PdfTextShapingOptions options) {
        if (options.ParagraphBidiLevels != null || options.RetainPresentationForms) return false;
        if (text.Length == 0 || text.Length > 256 || options.ShapingProvider != null || options.PreservesPaintedGlyphs ||
            options.ShapingMode != PdfTextShapingMode.OpenTypeLigatures || !options.FeatureSettings.IsDefault ||
            !options.RecordGlyphUsage || !options.ThrowOnMissingGlyph || options.SkipLayoutControls ||
            options.ReportControlCharacters ||
            (options.Direction != OfficeTextDirection.Auto && options.Direction != OfficeTextDirection.LeftToRight)) return false;
        foreach (char character in text) if (character < 32 || character > 126) return false;
        return true;
    }

    internal bool TryGet(string text, PdfTextShapingOptions options, out T value) {
        var key = (text, options.Language, options.Direction);
        lock (_lock) {
            if (_current != null) {
                if (_current.Entries.TryGetValue(key, out Entry entry)) {
                    value = entry.Value;
                    return true;
                }
                if (_previous!.Entries.TryGetValue(key, out entry)) {
                    AddLocked(key, entry);
                    value = entry.Value;
                    return true;
                }
            }
        }
        value = null!;
        return false;
    }

    internal void Add(string text, PdfTextShapingOptions options, T value, int glyphs) {
        if (glyphs > MaximumGlyphs) return;
        var key = (text, options.Language, options.Direction);
        lock (_lock) {
            if (_current != null && _current.Entries.ContainsKey(key)) return;
            AddLocked(key, new Entry(value, glyphs));
        }
    }

    private void AddLocked((string Text, string? Language, OfficeTextDirection Direction) key, Entry entry) {
        if (_current == null) {
            _current = new Generation();
            _previous = new Generation();
        } else if (_current.Entries.Count >= MaxEntries || _current.Glyphs + entry.Glyphs > MaximumGlyphs) {
            Generation emptied = _previous!;
            emptied.Entries.Clear();
            emptied.Glyphs = 0;
            _previous = _current;
            _current = emptied;
        }
        _current.Entries[key] = entry;
        _current.Glyphs += entry.Glyphs;
    }

    private sealed class Generation {
        internal readonly Dictionary<(string Text, string? Language, OfficeTextDirection Direction), Entry> Entries =
            new(MaxEntries, KeyComparer.Instance);
        internal int Glyphs;
    }

    // The same equality as the default tuple comparer, without its per-field generic comparer dispatch, which
    // .NET Framework does not devirtualize.
    private sealed class KeyComparer : IEqualityComparer<(string Text, string? Language, OfficeTextDirection Direction)> {
        internal static readonly KeyComparer Instance = new();

        public bool Equals((string Text, string? Language, OfficeTextDirection Direction) x,
            (string Text, string? Language, OfficeTextDirection Direction) y) =>
            x.Direction == y.Direction && string.Equals(x.Text, y.Text, StringComparison.Ordinal)
            && string.Equals(x.Language, y.Language, StringComparison.Ordinal);

        public int GetHashCode((string Text, string? Language, OfficeTextDirection Direction) key) =>
            unchecked(StringComparer.Ordinal.GetHashCode(key.Text) * 31
                + (key.Language == null ? 0 : StringComparer.Ordinal.GetHashCode(key.Language)) * 7 + (int)key.Direction);
    }

    private readonly struct Entry {
        internal Entry(T value, int glyphs) {
            Value = value; Glyphs = glyphs;
        }
        internal T Value { get; }
        internal int Glyphs { get; }
    }
}

/// <summary>Nominal measurement and its exact glyph-usage effects, including substitution continuations.</summary>
internal sealed class PdfMeasuredText {
    internal PdfMeasuredText(int advance, List<(int GlyphId, string Unicode)> usage) {
        Advance = advance; Usage = usage.ToArray();
    }
    internal int Advance { get; }
    internal (int GlyphId, string Unicode)[] Usage { get; }
    internal void ReplayUsage(Action<int, string> record) {
        foreach (var glyph in Usage) record(glyph.GlyphId, glyph.Unicode);
    }
}

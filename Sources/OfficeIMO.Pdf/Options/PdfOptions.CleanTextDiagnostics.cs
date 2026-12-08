using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfCreateOptions {
    private CleanDiagnosedTextSet? _cleanDiagnosedTexts;

    /// <summary>
    /// Layout measures the same words many times while wrapping, sizing columns and painting. Text whose embedded-font
    /// encoding and shaping analysis found nothing is remembered for these options, so it is analysed once. A result
    /// depends only on the text, the font program and the shaping inputs in the key; text with findings is never
    /// remembered and is analysed, reported and rejected every time. Width measurement and text encoding run different
    /// shaping checks, so each remembers its own results.
    /// </summary>
    /// <remarks>
    /// Only a document's own options snapshot and the copies made from it fill this set. A caller's options instance
    /// reused for many documents never does, because <see cref="Clone"/> starts each snapshot without one.
    /// </remarks>
    internal bool IsCleanDiagnosedText(string text, object fontProgram, OfficeTextFeatureSettings? features,
        OfficeTextDirection direction, bool preservesPaintedGlyphs, bool measuring) =>
        Volatile.Read(ref _cleanDiagnosedTexts)?.Contains(new CleanDiagnosedText(text, fontProgram, features, direction, preservesPaintedGlyphs, measuring)) == true;

    internal void RecordCleanDiagnosedText(string text, object fontProgram, OfficeTextFeatureSettings? features,
        OfficeTextDirection direction, bool preservesPaintedGlyphs, bool measuring) {
        if (text.Length > CleanDiagnosedTextSet.MaximumTextLength) return;
        LazyInitializer.EnsureInitialized(ref _cleanDiagnosedTexts)!
            .Add(new CleanDiagnosedText(text, fontProgram, features, direction, preservesPaintedGlyphs, measuring));
    }

    internal int CleanDiagnosedTextCount => Volatile.Read(ref _cleanDiagnosedTexts)?.Count ?? 0;

    /// <summary>
    /// Bounded by entries and characters. Frame copies of the options share it, so it is safe for concurrent use; lookups,
    /// made for every measured word, take no lock. Once a bound is reached the set starts again empty.
    /// </summary>
    private sealed class CleanDiagnosedTextSet {
        internal const int MaximumTextLength = 1024;
        // At this count the dictionary's bucket array stays below the large object heap threshold; regrowing it
        // there would cost full collections in every document that measures this many distinct words.
        private const int MaximumTexts = 2048;
        private const int MaximumCharacters = 262144;
        private System.Collections.Concurrent.ConcurrentDictionary<CleanDiagnosedText, bool> _texts = new();
        private readonly object _resetLock = new();
        private int _count;
        private int _characters;

        internal int Count => Volatile.Read(ref _count);

        internal bool Contains(CleanDiagnosedText text) => Volatile.Read(ref _texts).ContainsKey(text);

        internal void Add(CleanDiagnosedText text) {
            if (Volatile.Read(ref _count) >= MaximumTexts || Volatile.Read(ref _characters) + text.Length > MaximumCharacters) {
                lock (_resetLock) {
                    if (_count >= MaximumTexts || _characters + text.Length > MaximumCharacters) {
                        Volatile.Write(ref _texts, new System.Collections.Concurrent.ConcurrentDictionary<CleanDiagnosedText, bool>());
                        Volatile.Write(ref _count, 0);
                        Volatile.Write(ref _characters, 0);
                    }
                }
            }
            if (Volatile.Read(ref _texts).TryAdd(text, true)) {
                Interlocked.Increment(ref _count);
                Interlocked.Add(ref _characters, text.Length);
            }
        }
    }

    private readonly struct CleanDiagnosedText : IEquatable<CleanDiagnosedText> {
        private readonly string _text;
        private readonly object _fontProgram;
        private readonly OfficeTextFeatureSettings? _features;
        private readonly OfficeTextDirection _direction;
        private readonly bool _preservesPaintedGlyphs;
        private readonly bool _measuring;

        internal CleanDiagnosedText(string text, object fontProgram, OfficeTextFeatureSettings? features,
            OfficeTextDirection direction, bool preservesPaintedGlyphs, bool measuring) {
            _text = text;
            _fontProgram = fontProgram;
            _features = features;
            _direction = direction;
            _preservesPaintedGlyphs = preservesPaintedGlyphs;
            _measuring = measuring;
        }

        internal int Length => _text.Length;

        public bool Equals(CleanDiagnosedText other) =>
            ReferenceEquals(_fontProgram, other._fontProgram) && _direction == other._direction &&
            _preservesPaintedGlyphs == other._preservesPaintedGlyphs && _measuring == other._measuring &&
            string.Equals(_text, other._text, StringComparison.Ordinal) && Equals(_features, other._features);

        public override bool Equals(object? obj) => obj is CleanDiagnosedText other && Equals(other);

        public override int GetHashCode() {
            unchecked {
                int hash = StringComparer.Ordinal.GetHashCode(_text);
                hash = hash * 31 + System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(_fontProgram);
                hash = hash * 31 + (_features?.GetHashCode() ?? 0);
                return hash * 31 + (int)_direction * 4 + (_preservesPaintedGlyphs ? 2 : 0) + (_measuring ? 1 : 0);
            }
        }
    }
}

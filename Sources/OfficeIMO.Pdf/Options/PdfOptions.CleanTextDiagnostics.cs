using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfCreateOptions {
    private const int MaximumCleanDiagnosedTexts = 8192;
    private HashSet<CleanDiagnosedText>? _cleanDiagnosedTexts;

    /// <summary>
    /// Layout measures the same words many times while wrapping, sizing columns and painting. Text whose embedded-font
    /// encoding and shaping analysis found nothing is remembered for these options, so it is analysed once. A result
    /// depends only on the text, the font program and the shaping inputs in the key; text with findings is never
    /// remembered and is analysed, reported and rejected every time. Width measurement and text encoding run different
    /// shaping checks, so each remembers its own results.
    /// </summary>
    internal bool IsCleanDiagnosedText(string text, object fontProgram, OfficeTextFeatureSettings? features,
        OfficeTextDirection direction, bool preservesPaintedGlyphs, bool measuring) =>
        _cleanDiagnosedTexts != null &&
        _cleanDiagnosedTexts.Contains(new CleanDiagnosedText(text, fontProgram, features, direction, preservesPaintedGlyphs, measuring));

    internal void RecordCleanDiagnosedText(string text, object fontProgram, OfficeTextFeatureSettings? features,
        OfficeTextDirection direction, bool preservesPaintedGlyphs, bool measuring) {
        HashSet<CleanDiagnosedText> texts = _cleanDiagnosedTexts ??= new HashSet<CleanDiagnosedText>();
        if (texts.Count >= MaximumCleanDiagnosedTexts) texts.Clear();
        texts.Add(new CleanDiagnosedText(text, fontProgram, features, direction, preservesPaintedGlyphs, measuring));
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

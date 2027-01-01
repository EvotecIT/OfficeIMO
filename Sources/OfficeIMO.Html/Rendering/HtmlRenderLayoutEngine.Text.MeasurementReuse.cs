using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    // Intrinsic sizes, line breaking, vertical text and painting measure the same words again, often one character at
    // a time. A width from the registered faces depends only on the text, the font request and those faces, so it is
    // kept until the face collection changes. Host answers follow the host's own reuse rules and are not kept here.
    private const int MaximumRememberedTextWidths = 16384;
    private const int MaximumRememberedTextWidthLength = 256;
    private OfficeIMO.Core.Internal.OfficeSegmentedDictionary<TextWidthKey, double>? _registeredTextWidths;
    private object? _registeredTextWidthsGeneration;

    private bool TryMeasureRegisteredText(string text, OfficeFontInfo font, OfficeFontFaceDescriptor descriptor, out double width) {
        if (text.Length == 0 || text.Length > MaximumRememberedTextWidthLength)
            return _fonts.TryMeasureText(text, font.Size, font.FamilyName, descriptor, out width);

        var key = new TextWidthKey(text, font.FamilyName, descriptor, font.Size);
        if (ReferenceEquals(_fonts.SelectionGeneration, _registeredTextWidthsGeneration)
            && _registeredTextWidths!.TryGetValue(key, out width)) {
            // A negative width marks text that no registered face can measure.
            if (width >= 0D) return true;
            width = 0D;
            return false;
        }

        bool measured = _fonts.TryMeasureText(text, font.Size, font.FamilyName, descriptor, out width);
        if (!ReferenceEquals(_fonts.SelectionGeneration, _registeredTextWidthsGeneration)) {
            _registeredTextWidths = new OfficeIMO.Core.Internal.OfficeSegmentedDictionary<TextWidthKey, double>();
            _registeredTextWidthsGeneration = _fonts.SelectionGeneration;
        }
        // Tracking can make a width negative; such an answer is measured again each time.
        if (_registeredTextWidths!.Count < MaximumRememberedTextWidths && (!measured || width >= 0D))
            _registeredTextWidths[key] = measured ? width : -1D;
        return measured;
    }

    private readonly struct TextWidthKey : IEquatable<TextWidthKey> {
        private readonly string _text;
        private readonly string _family;
        private readonly OfficeFontFaceDescriptor _face;
        private readonly long _sizeBits;

        internal TextWidthKey(string text, string family, OfficeFontFaceDescriptor face, double size) {
            _text = text;
            _family = family;
            _face = face;
            _sizeBits = BitConverter.DoubleToInt64Bits(size);
        }

        public bool Equals(TextWidthKey other) =>
            _sizeBits == other._sizeBits
            && _face.Equals(other._face)
            && string.Equals(_text, other._text, StringComparison.Ordinal)
            && string.Equals(_family, other._family, StringComparison.Ordinal);

        public override bool Equals(object? obj) => obj is TextWidthKey other && Equals(other);

        public override int GetHashCode() {
            unchecked {
                int hash = StringComparer.Ordinal.GetHashCode(_text);
                hash = (hash * 397) ^ (_family == null ? 0 : StringComparer.Ordinal.GetHashCode(_family));
                return (((hash * 397) ^ _sizeBits.GetHashCode()) * 397) ^ _face.GetHashCode();
            }
        }
    }
}

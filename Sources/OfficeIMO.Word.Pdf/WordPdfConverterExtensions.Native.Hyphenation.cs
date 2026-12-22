using OfficeIMO.Drawing;
using OfficeIMO.Word.OpenXml;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        /// <summary>The document's automatic hyphenation settings, applied per run by its proofing language.</summary>
        private sealed class NativeHyphenation {
            // Word's zone when the document does not state one, and always in the current layout mode, which ignores a stated zone.
            private const double DefaultZone = 18D;
            private readonly Dictionary<string, PdfCore.PdfTextHyphenation?> _languages = new(StringComparer.OrdinalIgnoreCase);
            private readonly string? _defaultLanguage;
            private readonly double _zone;
            private readonly int _limit;
            private readonly bool _skipCapitals;
            private readonly bool? _suppressedByDefault;

            private NativeHyphenation(WordDocument document, string? defaultLanguage) {
                WordSettings settings = document.Settings;
                _defaultLanguage = defaultLanguage;
                _zone = UsesModernNativeWordLayout(document)
                    ? DefaultZone : Math.Max(0D, settings.HyphenationZone?.ToPoints() ?? DefaultZone);
                _limit = settings.ConsecutiveHyphenLimit ?? 0;
                _skipCapitals = settings.DoNotHyphenateCaps;
                _suppressedByDefault = ReadNativeOnOff(WordStyleCatalog.For(document).DocumentDefaultsNode()
                    .WChild("pPrDefault").WChild("pPr").WChild("suppressAutoHyphens"));
            }

            /// <summary>Languages the document hyphenates in Word whose text is left whole here.</summary>
            internal SortedSet<string> UnsupportedLanguages { get; } = new(StringComparer.OrdinalIgnoreCase);

            internal static NativeHyphenation? Create(WordDocument? document, string? defaultLanguage) =>
                document?.Settings is { AutoHyphenation: true } ? new NativeHyphenation(document, defaultLanguage) : null;

            internal PdfCore.PdfTextHyphenation? For(NativeTextSpacing text, WordParagraph run, WordParagraph paragraph, NativeParagraphStyleDefaults styleDefaults, bool? suppressedByTableStyle) {
                if ((ReadNativeDirectParagraphOnOff(paragraph, "suppressAutoHyphens") ?? styleDefaults.SuppressAutoHyphens ??
                    suppressedByTableStyle ?? _suppressedByDefault) == true) return null;
                string? language = text.Language ?? _defaultLanguage;
                if (text.NoProof == true || string.IsNullOrWhiteSpace(language) || string.Equals(language, "x-none", StringComparison.OrdinalIgnoreCase)) return null;
                if (!_languages.TryGetValue(language!, out PdfCore.PdfTextHyphenation? hyphenation)) {
                    hyphenation = OfficeTextHyphenationPatterns.SupportsLanguage(language)
                        ? new PdfCore.PdfTextHyphenation(language!, _zone, _limit, _skipCapitals) : null;
                    _languages.Add(language!, hyphenation);
                }
                if (hyphenation == null && !UnsupportedLanguages.Contains(language!) && run.Text.Any(char.IsLetter)) UnsupportedLanguages.Add(language!);
                return hyphenation;
            }
        }
    }
}

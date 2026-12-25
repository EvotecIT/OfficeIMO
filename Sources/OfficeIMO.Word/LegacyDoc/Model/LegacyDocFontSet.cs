namespace OfficeIMO.Word.LegacyDoc.Model {
    /// <summary>
    /// The fonts a DOC character format names, one for each kind of script. A name that is missing is inherited.
    /// </summary>
    internal sealed class LegacyDocFontSet : IEquatable<LegacyDocFontSet> {
        private LegacyDocFontSet(string? ascii, string? highAnsi, string? eastAsia, string? complexScript) {
            Ascii = ascii;
            HighAnsi = highAnsi;
            EastAsia = eastAsia;
            ComplexScript = complexScript;
        }

        internal string? Ascii { get; }

        internal string? HighAnsi { get; }

        internal string? EastAsia { get; }

        internal string? ComplexScript { get; }

        internal IEnumerable<string> Names => new[] { Ascii, HighAnsi, EastAsia, ComplexScript }
            .Where(name => name != null).Select(name => name!);

        /// <summary>Creates a set from the names that are not blank, or null when all are.</summary>
        internal static LegacyDocFontSet? Create(string? ascii, string? highAnsi, string? eastAsia, string? complexScript) {
            ascii = Normalize(ascii);
            highAnsi = Normalize(highAnsi);
            eastAsia = Normalize(eastAsia);
            complexScript = Normalize(complexScript);
            return ascii == null && highAnsi == null && eastAsia == null && complexScript == null
                ? null
                : new LegacyDocFontSet(ascii, highAnsi, eastAsia, complexScript);
        }

        /// <summary>Fills the names missing from <paramref name="fonts"/> with those of <paramref name="inherited"/>.</summary>
        internal static LegacyDocFontSet? Merge(LegacyDocFontSet? fonts, LegacyDocFontSet? inherited) =>
            fonts == null ? inherited : inherited == null ? fonts : new LegacyDocFontSet(
                fonts.Ascii ?? inherited.Ascii,
                fonts.HighAnsi ?? inherited.HighAnsi,
                fonts.EastAsia ?? inherited.EastAsia,
                fonts.ComplexScript ?? inherited.ComplexScript);

        public bool Equals(LegacyDocFontSet? other) => other != null
            && string.Equals(Ascii, other.Ascii, StringComparison.OrdinalIgnoreCase)
            && string.Equals(HighAnsi, other.HighAnsi, StringComparison.OrdinalIgnoreCase)
            && string.Equals(EastAsia, other.EastAsia, StringComparison.OrdinalIgnoreCase)
            && string.Equals(ComplexScript, other.ComplexScript, StringComparison.OrdinalIgnoreCase);

        public override bool Equals(object? obj) => Equals(obj as LegacyDocFontSet);

        public override int GetHashCode() {
            int hash = 17;
            foreach (string? name in new[] { Ascii, HighAnsi, EastAsia, ComplexScript }) {
                hash = unchecked((hash * 31) + StringComparer.OrdinalIgnoreCase.GetHashCode(name ?? string.Empty));
            }
            return hash;
        }

        private static string? Normalize(string? name) => string.IsNullOrWhiteSpace(name) ? null : name!.Trim();
    }
}

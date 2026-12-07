namespace OfficeIMO.Core.Internal {
    /// <summary>
    /// Makes text decoded from binary formats safe to write as XML.
    /// </summary>
    /// <remarks>
    /// Binary documents (DOC, XLS, PPT and their property sets) can store characters XML 1.0 does not allow, such as
    /// NUL or other C0 controls and unpaired surrogates. Importers that project such text into an Open XML package pass
    /// it through <see cref="Replace"/>, which substitutes U+FFFD so the text keeps its length and any character offsets
    /// stored next to it (formatting runs) stay aligned.
    /// </remarks>
    internal static class OfficeXmlCharacters {
        internal const char ReplacementCharacter = '�';

        internal static string Replace(string value) {
            if (value == null) throw new ArgumentNullException(nameof(value));
            char[]? characters = null;
            for (int index = 0; index < value.Length; index++) {
                char current = value[index];
                if (char.IsHighSurrogate(current) && index + 1 < value.Length && char.IsLowSurrogate(value[index + 1])) {
                    index++;
                    continue;
                }
                if (IsAllowed(current)) continue;
                characters ??= value.ToCharArray();
                characters[index] = ReplacementCharacter;
            }
            return characters == null ? value : new string(characters);
        }

        internal static string? ReplaceOrNull(string? value) => value == null ? null : Replace(value);

        /// <summary>True when every character of <paramref name="value"/> can be written as XML text.</summary>
        internal static bool IsValid(string value) => ReferenceEquals(Replace(value), value);

        private static bool IsAllowed(char value) =>
            value == '\t' || value == '\n' || value == '\r'
            || (value >= ' ' && value <= '퟿')
            || (value >= '' && value <= '�');
    }
}

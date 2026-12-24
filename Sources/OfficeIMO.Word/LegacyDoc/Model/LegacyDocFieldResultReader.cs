namespace OfficeIMO.Word.LegacyDoc.Model {
    /// <summary>Retains the formatted, revision-aware text runs inside an editable field cache.</summary>
    internal sealed class LegacyDocFieldResultReader {
        private readonly IReadOnlyList<LegacyDocCharacterFormatRange> _ranges;
        private readonly LegacyDocFieldMetadataReader? _metadata;

        internal LegacyDocFieldResultReader(IReadOnlyList<LegacyDocCharacterFormatRange> ranges, LegacyDocFieldMetadataReader? metadata = null) {
            _metadata = metadata;
            _ranges = ranges;
        }

        internal LegacyDocTextRun Read(
            IReadOnlyList<LegacyDocTextCharacter> characters, int start, int end,
            LegacyDocFieldKind kind, string? instruction, Func<char, char?> normalize,
            LegacyDocHyperlinkTarget hyperlink = default) {
            var text = new System.Text.StringBuilder();
            var positions = new List<int>();
            var runText = new System.Text.StringBuilder();
            var runPositions = new List<int>();
            var runs = new List<LegacyDocTextRun>();
            LegacyDocCharacterFormat firstFormat = LegacyDocCharacterFormat.Default;
            LegacyDocCharacterFormat currentFormat = LegacyDocCharacterFormat.Default;
            for (int index = start; index < end; index++) {
                var character = characters[index];
                char? value = normalize(character.Character);
                if (value == null) continue;
                var format = FormatAt(character.FileOffset);
                if (positions.Count == 0) firstFormat = format;
                if (runText.Length > 0 && !format.Equals(currentFormat)) FlushRun();
                currentFormat = format;
                text.Append(value.Value);
                positions.Add(character.CharacterPosition);
                runText.Append(value.Value);
                runPositions.Add(character.CharacterPosition);
            }
            FlushRun();
            return LegacyDocTextRunFactory.CreateFieldRun(text.ToString(),
                kind, instruction, firstFormat, positions, hyperlink, runs,
                fieldLocked: end < characters.Count ? _metadata?.ReadLock(characters[end].CharacterPosition) : null);

            void FlushRun() {
                if (runText.Length == 0) return;
                runs.Add(LegacyDocTextRunFactory.CreateFieldRun(runText.ToString(), LegacyDocFieldKind.None,
                    currentFormat, runPositions));
                runText.Clear();
                runPositions.Clear();
            }
        }

        internal static char? NormalizeStoryCharacter(char character) =>
            char.IsControl(character) && !LegacyDocSpecialCharacters.IsSupportedInlineControl(character)
                ? null : character;

        private LegacyDocCharacterFormat FormatAt(int offset) =>
            LegacyDocDocument.GetFormatForFileOffset(_ranges, offset);
    }
}

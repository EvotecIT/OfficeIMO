namespace OfficeIMO.Word.LegacyDoc.Model {
    internal readonly struct LegacyDocTextCharacter {
        /// <summary>Copies the characters of a story. The characters of a document are in the order of their positions.</summary>
        internal static LegacyDocTextCharacter[] Slice(IReadOnlyList<LegacyDocTextCharacter> characters, int startCharacter, int endCharacter) {
            int start = FindFirstAt(characters, startCharacter);
            int end = Math.Max(start, FindFirstAt(characters, endCharacter));
            if (end == start) return Array.Empty<LegacyDocTextCharacter>();
            var result = new LegacyDocTextCharacter[end - start];
            for (int index = 0; index < result.Length; index++) result[index] = characters[start + index];
            return result;
        }

        private static int FindFirstAt(IReadOnlyList<LegacyDocTextCharacter> characters, int position) {
            int first = 0;
            int last = characters.Count;
            while (first < last) {
                int middle = first + (last - first) / 2;
                if (characters[middle].CharacterPosition < position) first = middle + 1;
                else last = middle;
            }
            return first;
        }

        internal LegacyDocTextCharacter(char character, int fileOffset, int characterPosition) {
            Character = character;
            FileOffset = fileOffset;
            CharacterPosition = characterPosition;
        }

        internal char Character { get; }

        internal int FileOffset { get; }

        internal int CharacterPosition { get; }
    }
}

using System.Globalization;
using System.Text;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// A text sort key split the way Excel compares it: signs before digits before letters without regard to case,
        /// then the accents, then the places of hyphens and apostrophes, which are passed over at first.
        /// </summary>
        private sealed class TextSortKey {
            private const string PolishLetters = "aąbcćdeęfghijklłmnńoópqrsśtuvwxyzźż";
            // A letter with an accent that Polish doesn't use sorts beside its base letter, in the order of these groups.
            private static readonly string[] AccentedLetters = {
                "áaéeíiúuýyĺlŕr", "àaèeìiòoùu", "ċcėeġg", "âaĉcêeĝgĥhîiĵjôoŝsûuŵwŷy", "äaëeïiöoüuÿy", "čcďděeľlňnřršsťtžz",
                "ăaĕeğgĭiŏoŭu", "āaēeīiōoūu", "ãañnõoĩiũu", "åaůu", "çcģgķkļlņnŗrşsţt", "őoűu"
            };
            private const byte LastOrderedAccent = 8, Ring = 10, DoubleAcute = 12;
            private static readonly Dictionary<char, (char Letter, byte Accent)> Accents = CreateAccents();

            private readonly string _letters;
            // The accent of each letter up to the last one that has any, and the passed-over characters as place and kind.
            private readonly byte[]? _accents;
            private readonly List<(int Place, bool IsHyphen)>? _ignored;

            private TextSortKey(string letters, byte[]? accents, List<(int, bool)>? ignored) {
                _letters = letters;
                _accents = accents;
                _ignored = ignored;
            }

            private static Dictionary<char, (char, byte)> CreateAccents() {
                var accents = new Dictionary<char, (char, byte)>();
                for (int accent = 0; accent < AccentedLetters.Length; accent++)
                    for (int index = 0; index < AccentedLetters[accent].Length; index += 2)
                        accents.Add(AccentedLetters[accent][index], (AccentedLetters[accent][index + 1], (byte)(accent + 1)));
                return accents;
            }

            /// <summary>
            /// Reads a key in the language of the current culture. It gives none for characters whose place isn't known there:
            /// letters outside A to Z are known for Polish only, and some languages sort pairs such as "ch" as one letter.
            /// </summary>
            internal static bool TryCreate(string text, out TextSortKey key) {
                key = null!;
                string language = CultureInfo.CurrentCulture.TwoLetterISOLanguageName;
                bool polish = language == "pl";
                var letters = new StringBuilder(text.Length);
                List<byte>? accents = null;
                List<(int, bool)>? ignored = null;
                foreach (char source in text) {
                    char character = source == '\u0130' ? source : char.ToLowerInvariant(source);
                    if (character is '-' or '\'') {
                        (ignored ??= new List<(int, bool)>()).Add((letters.Length, character == '-'));
                    } else if (character is >= '0' and <= '9') {
                        letters.Append((char)(100 + character - '0'));
                    } else if (character is >= 'a' and <= 'z' || polish && PolishLetters.IndexOf(character) >= 0) {
                        AppendLetter(letters, character);
                    } else if (character < 128) {
                        int sign = PunctuationOrder.IndexOf(character);
                        if (sign < 0) return false;
                        letters.Append((char)(1 + sign));
                    } else if (!polish) {
                        return false;
                    } else if (Accents.TryGetValue(character, out var accented)) {
                        accents ??= new List<byte>();
                        while (accents.Count < letters.Length) accents.Add(0);
                        AppendLetter(letters, accented.Letter);
                        accents.Add(accented.Accent);
                    } else {
                        string? expanded = character switch { 'ß' => "ss", 'æ' => "ae", 'œ' => "oe", 'þ' => "th", _ => null };
                        if (expanded == null) return false;
                        foreach (char letter in expanded) AppendLetter(letters, letter);
                    }
                }
                if (letters.Length == 0 && ignored == null) return false;
                foreach (string pair in GetLettersOfLanguage(language)) {
                    var weights = new StringBuilder(pair.Length);
                    foreach (char letter in pair) AppendLetter(weights, letter);
                    if (letters.ToString().IndexOf(weights.ToString(), StringComparison.Ordinal) >= 0) return false;
                }
                key = new TextSortKey(letters.ToString(), accents?.ToArray(), ignored);
                return true;
            }

            private static void AppendLetter(StringBuilder letters, char letter) => letters.Append((char)(200 + PolishLetters.IndexOf(letter)));

            /// <summary>Letters A to Z, alone or together, that a language doesn't sort where English does.</summary>
            private static string[] GetLettersOfLanguage(string language) {
                switch (language) {
                    case "da": case "nb": case "nn": case "no": case "fo": case "kl": return new[] { "aa" };
                    case "cs": case "sk": return new[] { "ch" };
                    case "hu": return new[] { "cs", "dz", "gy", "ly", "ny", "sz", "ty", "zs" };
                    case "hr": case "bs": case "sr": return new[] { "lj", "nj" };
                    case "sq": return new[] { "dh", "gj", "ll", "nj", "rr", "sh", "th", "xh", "zh" };
                    case "cy": return new[] { "ch", "dd", "ff", "ng", "ll", "ph", "rh", "th" };
                    case "vi": return new[] { "ch", "gi", "gh", "kh", "ng", "nh", "ph", "qu", "th", "tr" };
                    case "et": return new[] { "w", "z" };
                    case "fi": case "sv": return new[] { "w" };
                    case "lt": case "lv": return new[] { "y" };
                    case "tr": case "az": return new[] { "i" };
                    default: return Array.Empty<string>();
                }
            }

            /// <summary>
            /// Compares two keys. The order is always complete, but <paramref name="settled"/> is false when it rests on two
            /// accents whose order isn't known. Such a pair in a sorted list always leaves an unsettled pair of neighbours.
            /// </summary>
            internal int CompareTo(TextSortKey other, out bool settled) {
                settled = true;
                int comparison = string.CompareOrdinal(_letters, other._letters);
                if (comparison != 0) return comparison;
                int accents = Math.Max(_accents?.Length ?? 0, other._accents?.Length ?? 0);
                for (int index = 0; index < accents; index++) {
                    int left = index < _accents?.Length ? _accents[index] : 0, right = index < other._accents?.Length ? other._accents[index] : 0;
                    if (left == right) continue;
                    int first = Math.Min(left, right), last = Math.Max(left, right);
                    settled = first == 0 || last <= LastOrderedAccent || first <= 5 && last is Ring or DoubleAcute;
                    return left.CompareTo(right);
                }
                int count = _ignored?.Count ?? 0, otherCount = other._ignored?.Count ?? 0;
                for (int index = 0; index < count && index < otherCount; index++) {
                    var (place, isHyphen) = _ignored![index];
                    var (otherPlace, otherIsHyphen) = other._ignored![index];
                    // The text whose first one comes later sorts first, and an apostrophe sorts before a hyphen.
                    if (place != otherPlace) return otherPlace.CompareTo(place);
                    if (isHyphen != otherIsHyphen) return isHyphen ? 1 : -1;
                }
                return count.CompareTo(otherCount);
            }
        }
    }
}

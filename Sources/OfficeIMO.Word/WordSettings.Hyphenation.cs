using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordSettings {
        /// <summary>Whether Word hyphenates the document automatically.</summary>
        public bool AutoHyphenation {
            get => IsSettingEnabled("autoHyphenation");
            set => SetSettingPresence("autoHyphenation", value);
        }

        /// <summary>
        /// The hyphenation zone: how much space automatic hyphenation may leave at the end of a line before it
        /// hyphenates the next word. Null uses Word's default of 0.25 inch. Word applies a stored zone only to documents
        /// in a compatibility mode before Word 2013.
        /// </summary>
        public OfficeLength? HyphenationZone {
            get => int.TryParse(ReadSetting("hyphenationZone").WVal(), NumberStyles.Integer, CultureInfo.InvariantCulture, out int twips)
                ? OfficeLength.Points(twips / 20D) : null;
            set => SetValueSetting("hyphenationZone", value == null ? null : checked((int)value.Value.ToTwips()).ToString(CultureInfo.InvariantCulture));
        }

        /// <summary>The most consecutive lines that may end with a hyphen, or null for no limit.</summary>
        public int? ConsecutiveHyphenLimit {
            get => int.TryParse(ReadSetting("consecutiveHyphenLimit").WVal(), NumberStyles.Integer, CultureInfo.InvariantCulture, out int limit) && limit > 0
                ? limit : null;
            set {
                if (value is < 1) throw new ArgumentOutOfRangeException(nameof(value), value, "The limit is at least one line; use null for no limit.");
                SetValueSetting("consecutiveHyphenLimit", value?.ToString(CultureInfo.InvariantCulture));
            }
        }

        /// <summary>Whether automatic hyphenation leaves words in capital letters unhyphenated.</summary>
        public bool DoNotHyphenateCaps {
            get => IsSettingEnabled("doNotHyphenateCaps");
            set => SetSettingPresence("doNotHyphenateCaps", value);
        }

        private void SetValueSetting(string name, string? value) {
            if (value == null) RemoveSetting(name);
            else SetSettingAttribute(name, "val", value);
        }
    }
}

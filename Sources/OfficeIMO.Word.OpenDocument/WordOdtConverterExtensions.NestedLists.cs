using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;

namespace OfficeIMO.Word.OpenDocument;

public static partial class WordOdtConverterExtensions {
    private static System.Text.RegularExpressions.Match? SingleCounter(string pattern, int level) {
        var token = System.Text.RegularExpressions.Regex.Match(pattern, "%CurrentLevel|%([0-9]+)");
        if (!token.Success || token.NextMatch().Success) return null;
        if (token.Value == "%CurrentLevel") return token;
        return int.TryParse(token.Groups[1].Value, System.Globalization.NumberStyles.None,
            System.Globalization.CultureInfo.InvariantCulture, out int reference) && reference == level + 1 ? token : null;
    }

    /// <summary>
    /// Writes consecutive Word list paragraphs as ODT lists, nesting a deeper item inside the item before it. A
    /// change between bullets and numbers at a level, or an ordered counter that starts again, begins a new list, which
    /// keeps the number Word shows for its first item.
    /// </summary>
    private sealed class OdtNestedLists {
        private const int MaxDepth = 10;
        private readonly OdtDocument _target;
        private readonly List<OpenList> _open = new();

        private readonly OdfConversionReport _report;

        internal OdtNestedLists(OdtDocument target, OdfConversionReport report) {
            _report = report;
            _target = target;
        }

        internal void Close() => _open.Clear();

        internal OdtListItem AddItem(WordParagraphInfo paragraph, ref int lists, ref int flattenedLevels) {
            bool ordered = paragraph.IsOrderedList == true;
            int sourceLevel = Math.Max(0, paragraph.ListLevel ?? 0);
            int level = Math.Min(MaxDepth - 1, sourceLevel);
            if (level != sourceLevel) flattenedLevels++;

            string? fixedLabel = ordered ? ReadFixedLabel(paragraph, sourceLevel) : null;
            while (_open.Count > 0 && _open[_open.Count - 1].Level > level) _open.RemoveAt(_open.Count - 1);
            if (_open.Count > 0 && _open[_open.Count - 1].Level == level) {
                OpenList current = _open[_open.Count - 1];
                bool restarted = ordered && paragraph.ListIndex.HasValue && current.LastIndex.HasValue &&
                    paragraph.ListIndex.Value != current.LastIndex.Value + 1;
                bool changedLabel = ordered && (current.Format != paragraph.CounterFormat ||
                    current.Pattern != paragraph.CounterPattern || current.Separator != paragraph.CounterSeparator ||
                    current.FixedLabel != fixedLabel);
                if (current.Ordered != ordered || restarted || changedLabel) _open.RemoveAt(_open.Count - 1);
            }

            bool opensList = _open.Count == 0 || _open[_open.Count - 1].Level < level;
            if (opensList) {
                // ODT nests one level per list, so an item that skips a level sits one level below the item before it.
                int expectedLevel = _open.Count == 0 ? 0 : _open[_open.Count - 1].Level + 1;
                if (level > expectedLevel && level == sourceLevel) flattenedLevels++;
                OdtList list = _open.Count == 0
                    ? _target.AddList(ordered)
                    : _open[_open.Count - 1].LastItem!.AddList(ordered);
                if (ordered) ApplyNumbering(list, paragraph, sourceLevel, fixedLabel);
                if (paragraph.NumberingLevel is { } layout) list.SetLevelLayout((layout.LeftIndentTwips ?? 36 * 20 * (sourceLevel + 1)) / 20D,
                    (layout.FirstLineIndentTwips ?? -(layout.HangingIndentTwips ?? 0)) / 20D, ordered ? null : ReadBullet(layout));
                if (_open.Count == 0) lists++;
                _open.Add(new OpenList(level, ordered, list, paragraph, fixedLabel));
            }

            OpenList owner = _open[_open.Count - 1];
            OdtListItem item = owner.List.AddItem();
            // A new ordered list counts from 1; Word numbering that restarts at another number keeps it.
            if (opensList && ordered && paragraph.ListIndex is int start && start != 1 && start >= 0) item.StartValue = start;
            owner.LastItem = item;
            owner.LastIndex = paragraph.ListIndex;
            return item;
        }

        /// <summary>
        /// The label's text before its own counter when that holds the counters of outer levels, as in 1.2, or the whole
        /// label of a level without a counter. ODT nests a list for each level, so its counters cannot refer to them.
        /// </summary>
        private static string? ReadFixedLabel(WordParagraphInfo paragraph, int level) {
            if (paragraph.CounterPattern is not { Length: > 0 } pattern || paragraph.ListMarker is not { Length: > 0 } label) return null;
            if (paragraph.CounterFormat == WordNumberFormat.None) return label;
            string marker = "%" + (level + 1).ToString(System.Globalization.CultureInfo.InvariantCulture);
            int own = pattern.IndexOf(marker, StringComparison.Ordinal);
            if (own <= pattern.IndexOf('%') || paragraph.ListIndex is not int index || MapNumberFormat(paragraph.CounterFormat) == null) return null;
            string ending = WordDocumentTraversal.FormatNumber(index, paragraph.CounterFormat) + pattern.Substring(own + marker.Length);
            return ending.IndexOf('%') < 0 && label.EndsWith(ending, StringComparison.Ordinal) ? label.Substring(0, label.Length - ending.Length) : null;
        }

        private static string ReadBullet(WordDocumentTraversal.ListInfo level) {
            string bullet = OfficeTextListMarkerNormalizer.Normalize(level.LevelText ?? string.Empty, level.MarkerFontFamily).Marker.Trim();
            return bullet.Length > 0 && !char.IsSurrogate(bullet[0]) ? bullet.Substring(0, 1) : "\u2022";
        }

        private static OdtNumberFormat? MapNumberFormat(WordNumberFormat? format) => format switch {
            WordNumberFormat.Decimal => OdtNumberFormat.Decimal,
            WordNumberFormat.UpperLetter => OdtNumberFormat.UpperLetter,
            WordNumberFormat.LowerLetter => OdtNumberFormat.LowerLetter,
            WordNumberFormat.UpperRoman => OdtNumberFormat.UpperRoman,
            WordNumberFormat.LowerRoman => OdtNumberFormat.LowerRoman,
            _ => null
        };

        private void ApplyNumbering(OdtList list, WordParagraphInfo paragraph, int level, string? fixedLabel) {
            OdtNumberFormat? format = MapNumberFormat(paragraph.CounterFormat);
            OdtLabelSpacing spacing = paragraph.CounterSeparator switch {
                WordListLevelSuffix.Space => OdtLabelSpacing.Space,
                WordListLevelSuffix.Nothing => OdtLabelSpacing.Nothing,
                _ => OdtLabelSpacing.Tab
            };
            // Word shows no label for an empty pattern, and the default one when the level has none.
            if (paragraph.CounterPattern is { Length: 0 }) {
                list.HiddenNumbering(spacing);
                return;
            }
            string marker = "%" + (level + 1).ToString(System.Globalization.CultureInfo.InvariantCulture);
            string pattern = paragraph.CounterPattern ?? marker + ".";
            if (fixedLabel != null) {
                if (paragraph.CounterFormat == WordNumberFormat.None) list.HiddenNumbering(spacing, fixedLabel);
                else list.Numbering(format!.Value, fixedLabel, pattern.Substring(pattern.IndexOf(marker, StringComparison.Ordinal) + marker.Length), spacing);
                if (pattern.IndexOf(marker, StringComparison.Ordinal) > pattern.IndexOf('%')) _report.Add("list-numbering", OdfConversionMappingStatus.Approximated, 1,
                    "The numbers of outer levels are fixed text in the label and do not follow later changes.");
                return;
            }
            var token = SingleCounter(pattern, level);
            if (format == null || token == null) {
                _report.Add("list-numbering", OdfConversionMappingStatus.Approximated, 1,
                    "The Word counter format or composite pattern was replaced with decimal numbering.");
                return;
            }
            list.Numbering(format.Value, pattern.Substring(0, token.Index), pattern.Substring(token.Index + token.Length),
                spacing);
        }

        private sealed class OpenList {
            internal OpenList(int level, bool ordered, OdtList list, WordParagraphInfo paragraph, string? fixedLabel) {
                FixedLabel = fixedLabel;
                Format = paragraph.CounterFormat;
                Pattern = paragraph.CounterPattern;
                Separator = paragraph.CounterSeparator;
                Level = level;
                Ordered = ordered;
                List = list;
            }

            internal string? FixedLabel { get; }
            internal WordNumberFormat? Format { get; }
            internal string? Pattern { get; }
            internal WordListLevelSuffix? Separator { get; }
            internal int Level { get; }

            internal bool Ordered { get; }

            internal OdtList List { get; }

            internal OdtListItem? LastItem { get; set; }

            internal int? LastIndex { get; set; }
        }
    }
}

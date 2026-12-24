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

            while (_open.Count > 0 && _open[_open.Count - 1].Level > level) _open.RemoveAt(_open.Count - 1);
            if (_open.Count > 0 && _open[_open.Count - 1].Level == level) {
                OpenList current = _open[_open.Count - 1];
                bool restarted = ordered && paragraph.ListIndex.HasValue && current.LastIndex.HasValue &&
                    paragraph.ListIndex.Value != current.LastIndex.Value + 1;
                bool changedLabel = ordered && (current.Format != paragraph.CounterFormat ||
                    current.Pattern != paragraph.CounterPattern || current.Separator != paragraph.CounterSeparator);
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
                if (ordered) ApplyNumbering(list, paragraph, sourceLevel);
                if (_open.Count == 0) lists++;
                _open.Add(new OpenList(level, ordered, list, paragraph));
            }

            OpenList owner = _open[_open.Count - 1];
            OdtListItem item = owner.List.AddItem();
            // A new ordered list counts from 1; Word numbering that restarts at another number keeps it.
            if (opensList && ordered && paragraph.ListIndex is int start && start != 1 && start >= 0) item.StartValue = start;
            owner.LastItem = item;
            owner.LastIndex = paragraph.ListIndex;
            return item;
        }

        private void ApplyNumbering(OdtList list, WordParagraphInfo paragraph, int level) {
            OdtNumberFormat? format = paragraph.CounterFormat switch {
                WordNumberFormat.Decimal => OdtNumberFormat.Decimal,
                WordNumberFormat.UpperLetter => OdtNumberFormat.UpperLetter,
                WordNumberFormat.LowerLetter => OdtNumberFormat.LowerLetter,
                WordNumberFormat.UpperRoman => OdtNumberFormat.UpperRoman,
                WordNumberFormat.LowerRoman => OdtNumberFormat.LowerRoman,
                _ => null
            };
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
            internal OpenList(int level, bool ordered, OdtList list, WordParagraphInfo paragraph) {
                Format = paragraph.CounterFormat;
                Pattern = paragraph.CounterPattern;
                Separator = paragraph.CounterSeparator;
                Level = level;
                Ordered = ordered;
                List = list;
            }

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

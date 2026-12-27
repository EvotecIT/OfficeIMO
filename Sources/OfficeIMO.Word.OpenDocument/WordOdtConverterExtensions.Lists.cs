using OfficeIMO.OpenDocument;
using OfficeIMO.Word;
using System.Xml.Linq;

namespace OfficeIMO.Word.OpenDocument;

public static partial class WordOdtConverterExtensions {
    private sealed class OdtListConversionState {
        private sealed class Sequence(WordList list, long next, string? style, int level, XElement root) {
            internal WordList List { get; } = list;
            internal long Next { get; set; } = next;
            internal string? Style { get; } = style;
            internal int Level { get; } = level;
            /// <summary>The outermost list around this one.</summary>
            internal XElement Root { get; } = root;
        }

        private readonly Dictionary<XElement, Sequence> _lists = new();
        private readonly Dictionary<string, Sequence> _byId = new();
        private Sequence? _previous;
        private readonly HashSet<XElement> _items = new();
        // The last sequence at each level of an outermost list. A list that continues another one shares them.
        private readonly Dictionary<XElement, Sequence?[]> _levels = new();
        private readonly Dictionary<string, Sequence?[]> _levelsById = new();
        private Sequence?[]? _previousLevels;

        internal static void ReportUnsupportedItems(OdtDocument document, OdfConversionReport report) {
            var text = OdfNamespaces.Text;
            int overrides = 0, withoutParagraph = 0;
            // Paragraph traversal skips parent items containing only a nested list or table.
            foreach (var item in document.TextBody.Descendants(text + "list-item")) {
                if (item.Ancestors(text + "tracked-changes").Any()) continue;
                if (item.Attribute(text + "style-override") != null) overrides++;
                if (!item.Elements(text + "p").Any() && !item.Elements(text + "h").Any()) withoutParagraph++;
            }
            if (overrides > 0) report.Add("list-numbering", OdfConversionMappingStatus.Approximated, overrides,
                "Word uses the enclosing list style instead of individual item overrides.");
            if (withoutParagraph > 0) report.Add("list-numbering", OdfConversionMappingStatus.Approximated, withoutParagraph,
                "Items without a direct paragraph or heading may change subsequent counters.");
        }

        internal WordParagraph AddParagraph(OdtContentBlock block, Func<bool, WordList> createList,
            Func<WordParagraph> createParagraph, Action<WordParagraph> appendItem,
            OdfConversionReport report, out bool createdList) {
            XElement source = block.Paragraph!.Element;
            XElement list = source.Ancestors(OdfNamespaces.Text + "list").First();
            // A list header has no item in its immediate containing list. A
            // continuation paragraph belongs to the already numbered item.
            XElement? item = source.Ancestors().TakeWhile(element => element != list)
                .FirstOrDefault(element => element.Name == OdfNamespaces.Text + "list-item");
            createdList = false;
            if (item == null) return createParagraph();
            int level = Math.Max(0, Math.Min(8, block.ListLevel));
            if (block.ListLevel > 8) report.Add("list-levels", OdfConversionMappingStatus.Approximated, 1);
            if (!_items.Add(item)) {
                WordParagraph continuation = createParagraph();
                WordListLevel? definition = _lists[list].List.Numbering.Levels
                    .FirstOrDefault(value => value.LevelIndex == level);
                if (definition != null) {
                    continuation.IndentStart = global::OfficeIMO.OfficeLength.Points((checked((int)(definition.IndentStart.ToTwips()))) / 20D);
                    continuation.FirstLineIndent = global::OfficeIMO.OfficeLength.Zero;
                }
                return continuation;
            }
            string? restart = (string?)item.Attribute(OdfNamespaces.Text + "start-value");
            bool ordered = block.IsOrderedList == true;
            _lists.TryGetValue(list, out var sequence);
            if (ordered && restart == null && sequence != null && sequence.Next > int.MaxValue) {
                ReportLoss(report, "The list counter exceeded the Word numbering range and restarted at one.");
                restart = "1";
            } else if (ordered && restart == null && sequence != null) {
                // Start a separate sequence so the fallback cannot change earlier labels.
                var current = sequence.List.Numbering.Levels.FirstOrDefault(value => value.LevelIndex == level);
                if (current != null && !FitsMarker(current, (int)sequence.Next))
                    restart = sequence.Next.ToString(System.Globalization.CultureInfo.InvariantCulture);
            }
            XElement root = OdtList.ContainingLists(list).Last();
            Sequence?[] levels = LevelsOf(root, out bool continues);
            // A nested list of a continued list goes on where the last one at its level ended.
            if (ordered && sequence == null && restart == null && continues && root != list && levels[level] is { } interrupted &&
                interrupted.Root != root && interrupted.Next <= int.MaxValue && interrupted.Style == new OdtList(block.Paragraph.Document, list).StyleName)
                restart = interrupted.Next.ToString(System.Globalization.CultureInfo.InvariantCulture);
            if (sequence == null || restart != null) {
                var native = new OdtList(block.Paragraph.Document, list);
                string? id = (string?)list.Attribute(XNamespace.Xml + "id");
                string? prior = native.ContinuedListId;
                if (sequence == null && (prior != null || native.ContinueNumbering)) {
                    Sequence? previous = null;
                    if (prior != null) _byId.TryGetValue(prior, out previous);
                    else previous = _previous;
                    if (previous == null) ReportLoss(report, "The preceding list could not be resolved.");
                    else if (previous.Style != native.StyleName || previous.Level != level) {
                        // Only an explicit reference can resume a nonadjacent list.
                        if (prior != null && restart == null) ReportLoss(report, "Continuation changes style or depth.");
                    }
                    else if (ordered && restart == null) restart = previous.Next.ToString(System.Globalization.CultureInfo.InvariantCulture);
                }
                // Independent continuations can reference the same list, each starting at its next counter.
                WordList targetList = createList(ordered);
                createdList = true;
                if (ordered) Configure(native, targetList, level, restart, ReadOuterNumbers(native, list, block.Paragraph.Document), report);
                else if (restart != null) ReportLoss(report, "A bullet cannot display a counter restart.");
                if (native.Level is { } layout && targetList.Numbering.Levels.FirstOrDefault(value => value.LevelIndex == level) is { } placed) {
                    ApplyLevelLayout(layout, placed);
                    if (!ordered) ApplyBullet(layout, placed, block.Paragraph.Document);
                }
                int start = targetList.Numbering.Levels.FirstOrDefault(value => value.LevelIndex == level)?.StartNumberingValue ?? 1;
                sequence = new Sequence(targetList, start, native.StyleName, level, root);
                _lists[list] = sequence;
                if (id != null) _byId[id] = sequence;
                _previous = sequence;
            }
            WordParagraph paragraph = sequence.List.AddItem(null, level);
            sequence.Next++;
            levels[level] = sequence;
            Array.Clear(levels, level + 1, levels.Length - level - 1);
            _previousLevels = levels;
            // AddItem normally follows the prior numbered item, which may precede
            // continuation paragraphs or an intervening nested table/list.
            appendItem(paragraph);
            return paragraph;
        }

        private Sequence?[] LevelsOf(XElement root, out bool continues) {
            string? prior = (string?)root.Attribute(OdfNamespaces.Text + "continue-list");
            continues = prior != null || OdfBoolean.ReadCompatible((string?)root.Attribute(OdfNamespaces.Text + "continue-numbering"), false);
            if (_levels.TryGetValue(root, out Sequence?[]? levels)) return levels;
            levels = (prior != null ? _levelsById.TryGetValue(prior, out Sequence?[]? named) ? named : null : continues ? _previousLevels : null) ?? new Sequence?[9];
            _levels.Add(root, levels);
            if ((string?)root.Attribute(XNamespace.Xml + "id") is { } id) _levelsById[id] = levels;
            return levels;
        }

        /// <summary>
        /// The numbers of the outer items that a level shows before its own, as in 1.2. All items of a nested list are
        /// inside the same outer items. Null when they are not known.
        /// </summary>
        private string? ReadOuterNumbers(OdtList native, XElement list, OdtDocument document) {
            if (!int.TryParse((string?)native.Level?.Attribute(OdfNamespaces.Text + "display-levels"), System.Globalization.NumberStyles.Integer,
                System.Globalization.CultureInfo.InvariantCulture, out int shown) || shown < 2) return null;
            string numbers = string.Empty;
            foreach (XElement outer in OdtList.ContainingLists(list).Skip(1).Take(shown - 1)) {
                var definition = new OdtList(document, outer);
                if (string.IsNullOrEmpty((string?)definition.Level?.Attribute(OdfNamespaces.Style + "num-format"))) continue;
                if (definition.NumberFormat is not { } format || !_lists.TryGetValue(outer, out Sequence? sequence) || sequence.Next is < 1 or > MaximumWordCounter) return null;
                string number = WordDocumentTraversal.FormatNumber((int)sequence.Next - 1, MapNumberFormat(format));
                // A percent sign or a long number would read as a counter of its own.
                if (number.Length is 0 or > 12) return null;
                numbers = number + "." + numbers;
            }
            return numbers;
        }

        // Word counts no further.
        private const int MaximumWordCounter = 32767;

        private static WordNumberFormat MapNumberFormat(OdtNumberFormat? format) => format switch {
            OdtNumberFormat.UpperLetter => WordNumberFormat.UpperLetter,
            OdtNumberFormat.LowerLetter => WordNumberFormat.LowerLetter,
            OdtNumberFormat.UpperRoman => WordNumberFormat.UpperRoman,
            OdtNumberFormat.LowerRoman => WordNumberFormat.LowerRoman,
            _ => WordNumberFormat.Decimal
        };

        private static void ReportLoss(OdfConversionReport report, string message) =>
            report.Add("list-numbering", OdfConversionMappingStatus.Approximated, 1, message);

        // Each supported Word level has one two-character placeholder (%1 through %9).
        private static bool FitsMarker(WordListLevel definition, int index) =>
            WordDocumentTraversal.FitsSingleCounter(index, definition.NumberFormat, definition.LevelText, 2);

        private static void Configure(OdtList native, WordList list, int level, string? restart, string? outerNumbers, OdfConversionReport report) {
            var definition = list.Numbering.Levels.FirstOrDefault(value => value.LevelIndex == level);
            var source = native.Level;
            if (definition == null || source == null || native.NumberFormat == null) {
                ReportLoss(report, "The list level or counter format has no matching Word definition.");
                return;
            }
            definition.NumberFormat = MapNumberFormat(native.NumberFormat);
            string prefix = native.Prefix + outerNumbers, suffix = native.Suffix;
            string marker = "%" + (level + 1).ToString(System.Globalization.CultureInfo.InvariantCulture);
            string pattern = prefix + marker + suffix;
            string? displayLevels = (string?)source.Attribute(OdfNamespaces.Text + "display-levels");
            bool singleLevel = displayLevels == null || (int.TryParse(displayLevels, System.Globalization.NumberStyles.Integer,
                System.Globalization.CultureInfo.InvariantCulture, out int levels) && levels == 1);
            bool singleCounter = SingleCounter(pattern, level) != null;
            if (!singleCounter || !singleLevel && outerNumbers == null ||
                (string?)source.Attribute(OdfNamespaces.Style + "num-letter-sync") is "true" or "1") {
                ReportLoss(report, "Compound counters, synchronized letters and ambiguous counter references may change the label.");
            }
            definition.LevelText = singleCounter ? pattern : marker + ".";
            definition.LevelSuffix = native.LabelSpacing switch {
                OdtLabelSpacing.Space => WordListLevelSuffix.Space,
                OdtLabelSpacing.Nothing => WordListLevelSuffix.Nothing,
                _ => WordListLevelSuffix.Tab
            };
            if (native.LabelSpacing == null && source.Descendants(OdfNamespaces.Style + "list-level-label-alignment").Any())
                ReportLoss(report, "The label separator was replaced with a tab.");
            string? start = restart ?? (string?)source.Attribute(OdfNamespaces.Text + "start-value");
            if (start != null) {
                if (int.TryParse(start, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out int number) && number >= 0)
                    definition.StartNumberingValue = number;
                else ReportLoss(report, "The counter start is outside the Word numbering range.");
            }
            if (!FitsMarker(definition, definition.StartNumberingValue)) {
                ReportLoss(report, "The formatted list marker exceeded the Word length limit and was replaced with decimal numbering.");
                definition.NumberFormat = WordNumberFormat.Decimal;
                definition.LevelText = marker + ".";
            }
            report.Add("list-levels", OdfConversionMappingStatus.Converted, 1);
        }
    }
}

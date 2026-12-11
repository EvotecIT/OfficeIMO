using OfficeIMO.OpenDocument;
using OfficeIMO.Word;
using System.Xml.Linq;

namespace OfficeIMO.Word.OpenDocument;

public static partial class WordOpenDocumentConversionExtensions {
    private sealed class OdtListConversionState {
        private readonly Dictionary<XElement, WordList> _lists = new();
        private readonly Dictionary<string, (WordList List, string? Style, int Level)> _byId = new();
        private readonly Dictionary<(string Style, int Level), WordList> _byStyle = new();
        private readonly HashSet<XElement> _items = new();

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
                WordListLevel? definition = _lists[list].Numbering.Levels
                    .FirstOrDefault(value => value.LevelIndex == level);
                if (definition != null) {
                    continuation.IndentationBefore = global::OfficeIMO.OfficeLength.Points((checked((int)(definition.IndentationLeft.ToTwips()))) / 20D);
                    continuation.IndentationFirstLine = global::OfficeIMO.OfficeLength.Zero;
                }
                return continuation;
            }
            string? restart = (string?)item.Attribute(OdfNamespaces.Text + "start-value");
            bool ordered = block.IsOrderedList == true;
            if (!_lists.TryGetValue(list, out WordList? targetList) || restart != null) {
                var native = new OdtList(block.Paragraph.Document, list);
                string? id = (string?)list.Attribute(XNamespace.Xml + "id");
                string? prior = native.ContinuedListId;
                if (prior != null || native.ContinueNumbering) {
                    if (prior != null) {
                        if (_byId.TryGetValue(prior, out var previous)) {
                            targetList = previous.List;
                            if (restart == null && (previous.Style != native.StyleName || previous.Level != level))
                                ReportLoss(report, "Continuation uses the preceding list definition despite a change of style or depth.");
                        }
                    } else if (native.StyleName != null) _byStyle.TryGetValue((native.StyleName, level), out targetList);
                    if (targetList == null) ReportLoss(report, "The preceding list could not be resolved.");
                }
                if (targetList == null || restart != null) {
                    targetList = createList(ordered);
                    createdList = true;
                    if (ordered) Configure(native, targetList, level, restart, report);
                    else if (restart != null) ReportLoss(report, "A bullet cannot display a counter restart.");
                }
                _lists[list] = targetList;
                if (id != null) _byId[id] = (targetList, native.StyleName, level);
                if (native.StyleName != null) _byStyle[(native.StyleName, level)] = targetList;
            }
            WordParagraph paragraph = targetList.AddItem(null, level);
            // AddItem normally follows the prior numbered item, which may precede
            // continuation paragraphs or an intervening nested table/list.
            appendItem(paragraph);
            return paragraph;
        }

        private static void ReportLoss(OdfConversionReport report, string message) =>
            report.Add("list-numbering", OdfConversionMappingStatus.Approximated, 1, message);

        private static void Configure(OdtList native, WordList list, int level, string? restart, OdfConversionReport report) {
            var definition = list.Numbering.Levels.FirstOrDefault(value => value.LevelIndex == level);
            var source = native.Level;
            if (definition == null || source == null || native.NumberFormat == null) {
                ReportLoss(report, "The list level or counter format has no matching Word definition.");
                return;
            }
            definition.NumberFormat = native.NumberFormat switch {
                OdtNumberFormat.UpperLetter => WordNumberFormat.UpperLetter,
                OdtNumberFormat.LowerLetter => WordNumberFormat.LowerLetter,
                OdtNumberFormat.UpperRoman => WordNumberFormat.UpperRoman,
                OdtNumberFormat.LowerRoman => WordNumberFormat.LowerRoman,
                _ => WordNumberFormat.Decimal
            };
            string prefix = native.Prefix, suffix = native.Suffix;
            if (prefix.Contains("%") || suffix.Contains("%") ||
                (string?)source.Attribute(OdfNamespaces.Text + "display-levels") is not (null or "1") ||
                (string?)source.Attribute(OdfNamespaces.Style + "num-letter-sync") is "true" or "1") {
                ReportLoss(report, "Compound counters, synchronized letters and literal percent signs may change the label.");
            }
            definition.LevelText = prefix + "%" + (level + 1).ToString(System.Globalization.CultureInfo.InvariantCulture) + suffix;
            definition.LevelSuffix = native.LabelSpacing switch {
                OdtLabelSpacing.Space => WordListLevelSuffix.Space,
                OdtLabelSpacing.Nothing => WordListLevelSuffix.Nothing,
                _ => WordListLevelSuffix.Tab
            };
            if (native.LabelSpacing == null && source.Descendants(OdfNamespaces.Style + "list-level-label-alignment").Any())
                ReportLoss(report, "The label separator was replaced with a tab.");
            string? start = restart ?? (string?)source.Attribute(OdfNamespaces.Text + "start-value");
            if (start != null) {
                if (int.TryParse(start, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int number))
                    definition.StartNumberingValue = number;
                else ReportLoss(report, "The counter start is outside the Word numbering range.");
            }
            report.Add("list-levels", OdfConversionMappingStatus.Converted, 1);
        }
    }
}

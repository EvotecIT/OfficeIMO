using OfficeIMO.Html;
using AngleSharp.Dom;
using AngleSharp.Html.Dom;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word.Html {
    /// <summary>Content the page does not show becomes Word's hidden text, so its words are neither shown nor lost.</summary>
    internal partial class HtmlToWordConverter {
        // Elements whose own text is not shown, and those of them that hold an element that is shown again.
        private readonly HashSet<IElement> _hiddenElements = new();
        private readonly HashSet<IElement> _partlyHiddenElements = new();
        // Paragraphs that received hidden text; those without visible content also hide their paragraph mark.
        private readonly HashSet<OfficeXmlNode> _paragraphsWithHiddenText = new();
        private int _hiddenDepth;

        private void FindHiddenElements(IHtmlDocument document) {
            _hiddenElements.Clear();
            _partlyHiddenElements.Clear();
            _paragraphsWithHiddenText.Clear();
            _hiddenDepth = 0;
            // Scripts often reveal a page that starts hidden, so hiding the whole body says nothing about its content.
            if (document.Body is not { } body) return;
            var rules = _cssRules.Where(rule => rule.Selector != null
                && (rule.Style.GetPropertyValue("display").Length > 0 || rule.Style.GetPropertyValue("visibility").Length > 0)).ToArray();
            var withoutBox = new HashSet<IElement>();
            // This pass has a budget of its own, so it doesn't use up the one that styling the page needs.
            var budget = new HtmlCssProcessingBudget(_options.Limits);
            foreach (IElement element in body.QuerySelectorAll("*")) {
                _cancellationToken.ThrowIfCancellationRequested();
                IElement? parent = element.ParentElement;
                bool parentHasNoBox = parent != null && withoutBox.Contains(parent);
                bool hidden = parent != null && _hiddenElements.Contains(parent);
                string? display = null, visibility = null;
                string? style = element.GetAttribute("style");
                List<AngleSharp.Css.Dom.ICssStyleRule> matching = _materializedRoleTableElements.Contains(element) ? []
                    : rules.Where(rule => MatchesHidingRule(rule, element, budget)).ToList();
                if (style != null && (style.IndexOf("display", StringComparison.OrdinalIgnoreCase) >= 0
                        || style.IndexOf("visibility", StringComparison.OrdinalIgnoreCase) >= 0)
                    || matching.Count > 0) {
                    var declarations = CollectCssDeclarations(element, inheritedOnly: false, matching);
                    if (declarations.TryGetValue("display", out var displayValue)) display = displayValue.Value.Trim();
                    if (declarations.TryGetValue("visibility", out var visibilityValue)) visibility = visibilityValue.Value.Trim();
                }

                bool noBox = parentHasNoBox || (string.IsNullOrEmpty(display)
                    ? element.HasAttribute("hidden") || element.HasAttribute("popover")
                        || element.TagName.Equals("dialog", StringComparison.OrdinalIgnoreCase) && !element.HasAttribute("open")
                    : display!.Equals("none", StringComparison.OrdinalIgnoreCase));
                if (noBox) {
                    withoutBox.Add(element);
                    hidden = true;
                } else if (visibility != null) {
                    if (visibility.Equals("hidden", StringComparison.OrdinalIgnoreCase)
                        || visibility.Equals("collapse", StringComparison.OrdinalIgnoreCase)) {
                        hidden = true;
                    } else if (hidden && (visibility.Equals("visible", StringComparison.OrdinalIgnoreCase)
                        || visibility.Equals("initial", StringComparison.OrdinalIgnoreCase))) {
                        hidden = false;
                        for (IElement? up = parent; up != null && _hiddenElements.Contains(up) && _partlyHiddenElements.Add(up);) up = up.ParentElement;
                    }
                }
                if (hidden) _hiddenElements.Add(element);
            }
        }

        private bool MatchesHidingRule(AngleSharp.Css.Dom.ICssStyleRule rule, IElement element, HtmlCssProcessingBudget budget) {
            RecordSelectorEvaluation(budget);
            return SelectorMatches(rule, element);
        }

        private bool StartsHiddenContent(INode node) {
            if (_hiddenDepth > 0 || _hiddenElements.Count == 0) return false;
            return node switch {
                IElement element => _hiddenElements.Contains(element) && !_partlyHiddenElements.Contains(element),
                IText text => text.ParentElement is { } parent && _hiddenElements.Contains(parent),
                _ => false
            };
        }

        /// <summary>The end of the content before a hidden element is written, to find what the element adds.</summary>
        private readonly struct ContentMark {
            internal ContentMark(OfficeXmlNode container, OfficeXmlNode after, OfficeXmlNode paragraph) {
                Container = container;
                After = after;
                BeforeAfter = after.Exists ? after.PreviousSibling : default;
                Until = after.Exists ? after.NextSibling : container.Children().First();
                Paragraph = paragraph;
                LastInline = paragraph.Exists ? paragraph.Children().Last() : default;
                // The first text of a paragraph can fill the empty run it starts with.
                LastInlineIsEmpty = LastInline.IsW("r") && !HasRunContent(LastInline);
            }

            private OfficeXmlNode Container { get; }
            private OfficeXmlNode After { get; }
            private OfficeXmlNode BeforeAfter { get; }
            private OfficeXmlNode Until { get; }
            internal OfficeXmlNode Paragraph { get; }
            private OfficeXmlNode LastInline { get; }
            private bool LastInlineIsEmpty { get; }

            internal IEnumerable<OfficeXmlNode> NewBlocks() {
                OfficeXmlNode node = After.Exists && After.Parent.Exists ? After.NextSibling
                    : BeforeAfter.Exists && BeforeAfter.Parent.Exists ? BeforeAfter.NextSibling : Container.Children().First();
                for (; node.Exists && node != Until; node = node.NextSibling) yield return node;
            }

            internal IEnumerable<OfficeXmlNode> NewInlines() {
                if (Paragraph.IsNone || Paragraph.Parent.IsNone) yield break;
                OfficeXmlNode node = LastInline.IsNone || LastInline.Parent.IsNone ? Paragraph.Children().First()
                    : LastInlineIsEmpty ? LastInline : LastInline.NextSibling;
                for (; node.Exists; node = node.NextSibling) yield return node;
            }
        }

        private void ProcessHiddenNode(Action process, WordSection section, WordParagraph? currentParagraph, WordTableCell? cell, WordHeaderFooter? headerFooter) {
            OfficeXmlNode container = cell?.Node() ?? headerFooter?.Node() ?? section._document.BodyNode();
            OfficeXmlNode last = default;
            if (cell != null || headerFooter != null || !section.TryGetLastBlockNodes(out last, out _)) last = container.Children().Last();
            var marks = new List<ContentMark> { new(container, last, last.IsW("p") ? last : default) };
            if (currentParagraph?.Node() is { Exists: true } current && current != last) marks.Add(new(current.Parent, current, current));

            _hiddenDepth++;
            try {
                process();
            } finally {
                _hiddenDepth--;
            }

            foreach (ContentMark mark in marks) {
                foreach (OfficeXmlNode block in mark.NewBlocks()) HideContent(block);
                bool added = false;
                foreach (OfficeXmlNode inline in mark.NewInlines()) {
                    HideContent(inline);
                    added = true;
                }
                if (added) _paragraphsWithHiddenText.Add(mark.Paragraph);
            }
        }

        private void HideContent(OfficeXmlNode node) {
            if (node.IsW("p")) _paragraphsWithHiddenText.Add(node);
            if (node.IsW("r") || node.Is(WordXml.M, "r")) HideRun(node);
            if (node.IsW("tr")) HideRow(node);
            foreach (OfficeXmlNode paragraph in node.Descendants(WordXml.W, "p")) _paragraphsWithHiddenText.Add(paragraph);
            foreach (OfficeXmlNode run in node.Descendants(WordXml.W, "r")) HideRun(run);
            foreach (OfficeXmlNode run in node.Descendants(WordXml.M, "r")) HideRun(run);
            foreach (OfficeXmlNode row in node.Descendants(WordXml.W, "tr")) HideRow(row);
        }

        private static void HideRow(OfficeXmlNode row) =>
            WordXmlEdits.ReplaceChild(row.GetOrPrependChild(WordXml.W, "trPr"), "hidden", new OfficeXmlChildOrder([WordXml.W], ["hidden"]));

        private static void HideRun(OfficeXmlNode run) {
            OfficeXmlNode properties = run.WChild("rPr");
            if (properties.IsNone) {
                OfficeXmlNode first = run.Children().First();
                properties = run.InsertBefore(run.CreateElement(WordXml.W, "rPr"), first.Is(WordXml.M, "rPr") ? first.NextSibling : first);
            }
            WordXmlEdits.ReplaceChild(properties, "vanish", WRPrView.Order);
        }

        private static bool HasRunContent(OfficeXmlNode run) =>
            run.Children().ToList().Any(child => !child.IsW("rPr") && !(child.IsW("t") && child.InnerText.Length == 0));

        /// <summary>Hides the paragraph marks that would leave an empty line where all text is hidden.</summary>
        private void HideParagraphsWithoutVisibleContent() {
            foreach (OfficeXmlNode paragraph in _paragraphsWithHiddenText) {
                if (paragraph.Parent.IsNone || paragraph.WChild("pPr").WChild("sectPr").Exists) continue;
                if (paragraph.Descendants(WordXml.W, "r").Any(run => HasRunContent(run) && run.WChild("rPr").WChild("vanish").IsNone)
                    || paragraph.Descendants(WordXml.M, "r").Any(run => run.WChild("rPr").WChild("vanish").IsNone)) continue;
                OfficeXmlNode mark = paragraph.GetOrPrependChild(WordXml.W, "pPr").GetOrAddChild(WordXml.W, "rPr", WPPrView.Order);
                WordXmlEdits.ReplaceChild(mark, "vanish", WRPrView.Order);
            }
            _paragraphsWithHiddenText.Clear();
        }
    }
}

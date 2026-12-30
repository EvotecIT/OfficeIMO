using AngleSharp.Dom;
using OfficeIMO.Html;
using OfficeIMO.Markdown;

namespace OfficeIMO.Markdown.Html;

internal sealed partial class HtmlToMarkdownConverter {
    private static void AppendParagraphElement(List<IMarkdownBlock> blocks, IElement element, ConversionContext context) {
        if (TryConvertParagraphAsStandaloneMediaBlock(element, context, out var mediaBlocks)) {
            blocks.AddRange(mediaBlocks);
            return;
        }

        var inlineSequence = NormalizeInlineSequenceForBlock(ConvertInlineNodesToInlineSequence(element.ChildNodes, context));
        if (HasVisibleInlineContent(inlineSequence)) {
            blocks.Add(new ParagraphBlock(inlineSequence));
        }
    }

    private static bool TryConvertParagraphAsStandaloneMediaBlock(IElement element, ConversionContext context, out IReadOnlyList<IMarkdownBlock> blocks) {
        blocks = Array.Empty<IMarkdownBlock>();
        if (element == null || context == null) {
            return false;
        }

        IElement? onlyElement = null;
        var childNodes = element.ChildNodes;
        for (int i = 0; i < childNodes.Length; i++) {
            switch (childNodes[i]) {
                case IComment:
                    continue;
                case IText textNode when string.IsNullOrWhiteSpace(textNode.Data):
                    continue;
                case IElement childElement:
                    if (onlyElement != null) {
                        return false;
                    }

                    onlyElement = childElement;
                    break;
                default:
                    return false;
            }
        }

        if (onlyElement == null) {
            return false;
        }

        bool isStandaloneMedia = HasEffectiveTagName(onlyElement, context, "IMG")
                                 || HasEffectiveTagName(onlyElement, context, "PICTURE")
                                 || CanConvertAnchorToLinkedImageBlock(onlyElement, context);
        if (!isStandaloneMedia) {
            return false;
        }

        var converted = ConvertElementToBlocks(onlyElement, context).ToArray();
        if (converted.Length == 0) {
            return false;
        }

        blocks = converted;
        return true;
    }

    private static HeadingBlock ConvertHeadingElement(IElement element, int level, ConversionContext context) {
        return new HeadingBlock(level, NormalizeInlineSequenceForBlock(ConvertInlineNodesToInlineSequence(element.ChildNodes, context)));
    }

    private static IMarkdownBlock ConvertListElement(IElement element, bool ordered, ConversionContext context) {
        if (ordered) {
            var list = new OrderedListBlock();
            list.MarkerStyle = ParseOrderedListMarkerStyle(element.GetLowerCaseNamedAttribute("type"));
            List<(IElement? Element, ListItem Item)> items = ConvertListItems(element, context);
            bool reversed = element.HasAttribute("reversed");
            list.Reversed = reversed;
            int currentValue = reversed ? items.Count(static item => item.Element != null) : 1;
            if (HtmlIntegerSemantics.TryParseInteger(element.GetLowerCaseNamedAttribute("start"), out int start)) {
                currentValue = start;
            }
            list.Start = currentValue;
            int step = reversed ? -1 : 1;

            foreach ((IElement? itemElement, ListItem item) in items) {
                if (HtmlIntegerSemantics.TryParseInteger(itemElement?.GetAttribute("value"), out int itemValue)) {
                    currentValue = itemValue;
                }
                item.MarkerText = currentValue.ToString(System.Globalization.CultureInfo.InvariantCulture) + ".";
                list.AddItem(item);
                if (itemElement != null) currentValue = HtmlIntegerSemantics.AdvanceSaturating(currentValue, step);
            }

            return list;
        }

        var unordered = new UnorderedListBlock();
        foreach ((_, ListItem item) in ConvertListItems(element, context)) {
            unordered.AddItem(item);
        }
        return unordered;
    }

    /// <summary>
    /// Converts the items of a list. Content placed directly in the list, such as <c>&lt;ul&gt;&lt;li&gt;A&lt;/li&gt;&lt;ul&gt;…</c>
    /// where a nested list belongs inside the item, joins the item before it. Without one it becomes an item of its own.
    /// </summary>
    private static List<(IElement? Element, ListItem Item)> ConvertListItems(IElement list, ConversionContext context) {
        var items = new List<(IElement? Element, ListItem Item)>();
        var stray = new List<INode>();
        void FlushStray() {
            if (stray.Count == 0) return;
            List<IMarkdownBlock> blocks = ConvertNodesToBlocks(stray, context);
            stray.Clear();
            if (blocks.Count == 0) return;
            if (items.Count == 0) {
                items.Add((null, CreateListItem(blocks, isTask: false, isChecked: false)));
                return;
            }
            foreach (IMarkdownBlock block in blocks) items[items.Count - 1].Item.AddNestedBlock(block);
        }

        foreach (INode child in list.ChildNodes) {
            if (child is IElement element && HasEffectiveTagName(element, context, "LI")) {
                FlushStray();
                items.Add((element, ConvertListItem(element, context)));
            } else if (child is IElement || child is IText text && (stray.Count > 0 || !string.IsNullOrWhiteSpace(text.Data))) {
                stray.Add(child);
            }
        }

        FlushStray();
        return items;
    }

    private static ListItem ConvertListItem(IElement element, ConversionContext context) {
        // Set only for a task item, whose checkbox is not part of the content.
        List<INode>? filteredNodes = null;
        bool isTask = false;
        bool isChecked = false;

        var childNodes = element.ChildNodes;
        for (int i = 0; i < childNodes.Length; i++) {
            INode child = childNodes[i];
            if (child is IElement childElement
                && HasEffectiveTagName(childElement, context, "INPUT")
                && string.Equals(childElement.GetLowerCaseNamedAttribute("type"), "checkbox", StringComparison.OrdinalIgnoreCase)) {
                isTask = true;
                isChecked = childElement.HasAttribute("checked");
                filteredNodes ??= childNodes.Take(i).ToList();
                continue;
            }

            filteredNodes?.Add(child);
        }

        var blocks = ConvertNodesToBlocks(filteredNodes ?? (IEnumerable<INode>)childNodes, context);
        return CreateListItem(blocks, isTask, isChecked);
    }

    private static ListItem CreateListItem(List<IMarkdownBlock> blocks, bool isTask, bool isChecked) {
        InlineSequence firstParagraph;
        int index = 0;
        if (blocks.Count > 0 && blocks[0] is ParagraphBlock first) {
            firstParagraph = first.Inlines;
            index = 1;
        } else {
            firstParagraph = new InlineSequence();
        }

        var item = isTask ? ListItem.TaskInlines(firstParagraph, isChecked) : new ListItem(firstParagraph);
        bool encounteredNonParagraphBlock = false;
        for (; index < blocks.Count; index++) {
            if (blocks[index] is ParagraphBlock paragraph) {
                if (!encounteredNonParagraphBlock) {
                    item.AddAdditionalParagraph(paragraph.Inlines);
                } else {
                    item.AddNestedBlock(paragraph);
                }
            } else {
                encounteredNonParagraphBlock = true;
                item.AddNestedBlock(blocks[index]);
            }
        }

        return item;
    }

    private static IMarkdownBlock ConvertBlockquoteElement(IElement element, ConversionContext context) {
        if (TryConvertCalloutElement(element, context, out var callout)) {
            return callout;
        }

        var quote = new QuoteBlock();
        AppendNodesAsBlocks(quote.ChildBlockList, element.ChildNodes, context);
        // A custom converter can read the quote before the document binds its tree.
        MarkdownObjectTreeBinder.PlaceChildren(quote);

        if (quote.ChildBlocks.Count == 0) {
            string text = NormalizeBlockText(element.TextContent);
            if (text.Length > 0) {
                quote.Lines = new[] { text };
            }
        }

        return quote;
    }

    private static bool TryConvertCalloutElement(IElement element, ConversionContext context, out CalloutBlock callout) {
        callout = null!;
        if (!element.HasClass("callout")) {
            return false;
        }

        string kind = "info";
        foreach (string token in element.ClassList) {
            if (string.IsNullOrWhiteSpace(token) || token.Equals("callout", StringComparison.OrdinalIgnoreCase)) {
                continue;
            }

            kind = token.Trim().ToLowerInvariant();
            break;
        }

        var childBlocks = ConvertNodesToBlocks(element.ChildNodes, context);
        if (childBlocks.Count == 0) {
            callout = new CalloutBlock(kind, string.Empty, Array.Empty<IMarkdownBlock>());
            return true;
        }

        var blocks = new List<IMarkdownBlock>(childBlocks);
        var titleInlines = new InlineSequence();
        bool titleExplicit = IsCalloutTitleExplicit(element);
        if (!titleExplicit && blocks[0] is ParagraphBlock synthesizedTitleParagraph && IsStrongOnlyParagraph(synthesizedTitleParagraph)) {
            blocks.RemoveAt(0);
        } else if (blocks[0] is ParagraphBlock firstParagraph
            && TryExtractCalloutTitleFromParagraph(firstParagraph, out var extractedTitle)) {
            titleInlines = extractedTitle;
            blocks.RemoveAt(0);
        }

        callout = new CalloutBlock(kind, titleInlines, blocks);
        return true;
    }

    private static bool IsCalloutTitleExplicit(IElement element) {
        string? explicitAttribute = element.GetLowerCaseNamedAttribute("data-omd-callout-title-explicit");
        if (string.IsNullOrWhiteSpace(explicitAttribute)) {
            return true;
        }

        if (bool.TryParse(explicitAttribute, out bool explicitTitle)) {
            return explicitTitle;
        }

        return true;
    }

    private static bool TryExtractCalloutTitleFromParagraph(ParagraphBlock paragraph, out InlineSequence titleInlines) {
        titleInlines = new InlineSequence();
        if (paragraph == null) {
            return false;
        }

        string markdown = paragraph.Inlines.RenderMarkdown().Trim();
        if (!IsStrongOnlyMarkdown(markdown)) {
            return false;
        }

        string inner = markdown.Substring(2, markdown.Length - 4).Trim();
        if (inner.Length == 0) {
            return false;
        }

        titleInlines = ParseInlines(inner);
        return true;
    }

    private static bool IsStrongOnlyParagraph(ParagraphBlock paragraph) {
        if (paragraph == null) {
            return false;
        }

        return IsStrongOnlyMarkdown(paragraph.Inlines.RenderMarkdown().Trim());
    }

    private static bool IsStrongOnlyMarkdown(string markdown) {
        if (markdown.Length < 4
            || !markdown.StartsWith("**", StringComparison.Ordinal)
            || !markdown.EndsWith("**", StringComparison.Ordinal)) {
            return false;
        }

        return true;
    }

    private static CodeBlock ConvertPreElement(IElement element) {
        var codeElement = element.QuerySelector("code");
        string language = ExtractCodeLanguage(codeElement?.GetLowerCaseNamedAttribute("class"));
        if (language.Length == 0) language = ReadCodeLanguageAttribute(codeElement);
        if (language.Length == 0) language = ExtractCodeLanguage(element.GetLowerCaseNamedAttribute("class"));
        if (language.Length == 0) language = ReadCodeLanguageAttribute(element);
        language = NormalizeCodeLanguage(language);

        string content = codeElement?.TextContent ?? element.TextContent ?? string.Empty;
        content = content.Replace("\r\n", "\n").Replace('\r', '\n').TrimEnd('\n');
        return new CodeBlock(language, content);
    }

    private static MarkdownOrderedListMarkerStyle ParseOrderedListMarkerStyle(string? value) {
        switch (value?.Trim()) {
            case "a": return MarkdownOrderedListMarkerStyle.LowerAlpha;
            case "A": return MarkdownOrderedListMarkerStyle.UpperAlpha;
            case "i": return MarkdownOrderedListMarkerStyle.LowerRoman;
            case "I": return MarkdownOrderedListMarkerStyle.UpperRoman;
            default: return MarkdownOrderedListMarkerStyle.Decimal;
        }
    }

    private static string ReadCodeLanguageAttribute(IElement? element) {
        if (element == null) return string.Empty;
        foreach (string name in new[] { "data-language", "data-lang", "lang" }) {
            string? value = element.GetAttribute(name);
            if (!string.IsNullOrWhiteSpace(value)) return value!.Trim();
        }
        return string.Empty;
    }

    private static string ExtractCodeLanguage(string? classValue) {
        if (string.IsNullOrWhiteSpace(classValue)) {
            return string.Empty;
        }

        foreach (string token in classValue!.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries)) {
            if (token.StartsWith("language-", StringComparison.OrdinalIgnoreCase)) {
                return token.Substring("language-".Length);
            }
            if (token.StartsWith("lang-", StringComparison.OrdinalIgnoreCase)) {
                return token.Substring("lang-".Length);
            }
        }

        return string.Empty;
    }

    private static string NormalizeCodeLanguage(string? value) {
        if (string.IsNullOrWhiteSpace(value)) return string.Empty;
        string candidate = value!.Trim();
        if (candidate.Length > 64) return string.Empty;
        for (int index = 0; index < candidate.Length; index++) {
            char character = candidate[index];
            if (!(char.IsLetterOrDigit(character)
                || character == '-'
                || character == '_'
                || character == '+'
                || character == '.'
                || character == '#')) {
                return string.Empty;
            }
        }
        return candidate;
    }

}

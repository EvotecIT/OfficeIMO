using AngleSharp.Dom;
using OfficeIMO.Html;
using OfficeIMO.Markdown;

namespace OfficeIMO.Markdown.Html;

internal sealed partial class HtmlToMarkdownConverter {
    private static readonly HashSet<string> s_BlockTags = new(StringComparer.OrdinalIgnoreCase) {
        "ADDRESS", "ARTICLE", "ASIDE", "BLOCKQUOTE", "BODY", "DETAILS", "DIV", "DL", "FIGURE",
        "FOOTER", "FORM", "H1", "H2", "H3", "H4", "H5", "H6", "HEADER", "HR", "LI", "MAIN",
        "NAV", "OL", "P", "PICTURE", "PRE", "SECTION", "TABLE", "UL"
    };

    private static readonly HashSet<string> s_InlineTags = new(StringComparer.OrdinalIgnoreCase) {
        "A", "ABBR", "B", "BDI", "BDO", "BR", "BUTTON", "CITE", "CODE", "DATA", "DEL", "DFN",
        "EM", "I", "IMG", "INPUT", "INS", "KBD", "LABEL", "MARK", "Q", "RP", "RT", "RTC", "RUBY",
        "S", "SAMP", "SMALL", "SPAN", "STRONG", "SUB", "SUP", "TIME", "U", "VAR", "WBR"
    };

    private static List<IMarkdownBlock> ConvertNodesToBlocks(IEnumerable<INode> nodes, ConversionContext context) {
        var blocks = new List<IMarkdownBlock>();
        AppendNodesAsBlocks(blocks, nodes, context);
        return blocks;
    }

    private static void AppendNodesAsBlocks(List<IMarkdownBlock> blocks, IEnumerable<INode> nodes, ConversionContext context) {
        List<INode>? inlineBuffer = null;
        if (nodes is INodeList nodeList) {
            for (int i = 0; i < nodeList.Length; i++) {
                AppendNodeAsBlocks(blocks, ref inlineBuffer, nodeList[i], context);
            }
        } else {
            foreach (var node in nodes) {
                AppendNodeAsBlocks(blocks, ref inlineBuffer, node, context);
            }
        }

        FlushInlineParagraph(blocks, inlineBuffer, context);
    }

    private static void AppendNodeAsBlocks(List<IMarkdownBlock> blocks, ref List<INode>? inlineBuffer, INode node, ConversionContext context) {
        context.CancellationToken.ThrowIfCancellationRequested();
        if (node is IComment) {
            return;
        }

        if (node is IElement element) {
            if (ShouldIgnoreElement(element, context)) {
                return;
            }

            if (ShouldTreatAsBlockElement(element, context)) {
                FlushInlineParagraph(blocks, inlineBuffer, context);
                AppendElementBlocks(blocks, element, context);
                return;
            }
        }

        // Whitespace that starts a run of inline content is trimmed away, so whitespace between blocks adds nothing.
        if ((inlineBuffer == null || inlineBuffer.Count == 0) && node is IText text && string.IsNullOrWhiteSpace(text.Data)) {
            return;
        }

        (inlineBuffer ??= new List<INode>()).Add(node);
    }

    private static void FlushInlineParagraph(List<IMarkdownBlock> blocks, List<INode>? inlineBuffer, ConversionContext context) {
        if (inlineBuffer == null || inlineBuffer.Count == 0) {
            return;
        }

        InlineSequence inlineSequence = NormalizeInlineSequenceForBlock(ConvertInlineNodesToInlineSequence(inlineBuffer, context));
        inlineBuffer.Clear();
        if (HasVisibleInlineContent(inlineSequence)) {
            blocks.Add(new ParagraphBlock(inlineSequence));
        }
    }

    private static bool IsBlockElement(IElement element, ConversionContext context) {
        return s_BlockTags.Contains(GetEffectiveTagName(element, context));
    }

    private static bool IsInlineElement(IElement element, ConversionContext context) {
        return s_InlineTags.Contains(GetEffectiveTagName(element, context));
    }

    private static bool ShouldTreatAsBlockElement(IElement element, ConversionContext context) {
        if (ShouldTreatAsIntrinsicBlockElement(element, context)) {
            return true;
        }

        if (HasDirectBlockChildren(element, context)) {
            return true;
        }

        return ShouldTreatAsNonIntrinsicBlockElement(element, context);
    }

    private static bool ShouldTreatAsNonIntrinsicBlockElement(IElement element, ConversionContext context) {
        if (!IsInlineElement(element, context)) {
            if (IsVisualContractElement(element)
                || context.Options.PreservesUnknownBlocks) {
                return true;
            }

            return !HasVisibleInlineSibling(element, context);
        }

        return false;
    }

    private static bool ShouldTreatAsIntrinsicBlockElement(IElement element, ConversionContext context) =>
        context.Footnotes.TryGetDefinitionLabel(element, out _)
        || context.Footnotes.ShouldConvertContainer(element)
        || HtmlAccessibilitySemantics.TryGetHeadingLevel(element, out _)
        || IsBlockElement(element, context)
        || CanConvertAnchorToLinkedImageBlock(element, context);

    private static bool IsVisualContractElement(IElement element) {
        if (element == null || !HasVisualContractAttribute(element)) {
            return false;
        }

        var attributes = new List<KeyValuePair<string, string?>>();
        foreach (var attribute in element.Attributes) {
            attributes.Add(new KeyValuePair<string, string?>(attribute.Name, attribute.Value));
        }

        return MarkdownVisualElementContract.TryParse(attributes, out _);
    }

    // The contract needs this attribute, so most elements are answered without copying attributes.
    private static bool HasVisualContractAttribute(IElement element) {
        var attributes = element.Attributes;
        for (int index = 0; index < attributes.Length; index++) {
            if (string.Equals(attributes[index]?.Name, MarkdownVisualElementContract.AttributeVisualContract, StringComparison.OrdinalIgnoreCase)) {
                return true;
            }
        }

        return false;
    }

    private static bool HasVisibleInlineSibling(IElement element, ConversionContext context) {
        if (element == null || element.ParentElement == null) {
            return false;
        }

        var siblings = element.ParentElement.ChildNodes;
        for (int i = 0; i < siblings.Length; i++) {
            var sibling = siblings[i];
            if (ReferenceEquals(sibling, element)) {
                continue;
            }

            if (IsVisibleInlineFlowNode(sibling, context)) {
                return true;
            }
        }

        return false;
    }

    private static bool IsVisibleInlineFlowNode(INode node, ConversionContext context) {
        switch (node) {
            case IText text:
                return !string.IsNullOrWhiteSpace(text.Data);
            case IElement element:
                if (ShouldIgnoreElement(element, context) || IsBlockElement(element, context)) {
                    return false;
                }

                return !HasDirectBlockChildren(element, context);
            default:
                return false;
        }
    }

    private static bool CanConvertAnchorToLinkedImageBlock(IElement element, ConversionContext context) {
        if (element == null
            || context == null
            || !TryResolveAnchorMediaElement(element, context, out var mediaElement)) {
            return false;
        }

        string href = ResolveUrl(element.GetLowerCaseNamedAttribute("href"), context);
        if (string.IsNullOrWhiteSpace(href)) {
            return false;
        }

        if (HasEffectiveTagName(mediaElement, context, "IMG")) {
            return CanCreateImageBlockWithoutSideEffects(mediaElement, context);
        }

        return HasEffectiveTagName(mediaElement, context, "PICTURE")
               && CanCreatePictureImageBlockWithoutSideEffects(mediaElement, context);
    }

    // Answers for elements without element children are not cached: they follow from the child list, and most
    // elements of a document are such leaves.
    private static bool HasDirectBlockChildren(IElement element, ConversionContext context) {
        if (!HasElementChild(element)) {
            return false;
        }

        // A few children without elements of their own are read again in less time than an answer is kept.
        bool isShort = HasFewLeafChildren(element);
        if (isShort && TryFindBlockChildWithoutSearch(element, context, out bool hasBlockChild)) {
            return hasBlockChild;
        }

        var cache = context.BlockDescendantCache;
        if (cache.TryGetValue(element, out bool cached)) {
            return cached;
        }

        if (!isShort && TryFindBlockChildWithoutSearch(element, context, out hasBlockChild)) {
            cache[element] = hasBlockChild;
            return hasBlockChild;
        }

        var pending = context.PendingBlockDescendants;
        int outerCount = pending.Count;
        pending.Push((element, false));
        while (pending.Count > outerCount) {
            var current = pending.Pop();
            if (cache.ContainsKey(current.Element)) {
                continue;
            }

            // Child nodes are read by index; Children builds a collection on every read.
            var childNodes = current.Element.ChildNodes;
            if (!current.Expanded) {
                int countBefore = pending.Count;
                pending.Push((current.Element, true));
                for (int i = 0; i < childNodes.Length; i++) {
                    if (childNodes[i] is IElement child && HasElementChild(child) && !cache.ContainsKey(child)) {
                        pending.Push((child, false));
                    }
                }

                if (pending.Count > countBefore + 1) {
                    continue;
                }

                pending.Pop();
            }

            bool containsBlock = false;
            for (int i = 0; i < childNodes.Length; i++) {
                if (childNodes[i] is not IElement child) {
                    continue;
                }

                if (ShouldTreatAsIntrinsicBlockElement(child, context)
                    || (HasElementChild(child) && cache.TryGetValue(child, out bool childContainsBlock) && childContainsBlock)
                    || ShouldTreatAsNonIntrinsicBlockElement(child, context)) {
                    containsBlock = true;
                    break;
                }
            }

            cache[current.Element] = containsBlock;
        }

        return cache.TryGetValue(element, out bool result) && result;
    }

    // Most containers hold a block, and most paragraphs, headings and cells only text, links and formatting.
    // Both are decided here; anything else needs a search of the descendants.
    private static bool TryFindBlockChildWithoutSearch(IElement element, ConversionContext context, out bool hasBlockChild) {
        hasBlockChild = false;
        bool decided = true;
        var childNodes = element.ChildNodes;
        for (int i = 0; i < childNodes.Length; i++) {
            if (childNodes[i] is not IElement child) {
                continue;
            }

            if (ShouldTreatAsIntrinsicBlockElement(child, context)) {
                hasBlockChild = true;
                return true;
            }

            decided = decided && IsInlineElement(child, context) && !HasElementChild(child);
        }

        return decided;
    }

    private static bool HasFewLeafChildren(IElement element) {
        var childNodes = element.ChildNodes;
        if (childNodes.Length > 8) {
            return false;
        }

        for (int i = 0; i < childNodes.Length; i++) {
            if (childNodes[i] is IElement child && HasElementChild(child)) {
                return false;
            }
        }

        return true;
    }

    private static bool HasElementChild(IElement element) {
        var childNodes = element.ChildNodes;
        for (int i = 0; i < childNodes.Length; i++) {
            if (childNodes[i] is IElement) {
                return true;
            }
        }

        return false;
    }

    private static List<IMarkdownBlock> ConvertElementToBlocks(IElement element, ConversionContext context) {
        var blocks = new List<IMarkdownBlock>();
        AppendElementBlocks(blocks, element, context);
        return blocks;
    }

    private static void AppendElementBlocks(List<IMarkdownBlock> blocks, IElement element, ConversionContext context) {
        context.CancellationToken.ThrowIfCancellationRequested();
        if (IsPassThroughTag(element, context)) {
            blocks.Add(new HtmlRawBlock(NormalizeRawElement(element, context)));
            return;
        }

        if (TryConvertVisualContractElement(element, context, out var visualBlock)) {
            blocks.Add(visualBlock);
            return;
        }

        if (TryConvertMermaidElement(element, out var mermaidBlock)) {
            blocks.Add(mermaidBlock);
            return;
        }

        if (TryConvertMathElement(element, out var mathBlock)) {
            blocks.Add(mathBlock);
            return;
        }

        if (TryConvertConfiguredElementConverters(element, context, out var customBlocks)) {
            blocks.AddRange(customBlocks);
            return;
        }

        if (TryConvertFootnoteElement(element, context, out IReadOnlyList<IMarkdownBlock> footnoteBlocks)) {
            blocks.AddRange(footnoteBlocks);
            return;
        }

        if (HtmlAccessibilitySemantics.TryGetHeadingLevel(element, out int accessibleHeadingLevel)) {
            blocks.Add(ConvertHeadingElement(element, accessibleHeadingLevel, context));
            return;
        }

        string tag = GetEffectiveTagName(element, context);
        switch (tag) {
            case "P":
                AppendParagraphElement(blocks, element, context);
                return;
            case "H1":
            case "H2":
            case "H3":
            case "H4":
            case "H5":
            case "H6":
                blocks.Add(ConvertHeadingElement(element, tag[1] - '0', context));
                return;
            case "UL":
                blocks.Add(ConvertListElement(element, ordered: false, context));
                return;
            case "OL":
                blocks.Add(ConvertListElement(element, ordered: true, context));
                return;
            case "BLOCKQUOTE":
                blocks.Add(ConvertBlockquoteElement(element, context));
                return;
            case "PRE":
                blocks.Add(ConvertPreElement(element));
                return;
            case "TABLE":
                IElement? caption = FindDirectChildByEffectiveTagName(element, context, "CAPTION");
                if (caption != null) {
                    InlineSequence captionInlines = NormalizeInlineSequenceForBlock(
                        ConvertInlineNodesToInlineSequence(caption.ChildNodes, context));
                    if (HasVisibleInlineContent(captionInlines)) {
                        context.Diagnostics.Add(new HtmlDiagnostic(
                            "OfficeIMO.Markdown.Html",
                            HtmlConversionDiagnosticCodes.ContentApproximated,
                            "A table caption was retained as a preceding paragraph because Markdown tables have no native caption.",
                            OfficeDiagnosticSeverity.Warning,
                            source: !string.IsNullOrEmpty(element.Id) ? "#" + element.Id : "table",
                            detail: "projection=adjacentParagraph",
                            lossKind: OfficeConversionLossKind.Approximation));
                        blocks.Add(new ParagraphBlock(captionInlines));
                    }
                }
                blocks.Add(ConvertTableElement(element, context));
                return;
            case "HR":
                blocks.Add(new HorizontalRuleBlock());
                return;
            case "IMG":
                blocks.AddRange(ConvertImageElement(element, context));
                return;
            case "PICTURE":
                blocks.AddRange(ConvertPictureElement(element, context));
                return;
            case "FIGURE":
                blocks.AddRange(ConvertFigureElement(element, context));
                return;
            case "AUDIO":
            case "VIDEO":
                blocks.AddRange(ConvertMediaElement(element, context));
                return;
            case "A":
                if (TryCreateLinkedImageBlockFromAnchor(element, context, out var linkedImage)) {
                    blocks.Add(linkedImage);
                    return;
                }

                if (HasRejectedHref(element, context)) {
                    AppendNodesAsBlocks(blocks, element.ChildNodes, context);
                    return;
                }

                if (TryConvertRejectedAnchorMedia(element, context, out var anchorMediaBlocks)) {
                    blocks.AddRange(anchorMediaBlocks);
                    return;
                }

                if (context.Options.PreservesUnknownBlocks) {
                    blocks.Add(new HtmlRawBlock(NormalizeRawElement(element, context)));
                    return;
                }

                var anchorInline = NormalizeInlineSequenceForBlock(ConvertInlineNodesToInlineSequence(element.ChildNodes, context));
                if (!HasVisibleInlineContent(anchorInline)) {
                    return;
                }

                blocks.Add(new ParagraphBlock(anchorInline));
                return;
            case "DETAILS":
                blocks.Add(ConvertDetailsElement(element, context));
                return;
            case "DL":
                blocks.Add(ConvertDefinitionListElement(element, context));
                return;
            case "DIV":
            case "SECTION":
            case "ARTICLE":
            case "MAIN":
            case "HEADER":
            case "FOOTER":
            case "NAV":
            case "ASIDE":
            case "FORM":
            case "ADDRESS":
            case "BODY":
                if (HasDirectBlockChildren(element, context)) {
                    AppendNodesAsBlocks(blocks, element.ChildNodes, context);
                    return;
                }

                var inlineSequence = NormalizeInlineSequenceForBlock(ConvertInlineNodesToInlineSequence(element.ChildNodes, context));
                if (!HasVisibleInlineContent(inlineSequence)) {
                    return;
                }

                blocks.Add(new ParagraphBlock(inlineSequence));
                return;
            default:
                blocks.AddRange(ConvertUnknownElementToBlocks(element, context));
                return;
        }
    }

    private static bool HasRejectedHref(IElement element, ConversionContext context) {
        if (element == null || context == null || !HasEffectiveTagName(element, context, "A")) {
            return false;
        }

        string? href = element.GetLowerCaseNamedAttribute("href");
        return !string.IsNullOrWhiteSpace(href) && string.IsNullOrWhiteSpace(ResolveUrl(href, context));
    }

    private static bool TryConvertRejectedAnchorMedia(IElement element, ConversionContext context, out IReadOnlyList<IMarkdownBlock> blocks) {
        blocks = Array.Empty<IMarkdownBlock>();
        if (element == null
            || context == null
            || !HasEffectiveTagName(element, context, "A")
            || !TryResolveAnchorMediaElement(element, context, out var mediaElement)) {
            return false;
        }

        if (!HasRejectedMediaSourceCandidate(mediaElement, context)
            && !HasBlockedBase64MediaSourceCandidate(mediaElement, context)) {
            return false;
        }

        blocks = ConvertNodesToBlocks(new INode[] { mediaElement }, context);
        return true;
    }

    private static bool TryConvertConfiguredElementConverters(IElement element, ConversionContext context, out IReadOnlyList<IMarkdownBlock> blocks) {
        blocks = Array.Empty<IMarkdownBlock>();
        if (element == null || context == null || !context.Options.HasElementBlockConverters) {
            return false;
        }

        return TryConvertWithElementConverters(element, context, ref blocks);
    }

    private static bool TryConvertWithElementConverters(IElement element, ConversionContext context, ref IReadOnlyList<IMarkdownBlock> blocks) {
        var conversionContext = new MarkdownHtmlBlockConversionContext(
            element,
            context.Options,
            nodes => ConvertNodesToBlocks(nodes, context),
            nodes => NormalizeInlineSequenceForBlock(ConvertInlineNodesToInlineSequence(nodes, context)),
            NormalizeBlockText);

        for (int i = 0; i < context.Options.ElementBlockConverters.Count; i++) {
            context.CancellationToken.ThrowIfCancellationRequested();
            var converter = context.Options.ElementBlockConverters[i];
            if (converter == null) {
                continue;
            }

            bool converted = converter.TryConvert(conversionContext, out var convertedBlocks);
            context.CancellationToken.ThrowIfCancellationRequested();
            if (converted) {
                blocks = convertedBlocks!;
                return true;
            }
        }

        return false;
    }

    private static bool TryConvertVisualContractElement(IElement element, ConversionContext context, out SemanticFencedBlock visualBlock) {
        visualBlock = null!;
        if (element == null || context == null || !HasVisualContractAttribute(element)) {
            return false;
        }

        var attributes = new List<KeyValuePair<string, string?>>();
        foreach (var attribute in element.Attributes) {
            attributes.Add(new KeyValuePair<string, string?>(attribute.Name, attribute.Value));
        }

        if (!MarkdownVisualElementContract.TryParse(attributes, out var visualElement)) {
            return false;
        }

        if (!visualElement!.TryDecodePayload(out var payload)) {
            return false;
        }

        var roundTripContext = new MarkdownVisualElementRoundTripContext(
            element.TagName,
            visualElement,
            payload!,
            TryReadVisualContractCaption(element));

        for (int i = 0; i < context.Options.VisualElementRoundTripHints.Count; i++) {
            var hint = context.Options.VisualElementRoundTripHints[i];
            if (hint == null) {
                continue;
            }

            if (hint.TryCreateBlock(roundTripContext, out var hintedBlock)) {
                visualBlock = hintedBlock!;
                return true;
            }
        }

        visualBlock = roundTripContext.CreateBlock();
        return true;
    }

    private static string? TryReadVisualContractCaption(IElement element) {
        if (element == null) {
            return null;
        }

        if (!element.TagName.Equals("FIGURE", StringComparison.OrdinalIgnoreCase)) {
            return null;
        }

        foreach (var child in element.Children) {
            if (!child.TagName.Equals("FIGCAPTION", StringComparison.OrdinalIgnoreCase)) {
                continue;
            }

            var caption = NormalizeBlockText(child.TextContent);
            return caption.Length == 0 ? null : caption;
        }

        return null;
    }

    private static string BuildFenceInfoString(MarkdownVisualElement visualElement) {
        if (visualElement == null || string.IsNullOrWhiteSpace(visualElement.FenceLanguage)) {
            return string.Empty;
        }

        return MarkdownVisualElementRoundTripContext.BuildFenceInfoString(visualElement);
    }

    private static bool TryConvertMermaidElement(IElement element, out SemanticFencedBlock mermaidBlock) {
        mermaidBlock = null!;
        if (element == null
            || !element.TagName.Equals("PRE", StringComparison.OrdinalIgnoreCase)
            || !element.HasClass("mermaid")) {
            return false;
        }

        var content = (element.TextContent ?? string.Empty)
            .Replace("\r\n", "\n")
            .Replace('\r', '\n')
            .TrimEnd('\n');
        if (string.IsNullOrWhiteSpace(content)) {
            return false;
        }

        mermaidBlock = new SemanticFencedBlock(MarkdownSemanticKinds.Mermaid, "mermaid", content);
        return true;
    }

    private static bool TryConvertMathElement(IElement element, out SemanticFencedBlock mathBlock) {
        mathBlock = null!;
        if (element == null
            || !element.TagName.Equals("DIV", StringComparison.OrdinalIgnoreCase)
            || !element.HasClass("omd-math")) {
            return false;
        }

        var content = (element.TextContent ?? string.Empty)
            .Replace("\r\n", "\n")
            .Replace('\r', '\n')
            .Trim();
        if (!TryExtractDisplayMathContent(content, out var mathContent)) {
            return false;
        }

        mathBlock = new SemanticFencedBlock(MarkdownSemanticKinds.Math, "math", mathContent);
        return true;
    }

    private static bool TryExtractDisplayMathContent(string content, out string mathContent) {
        mathContent = string.Empty;
        if (string.IsNullOrWhiteSpace(content)) {
            return false;
        }

        if (content.StartsWith("$$", StringComparison.Ordinal)
            && content.EndsWith("$$", StringComparison.Ordinal)
            && content.Length >= 4) {
            mathContent = content.Substring(2, content.Length - 4).Trim('\r', '\n');
            return mathContent.Length > 0;
        }

        return false;
    }

}

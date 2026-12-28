using AngleSharp.Dom;
using OfficeIMO.Html;

namespace OfficeIMO.Markdown.Html;

internal sealed partial class HtmlToMarkdownConverter {
    internal static InlineSequence ConvertInlineNodesToInlineSequence(IEnumerable<INode> nodes, ConversionContext? context) {
        if (nodes is INodeList nodeList) {
            // One inline per child node is the usual result, so size the sequence for that.
            var sized = new InlineSequence(nodeList.Length) { AutoSpacing = false };
            for (int i = 0; i < nodeList.Length; i++) {
                bool trimEnd = NextVisibleInlineNodeIsBoundary(nodeList, i + 1, context);
                AppendInlineNode(sized, nodeList[i], context, trimEnd);
            }

            return sized;
        }

        var sequence = new InlineSequence { AutoSpacing = false };
        var materializedNodes = nodes as IList<INode> ?? nodes.ToList();
        for (int i = 0; i < materializedNodes.Count; i++) {
            bool trimEnd = NextVisibleInlineNodeIsBoundary(materializedNodes, i + 1, context);
            AppendInlineNode(sequence, materializedNodes[i], context, trimEnd);
        }
        return sequence;
    }

    private static string ConvertInlineNodesToMarkdown(IEnumerable<INode> nodes, ConversionContext? context) {
        var sb = new StringBuilder();
        foreach (var node in nodes) {
            sb.Append(ConvertInlineNodeToMarkdown(node, context));
        }
        return sb.ToString();
    }

    private static void AppendInlineNode(InlineSequence sequence, INode node, ConversionContext? context, bool trimEnd) {
        context?.CancellationToken.ThrowIfCancellationRequested();
        switch (node) {
            case null:
            case IComment:
                return;
            case IText text:
                AppendNormalizedText(sequence, text.Data, trimEnd, context);
                return;
            case IElement element:
                if (context != null && ShouldIgnoreElement(element, context)) {
                    return;
                }
                AppendInlineElement(sequence, element, context);
                return;
        }
    }

    private static void AppendInlineElement(InlineSequence sequence, IElement element, ConversionContext? context) {
        if (IsPassThroughTag(element, context)) {
            sequence.AddRaw(new HtmlRawInline(NormalizeRawElement(element, context)));
            return;
        }

        if (TryConvertConfiguredInlineElementConverters(sequence, element, context)) {
            return;
        }

        if (context != null && element.TagName.Equals("A", StringComparison.OrdinalIgnoreCase)) {
            if (context.Footnotes.IsBacklink(element)) return;
            if (context.Footnotes.TryGetReferenceLabel(element, out string footnoteLabel)) {
                sequence.FootnoteRef(footnoteLabel);
                return;
            }
        }
        if (context != null && context.Footnotes.TryGetWrappedReferenceLabel(element, out string wrappedFootnoteLabel)) {
            sequence.FootnoteRef(wrappedFootnoteLabel);
            return;
        }

        string tag = GetEffectiveTagName(element, context);
        switch (tag) {
            case "BR":
                sequence.HardBreak();
                return;
            case "STRONG":
            case "B":
                AppendWrappedInlineSequence(sequence, ConvertInlineNodesToInlineSequence(element.ChildNodes, context), static child => new BoldSequenceInline(child));
                return;
            case "EM":
            case "I":
                AppendWrappedInlineSequence(sequence, ConvertInlineNodesToInlineSequence(element.ChildNodes, context), static child => new ItalicSequenceInline(child));
                return;
            case "S":
            case "STRIKE":
            case "DEL":
                AppendWrappedInlineSequence(sequence, ConvertInlineNodesToInlineSequence(element.ChildNodes, context), static child => new StrikethroughSequenceInline(child));
                return;
            case "MARK":
                AppendWrappedInlineSequence(sequence, ConvertInlineNodesToInlineSequence(element.ChildNodes, context), static child => new HighlightSequenceInline(child));
                return;
            case "U":
            case "SUP":
            case "SUB":
            case "INS":
            case "Q":
                AppendHtmlTagInlineSequence(sequence, ConvertInlineNodesToInlineSequence(element.ChildNodes, context), tag.ToLowerInvariant());
                return;
            case "CODE":
                sequence.AddRaw(new CodeSpanInline(ReadTextContent(element)));
                return;
            case "A":
                AppendInlineAnchor(sequence, element, context);
                return;
            case "IMG":
                AppendInlineImage(sequence, element, context);
                return;
            case "INPUT":
                AppendInlineInput(sequence, element, context);
                return;
            case "SPAN":
            case "SMALL":
            case "BIG":
            case "ABBR":
            case "CITE":
            case "TIME":
            case "KBD":
            case "SAMP":
            case "VAR":
            case "LABEL":
                AppendInlineElementChildren(sequence, element, context);
                return;
            default:
                AppendUnknownInlineElement(sequence, element, context);
                return;
        }
    }

    // The usual element with one text node returns that text; the DOM property joins every text below through a builder.
    private static string ReadTextContent(IElement element) =>
        element.ChildNodes is { Length: 1 } children && children[0] is IText text
            ? text.Data
            : element.TextContent ?? string.Empty;

    private static bool TryConvertConfiguredInlineElementConverters(InlineSequence sequence, IElement element, ConversionContext? context) {
        if (sequence == null || element == null || context?.Options.HasInlineElementConverters != true) {
            return false;
        }

        var conversionContext = new MarkdownHtmlInlineConversionContext(element, context.Options, context);
        for (int i = 0; i < context.Options.InlineElementConverters.Count; i++) {
            context.CancellationToken.ThrowIfCancellationRequested();
            var converter = context.Options.InlineElementConverters[i];
            if (converter == null) {
                continue;
            }

            var converted = converter.Convert(conversionContext);
            context.CancellationToken.ThrowIfCancellationRequested();
            if (converted == null) {
                continue;
            }

            for (int j = 0; j < converted.Count; j++) {
                context.CancellationToken.ThrowIfCancellationRequested();
                var inline = converted[j];
                if (inline != null) {
                    sequence.AddRaw(inline);
                }
            }

            return true;
        }

        return false;
    }

    private static string ConvertInlineNodeToMarkdown(INode node, ConversionContext? context) {
        context?.CancellationToken.ThrowIfCancellationRequested();
        switch (node) {
            case IComment:
                return string.Empty;
            case IText text:
                return EscapeInlineText(text.Data);
            case IElement element:
                if (context != null && ShouldIgnoreElement(element, context)) {
                    return string.Empty;
                }
                if (IsPassThroughTag(element, context)) {
                    return NormalizeRawElement(element, context);
                }
                return ConvertInlineElementToMarkdown(element, context);
            default:
                return string.Empty;
        }
    }

    private static string ConvertInlineElementToMarkdown(IElement element, ConversionContext? context) {
        if (context != null && element.TagName.Equals("A", StringComparison.OrdinalIgnoreCase)) {
            if (context.Footnotes.IsBacklink(element)) return string.Empty;
            if (context.Footnotes.TryGetReferenceLabel(element, out string footnoteLabel)) {
                return "[^" + footnoteLabel + "]";
            }
        }
        if (context != null && context.Footnotes.TryGetWrappedReferenceLabel(element, out string wrappedFootnoteLabel)) {
            return "[^" + wrappedFootnoteLabel + "]";
        }

        string tag = GetEffectiveTagName(element, context);
        switch (tag) {
            case "BR":
                return "  \n";
            case "STRONG":
            case "B":
                return ConvertStrongInlineElementToMarkdown(element, context);
            case "EM":
            case "I":
                return "*" + ConvertInlineNodesToMarkdown(element.ChildNodes, context) + "*";
            case "S":
            case "STRIKE":
            case "DEL":
                return "~~" + ConvertInlineNodesToMarkdown(element.ChildNodes, context) + "~~";
            case "MARK":
                return "==" + ConvertInlineNodesToMarkdown(element.ChildNodes, context) + "==";
            case "U":
                return ConvertHtmlWrappedInlineElementToMarkdown(element, context, "u");
            case "SUP":
                return ConvertHtmlWrappedInlineElementToMarkdown(element, context, "sup");
            case "SUB":
                return ConvertHtmlWrappedInlineElementToMarkdown(element, context, "sub");
            case "INS":
                return ConvertHtmlWrappedInlineElementToMarkdown(element, context, "ins");
            case "Q":
                return ConvertHtmlWrappedInlineElementToMarkdown(element, context, "q");
            case "CODE":
                return WrapCode(ReadTextContent(element));
            case "A":
                return ConvertInlineAnchorToMarkdown(element, context);
            case "IMG":
                return ConvertInlineImageToMarkdown(element, context);
            case "INPUT":
                return ConvertInlineInputToMarkdown(element, context);
            case "SPAN":
            case "SMALL":
            case "BIG":
            case "ABBR":
            case "CITE":
            case "TIME":
            case "KBD":
            case "SAMP":
            case "VAR":
            case "LABEL":
                return ConvertInlineNodesToMarkdown(element.ChildNodes, context);
            default:
                return ConvertUnknownInlineElementToMarkdown(element, context);
        }
    }

    private static string ConvertHtmlWrappedInlineElementToMarkdown(IElement element, ConversionContext? context, string tagName) {
        return "<" + tagName + ">" + ConvertInlineNodesToMarkdown(element.ChildNodes, context) + "</" + tagName + ">";
    }

    private static string ConvertInlineInputToMarkdown(IElement element, ConversionContext? context) {
        string? type = element.GetLowerCaseNamedAttribute("type");
        if (string.Equals(type, "checkbox", StringComparison.OrdinalIgnoreCase)) {
            if (context != null && context.Options.PreservesUnknownInlines) {
                return NormalizeRawElement(element, context);
            }

            return element.HasAttribute("checked") ? "[x]" : "[ ]";
        }

        if (context != null && context.Options.PreservesUnknownInlines) {
            return NormalizeRawElement(element, context);
        }

        return string.Empty;
    }

    private static string ConvertInlineAnchorToMarkdown(IElement element, ConversionContext? context) {
        string href = context == null
            ? element.GetLowerCaseNamedAttribute("href") ?? string.Empty
            : ResolveUrl(element.GetLowerCaseNamedAttribute("href"), context);
        string label = ConvertInlineNodesToMarkdown(element.ChildNodes, context).Trim();
        if (label.Length == 0) {
            label = EscapeInlineText(HtmlAccessibilitySemantics.GetAccessibleName(element, includeTextFallback: true));
            if (label.Length == 0) return string.Empty;
        }
        if (href.Length == 0) {
            return label;
        }

        if (context?.Options.SmartHref == true && TryConvertSmartHrefToPlainText(label, href, out string plainText)) {
            return EscapeInlineText(plainText);
        }

        string title = element.GetLowerCaseNamedAttribute("title") ?? string.Empty;
        string titlePart = title.Length == 0
            ? string.Empty
            : " \"" + title.Replace("\"", "\\\"") + "\"";
        return "[" + label + "](" + EscapeLinkTarget(href) + titlePart + ")";
    }

    private static void AppendInlineAnchor(InlineSequence sequence, IElement element, ConversionContext? context) {
        string href = context == null
            ? element.GetLowerCaseNamedAttribute("href") ?? string.Empty
            : ResolveUrl(element.GetLowerCaseNamedAttribute("href"), context);
        var label = ConvertInlineNodesToInlineSequence(element.ChildNodes, context);
        if (label.NodeCount == 0) {
            string accessibleName = HtmlAccessibilitySemantics.GetAccessibleName(element, includeTextFallback: true);
            if (accessibleName.Length == 0) return;
            label.Text(accessibleName);
        }

        if (href.Length == 0) {
            for (int i = 0; i < label.NodeCount; i++) {
                sequence.AddRaw(label.NodeAt(i));
            }
            return;
        }

        if (context?.Options.SmartHref == true
            && LabelMayRepeatHref(element, href)
            && TryConvertSmartHrefToPlainText(ConvertInlineNodesToMarkdown(element.ChildNodes, context).Trim(), href, out string plainText)) {
            sequence.Text(plainText);
            return;
        }

        sequence.AddRaw(new LinkInline(
            label,
            href,
            element.GetLowerCaseNamedAttribute("title"),
            element.GetLowerCaseNamedAttribute("target"),
            element.GetLowerCaseNamedAttribute("rel")));
    }

    // A label that repeats its address ends as the address does, which most text labels don't.
    private static bool LabelMayRepeatHref(IElement anchor, string href) {
        var children = anchor.ChildNodes;
        if (children.Length != 1 || children[0] is not IText text) {
            return true;
        }

        ReadOnlySpan<char> label = text.Data.AsSpan().TrimEnd();
        ReadOnlySpan<char> address = href.AsSpan().TrimEnd();
        return label.Length > 0 && address.Length > 0
            // Half of a surrogate pair has no case of its own, so the full comparison decides.
            && (char.IsSurrogate(label[label.Length - 1])
                || char.ToUpperInvariant(label[label.Length - 1]) == char.ToUpperInvariant(address[address.Length - 1]));
    }

    private static bool TryConvertSmartHrefToPlainText(string label, string href, out string plainText) {
        plainText = string.Empty;
        if (string.IsNullOrWhiteSpace(label) || string.IsNullOrWhiteSpace(href)) {
            return false;
        }

        string normalizedLabel = NormalizeSmartHrefText(label);
        string normalizedHref = href.Trim();
        if (normalizedLabel.Length == 0 || normalizedHref.Length == 0) {
            return false;
        }

        if (string.Equals(normalizedLabel, normalizedHref, StringComparison.OrdinalIgnoreCase)) {
            plainText = normalizedHref;
            return true;
        }

        if (normalizedHref.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase)
            && string.Equals(normalizedLabel, normalizedHref.Substring("mailto:".Length), StringComparison.OrdinalIgnoreCase)) {
            plainText = normalizedLabel;
            return true;
        }

        if (normalizedHref.StartsWith("http://", StringComparison.OrdinalIgnoreCase)
            && string.Equals(normalizedLabel, normalizedHref.Substring("http://".Length), StringComparison.OrdinalIgnoreCase)) {
            plainText = normalizedHref;
            return true;
        }

        if (normalizedHref.StartsWith("https://", StringComparison.OrdinalIgnoreCase)
            && string.Equals(normalizedLabel, normalizedHref.Substring("https://".Length), StringComparison.OrdinalIgnoreCase)) {
            plainText = normalizedHref;
            return true;
        }

        return false;
    }

    private static string NormalizeSmartHrefText(string value) {
        return value
            .Replace("\\.", ".")
            .Replace("\\-", "-")
            .Replace("\\_", "_")
            .Trim();
    }

    private static string ConvertInlineImageToMarkdown(IElement element, ConversionContext? context) {
        var metadata = ResolveInlineImageMetadata(element, context);
        if (metadata.src.Length == 0) {
            return string.Empty;
        }

        string escapedAlt = EscapeInlineText(metadata.alt);
        string normalizedTitle = metadata.title ?? string.Empty;
        string titlePart = normalizedTitle.Length == 0
            ? string.Empty
            : " \"" + normalizedTitle.Replace("\"", "\\\"") + "\"";
        return "![" + escapedAlt + "](" + EscapeLinkTarget(metadata.src) + titlePart + ")";
    }

    private static void AppendInlineImage(InlineSequence sequence, IElement element, ConversionContext? context) {
        var metadata = ResolveInlineImageMetadata(element, context);
        if (metadata.src.Length == 0) {
            return;
        }

        sequence.AddRaw(new ImageInline(
            metadata.alt ?? string.Empty,
            metadata.src,
            metadata.title,
            metadata.plainAlt));
    }

    private static (string src, string? alt, string? title, string? plainAlt) ResolveInlineImageMetadata(IElement element, ConversionContext? context) {
        if (context != null && TryCreateImageBlock(element, context, out var image)) {
            return (image.Path, image.AltText, image.Title, image.PlainAltText);
        }

        if (context != null) ReportBrokenImage(element, context);

        if (context != null
            && !context.Options.EmbedsImages
            && ResolveImageSourceCandidates(element, context).Any(IsBase64ImageDataUri)) {
            string? accessibleName = GetAccessibleImageName(element);
            return (string.Empty, accessibleName, element.GetLowerCaseNamedAttribute("title"), accessibleName);
        }

        string src = context == null
            ? element.GetLowerCaseNamedAttribute("src") ?? string.Empty
            : ResolveResourceUrl(element.GetLowerCaseNamedAttribute("src"), context);
        string? alt = GetAccessibleImageName(element);
        return (src, alt, element.GetLowerCaseNamedAttribute("title"), alt);
    }

    private static void AppendWrappedInlineSequence(
        InlineSequence target,
        InlineSequence childSequence,
        Func<InlineSequence, IMarkdownInline> factory) {
        if (target == null || childSequence == null || factory == null) {
            return;
        }

        if (childSequence.NodeCount == 0) {
            return;
        }

        target.AddRaw(factory(childSequence));
    }

    private static void AppendHtmlTagInlineSequence(InlineSequence target, InlineSequence childSequence, string tagName) {
        if (childSequence.NodeCount > 0) {
            target.AddRaw(new HtmlTagSequenceInline(tagName, childSequence));
        }
    }

    private static void AppendNormalizedText(InlineSequence sequence, string? text, bool trimEnd, ConversionContext? context) {
        if (sequence == null || string.IsNullOrEmpty(text)) {
            return;
        }

        string normalized = CollapseHtmlInlineWhitespace(text!);
        if (normalized.Length == 0) {
            return;
        }

        bool trimLeading = sequence.NodeCount == 0 || sequence.NodeAt(sequence.NodeCount - 1) is HardBreakInline;
        if (trimLeading) {
            normalized = normalized.TrimStart(' ');
        }

        if (trimEnd) {
            normalized = normalized.TrimEnd(' ');
        }

        if (normalized.Length == 0) {
            return;
        }

        if (context?.Options.EscapeMarkdownLineStarts == true) {
            if (sequence.NodeCount > 0 && sequence.NodeAt(sequence.NodeCount - 1) is LineStartEscapedTextRun previous) {
                var nodes = sequence.Nodes.Take(sequence.Nodes.Count - 1).ToList();
                nodes.Add(new LineStartEscapedTextRun(previous.Text + normalized));
                sequence.ReplaceItems(nodes);
                return;
            }

            sequence.AddRaw(new LineStartEscapedTextRun(normalized));
            return;
        }

        sequence.AddRaw(MarkdownTextRun.CreateLiteral(normalized));
    }

    internal static string CollapseHtmlInlineWhitespace(string text) {
        if (string.IsNullOrEmpty(text)) {
            return string.Empty;
        }

        StringBuilder? sb = null;
        bool previousWasWhitespace = false;
        for (int i = 0; i < text.Length; i++) {
            char ch = text[i];
            if (char.IsWhiteSpace(ch)) {
                if (previousWasWhitespace) {
                    sb ??= AllocateWhitespaceBuilder(text, i);
                    continue;
                }

                if (ch != ' ') {
                    sb ??= AllocateWhitespaceBuilder(text, i);
                    sb.Append(' ');
                } else {
                    sb?.Append(ch);
                }
                previousWasWhitespace = true;
                continue;
            }

            sb?.Append(ch);
            previousWasWhitespace = false;
        }

        return sb == null ? text : MarkdownStringBuilderCache.GetStringAndRelease(sb);
    }

    private static StringBuilder AllocateWhitespaceBuilder(string text, int prefixLength) {
        var builder = MarkdownStringBuilderCache.Acquire(text.Length);
        if (prefixLength > 0) {
            builder.Append(text, 0, prefixLength);
        }
        return builder;
    }

    private static bool NextVisibleInlineNodeIsBoundary(IList<INode> nodes, int startIndex, ConversionContext? context) {
        for (int i = startIndex; i < nodes.Count; i++) {
            var node = nodes[i];
            switch (node) {
                case null:
                case IComment:
                    continue;
                case IText text when string.IsNullOrWhiteSpace(text.Data):
                    continue;
                case IElement element when context != null && ShouldIgnoreElement(element, context):
                    continue;
                case IElement element when element.TagName.Equals("BR", StringComparison.OrdinalIgnoreCase):
                    return true;
                default:
                    return false;
            }
        }

        return true;
    }

    private static bool NextVisibleInlineNodeIsBoundary(INodeList nodes, int startIndex, ConversionContext? context) {
        for (int i = startIndex; i < nodes.Length; i++) {
            var node = nodes[i];
            switch (node) {
                case null:
                case IComment:
                    continue;
                case IText text when string.IsNullOrWhiteSpace(text.Data):
                    continue;
                case IElement element when context != null && ShouldIgnoreElement(element, context):
                    continue;
                case IElement element when element.TagName.Equals("BR", StringComparison.OrdinalIgnoreCase):
                    return true;
                default:
                    return false;
            }
        }

        return true;
    }

    private static string ConvertStrongInlineElementToMarkdown(IElement element, ConversionContext? context) {
        string content = TrimInlineMarkupBoundaryWhitespace(ConvertInlineNodesToMarkdown(element.ChildNodes, context));
        if (content.Length == 0) {
            return string.Empty;
        }

        return "**" + content + "**";
    }

    private static void AppendInlineInput(InlineSequence sequence, IElement element, ConversionContext? context) {
        string? type = element.GetLowerCaseNamedAttribute("type");
        if (string.Equals(type, "checkbox", StringComparison.OrdinalIgnoreCase)) {
            if (context != null && context.Options.PreservesUnknownInlines) {
                sequence.AddRaw(new HtmlRawInline(NormalizeRawElement(element, context)));
                return;
            }

            sequence.Text(element.HasAttribute("checked") ? "[x]" : "[ ]");
            return;
        }

        if (context != null && context.Options.PreservesUnknownInlines) {
            sequence.AddRaw(new HtmlRawInline(NormalizeRawElement(element, context)));
        }
    }

    private static string TrimInlineMarkupBoundaryWhitespace(string value) {
        if (string.IsNullOrEmpty(value)) {
            return string.Empty;
        }

        int start = 0;
        int end = value.Length - 1;

        while (start <= end && char.IsWhiteSpace(value[start])) {
            start++;
        }

        while (end >= start && char.IsWhiteSpace(value[end])) {
            end--;
        }

        return start > end
            ? string.Empty
            : value.Substring(start, end - start + 1);
    }
}

namespace OfficeIMO.Markdown;

internal static class MarkdownListRendering {
    private static readonly string[] ContainsTaskListClasses = { "contains-task-list" };
    private static readonly string[] TaskListItemClasses = { "task-list-item" };

    internal static string RenderMarkdown(
        MarkdownAttributeSet? attributes,
        IReadOnlyList<ListItem> items,
        Func<ListItem, int, string> markerFactory) {
        var sb = MarkdownStringBuilderCache.Acquire();
        var attributeBlock = MarkdownAttributeBlockRenderer.RenderInlineTrailing(attributes);
        if (!string.IsNullOrEmpty(attributeBlock)) {
            sb.Append(attributeBlock).AppendLine();
        }

        MarkdownWriteContext? context = MarkdownRenderContext.WriteContext;
        char avoidedMarker = context?.TakeListMarkerToAvoid() ?? '\0';
        char writtenMarker = '\0';
        int topLevelIndex = 0;
        bool[]? looseItems = FindLooseItems(items);
        // Where the content of the last item at each level starts; its nested items are written there.
        var contentIndents = new List<string>();
        for (int idx = 0; idx < items.Count; idx++) {
            var item = items[idx];
            int level = Math.Max(0, item.Level);
            string marker = markerFactory(item, topLevelIndex);
            if (level == 0) {
                topLevelIndex++;
            }

            if (avoidedMarker != '\0' && level == 0) {
                marker = ReplaceMarker(marker, avoidedMarker);
            }

            if (level == 0) {
                writtenMarker = GetMarkerCharacter(marker);
            }

            string baseIndent = level == 0 ? string.Empty
                : level <= contentIndents.Count ? contentIndents[level - 1]
                : new string(' ', level * 2);
            string contentIndent = baseIndent + new string(' ', marker.Length + 1);
            if (contentIndents.Count > level) {
                contentIndents.RemoveRange(level, contentIndents.Count - level);
            }

            while (contentIndents.Count < level) {
                contentIndents.Add(new string(' ', (contentIndents.Count + 1) * 2));
            }

            contentIndents.Add(contentIndent);

            // A blank line makes the list it belongs to loose, so it is written only where the list already is.
            if (idx > 0 && looseItems != null && looseItems[level > items[idx - 1].Level ? idx - 1 : idx]) {
                sb.AppendLine();
            }

            AppendItemMarkdown(sb, item, looseItems?[idx] == true, baseIndent + marker, contentIndent);
        }

        context?.SetWrittenListMarker(writtenMarker);
        return MarkdownStringBuilderCache.GetTrimmedStringAndRelease(sb);
    }

    // The items whose list is loose, by the rule the HTML output uses, or null when none is.
    private static bool[]? FindLooseItems(IReadOnlyList<ListItem> items) {
        bool[]? loose = null;
        for (int index = 0; index < items.Count; index++) {
            if (!items[index].RequiresLooseListRendering()) {
                continue;
            }

            loose ??= new bool[items.Count];
            if (loose[index]) {
                continue;
            }

            int level = items[index].Level;
            for (int i = index; i >= 0 && items[i].Level >= level; i--) {
                if (items[i].Level == level) loose[i] = true;
            }

            for (int i = index + 1; i < items.Count && items[i].Level >= level; i++) {
                if (items[i].Level == level) loose[i] = true;
            }
        }

        return loose;
    }

    private static char GetMarkerCharacter(string marker) => marker[marker.Length - 1];

    // A list written right after another one with the same marker would continue it.
    private static string ReplaceMarker(string marker, char avoided) {
        char current = GetMarkerCharacter(marker);
        if (current != avoided) {
            return marker;
        }

        char replacement = current switch {
            '.' => ')',
            ')' => '.',
            '-' => '*',
            _ => '-'
        };
        return marker.Substring(0, marker.Length - 1) + replacement;
    }

    internal static string RenderHtml(
        string listTag,
        IReadOnlyList<ListItem> items,
        MarkdownAttributeSet? attributes,
        string topLevelAttributes,
        bool renderItemAttributes = false) {
        var sb = new System.Text.StringBuilder();
        AppendHtml(sb, listTag, items, attributes, topLevelAttributes, renderItemAttributes);
        return sb.ToString();
    }

    internal static void AppendHtml(
        System.Text.StringBuilder sb,
        string listTag,
        IReadOnlyList<ListItem> items,
        MarkdownAttributeSet? attributes,
        string topLevelAttributes,
        bool renderItemAttributes = false) {
        renderItemAttributes = renderItemAttributes || HtmlRenderContext.RenderListItemAttributes;

        // The item index where the open list at each level started. A flat list has one scope, which
        // starts at the first item, so it needs no array.
        int maxLevel = 0;
        for (int index = 0; index < items.Count; index++) {
            maxLevel = Math.Max(maxLevel, items[index].Level);
        }

        int[]? scopeStarts = maxLevel == 0 ? null : new int[maxLevel + 1];
        int scopeCount = 0;
        // Most lists have neither task items nor loose items, so the sets are made on first use.
        HashSet<(int StartIndex, int Level)>? taskScopes = null;
        HashSet<(int StartIndex, int Level)>? looseScopes = null;
        for (int index = 0; index < items.Count; index++) {
            int level = Math.Max(0, items[index].Level);
            if (scopeCount > level + 1) {
                scopeCount = level + 1;
            }

            while (scopeCount <= level) {
                if (scopeStarts != null) {
                    scopeStarts[scopeCount] = index;
                }

                scopeCount++;
            }

            var scopeKey = (scopeStarts?[level] ?? 0, level);
            if (items[index].IsTask) {
                (taskScopes ??= new HashSet<(int StartIndex, int Level)>()).Add(scopeKey);
            }

            if (items[index].RequiresLooseListRendering()) {
                (looseScopes ??= new HashSet<(int StartIndex, int Level)>()).Add(scopeKey);
            }
        }

        bool ContainsTasksInScope(int startIndex, int level) => taskScopes?.Contains((startIndex, level)) == true;

        bool IsLooseInScope(int startIndex, int level) => looseScopes?.Contains((startIndex, level)) == true;

        void AppendOpenList(int startIndex, int level, bool isTopLevel) {
            var options = HtmlRenderContext.Options;
            var containsTasks = ContainsTasksInScope(startIndex, level);
            var useGitHubTaskListHtml = options?.GitHubTaskListHtml == true;
            sb.Append('<').Append(listTag);
            if (isTopLevel) {
                var taskClasses = containsTasks && !useGitHubTaskListHtml
                    ? ContainsTaskListClasses
                    : null;
                sb.Append(MarkdownHtmlAttributes.Render(attributes, options, additionalClasses: taskClasses));
                if (!string.IsNullOrEmpty(topLevelAttributes)) {
                    sb.Append(topLevelAttributes);
                }
            } else if (containsTasks && !useGitHubTaskListHtml) {
                sb.Append(" class=\"contains-task-list\"");
            }
            sb.Append('>');
        }

        AppendOpenList(0, 0, isTopLevel: true);
        var renderOptions = HtmlRenderContext.Options;
        bool needsInlineTaskMarker = renderOptions == null
            || renderOptions.DocumentOutput.DefaultStyles == OfficeHtmlStyleDelivery.None
            || HtmlRenderer.GetEffectiveStyle(renderOptions) == OfficeHtmlStyle.Plain;
        int[]? scopeStartByLevel = maxLevel == 0 ? null : new int[maxLevel + 1];
        int currentLevel = 0;
        bool liOpen = false;

        for (int idx = 0; idx < items.Count; idx++) {
            var item = items[idx];
            int level = item.Level;
            if (level > currentLevel) {
                for (int k = currentLevel + 1; k <= level; k++) {
                    AppendOpenList(idx, k, isTopLevel: false);
                    scopeStartByLevel![k] = idx;
                }
                currentLevel = level;
            } else if (level < currentLevel) {
                if (liOpen) { sb.Append("</li>"); }
                for (int k = currentLevel; k > level; k--) { sb.Append("</").Append(listTag).Append("></li>"); }
                currentLevel = level;
            } else {
                if (liOpen) { sb.Append("</li>"); }
            }

            int scopeStart = scopeStartByLevel?[level] ?? 0;
            bool renderLoose = IsLooseInScope(scopeStart, level);
            var options = HtmlRenderContext.Options;
            bool useGitHubTaskListHtml = options?.GitHubTaskListHtml == true;
            var itemClasses = item.IsTask && !useGitHubTaskListHtml
                ? TaskListItemClasses
                : null;
            var itemAttributes = renderItemAttributes
                ? item.Attributes
                : null;
            string taskMarkerStyle = string.Empty;
            if (item.IsTask && !useGitHubTaskListHtml && needsInlineTaskMarker) {
                string? authoredStyle = itemAttributes?.GetAttribute("style");
                if (itemAttributes != null && itemAttributes.TryGetAttribute("style", out _)) {
                    itemAttributes = MarkdownAttributeSet.Create(itemAttributes.ElementId, itemAttributes.Classes,
                        itemAttributes.Attributes.Where(pair => !string.Equals(pair.Key, "style", StringComparison.OrdinalIgnoreCase)));
                }
                // The checkbox is the task marker, including without a presentation stylesheet.
                // Retain authored CSS after the safe default so source declarations win.
                string retainedStyle = (options?.RawHtmlHandling ?? MarkdownRawHtmlHandling.Allow) == MarkdownRawHtmlHandling.Allow
                    ? authoredStyle ?? string.Empty
                    : string.Empty;
                taskMarkerStyle = " style=\"list-style:none;" + HtmlTextEncoder.Encode(retainedStyle, options) + "\"";
            }
            sb.Append("<li")
                .Append(MarkdownHtmlAttributes.Render(itemAttributes, options, additionalClasses: itemClasses))
                .Append(taskMarkerStyle)
                .Append('>');
            item.AppendHtml(sb, renderLoose, renderGenericAttributeConsumedWhitespace: !renderItemAttributes);
            liOpen = true;
        }

        if (liOpen) { sb.Append("</li>"); }
        for (int k = currentLevel; k > 0; k--) { sb.Append("</").Append(listTag).Append("></li>"); }
        sb.Append("</").Append(listTag).Append('>');
    }

    private static void AppendItemMarkdown(StringBuilder sb, ListItem item, bool isLoose, string marker, string contentIndent) {
        sb.Append(marker).Append(' ');
        string content = NormalizeLineEndings(RenderItemMarkdown(item));
        IMarkdownBlock? previous = null;
        bool isFirst = true;
        if (item.IsTask) {
            sb.Append(item.Checked ? "[x] " : "[ ] ");
        }

        if (!string.IsNullOrEmpty(content) || item.NestedBlockCount == 0) {
            AppendIndentedLines(sb, content, contentIndent, startsOnMarkerLine: true);
            previous = item.LeadParagraphBlock;
            isFirst = false;
        }

        for (int index = 0; index < item.NestedBlockCount; index++) {
            var child = item.NestedBlocks[index];
            string markdown = NormalizeLineEndings(MarkdownBlockRenderDispatcher.RenderMarkdownAfter(previous, child));
            if (string.IsNullOrWhiteSpace(markdown)) {
                continue;
            }

            if (child is HorizontalRuleBlock && markdown.StartsWith("---", StringComparison.Ordinal)
                && (isFirst ? GetMarkerCharacter(marker) == '-' : !isLoose)) {
                // "- ---" is one thematic break, and "---" under text makes it a heading.
                markdown = "***" + markdown.Substring(3);
            }

            if (isFirst) {
                if (markdown[0] is ' ' or '\t' or '\n' or '\r') {
                    // Spaces after the marker would move the start of the content.
                    sb.AppendLine();
                    AppendIndentedLines(sb, markdown, contentIndent, startsOnMarkerLine: false);
                } else {
                    AppendIndentedLines(sb, markdown, contentIndent, startsOnMarkerLine: true);
                }
            } else {
                if (isLoose || NeedsBlankLineBetween(previous!, child, markdown)) {
                    sb.AppendLine();
                }

                AppendIndentedLines(sb, markdown, contentIndent, startsOnMarkerLine: false);
            }

            previous = child;
            isFirst = false;
        }

        if (isFirst) {
            sb.AppendLine();
        }
    }

    // Every line ending starts a line that has to be indented.
    private static string NormalizeLineEndings(string text) =>
        text.IndexOf('\r') < 0 ? text : text.Replace("\r\n", "\n").Replace('\r', '\n');

    private static void AppendIndentedLines(StringBuilder sb, string markdown, string indent, bool startsOnMarkerLine) {
        int start = 0;
        while (true) {
            int newline = markdown.IndexOf('\n', start);
            int end = newline < 0 ? markdown.Length : newline;
            int length = end - start;
            if (length > 0) {
                if (!startsOnMarkerLine || start > 0) sb.Append(indent);
                sb.Append(markdown, start, length);
            }

            sb.AppendLine();
            if (newline < 0) {
                return;
            }

            start = newline + 1;
        }
    }

    // Blocks of a tight item follow each other directly, unless the second would then be read as part of the first.
    private static bool NeedsBlankLineBetween(IMarkdownBlock previous, IMarkdownBlock next, string nextMarkdown) {
        if (previous is HtmlRawBlock or HtmlCommentBlock or DetailsBlock) return true;
        bool endsWithParagraph = previous is IParagraphMarkdownBlock or QuoteBlock or CalloutBlock or IMarkdownListBlock or DefinitionListBlock or FootnoteDefinitionBlock;
        if (previous is TableBlock) return next is IParagraphMarkdownBlock or TableBlock or DefinitionListBlock;
        if (!endsWithParagraph) return false;
        return next switch {
            IParagraphMarkdownBlock => true,
            QuoteBlock => previous is QuoteBlock or CalloutBlock,
            OrderedListBlock => previous is IParagraphMarkdownBlock && !nextMarkdown.StartsWith("1.", StringComparison.Ordinal) && !nextMarkdown.StartsWith("1)", StringComparison.Ordinal),
            UnorderedListBlock or CodeBlock or HeadingBlock or HorizontalRuleBlock => false,
            TableBlock or CustomContainerBlock => previous is not IParagraphMarkdownBlock,
            _ => true
        };
    }

    private static string RenderItemMarkdown(ListItem item) {
        if (item == null) {
            return string.Empty;
        }

        var content = EscapeItemLineStarts(item);
        var syntaxChildren = item.SyntaxChildrenForWriting;
        if (syntaxChildren == null || syntaxChildren.Count == 0) {
            return content;
        }

        var definitions = new List<string>();
        for (int i = 0; i < syntaxChildren.Count; i++) {
            var syntaxChild = syntaxChildren[i];
            if (syntaxChild.Kind != MarkdownSyntaxKind.AbbreviationDefinition
                || string.IsNullOrWhiteSpace(syntaxChild.Literal)) {
                continue;
            }

            definitions.Add(syntaxChild.Literal!.TrimEnd('\r', '\n'));
        }

        if (definitions.Count == 0) {
            return content;
        }

        var prefix = string.Join("\n", definitions);
        return string.IsNullOrEmpty(content)
            ? prefix
            : prefix + "\n" + content;
    }

    private static string EscapeItemLineStarts(ListItem item) {
        // A tag or an address in angle brackets stays active; only text may need its bracket escaped.
        bool escapeHtml = HasAngleBracketText(item.Content);
        bool escapeFirstLine = escapeHtml && item.Content.NodeAt(0) is MarkdownTextRun;
        for (int i = 0; !escapeHtml && i < item.AdditionalParagraphs.Count; i++) escapeHtml = HasAngleBracketText(item.AdditionalParagraphs[i]);
        return MarkdownEscaper.EscapeRenderedListItemLineStarts(TrimIndentation(item), escapeHtml, escapeFirstLine);
    }

    // Text that starts with spaces would be code in the item.
    private static string TrimIndentation(ListItem item) {
        string markdown = NormalizeLineEndings(item.RenderMarkdown());
        return item.Content.NodeCount > 0 && item.Content.NodeAt(0) is MarkdownTextRun ? markdown.TrimStart(' ', '\t') : markdown;
    }

    private static bool HasAngleBracketText(InlineSequence inlines) {
        for (int i = 0; i < inlines.NodeCount; i++) {
            if (inlines.NodeAt(i) is not MarkdownTextRun { IsEscapedCharacter: false, IsLiteral: false } run) continue;
            string text = run.Text;
            for (int at = text.IndexOf('<'); at >= 0 && at + 1 < text.Length; at = text.IndexOf('<', at + 1)) {
                if (text[at + 1] is '/' or '!' or '?' || char.IsLetter(text[at + 1])) return true;
            }
        }

        return false;
    }
}

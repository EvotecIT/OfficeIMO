namespace OfficeIMO.Markdown;

internal static partial class MarkdownReader {
    internal sealed partial class HtmlBlockParser : MarkdownSourceLinesBlockParser {
        private enum HtmlBlockKind {
            None,
            Type1,
            Type2,
            Type3,
            Type4,
            Type5,
            Type6,
            Type7,
        }

        private readonly struct HtmlBlockState {
            public HtmlBlockState(HtmlBlockKind kind, string? primaryEndToken, string? primaryTagName, bool allowsBlankLineContinuation) {
                Kind = kind;
                PrimaryEndToken = primaryEndToken;
                PrimaryTagName = primaryTagName;
                AllowsBlankLineContinuation = allowsBlankLineContinuation;
            }

            public HtmlBlockKind Kind { get; }
            public string? PrimaryEndToken { get; }
            public string? PrimaryTagName { get; }
            public bool AllowsBlankLineContinuation { get; }

            public bool EndsOnBlankLine => Kind is HtmlBlockKind.Type6 or HtmlBlockKind.Type7;

            public bool TracksStack => !string.IsNullOrEmpty(PrimaryTagName);

            public bool IsSatisfiedBy(string line) {
                switch (Kind) {
                    case HtmlBlockKind.Type1:
                        return ContainsToken(line, PrimaryEndToken!);
                    case HtmlBlockKind.Type2:
                        return line.IndexOf("-->", StringComparison.Ordinal) >= 0;
                    case HtmlBlockKind.Type3:
                        return line.IndexOf("?>", StringComparison.Ordinal) >= 0;
                    case HtmlBlockKind.Type4:
                        return line.IndexOf('>') >= 0;
                    case HtmlBlockKind.Type5:
                        return line.IndexOf("]]>", StringComparison.Ordinal) >= 0;
                    default:
                        return false;
                }
            }

            private static bool ContainsToken(string line, string token) {
                return line.IndexOf(token, StringComparison.OrdinalIgnoreCase) >= 0;
            }
        }

        private static readonly HashSet<string> s_BlockTags = new(StringComparer.OrdinalIgnoreCase) {
            "address", "article", "aside", "base", "basefont", "blockquote", "body", "caption", "center",
            "col", "colgroup", "dd", "details", "dialog", "dir", "div", "dl", "dt", "fieldset", "figcaption",
            "figure", "footer", "form", "frame", "frameset", "h1", "h2", "h3", "h4", "h5", "h6", "head",
            "header", "hr", "html", "iframe", "legend", "li", "link", "main", "menu", "menuitem", "nav",
            "noframes", "ol", "optgroup", "option", "p", "param", "section", "summary", "table", "tbody",
            "td", "tfoot", "th", "thead", "title", "tr", "track", "ul",
        };

        public override bool TryParse(MarkdownSourceLines lines, ref int i, MarkdownLoadOptions options, MarkdownDocument doc, MarkdownReaderState state) {
            if (!options.HtmlBlocks) return false;
            if (lines == null || lines.Length == 0) return false;

            var line = lines[i];
            if (string.IsNullOrEmpty(line)) return false;

            int indent = CountLeadingSpaces(line);
            if (indent < 0 || indent > 3) return false;

            string trimmed = indent == 0 ? line : line.Substring(indent);
            if (trimmed.Length == 0 || trimmed[0] != '<') return false;

            if (IsHeaderlessSingleRowTableMarker(trimmed)) {
                return TryParseHeaderlessSingleRowTable(lines, ref i, options, doc, state);
            }

            // Avoid treating angle-bracket autolinks like "<https://...>" as HTML blocks.
            if (TryParseAngleAutolink(trimmed, 0, out _, out _, out _)) return false;

            if (!TryGetHtmlBlockState(trimmed, options, out var blockState)) return false;

            int j = i;
            var segments = new List<string>();
            int stackDepth = 0;

            while (j < lines.Length) {
                string current = lines[j];
                string normalized = current.Length > 0 && current[current.Length - 1] == '\r'
                    ? current.TrimEnd('\r')
                    : current;
                segments.Add(normalized);
                if (blockState.TracksStack) {
                    stackDepth = UpdateStackDepth(blockState, normalized, stackDepth);
                }
                bool completed = blockState.IsSatisfiedBy(normalized);
                j++;

                if (completed) break;
                if (blockState.TracksStack
                    && stackDepth <= 0
                    && blockState.Kind is HtmlBlockKind.Type6 or HtmlBlockKind.Type7
                    && string.Equals(blockState.PrimaryTagName, "details", StringComparison.OrdinalIgnoreCase)) {
                    break;
                }

                if (blockState.EndsOnBlankLine && j < lines.Length && lines.IsBlank(j)) {
                    if (!blockState.TracksStack) {
                        break;
                    }

                    if (!blockState.AllowsBlankLineContinuation || stackDepth <= 0) {
                        break;
                    }
                }
            }

            string htmlContent = string.Join("\n", segments);
            if (string.Equals(blockState.PrimaryTagName, "details", StringComparison.OrdinalIgnoreCase) &&
                TryParseDetails(htmlContent, i, options, state, out var details)) {
                doc.Add(details!);
            } else if (blockState.Kind == HtmlBlockKind.Type2) {
                doc.Add(new HtmlCommentBlock(htmlContent));
            } else {
                doc.Add(new HtmlRawBlock(htmlContent) { IsParsedBlock = true, AppliesGitHubHtmlTagFilter = options.GitHubHtmlTagFilter });
            }
            i = j;
            return true;
        }

        /// <summary>Whether the line starts an HTML block of any kind, including those that cannot interrupt a paragraph.</summary>
        internal static bool IsHtmlBlockStart(string line, MarkdownLoadOptions options) =>
            TryGetHtmlBlockStart(line, options, out _);

        internal static bool IsParagraphInterruptingHtmlBlockStart(string line, MarkdownLoadOptions options) =>
            TryGetHtmlBlockStart(line, options, out var blockState) && blockState.Kind != HtmlBlockKind.Type7;

        internal static bool IsParagraphInterruptingHtmlBlockStart(string html) =>
            IsParagraphInterruptingHtmlBlockStart(html, BlockStartOptions);

        private static readonly MarkdownLoadOptions BlockStartOptions = new();

        private static bool TryGetHtmlBlockStart(string line, MarkdownLoadOptions options, out HtmlBlockState blockState) {
            blockState = default;
            if (options?.HtmlBlocks != true) return false;
            if (string.IsNullOrEmpty(line)) return false;

            int indent = CountLeadingSpaces(line);
            if (indent < 0 || indent > 3) return false;

            string trimmed = indent == 0 ? line : line.Substring(indent);
            if (trimmed.Length == 0 || trimmed[0] != '<') return false;
            if (TryParseAngleAutolink(trimmed, 0, out _, out _, out _)) return false;
            return TryGetHtmlBlockState(trimmed, options, out blockState);
        }

        internal static bool TryGetHtmlBlockLineCount(
            MarkdownSourceLines lines,
            int startIndex,
            MarkdownLoadOptions options,
            out int lineCount,
            int lastLine = int.MaxValue) {
            lineCount = 0;
            if (options?.HtmlBlocks != true || lines == null || startIndex < 0 || startIndex >= lines.Length) {
                return false;
            }

            var line = lines[startIndex];
            if (string.IsNullOrEmpty(line)) {
                return false;
            }

            int indent = CountLeadingSpaces(line);
            if (indent < 0 || indent > 3) {
                return false;
            }

            string trimmed = indent == 0 ? line : line.Substring(indent);
            if (trimmed.Length == 0 || trimmed[0] != '<') {
                return false;
            }

            if (TryParseAngleAutolink(trimmed, 0, out _, out _, out _)) {
                return false;
            }

            if (!TryGetHtmlBlockState(trimmed, options, out var blockState)) {
                return false;
            }

            int j = startIndex;
            int stackDepth = 0;
            while (j < lines.Length) {
                string current = lines[j];
                string normalized = current.Length > 0 && current[current.Length - 1] == '\r'
                    ? current.TrimEnd('\r')
                    : current;
                if (blockState.TracksStack) {
                    stackDepth = UpdateStackDepth(blockState, normalized, stackDepth);
                }

                bool completed = blockState.IsSatisfiedBy(normalized);
                j++;

                if (completed || j > lastLine) {
                    break;
                }

                if (blockState.TracksStack
                    && stackDepth <= 0
                    && blockState.Kind is HtmlBlockKind.Type6 or HtmlBlockKind.Type7
                    && string.Equals(blockState.PrimaryTagName, "details", StringComparison.OrdinalIgnoreCase)) {
                    break;
                }

                if (blockState.EndsOnBlankLine && j < lines.Length && lines.IsBlank(j)) {
                    if (!blockState.TracksStack) {
                        break;
                    }

                    if (!blockState.AllowsBlankLineContinuation || stackDepth <= 0) {
                        break;
                    }
                }
            }

            lineCount = Math.Max(1, j - startIndex);
            return true;
        }

        private static bool IsHeaderlessSingleRowTableMarker(string trimmed) {
            return string.Equals(trimmed.Trim(), TableBlock.HeaderlessSingleRowTableMarker, StringComparison.Ordinal);
        }

        private static bool TryParseHeaderlessSingleRowTable(MarkdownSourceLines lines, ref int i, MarkdownLoadOptions options, MarkdownDocument doc, MarkdownReaderState state) {
            if (!options.Tables) {
                return false;
            }

            int tableStart = i + 1;
            if (tableStart >= lines.Length || !LooksLikeTableRow(lines[tableStart])) {
                return false;
            }

            if (!TryGetTableExtent(lines, tableStart, out int end, out _, allowSingleRowHeaderless: true)) {
                return false;
            }

            TableBlock table = ParseTable(lines, tableStart, end, options, state);
            if (table.Headers.Count == 0 && table.Rows.Count == 1) {
                table.PreserveHeaderlessSingleRowTable = true;
            }

            doc.Add(table);
            i = end + 1;
            return true;
        }

        private static bool TryGetHtmlBlockState(string trimmedLine, MarkdownLoadOptions options, out HtmlBlockState state) {
            if (IsType1Start(trimmedLine, out var token)) {
                state = new HtmlBlockState(HtmlBlockKind.Type1, token, null, allowsBlankLineContinuation: false);
                return true;
            }

            if (trimmedLine.StartsWith("<!--", StringComparison.Ordinal)) {
                state = new HtmlBlockState(HtmlBlockKind.Type2, null, null, allowsBlankLineContinuation: false);
                return true;
            }

            if (trimmedLine.StartsWith("<?", StringComparison.Ordinal)) {
                state = new HtmlBlockState(HtmlBlockKind.Type3, null, null, allowsBlankLineContinuation: false);
                return true;
            }

            if (IsType4Start(trimmedLine)) {
                state = new HtmlBlockState(HtmlBlockKind.Type4, null, null, allowsBlankLineContinuation: false);
                return true;
            }

            if (trimmedLine.StartsWith("<![CDATA[", StringComparison.Ordinal)) {
                state = new HtmlBlockState(HtmlBlockKind.Type5, null, null, allowsBlankLineContinuation: false);
                return true;
            }

            if (IsType6Start(trimmedLine, options, out var tagName, out var allowsBlankLines)) {
                state = new HtmlBlockState(HtmlBlockKind.Type6, null, tagName, allowsBlankLines);
                return true;
            }

            if (IsType7Start(trimmedLine, options, out var type7Tag, out var allowsBlankLinesType7)) {
                state = new HtmlBlockState(HtmlBlockKind.Type7, null, type7Tag, allowsBlankLinesType7);
                return true;
            }

            state = default;
            return false;
        }

        private static bool IsType1Start(string trimmedLine, out string? endToken) {
            if (!TryReadHtmlTagNamePrefix(trimmedLine, out var tagName, out var isClosing, out _, allowLineEnd: true)) {
                endToken = null;
                return false;
            }

            if (isClosing) {
                endToken = null;
                return false;
            }

            string[] tags = { "script", "pre", "style", "textarea" };
            foreach (var tag in tags) {
                if (string.Equals(tagName, tag, StringComparison.OrdinalIgnoreCase)) {
                    endToken = $"</{tag}>";
                    return true;
                }
            }

            endToken = null;
            return false;
        }

        private static bool IsType4Start(string trimmedLine) {
            if (!trimmedLine.StartsWith("<!", StringComparison.Ordinal) || trimmedLine.Length < 3) return false;
            return IsAsciiLetter(trimmedLine[2]);
        }

        private static bool IsType6Start(string trimmedLine, MarkdownLoadOptions options, out string? tagName, out bool allowsBlankLines) {
            allowsBlankLines = false;
            tagName = null;

            string? parsedName;
            bool isClosing;
            bool parsed = options.AllowLooseHtmlBlockStartTags
                ? TryReadHtmlTagNamePrefix(trimmedLine, out parsedName, out isClosing, out _, allowLineEnd: true)
                : TryParseTag(trimmedLine, out parsedName, out isClosing, out var endIndex) && endIndex >= 0;
            if (!parsed) return false;
            if (!s_BlockTags.Contains(parsedName!)) return false;

            if (!isClosing) {
                allowsBlankLines = AllowsBlankLineContinuation(parsedName!, options);
            }

            tagName = parsedName;
            return true;
        }

        private static bool IsType7Start(string trimmedLine, MarkdownLoadOptions options, out string? tagName, out bool allowsBlankLines) {
            allowsBlankLines = false;
            if (!TryParseTag(trimmedLine, out tagName, out var isClosing, out var endIndex)) return false;
            if (endIndex < 0) return false;
            if (s_BlockTags.Contains(tagName!)) return false;
            if (!isClosing && string.Equals(tagName, "script", StringComparison.OrdinalIgnoreCase)) return false;
            if (!isClosing && string.Equals(tagName, "style", StringComparison.OrdinalIgnoreCase)) return false;
            if (!isClosing && string.Equals(tagName, "pre", StringComparison.OrdinalIgnoreCase)) return false;
            if (!isClosing && string.Equals(tagName, "textarea", StringComparison.OrdinalIgnoreCase)) return false;
            if (!IsOnlyWhitespaceAfter(trimmedLine, endIndex + 1)) return false;
            allowsBlankLines = AllowsBlankLineContinuation(tagName!, options);
            return true;
        }

        private static bool IsOnlyWhitespaceAfter(string line, int startIndex) {
            for (int i = startIndex; i < line.Length; i++) {
                if (!IsHtmlAttributeWhitespace(line[i])) {
                    return false;
                }
            }

            return true;
        }

        private static bool AllowsBlankLineContinuation(string tagName, MarkdownLoadOptions options) {
            return options.PreserveHtmlBlockBlankLineContent && s_BlankLineFriendlyTags.Contains(tagName);
        }

        internal static bool IsBlockOrRawTextHtmlTagName(string tagName) {
            if (string.IsNullOrEmpty(tagName)) {
                return false;
            }

            return s_BlockTags.Contains(tagName)
                || string.Equals(tagName, "script", StringComparison.OrdinalIgnoreCase)
                || string.Equals(tagName, "style", StringComparison.OrdinalIgnoreCase)
                || string.Equals(tagName, "pre", StringComparison.OrdinalIgnoreCase)
                || string.Equals(tagName, "textarea", StringComparison.OrdinalIgnoreCase);
        }

        internal static bool TryParseHtmlTag(string line, out string tagName, out bool isClosing, out int endIndex) =>
            TryParseTag(line, out tagName, out isClosing, out endIndex);

        // endIndex is an absolute index into line.
        internal static bool TryParseHtmlTag(string line, int startIndex, out string tagName, out bool isClosing, out int endIndex) =>
            TryParseTagCore(line, startIndex, out tagName, out isClosing, out endIndex);

        private static readonly HashSet<string> s_BlankLineFriendlyTags = new(StringComparer.OrdinalIgnoreCase) {
            "details",
            "table",
        };

        private static int CountLeadingSpaces(string line) {
            int count = 0;
            while (count < line.Length && line[count] == ' ') {
                count++;
            }

            return count;
        }

        private static bool TryParseTag(string line, out string tagName, out bool isClosing, out int endIndex) =>
            TryParseTagCore(line, 0, out tagName, out isClosing, out endIndex);

        private static bool TryParseTagCore(
            string line,
            int startIndex,
            out string tagName,
            out bool isClosing,
            out int endIndex) {
            tagName = string.Empty;
            isClosing = false;
            endIndex = -1;

            if (startIndex < 0 || startIndex + 1 >= line.Length || line[startIndex] != '<') return false;

            int idx = startIndex + 1;
            if (idx < line.Length && line[idx] == '/') {
                isClosing = true;
                idx++;
            }

            if (idx >= line.Length || !IsAsciiLetter(line[idx])) return false;
            int nameStart = idx;
            idx++;
            while (idx < line.Length && IsHtmlTagNameContinuation(line[idx])) idx++;
            tagName = line.Substring(nameStart, idx - nameStart);
            if (tagName.Length == 0) return false;

            return TryConsumeHtmlTagRemainder(line, idx, isClosing, out endIndex);
        }

        private static bool TryReadHtmlTagNamePrefix(string line, out string tagName, out bool isClosing, out int nameEndIndex, bool allowLineEnd = false) {
            tagName = string.Empty;
            isClosing = false;
            nameEndIndex = -1;

            if (line.Length < 2 || line[0] != '<') return false;

            int idx = 1;
            if (idx < line.Length && line[idx] == '/') {
                isClosing = true;
                idx++;
            }

            if (idx >= line.Length || !IsAsciiLetter(line[idx])) return false;
            int nameStart = idx;
            idx++;
            while (idx < line.Length && IsHtmlTagNameContinuation(line[idx])) idx++;
            tagName = line.Substring(nameStart, idx - nameStart);
            nameEndIndex = idx - 1;

            if (idx >= line.Length) return allowLineEnd;

            char next = line[idx];
            if (next == '>') return true;
            if (next == '/' && idx + 1 < line.Length && line[idx + 1] == '>') return true;
            return IsHtmlAttributeWhitespace(next);
        }

        private static bool TryConsumeHtmlTagRemainder(string line, int index, bool isClosing, out int endIndex) {
            endIndex = -1;
            if (index < 0 || index >= line.Length) return false;

            int idx = index;
            if (isClosing) {
                while (idx < line.Length && IsHtmlAttributeWhitespace(line[idx])) idx++;
                if (idx < line.Length && line[idx] == '>') {
                    endIndex = idx;
                    return true;
                }

                return false;
            }

            while (idx < line.Length) {
                bool sawAttributeWhitespace = false;
                while (idx < line.Length && IsHtmlAttributeWhitespace(line[idx])) idx++;
                sawAttributeWhitespace = idx > index;
                if (idx >= line.Length) return false;

                if (line[idx] == '>') {
                    endIndex = idx;
                    return true;
                }

                if (line[idx] == '/' && idx + 1 < line.Length && line[idx + 1] == '>') {
                    endIndex = idx + 1;
                    return true;
                }

                if (!sawAttributeWhitespace) return false;
                if (!TryConsumeHtmlAttribute(line, ref idx)) return false;
                index = idx;
            }

            return false;
        }

        private static bool TryConsumeHtmlAttribute(string line, ref int index) {
            if (index < 0 || index >= line.Length || !IsHtmlAttributeNameStart(line[index])) return false;

            index++;
            while (index < line.Length && IsHtmlAttributeNameContinuation(line[index])) index++;

            int afterName = index;
            while (index < line.Length && IsHtmlAttributeWhitespace(line[index])) index++;
            if (index >= line.Length || line[index] != '=') {
                index = afterName;
                return true;
            }

            index++;
            while (index < line.Length && IsHtmlAttributeWhitespace(line[index])) index++;
            if (index >= line.Length) return false;

            char quote = line[index];
            if (quote == '"' || quote == '\'') {
                index++;
                while (index < line.Length && line[index] != quote) {
                    index++;
                }

                if (index >= line.Length) return false;
                index++;
                return true;
            }

            int valueStart = index;
            while (index < line.Length && !IsHtmlAttributeWhitespace(line[index]) && line[index] != '>') {
                char ch = line[index];
                if (ch == '"' || ch == '\'' || ch == '=' || ch == '<' || ch == '`') return false;
                index++;
            }

            return index > valueStart;
        }

        private static bool IsHtmlTagNameContinuation(char value) =>
            IsAsciiLetter(value) || char.IsDigit(value) || value == '-';

        private static bool IsHtmlAttributeNameStart(char value) =>
            IsAsciiLetter(value) || value == '_' || value == ':';

        private static bool IsHtmlAttributeNameContinuation(char value) =>
            IsHtmlAttributeNameStart(value) || char.IsDigit(value) || value == '.' || value == '-';

        /// <summary>The line on which each details element ends, by the line of its opening tag; the line count when it has no end.</summary>
        internal static Dictionary<int, int> FindDetailsEnds(MarkdownSourceLines lines) {
            var ends = new Dictionary<int, int>();
            var open = new Stack<int>();
            for (int index = 0; index < lines.Length; index++) {
                if (!lines.LineContains(index, "details")) continue;
                string line = lines[index];
                for (int at = line.IndexOf('<'); at >= 0; at = line.IndexOf('<', at)) {
                    if (!TryParseTagAt(line, at, out var tag, out bool isClosing, out int next, out int end)) {
                        at++;
                        continue;
                    }

                    if (string.Equals(tag, "details", StringComparison.OrdinalIgnoreCase) && !IsSelfClosing(line, at, end)) {
                        if (!isClosing) {
                            // Only the first element on a line is looked up.
                            open.Push(ends.ContainsKey(index) ? -1 : index);
                            if (!ends.ContainsKey(index)) ends[index] = lines.Length;
                        } else if (open.Count > 0) {
                            int start = open.Pop();
                            if (start >= 0) ends[start] = index;
                        }
                    }

                    at = next;
                }
            }

            return ends;
        }

        private static int UpdateStackDepth(HtmlBlockState state, string line, int currentDepth) {
            if (string.IsNullOrEmpty(state.PrimaryTagName)) return currentDepth;

            string tagName = state.PrimaryTagName!;
            int index = 0;

            while (index < line.Length) {
                int tagStart = line.IndexOf('<', index);
                if (tagStart < 0) break;

                if (!TryParseTagAt(line, tagStart, out var foundTag, out var isClosing, out var nextIndex, out var endIndex)) {
                    index = tagStart + 1;
                    continue;
                }

                bool isTarget = string.Equals(foundTag, tagName, StringComparison.OrdinalIgnoreCase);
                bool selfClosing = IsSelfClosing(line, tagStart, endIndex);

                if (isTarget && !selfClosing) {
                    currentDepth += isClosing ? -1 : 1;
                }

                index = nextIndex;
            }

            return currentDepth;
        }

        private static bool TryParseTagAt(string line, int startIndex, out string tagName, out bool isClosing, out int nextIndex, out int endIndex) {
            tagName = string.Empty;
            isClosing = false;
            nextIndex = startIndex + 1;
            endIndex = -1;

            if (startIndex < 0 || startIndex >= line.Length || line[startIndex] != '<') return false;

            if (!TryParseTagCore(line, startIndex, out tagName, out isClosing, out endIndex)) {
                return false;
            }

            nextIndex = endIndex + 1;
            return true;
        }

        private static bool IsSelfClosing(string line, int startIndex, int endIndex) {
            if (endIndex <= startIndex) return false;

            int idx = endIndex - 1;
            while (idx > startIndex && char.IsWhiteSpace(line[idx])) idx--;
            if (idx <= startIndex || line[idx] != '/') return false;

            int previous = idx - 1;
            while (previous > startIndex && char.IsWhiteSpace(line[previous])) previous--;

            return previous >= startIndex && line[previous] != '/';
        }
    }
}

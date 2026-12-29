using System.Text;
using OfficeIMO.Markdown;

namespace OfficeIMO.Adf;

internal static class AdfToMarkdownConverter {
    internal static string Convert(AdfDocument document, AdfConversionOptions options, List<AdfConversionDiagnostic> diagnostics) {
        var builder = new StringBuilder();
        if (document.ExtensionData.Count > 0) {
            diagnostics.Add(Warning("ADF_ROOT_PROPERTIES_DROPPED", "$", "ADF root extension properties cannot be represented in Markdown and were omitted."));
        }
        for (int i = 0; i < document.Content.Count; i++) {
            options.Limits.CancellationToken.ThrowIfCancellationRequested();
            ReportUnmappedProperties(document.Content[i], "$.content[" + i + "]", diagnostics, options.Limits.CancellationToken);
            AppendBlock(builder, document.Content[i], "$.content[" + i + "]", options, diagnostics, 0);
            if (i < document.Content.Count - 1 && !EndsWithBlankLine(builder)) builder.AppendLine().AppendLine();
            if (builder.Length > options.Limits.MaxOutputCharacters) throw AdfGraphGuard.Limit("MaxOutputCharacters");
        }
        return builder.ToString();
    }

    private static void AppendBlock(StringBuilder builder, AdfNode node, string path, AdfConversionOptions options, List<AdfConversionDiagnostic> diagnostics, int listDepth) {
        options.Limits.CancellationToken.ThrowIfCancellationRequested();
        switch (node.Type) {
            case "caption":
                builder.Append(RenderInlineContent(node, path, options, diagnostics));
                break;
            case "paragraph":
                if (node.Content.Count == 0) {
                    diagnostics.Add(Warning("ADF_EMPTY_PARAGRAPH_DROPPED", path, "Markdown cannot preserve an explicit empty ADF paragraph, so the paragraph was omitted."));
                }
                builder.Append(RenderInlineContent(node, path, options, diagnostics));
                break;
            case "heading":
                int level = node.GetInt32Attribute("level") ?? 1;
                level = Math.Max(1, Math.Min(6, level));
                if (node.ExtensionData.Count > 0 || node.Attributes.Keys.Any(key => !string.Equals(key, "level", StringComparison.Ordinal))) {
                    diagnostics.Add(Warning("ADF_HEADING_PROPERTIES_DROPPED", path, "ADF heading properties other than level cannot be represented in Markdown and were omitted."));
                }
                ReportMultilineHeadingText(node, path, diagnostics);
                builder.Append(new string('#', level)).Append(' ').Append(RenderInlineContent(node, path, options, diagnostics));
                break;
            case "codeBlock":
                string rawLanguage = node.GetStringAttribute("language") ?? string.Empty;
                string language = MarkdownFence.NormalizeLanguageToken(rawLanguage);
                if (node.ExtensionData.Count > 0 || node.Attributes.Keys.Any(key => !string.Equals(key, "language", StringComparison.Ordinal))) {
                    diagnostics.Add(Warning("ADF_CODE_PROPERTIES_DROPPED", path, "ADF code-block properties other than language cannot be represented in Markdown and were omitted."));
                }
                if (!string.Equals(language, rawLanguage, StringComparison.Ordinal)) {
                    diagnostics.Add(Warning("ADF_CODE_LANGUAGE_NORMALIZED", path, "ADF code-block language was normalized to one safe Markdown language token."));
                }
                string code = ExtractPlainText(node);
                if (code.IndexOf('\r') >= 0) {
                    diagnostics.Add(Warning("ADF_CODE_LINE_ENDINGS_NORMALIZED", path, "ADF code-block carriage-return line endings are normalized by Markdown round trips."));
                }
                string fence = MarkdownFence.BuildSafeFence(code);
                builder.Append(fence).Append(language).AppendLine();
                builder.Append(code);
                if (builder.Length > 0 && builder[builder.Length - 1] != '\n') builder.AppendLine();
                builder.Append(fence);
                break;
            case "blockquote":
                var quote = new StringBuilder();
                AppendChildrenAsBlocks(quote, node, path, options, diagnostics, listDepth);
                using (var reader = new StringReader(quote.ToString())) {
                    string? line;
                    bool first = true;
                    while ((line = reader.ReadLine()) != null) {
                        if (!first) builder.AppendLine();
                        builder.Append("> ").Append(line);
                        first = false;
                    }
                }
                break;
            case "bulletList":
            case "orderedList":
            case "taskList":
                AppendList(builder, node, path, options, diagnostics, listDepth);
                break;
            case "rule":
                builder.Append("---");
                break;
            case "table":
                AppendTable(builder, node, path, options, diagnostics);
                break;
            case "mediaSingle": case "mediaGroup": case "media":
                diagnostics.Add(Warning("ADF_MEDIA_PROJECTED", path, "ADF media is projected as external images or a visible file reference; its native identity and layout are retained only in ADF."));
                if (node.Type != "media") AppendChildrenAsBlocks(builder, node, path, options, diagnostics, listDepth);
                else {
                    string? url = node.GetStringAttribute("url");
                    string alt = node.GetStringAttribute("alt") ?? node.GetStringAttribute("id") ?? "Media";
                    if (!string.IsNullOrWhiteSpace(url)) builder.Append("![").Append(MarkdownEscaper.EscapeLiteralText(alt)).Append("](").Append(MarkdownEscaper.EscapeLinkUrl(url!)).Append(')');
                    else builder.Append(MarkdownEscaper.EscapeLiteralText("[Media: " + alt + "]"));
                }
                break;
            case "blockCard":
                AppendCard(builder, node, path, diagnostics);
                break;
            case "expand": case "nestedExpand": case "decisionList": case "decisionItem":
                diagnostics.Add(Warning("ADF_CONTAINER_PROJECTED", path, "ADF interactive or decision container state has no Markdown equivalent; visible child content is preserved."));
                string? containerTitle = node.GetStringAttribute("title");
                if (!string.IsNullOrEmpty(containerTitle)) builder.Append("**").Append(MarkdownEscaper.EscapeLiteralText(containerTitle!)).Append("**").AppendLine().AppendLine();
                if (node.Type == "decisionItem") builder.Append(RenderInlineContent(node, path, options, diagnostics));
                else AppendChildrenAsBlocks(builder, node, path, options, diagnostics, listDepth);
                break;
            case "panel":
                diagnostics.Add(Warning("ADF_PANEL_PROJECTED", path, "ADF panel styling is projected as a blockquote."));
                var panel = new StringBuilder();
                AppendChildrenAsBlocks(panel, node, path, options, diagnostics, listDepth);
                foreach (string line in panel.ToString().Split(new[] { "\r\n", "\n" }, StringSplitOptions.None)) {
                    if (builder.Length > 0 && builder[builder.Length - 1] != '\n') builder.AppendLine();
                    builder.Append("> ").Append(line);
                }
                break;
            default:
                if ((node.Type == "extension" || node.Type == "bodiedExtension") && options.ExtensionResolver != null && options.ExtensionResolver(node) is MarkdownDocument projection) {
                    AdfGraphGuard.CheckMarkdown(projection, options.Limits);
                    diagnostics.Add(Warning("ADF_EXTENSION_RESOLVED", path, "A caller-provided resolver projected extension content; native extension metadata has no Markdown representation."));
                    string projected = projection.ToMarkdown();
                    builder.Append(projected);
                    if (options.OpenTables == 0) options.TableLayouts.Add(AdfTableLayout.ForText(path, projected));
                    break;
                }
                diagnostics.Add(Warning("ADF_UNSUPPORTED_NODE", path, "ADF node '" + node.Type + "' is retained in the ADF model but has no exact Markdown projection."));
                if (node.Content.Count > 0) AppendChildrenAsBlocks(builder, node, path, options, diagnostics, listDepth);
                else if (!string.IsNullOrEmpty(node.Text)) builder.Append(MarkdownEscaper.EscapeLiteralText(node.Text!));
                else if (options.UnsupportedContent == OfficeUnsupportedContentMode.Keep) builder.Append("[Unsupported ADF node: ").Append(node.Type).Append(']');
                break;
        }
    }

    private static void AppendChildrenAsBlocks(StringBuilder builder, AdfNode node, string path, AdfConversionOptions options, List<AdfConversionDiagnostic> diagnostics, int listDepth) {
        for (int i = 0; i < node.Content.Count; i++) {
            if (i > 0) builder.AppendLine().AppendLine();
            AppendBlock(builder, node.Content[i], path + ".content[" + i + "]", options, diagnostics, listDepth);
        }
    }

    private static void AppendList(StringBuilder builder, AdfNode list, string path, AdfConversionOptions options, List<AdfConversionDiagnostic> diagnostics, int depth) {
        int order = list.GetInt32Attribute("order") ?? 1;
        if (list.Type == "taskList" &&
            (!string.IsNullOrWhiteSpace(list.GetStringAttribute("localId")) ||
             list.Content.Any(item => item.Type == "taskItem" && !string.IsNullOrWhiteSpace(item.GetStringAttribute("localId"))))) {
            diagnostics.Add(Warning(
                "ADF_TASK_LOCAL_IDS_REGENERATED",
                path,
                "Markdown has no task identity syntax; taskList and taskItem localId attributes were omitted and will be regenerated when Markdown is imported."));
        }
        for (int i = 0; i < list.Content.Count; i++) {
            AdfNode item = list.Content[i];
            if (i > 0) builder.AppendLine();
            if (item.Type == "taskList") {
                AppendList(builder, item, path + ".content[" + i + "]", options, diagnostics, depth + 1);
                continue;
            }
            string marker = list.Type == "orderedList" ? (order + i).ToString(System.Globalization.CultureInfo.InvariantCulture) + ". " : "- ";
            if (item.Type == "taskItem") {
                bool done = item.Attributes.TryGetValue("state", out var state) && string.Equals(state.GetString(), "DONE", StringComparison.OrdinalIgnoreCase);
                marker += done ? "[x] " : "[ ] ";
            }
            builder.Append(new string(' ', depth * 2)).Append(marker);
            var itemBody = new StringBuilder();
            if (item.Type == "taskItem") {
                itemBody.Append(RenderInlineContent(item, path + ".content[" + i + "]", options, diagnostics));
            } else {
                AppendChildrenAsBlocks(itemBody, item, path + ".content[" + i + "]", options, diagnostics, depth + 1);
            }
            string[] lines = itemBody.ToString().Split(new[] { "\r\n", "\n" }, StringSplitOptions.None);
            if (lines.Length > 0) builder.Append(lines[0]);
            for (int lineIndex = 1; lineIndex < lines.Length; lineIndex++) {
                builder.AppendLine().Append(new string(' ', depth * 2 + marker.Length)).Append(lines[lineIndex]);
            }
        }
    }

    private static void AppendTable(StringBuilder builder, AdfNode table, string path, AdfConversionOptions options, List<AdfConversionDiagnostic> diagnostics) {
        if (table.Attributes.Count > 0 || table.ExtensionData.Count > 0) {
            diagnostics.Add(Warning("ADF_TABLE_ATTRIBUTES_DROPPED", path, "ADF table attributes cannot be represented in Markdown and were omitted."));
        }
        var rows = table.Content.Where(node => node.Type == "tableRow").ToList();
        if (rows.Count == 0 || rows.All(static row => row.Content.Count == 0)) return;

        AdfTableLayout layout = AdfTableLayout.Create(rows, path, options.Limits);
        options.TableLayouts.Add(layout);
        layout.IsNested = options.OpenTables > 0;
        options.OpenTables++;
        int textStart = builder.Length;
        bool hasHeader = rows[0].Content.Any(cell => cell.Type == "tableHeader");
        bool hasMixedFirstRow = hasHeader && rows[0].Content.Any(cell => cell.Type != "tableHeader");
        bool hasHeaderBelowHeaderRows = rows.Skip(layout.HeaderRowCount).Any(row => row.Content.Any(cell => cell.Type == "tableHeader"));
        if (!hasHeader) diagnostics.Add(Warning("ADF_TABLE_HEADER_SYNTHESIZED", path, "Markdown requires a header row; the first ADF row was used as the header."));
        if (hasMixedFirstRow || hasHeaderBelowHeaderRows) {
            diagnostics.Add(Warning("ADF_TABLE_HEADER_LAYOUT_NORMALIZED", path, "Markdown supports only header rows at the top of a table; source table header cell types were normalized."));
        }
        AppendTableRow(builder, layout, 0, path, options, diagnostics);
        builder.AppendLine();
        builder.Append('|');
        for (int column = 0; column < layout.ColumnCount; column++) builder.Append(" --- |");
        for (int row = 1; row < rows.Count; row++) {
            builder.AppendLine();
            AppendTableRow(builder, layout, row, path, options, diagnostics);
        }
        options.OpenTables--;
        if (!layout.IsNested) layout.Text = builder.ToString(textStart, builder.Length - textStart);
    }

    private static void AppendTableRow(StringBuilder builder, AdfTableLayout layout, int row, string path, AdfConversionOptions options, List<AdfConversionDiagnostic> diagnostics) {
        builder.Append('|');
        int column = 0;
        foreach (AdfTableLayout.Cell cell in layout.Rows[row]) {
            for (; column < cell.Column; column++) builder.Append("  |");
            string value = cell.Node == null ? string.Empty
                : RenderCell(cell.Node, cell.IsShortened, path + ".content[" + row + "].content[" + cell.Index + "]", options, diagnostics);
            builder.Append(' ').Append(value.Replace("\r", " ").Replace("\n", "<br/>")).Append(" |");
            if (builder.Length > options.Limits.MaxOutputCharacters) throw AdfGraphGuard.Limit("MaxOutputCharacters", options.Limits.MaxOutputCharacters);
            column++;
        }
        for (; column < layout.ColumnCount; column++) builder.Append("  |");
    }

    private static string RenderCell(AdfNode cell, bool isShortened, string path, AdfConversionOptions options, List<AdfConversionDiagnostic> diagnostics) {
        if (isShortened || cell.ExtensionData.Count > 0 || cell.Attributes.Keys.Any(name => name is not ("colspan" or "rowspan") || cell.GetInt32Attribute(name) is not > 0)) {
            diagnostics.Add(Warning("ADF_TABLE_CELL_ATTRIBUTES_DROPPED", path, "ADF table-cell attributes cannot be represented in Markdown and were omitted or simplified."));
        }
        if (cell.Content.Count != 1 || cell.Content[0].Type != "paragraph") {
            diagnostics.Add(Warning("ADF_TABLE_CELL_BLOCKS_FLATTENED", path, "Markdown table cells reconstruct as one paragraph; the source cell block structure was flattened."));
        } else if (cell.Content[0] is { Content.Count: 0, Attributes.Count: 0, Marks.Count: 0, ExtensionData.Count: 0 }) {
            // An empty Markdown cell reads back as a cell with one empty paragraph.
            return string.Empty;
        }
        var builder = new StringBuilder();
        for (int i = 0; i < cell.Content.Count; i++) {
            if (i > 0) builder.Append("<br/>");
            AppendBlock(builder, cell.Content[i], path + ".content[" + i + "]", options, diagnostics, 0);
        }
        return builder.ToString();
    }

    private static string RenderInlineContent(AdfNode node, string path, AdfConversionOptions options, List<AdfConversionDiagnostic> diagnostics) {
        var builder = new StringBuilder();
        for (int i = 0; i < node.Content.Count; i++) {
            var fragment = new StringBuilder();
            AppendInline(fragment, node.Content[i], path + ".content[" + i + "]", options, diagnostics);
            // A comment separates adjacent delimiter runs without adding visible whitespace.
            if (builder.Length > 0 && fragment.Length > 0 && builder[builder.Length - 1] == fragment[0] &&
                fragment[0] is '*' or '_' or '~' or '^' or '`') builder.Append("<!-- -->");
            builder.Append(fragment);
        }
        return builder.ToString();
    }

    private static void ReportMultilineHeadingText(AdfNode heading, string path, List<AdfConversionDiagnostic> diagnostics) {
        for (int i = 0; i < heading.Content.Count; i++) {
            AdfNode child = heading.Content[i];
            if (child.Type == "text" && child.Text != null && (child.Text.IndexOf('\r') >= 0 || child.Text.IndexOf('\n') >= 0)) {
                diagnostics.Add(Warning(
                    "ADF_HEADING_LINE_BREAK_NORMALIZED",
                    path + ".content[" + i + "]",
                    "Markdown headings cannot preserve line endings inside one ADF text node; the projected heading structure is lossy."));
            }
        }
    }

    private static void AppendInline(StringBuilder builder, AdfNode node, string path, AdfConversionOptions options, List<AdfConversionDiagnostic> diagnostics) {
        options.Limits.CancellationToken.ThrowIfCancellationRequested();
        if (node.Type == "hardBreak") {
            builder.Append("<br />");
            return;
        }
        if (node.Type != "text") {
            if (node.Type == "inlineExtension" && options.ExtensionResolver != null && options.ExtensionResolver(node) is MarkdownDocument projection) {
                AdfGraphGuard.CheckMarkdown(projection, options.Limits);
                if (projection.Blocks.Count > 1 || projection.Blocks.Count == 1 && projection.Blocks[0] is not ParagraphBlock)
                    throw new InvalidOperationException("An inlineExtension resolver must return an empty document or one paragraph.");
                diagnostics.Add(Warning("ADF_EXTENSION_RESOLVED", path, "A caller-provided resolver projected inline extension content; native extension metadata has no Markdown representation."));
                if (projection.Blocks.Count == 1) builder.Append(projection.ToMarkdown().TrimEnd('\r', '\n'));
                return;
            }
            if (node.Type == "inlineCard") { AppendCard(builder, node, path, diagnostics); return; }
            string? visible = node.Type switch {
                "mention" => node.GetStringAttribute("text") ?? "@" + node.GetStringAttribute("id"),
                "emoji" => node.GetStringAttribute("text") ?? node.GetStringAttribute("shortName"),
                "status" => node.GetStringAttribute("text"),
                "date" => RenderDate(node.GetStringAttribute("timestamp"), options.Culture),
                _ => null
            };
            if (visible != null) {
                diagnostics.Add(Warning("ADF_INLINE_PROJECTED", path, "ADF '" + node.Type + "' is projected as visible text; native identity and presentation metadata are retained only in ADF."));
                builder.Append(MarkdownEscaper.EscapeLiteralText(visible));
                return;
            }
            string fallback = ExtractPlainText(node);
            diagnostics.Add(Warning(fallback.Length == 0 ? "ADF_UNSUPPORTED_INLINE_OMITTED" : "ADF_UNSUPPORTED_INLINE", path, "ADF inline node '" + node.Type + "' has no exact Markdown representation; its visible fallback is retained when available."));
            builder.Append(MarkdownEscaper.EscapeLiteralText(fallback));
            return;
        }

        string rawText = node.Text ?? string.Empty;
        bool hasCode = node.Marks.Any(mark => string.Equals(mark.Type, "code", StringComparison.Ordinal));
        if (hasCode && (rawText.IndexOf('\r') >= 0 || rawText.IndexOf('\n') >= 0)) {
            diagnostics.Add(Warning("ADF_CODE_MARK_LINE_BREAK_NORMALIZED", path, "Markdown code spans normalize line breaks to spaces; the original ADF code-mark text cannot be represented exactly."));
        }
        bool hasDelimiterMark = node.Marks.Any(mark =>
            string.Equals(mark.Type, "strong", StringComparison.Ordinal) ||
            string.Equals(mark.Type, "em", StringComparison.Ordinal) ||
            string.Equals(mark.Type, "strike", StringComparison.Ordinal) ||
            string.Equals(mark.Type, "subsup", StringComparison.Ordinal));
        int leadingWhitespace = 0;
        while (leadingWhitespace < rawText.Length && char.IsWhiteSpace(rawText[leadingWhitespace])) leadingWhitespace++;
        int trailingWhitespace = rawText.Length;
        while (trailingWhitespace > leadingWhitespace && char.IsWhiteSpace(rawText[trailingWhitespace - 1])) trailingWhitespace--;
        if (hasDelimiterMark && (leadingWhitespace > 0 || trailingWhitespace < rawText.Length)) {
            diagnostics.Add(Warning("ADF_MARK_BOUNDARY_WHITESPACE_NORMALIZED", path, "Markdown delimiters cannot preserve boundary whitespace inside an ADF strong, emphasis, strike, superscript, or subscript mark; the whitespace was moved outside the marked span."));
            builder.Append(MarkdownEscaper.EscapeLiteralText(rawText.Substring(0, leadingWhitespace)));
            if (trailingWhitespace > leadingWhitespace) {
                builder.Append(RenderMarkedText(rawText.Substring(leadingWhitespace, trailingWhitespace - leadingWhitespace), node.Marks, path, diagnostics, options.Limits.CancellationToken));
            }
            builder.Append(MarkdownEscaper.EscapeLiteralText(rawText.Substring(trailingWhitespace)));
            return;
        }
        builder.Append(RenderMarkedText(rawText, node.Marks, path, diagnostics, options.Limits.CancellationToken));
    }

    private static string RenderMarkedText(string rawText, IEnumerable<AdfMark> marks, string path, List<AdfConversionDiagnostic> diagnostics, CancellationToken cancellationToken) {
        AdfMark[] markList = marks.ToArray();
        bool hasCode = markList.Any(mark => string.Equals(mark.Type, "code", StringComparison.Ordinal));
        string? scriptType = markList
            .FirstOrDefault(mark => string.Equals(mark.Type, "subsup", StringComparison.Ordinal))
            ?.GetStringAttribute("type");
        string value = hasCode
            ? MarkdownFence.BuildSafeCodeSpan(rawText)
            : string.Equals(scriptType, "sup", StringComparison.OrdinalIgnoreCase)
                ? MarkdownEscaper.EscapeLiteralSuperscriptText(rawText)
                : string.Equals(scriptType, "sub", StringComparison.OrdinalIgnoreCase)
                    ? MarkdownEscaper.EscapeLiteralSubscriptText(rawText)
                    : MarkdownEscaper.EscapeLiteralText(rawText);
        var prefixes = new List<string>();
        var suffixes = new List<string>();
        foreach (AdfMark mark in markList.Where(mark => !string.Equals(mark.Type, "code", StringComparison.Ordinal))) {
            cancellationToken.ThrowIfCancellationRequested();
            switch (mark.Type) {
                case "strong": prefixes.Add("**"); suffixes.Add("**"); break;
                case "em": prefixes.Add("*"); suffixes.Add("*"); break;
                case "strike": prefixes.Add("~~"); suffixes.Add("~~"); break;
                case "underline": prefixes.Add("<u>"); suffixes.Add("</u>"); break;
                case "subsup":
                    string? script = mark.GetStringAttribute("type");
                    if (string.Equals(script, "sup", StringComparison.OrdinalIgnoreCase)) { prefixes.Add("^"); suffixes.Add("^"); }
                    else if (string.Equals(script, "sub", StringComparison.OrdinalIgnoreCase)) { prefixes.Add("~"); suffixes.Add("~"); }
                    else diagnostics.Add(Warning("ADF_SUBSUP_TYPE_UNSUPPORTED", path, "ADF subsup marks require attrs.type 'sup' or 'sub'; the invalid mark was flattened."));
                    break;
                case "link":
                    string? href = mark.GetStringAttribute("href");
                    string? title = mark.GetStringAttribute("title");
                    if (mark.Attributes.Keys.Any(key => !string.Equals(key, "href", StringComparison.Ordinal) && !string.Equals(key, "title", StringComparison.Ordinal)) || mark.ExtensionData.Count > 0) {
                        diagnostics.Add(Warning("ADF_LINK_ATTRIBUTES_DROPPED", path, "ADF link attributes other than href and title cannot be represented in Markdown."));
                    }
                    if (!string.IsNullOrWhiteSpace(href)) {
                        string renderedTitle = MarkdownEscaper.FormatOptionalTitle(title);
                        prefixes.Add("["); suffixes.Add("](" + MarkdownEscaper.EscapeLinkUrl(href) + renderedTitle + ")");
                    }
                    break;
                default:
                    diagnostics.Add(Warning("ADF_UNSUPPORTED_MARK", path, "ADF mark '" + mark.Type + "' was flattened."));
                    break;
            }
        }
        if (prefixes.Count == 0) return value;
        var result = new StringBuilder();
        for (int i = prefixes.Count - 1; i >= 0; i--) result.Append(prefixes[i]);
        result.Append(value);
        foreach (string suffix in suffixes) result.Append(suffix);
        return result.ToString();
    }

    private static string ExtractPlainText(AdfNode node) {
        if (node.Type == "text") return node.Text ?? string.Empty;
        string? label = node.GetStringAttribute("text") ?? node.GetStringAttribute("shortName") ?? node.GetStringAttribute("url") ?? node.GetStringAttribute("alt");
        if (!string.IsNullOrEmpty(label)) return label!;
        var builder = new StringBuilder();
        foreach (AdfNode child in node.Content) builder.Append(ExtractPlainText(child));
        return builder.ToString();
    }

    private static bool EndsWithBlankLine(StringBuilder builder) => builder.Length >= 2 && builder[builder.Length - 1] == '\n' && builder[builder.Length - 2] == '\n';

    private static void AppendCard(StringBuilder builder, AdfNode node, string path, List<AdfConversionDiagnostic> diagnostics) {
        diagnostics.Add(Warning("ADF_CARD_PROJECTED", path, "ADF cards are projected as links or a visible card reference; embedded metadata has no Markdown representation."));
        string? url = node.GetStringAttribute("url");
        if (!string.IsNullOrWhiteSpace(url)) builder.Append('[').Append(MarkdownEscaper.EscapeLiteralText(url!)).Append("](").Append(MarkdownEscaper.EscapeLinkUrl(url!)).Append(')');
        else builder.Append("[Card]");
    }

    private static string? RenderDate(string? timestamp, System.Globalization.CultureInfo? culture) {
        if (!long.TryParse(timestamp, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out long milliseconds)) return timestamp;
        try { return OfficeIMO.Internal.OfficeDateText.Format(DateTimeOffset.FromUnixTimeMilliseconds(milliseconds).DateTime, culture, "yyyy-MM-dd", "d"); }
        catch (ArgumentOutOfRangeException) { return timestamp; }
    }

    private static void ReportUnmappedProperties(AdfNode node, string path, List<AdfConversionDiagnostic> diagnostics, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        // Heading, code, table, cell and link properties have dedicated reports at their projection owners.
        if (node.Type == "paragraph" || node.Type == "text" || node.Type == "hardBreak" || node.Type == "rule" ||
            node.Type == "blockquote" || node.Type == "bulletList" || node.Type == "orderedList" || node.Type == "listItem" ||
            node.Type == "taskList" || node.Type == "taskItem" || node.Type == "tableRow") {
            bool extraAttributes = node.Attributes.Keys.Any(key =>
                !(node.Type == "orderedList" && key == "order") &&
                !((node.Type == "taskList" || node.Type == "taskItem") && key == "localId") &&
                !(node.Type == "taskItem" && key == "state"));
            if (extraAttributes || node.ExtensionData.Count > 0)
                diagnostics.Add(Warning("ADF_NODE_PROPERTIES_DROPPED", path, "ADF node attributes or extension properties have no Markdown representation and were omitted."));
        }
        if (node.Type != "text" && node.Marks.Count > 0)
            diagnostics.Add(Warning("ADF_BLOCK_MARKS_DROPPED", path + ".marks", "ADF block marks have no exact Markdown representation and were omitted."));
        if (node.Type == "text") {
            for (int index = 0; index < node.Marks.Count; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                AdfMark mark = node.Marks[index];
                if (mark.Type == "link") continue;
                bool extraAttributes = mark.Attributes.Keys.Any(key => !(mark.Type == "subsup" && key == "type"));
                if (extraAttributes || mark.ExtensionData.Count > 0)
                    diagnostics.Add(Warning("ADF_MARK_PROPERTIES_DROPPED", path + ".marks[" + index + "]", "ADF mark attributes or extension properties have no Markdown representation and were omitted."));
            }
        }
        for (int index = 0; index < node.Content.Count; index++)
            ReportUnmappedProperties(node.Content[index], path + ".content[" + index + "]", diagnostics, cancellationToken);
    }
    private static AdfConversionDiagnostic Warning(string code, string path, string message) => new AdfConversionDiagnostic(code, path, message, OfficeDiagnosticSeverity.Warning);
}

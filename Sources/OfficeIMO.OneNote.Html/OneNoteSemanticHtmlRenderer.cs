using OfficeIMO.Html;
using OfficeIMO.Markdown;
using OfficeIMO.OneNote.Markdown;
using System.Globalization;
using System.Net;

namespace OfficeIMO.OneNote.Html;

internal static class OneNoteSemanticHtmlRenderer {
    internal static MarkdownDocument CreateDocument(OneNoteSection section, OneNoteMarkdownExportOptions options) {
        var html = new StringBuilder(4096);
        OneNoteLinkTargets? links = options.LinkPagesWithinExport ? CreateLinkTargets(new OneNoteLinkTargets(new[] { section },
            options.IncludeConflictPages, options.IncludeVersionHistory, options.MaxPageRelationshipDepth)) : null;
        html.Append("<article class=\"officeimo-onenote-semantic\">");
        AppendHeading(html, options.HeadingLevel, Name(section.Name, "OneNote section"), links?.AnchorFor(section));
        foreach (OneNotePage page in section.Pages) AppendPageWithRelated(html, page, Math.Min(6, options.HeadingLevel + 1), null, options, 0, links);
        html.Append("</article>");
        var document = MarkdownDocument.Create();
        document.Add(new GeneratedHtmlBlock(RewriteLinks(html, links)));
        return document;
    }

    internal static MarkdownDocument CreateDocument(OneNoteNotebook notebook, OneNoteMarkdownExportOptions options) {
        var html = new StringBuilder(4096);
        OneNoteLinkTargets? links = options.LinkPagesWithinExport
            ? CreateLinkTargets(OneNoteLinkTargets.ForNotebook(notebook, options.MaxSectionGroupDepth,
                options.IncludeConflictPages, options.IncludeVersionHistory, options.MaxPageRelationshipDepth))
            : null;
        html.Append("<article class=\"officeimo-onenote-semantic\">");
        AppendHeading(html, options.HeadingLevel, Name(notebook.Name, "OneNote notebook"));
        AppendHierarchy(html, notebook.Sections, notebook.SectionGroups, Math.Min(6, options.HeadingLevel + 1), options, 0, links);
        html.Append("</article>");
        var document = MarkdownDocument.Create();
        document.Add(new GeneratedHtmlBlock(RewriteLinks(html, links)));
        return document;
    }

    private static OneNoteLinkTargets CreateLinkTargets(OneNoteLinkTargets targets) => targets.ResolveAll(targets.Hyperlinks().ToList());

    private static string RewriteLinks(StringBuilder html, OneNoteLinkTargets? links) {
        if (links != null) {
            foreach (KeyValuePair<string, string> rewrite in links.Rewrites) {
                html.Replace("href=\"" + Attribute(SafeLink(rewrite.Key)) + "\"", "href=\"" + Attribute(rewrite.Value) + "\"");
            }
        }
        return html.ToString();
    }

    private static void AppendHierarchy(StringBuilder html, IList<OneNoteSection> sections, IList<OneNoteSectionGroup> groups,
        int headingLevel, OneNoteMarkdownExportOptions options, int depth, OneNoteLinkTargets? links) {
        foreach (HierarchyItem item in Order(sections, groups)) {
            if (item.Section != null) {
                AppendHeading(html, headingLevel, Name(item.Section.Name, "OneNote section"), links?.AnchorFor(item.Section));
                foreach (OneNotePage page in item.Section.Pages) AppendPageWithRelated(html, page, Math.Min(6, headingLevel + 1), null, options, 0, links);
            } else {
                if (depth >= options.MaxSectionGroupDepth) continue;
                OneNoteSectionGroup group = item.Group!;
                AppendHeading(html, headingLevel, Name(group.Name, "Section group"));
                AppendHierarchy(html, group.Sections, group.SectionGroups, Math.Min(6, headingLevel + 1), options, depth + 1, links);
            }
        }
    }

    private static IEnumerable<HierarchyItem> Order(IList<OneNoteSection> sections, IList<OneNoteSectionGroup> groups) {
        int sequence = 0;
        var items = new List<HierarchyItem>(sections.Count + groups.Count);
        foreach (OneNoteSection section in sections) items.Add(new HierarchyItem(section, sequence++));
        foreach (OneNoteSectionGroup group in groups) items.Add(new HierarchyItem(group, sequence++));
        return items.OrderBy(item => item.Order.HasValue ? 0 : 1).ThenBy(item => item.Order).ThenBy(item => item.Sequence);
    }

    private static void AppendPageWithRelated(StringBuilder html, OneNotePage page, int headingLevel, string? prefix,
        OneNoteMarkdownExportOptions options, int depth, OneNoteLinkTargets? links = null) {
        if (depth >= options.MaxPageRelationshipDepth) return;
        AppendHeading(html, headingLevel, string.IsNullOrEmpty(prefix) ? Name(page.Title, "Untitled page") : prefix + ": " + Name(page.Title, "Untitled page"),
            links?.AnchorFor(page));
        html.Append("<section class=\"officeimo-onenote-page\">");
        AppendElements(html, page.Outlines.Cast<OneNoteElement>().Concat(page.DirectContent), options, 0);
        html.Append("</section>");
        int relatedLevel = Math.Min(6, headingLevel + 1);
        if (options.IncludeConflictPages) {
            foreach (OneNotePage conflict in page.ConflictPages) AppendPageWithRelated(html, conflict, relatedLevel, "Conflict", options, depth + 1, links);
        }
        if (options.IncludeVersionHistory) {
            foreach (OneNotePage version in page.VersionHistory) AppendPageWithRelated(html, version, relatedLevel, "Version", options, depth + 1, links);
        }
    }

    private static void AppendElement(StringBuilder html, OneNoteElement element, OneNoteMarkdownExportOptions options, int depth) {
        if (depth >= options.MaxContentDepth) return;
        switch (element) {
            case OneNoteOutline outline:
                html.Append("<section class=\"officeimo-onenote-outline\">");
                AppendElements(html, outline.Children, options, depth + 1);
                html.Append("</section>");
                break;
            case OneNoteParagraph paragraph:
                AppendParagraph(html, paragraph, options, depth);
                break;
            case OneNoteTable table:
                AppendTable(html, table, options, depth);
                break;
            case OneNoteImage image:
                AppendImage(html, image, options.AssetUriResolver);
                break;
            case OneNoteEmbeddedFile file:
                AppendBinary(html, file, file.FileName ?? "attachment", options.AssetUriResolver);
                break;
            case OneNoteMedia media:
                AppendBinary(html, media, media.FileName ?? "recording", options.AssetUriResolver);
                break;
            case OneNoteInk ink:
                AppendInk(html, ink, options.AssetUriResolver);
                break;
            case OneNoteMath math:
                html.Append("<pre class=\"officeimo-onenote-math\"><code>").Append(Text(math.Latex ?? math.Text ?? math.MathMl)).Append("</code></pre>");
                break;
        }
    }

    private static void AppendParagraph(StringBuilder html, OneNoteParagraph paragraph, OneNoteMarkdownExportOptions options, int depth) {
        if (paragraph.List != null) {
            AppendList(html, new[] { paragraph }, options, depth);
            return;
        }
        string tag = HeadingTag(paragraph.Style.StyleId);
        html.Append('<').Append(tag).Append(ParagraphStyle(paragraph.Style)).Append('>');
        AppendParagraphContent(html, paragraph);
        html.Append("</").Append(tag).Append('>');
        AppendElements(html, paragraph.Children, options, depth + 1);
    }

    private static void AppendElements(
        StringBuilder html,
        IEnumerable<OneNoteElement> elements,
        OneNoteMarkdownExportOptions options,
        int depth) {
        if (depth >= options.MaxContentDepth) return;
        IReadOnlyList<OneNoteElement> items = OneNoteInkGroups.Group(elements);
        for (int index = 0; index < items.Count;) {
            if (items[index] is OneNoteParagraph paragraph && paragraph.List != null) {
                var group = new List<OneNoteParagraph>();
                while (index < items.Count
                       && items[index] is OneNoteParagraph candidate
                       && candidate.List != null) {
                    group.Add(candidate);
                    index++;
                }
                AppendListHierarchy(html, group, options, depth);
                continue;
            }
            AppendElement(html, items[index], options, depth);
            index++;
        }
    }

    private static void AppendList(
        StringBuilder html,
        IReadOnlyList<OneNoteParagraph> paragraphs,
        OneNoteMarkdownExportOptions options,
        int depth) {
        if (paragraphs.Count == 0) return;
        OneNoteListInfo list = paragraphs[0].List!;
        string tag = list.Ordered ? "ol" : "ul";
        html.Append('<').Append(tag).Append(" data-level=\"")
            .Append(list.Level.ToString(CultureInfo.InvariantCulture)).Append('"');
        if (list.Ordered && (list.Restart || list.DisplayIndex.HasValue)) {
            html.Append(" start=\"").Append(Math.Max(1, list.DisplayIndex ?? 1).ToString(CultureInfo.InvariantCulture)).Append('"');
        }
        html.Append('>');
        int? previousOrdinal = null;
        foreach (OneNoteParagraph paragraph in paragraphs) {
            int? ordinal = AppendListItemStart(html, paragraph.List!, previousOrdinal);
            AppendParagraphContent(html, paragraph);
            AppendElements(html, paragraph.Children, options, depth + 1);
            html.Append("</li>");
            previousOrdinal = ordinal;
        }
        html.Append("</").Append(tag).Append('>');
    }

    private static void AppendListHierarchy(
        StringBuilder html,
        IReadOnlyList<OneNoteParagraph> paragraphs,
        OneNoteMarkdownExportOptions options,
        int depth) {
        int index = 0;
        while (index < paragraphs.Count) {
            AppendListLevel(html, paragraphs, ref index, paragraphs[index].List!.Level, options, depth);
        }
    }

    private static void AppendListLevel(
        StringBuilder html,
        IReadOnlyList<OneNoteParagraph> paragraphs,
        ref int index,
        int level,
        OneNoteMarkdownExportOptions options,
        int depth) {
        if (depth >= options.MaxContentDepth) {
            while (index < paragraphs.Count && paragraphs[index].List!.Level >= level) index++;
            return;
        }
        OneNoteListInfo first = paragraphs[index].List!;
        string tag = first.Ordered ? "ol" : "ul";
        html.Append('<').Append(tag).Append(" data-level=\"")
            .Append(level.ToString(CultureInfo.InvariantCulture)).Append('"');
        if (first.Ordered && (first.Restart || first.DisplayIndex.HasValue)) {
            html.Append(" start=\"").Append(Math.Max(1, first.DisplayIndex ?? 1).ToString(CultureInfo.InvariantCulture)).Append('"');
        }
        html.Append('>');
        int? previousOrdinal = null;
        while (index < paragraphs.Count) {
            OneNoteParagraph paragraph = paragraphs[index];
            OneNoteListInfo list = paragraph.List!;
            if (list.Level != level || list.Ordered != first.Ordered) break;

            int? ordinal = AppendListItemStart(html, list, previousOrdinal);
            AppendParagraphContent(html, paragraph);
            AppendElements(html, paragraph.Children, options, depth + 1);
            index++;
            while (index < paragraphs.Count && paragraphs[index].List!.Level > level) {
                int childLevel = paragraphs[index].List!.Level;
                AppendListLevel(html, paragraphs, ref index, childLevel, options, depth + 1);
            }
            html.Append("</li>");
            previousOrdinal = ordinal;
        }
        html.Append("</").Append(tag).Append('>');
    }

    private static int? AppendListItemStart(StringBuilder html, OneNoteListInfo list, int? previousOrdinal) {
        if (!list.Ordered) {
            html.Append("<li>");
            return null;
        }
        int ordinal = list.Restart || list.DisplayIndex.HasValue
            ? Math.Max(1, list.DisplayIndex ?? 1)
            : previousOrdinal.HasValue && previousOrdinal.Value < int.MaxValue ? previousOrdinal.Value + 1 : 1;
        bool explicitValue = previousOrdinal.HasValue && (list.Restart || list.DisplayIndex.HasValue || ordinal != previousOrdinal.Value + 1);
        html.Append("<li");
        if (explicitValue) html.Append(" value=\"").Append(ordinal.ToString(CultureInfo.InvariantCulture)).Append('"');
        html.Append('>');
        return ordinal;
    }

    private static void AppendParagraphContent(StringBuilder html, OneNoteParagraph paragraph) {
        OneNoteTag? styled = null;
        foreach (OneNoteTag tag in paragraph.Tags) {
            AppendTag(html, tag);
            if (styled == null && (tag.HighlightColorArgb.HasValue || tag.TextColorArgb.HasValue)) styled = tag;
        }
        if (styled != null) {
            html.Append("<mark class=\"officeimo-onenote-tag-highlight\" style=\"");
            if (styled.HighlightColorArgb.HasValue) html.Append("background-color:").Append(Color(styled.HighlightColorArgb.Value)).Append(';');
            else html.Append("background-color:transparent;");
            if (styled.TextColorArgb.HasValue) html.Append("color:").Append(Color(styled.TextColorArgb.Value)).Append(';');
            html.Append("\">");
        }
        foreach (OneNoteTextRun run in OneNoteFieldCodes.ResolveRuns(paragraph.Runs)) AppendRun(html, run);
        if (styled != null) html.Append("</mark>");
    }

    private static void AppendTag(StringBuilder html, OneNoteTag tag) {
        string name = tag.Name;
        bool checkable = tag.IsCheckable || tag.IsTask;
        html.Append("<span class=\"officeimo-onenote-tag\" data-onenote-tag=\"").Append(TagKindToken(tag.Kind))
            .Append("\" data-onenote-tag-name=\"").Append(Attribute(OneNoteTextProjection.Normalize(name))).Append('"');
        if (checkable) html.Append(" data-onenote-tag-checked=\"").Append(tag.IsCompleted ? "true" : "false").Append('"');
        if (tag.Shape.HasValue) html.Append(" data-onenote-tag-shape=\"").Append(tag.Shape.Value.ToString(CultureInfo.InvariantCulture)).Append('"');
        if (tag.HighlightColorArgb.HasValue) html.Append(" data-onenote-tag-highlight=\"").Append(Color(tag.HighlightColorArgb.Value)).Append('"');
        if (tag.TextColorArgb.HasValue) html.Append(" data-onenote-tag-color=\"").Append(Color(tag.TextColorArgb.Value)).Append('"');
        if (tag.DueUtc.HasValue) html.Append(" data-onenote-tag-due=\"").Append(Timestamp(tag.DueUtc.Value)).Append('"');
        if (tag.IsCompleted && tag.CompletedUtc.HasValue) html.Append(" data-onenote-tag-completed=\"").Append(Timestamp(tag.CompletedUtc.Value)).Append('"');
        if (checkable) {
            html.Append("><input type=\"checkbox\" disabled");
            if (tag.IsCompleted) html.Append(" checked");
            html.Append(" aria-label=\"").Append(Attribute(OneNoteTextProjection.Normalize(name))).Append("\"></span> ");
            return;
        }
        string? symbol = tag.Symbol;
        html.Append(" title=\"").Append(Attribute(OneNoteTextProjection.Normalize(name))).Append('"');
        if (symbol == null) {
            html.Append("></span>");
            return;
        }
        html.Append(" role=\"img\" aria-label=\"").Append(Attribute(OneNoteTextProjection.Normalize(name))).Append("\">")
            .Append(Text(symbol)).Append("</span> ");
    }

    private static string TagKindToken(OneNoteTagKind kind) {
        string value = kind.ToString();
        var token = new StringBuilder(value.Length + 4);
        for (int index = 0; index < value.Length; index++) {
            char character = value[index];
            if (char.IsUpper(character) && index > 0) token.Append('-');
            token.Append(char.ToLowerInvariant(character));
        }
        return token.ToString();
    }

    private static string Timestamp(DateTime value) =>
        DateTime.SpecifyKind(value, DateTimeKind.Utc).ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture);

    private static void AppendRun(StringBuilder html, OneNoteTextRun run) {
        bool linked = !string.IsNullOrWhiteSpace(run.Hyperlink);
        string hyperlink = linked ? SafeLink(run.Hyperlink) : string.Empty;
        if (hyperlink.Length > 0) html.Append("<a href=\"").Append(Attribute(hyperlink)).Append("\">");
        if (run.Style.Bold == true) html.Append("<strong>");
        if (run.Style.Italic == true) html.Append("<em>");
        if (run.Style.Underline == true) html.Append("<u>");
        if (run.Style.Strikethrough == true) html.Append("<s>");
        string style = RunStyle(run.Style);
        string? tag = run.Style.Superscript == true ? "sup" : run.Style.Subscript == true ? "sub" : style.Length > 0 ? "span" : null;
        if (tag != null) {
            html.Append('<').Append(tag);
            if (style.Length > 0) html.Append(" style=\"").Append(Attribute(style)).Append('"');
            html.Append('>');
        }
        if (run.MathExpression != null || run.Style.IsMath == true) {
            string math = run.MathExpression != null
                ? OfficeIMO.Drawing.OfficeMathMarkup.ToLatex(run.MathExpression)
                : OneNoteTextProjection.Normalize(run.Text);
            html.Append("<code class=\"officeimo-onenote-math\" data-officeimo-math-format=\"latex\">")
                .Append(Text(math))
                .Append("</code>");
        } else {
            string normalized = OneNoteTextProjection.Normalize(run.Text);
            html.Append(Text(normalized).Replace("\r\n", "<br>").Replace("\r", "<br>").Replace("\n", "<br>"));
        }
        if (tag != null) html.Append("</").Append(tag).Append('>');
        if (run.Style.Strikethrough == true) html.Append("</s>");
        if (run.Style.Underline == true) html.Append("</u>");
        if (run.Style.Italic == true) html.Append("</em>");
        if (run.Style.Bold == true) html.Append("</strong>");
        if (hyperlink.Length > 0) html.Append("</a>");
    }

    private static void AppendTable(StringBuilder html, OneNoteTable table, OneNoteMarkdownExportOptions options, int depth) {
        html.Append("<table").Append(table.BordersVisible ? " style=\"border-collapse:collapse\"" : string.Empty).Append('>');
        foreach (OneNoteTableRow row in table.Rows) {
            html.Append("<tr>");
            foreach (OneNoteTableCell cell in row.Cells) {
                html.Append("<td");
                if (cell.ShadingColorArgb.HasValue) html.Append(" style=\"background-color:").Append(Color(cell.ShadingColorArgb.Value)).Append("\"");
                html.Append('>');
                AppendElements(html, cell.Content, options, depth + 1);
                html.Append("</td>");
            }
            html.Append("</tr>");
        }
        html.Append("</table>");
    }

    private static void AppendImage(StringBuilder html, OneNoteImage image, Func<OneNoteBinaryElement, string?>? resolver) {
        string source = image.Payload == null ? string.Empty : ResolveResourceUri(resolver?.Invoke(image));
        string label = image.AltText ?? image.FileName ?? "image";
        string hyperlink = SafeLink(image.Hyperlink);
        if (hyperlink.Length > 0) html.Append("<a href=\"").Append(Attribute(hyperlink)).Append("\">");
        if (source.Length == 0) html.Append("<span class=\"officeimo-onenote-image-placeholder\">[Image: ").Append(Text(label)).Append("]</span>");
        else html.Append("<img src=\"").Append(Attribute(source)).Append("\" alt=\"").Append(Attribute(label)).Append("\">");
        if (hyperlink.Length > 0) html.Append("</a>");
    }

    private static void AppendInk(StringBuilder html, OneNoteInk ink, Func<OneNoteBinaryElement, string?>? resolver) {
        string label = OneNoteMarkdownProjection.InkLabel(ink);
        string source = ResolveResourceUri(resolver?.Invoke(ink));
        if (source.Length == 0) html.Append("<span class=\"officeimo-onenote-ink-placeholder\">[").Append(Text(label)).Append("]</span>");
        else html.Append("<img class=\"officeimo-onenote-ink\" src=\"").Append(Attribute(source)).Append("\" alt=\"").Append(Attribute(label)).Append("\">");
    }

    private static void AppendBinary(StringBuilder html, OneNoteBinaryElement element, string label, Func<OneNoteBinaryElement, string?>? resolver) {
        string target = element.Payload == null ? string.Empty : ResolveResourceUri(resolver?.Invoke(element));
        if (target.Length == 0) html.Append("<span class=\"officeimo-onenote-attachment\">[").Append(Text(label)).Append("]</span>");
        else {
            html.Append("<a class=\"officeimo-onenote-attachment\" href=\"").Append(Attribute(target)).Append('"');
            if (!string.IsNullOrWhiteSpace(element.FileName)) html.Append(" download=\"").Append(Attribute(Name(element.FileName, label))).Append('"');
            html.Append(">[").Append(Text(label)).Append("]</a>");
        }
    }

    private static string RunStyle(OneNoteTextStyle style) {
        var css = new List<string>();
        if (!string.IsNullOrWhiteSpace(style.FontFamily)) css.Add("font-family:\"" + CssString(style.FontFamily!) + "\"");
        if (style.FontSizePoints.HasValue) css.Add("font-size:" + style.FontSizePoints.Value.ToString("0.###", CultureInfo.InvariantCulture) + "pt");
        if (style.ColorArgb.HasValue) css.Add("color:" + Color(style.ColorArgb.Value));
        if (style.HighlightColorArgb.HasValue) css.Add("background-color:" + Color(style.HighlightColorArgb.Value));
        return string.Join(";", css);
    }

    private static string ParagraphStyle(OneNoteParagraphStyle style) {
        if (!style.Alignment.HasValue) return string.Empty;
        string value = style.Alignment.Value.ToString().ToLowerInvariant();
        return " style=\"text-align:" + value + "\"";
    }

    private static string HeadingTag(string? styleId) {
        if (!string.IsNullOrWhiteSpace(styleId) && styleId!.StartsWith("Heading", StringComparison.OrdinalIgnoreCase)
            && int.TryParse(styleId.Substring(7), NumberStyles.Integer, CultureInfo.InvariantCulture, out int level)) return "h" + Math.Max(1, Math.Min(6, level));
        return "p";
    }

    private static void AppendHeading(StringBuilder html, int level, string value, string? id = null) {
        string tag = "h" + Math.Max(1, Math.Min(6, level)).ToString(CultureInfo.InvariantCulture);
        html.Append('<').Append(tag);
        if (id != null) html.Append(" id=\"").Append(Attribute(id)).Append('"');
        html.Append('>').Append(Text(value)).Append("</").Append(tag).Append('>');
    }

    private static string SafeLink(string? value) => HtmlUrlPolicyEvaluator.ResolveUrl(EncodeUrl(value), null, CreateLinkPolicy());

    private static HtmlUrlPolicy CreateLinkPolicy() {
        HtmlUrlPolicy policy = HtmlUrlPolicy.CreateHyperlinkProfile();
        policy.AllowedUrlSchemes.Add(OneNoteHtmlExportOptions.OneNoteLinkScheme);
        return policy;
    }
    internal static string ResolveResourceUri(string? value) =>
        HtmlUrlPolicyEvaluator.ResolveUrl(EncodeUrl(value), null, HtmlUrlPolicy.CreateOfficeIMOProfile());
    private static string Name(string? value, string fallback) => OneNoteTextProjection.Normalize(string.IsNullOrWhiteSpace(value) ? fallback : value);
    private static string Text(string? value) => WebUtility.HtmlEncode(OneNoteTextProjection.Normalize(value));
    private static string Attribute(string? value) => WebUtility.HtmlEncode(value ?? string.Empty);
    private static string CssString(string value) => value.Replace("\\", "\\\\").Replace("\"", "\\\"").Replace("\r", " ").Replace("\n", " ");
    private static string Color(uint argb) {
        string rgb = (argb & 0x00FFFFFFU).ToString("X6", CultureInfo.InvariantCulture);
        byte alpha = (byte)(argb >> 24);
        return alpha == 255
            ? "#" + rgb
            : "#" + rgb + alpha.ToString("X2", CultureInfo.InvariantCulture);
    }

    private static string EncodeUrl(string? value) {
        if (string.IsNullOrEmpty(value)) return string.Empty;
        var encoded = new StringBuilder(value!.Length);
        foreach (char character in value) {
            if (character <= 0x20 || character == '\'' || character == '"' || character == '<' || character == '>'
                || character == '\\' || character == '[' || character == ']' || character == '^' || character == '`'
                || character == '{' || character == '|' || character == '}') {
                foreach (byte item in Encoding.UTF8.GetBytes(character.ToString())) encoded.Append('%').Append(item.ToString("X2", CultureInfo.InvariantCulture));
            } else {
                encoded.Append(character);
            }
        }
        return encoded.ToString();
    }

    private sealed class GeneratedHtmlBlock : IMarkdownBlock {
        private readonly string _html;
        internal GeneratedHtmlBlock(string html) => _html = html;
        public string RenderMarkdown() => _html;
        public string RenderHtml() => _html;
    }

    private sealed class HierarchyItem {
        internal HierarchyItem(OneNoteSection section, int sequence) { Section = section; Order = section.TableOfContentsOrder; Sequence = sequence; }
        internal HierarchyItem(OneNoteSectionGroup group, int sequence) { Group = group; Order = group.TableOfContentsOrder; Sequence = sequence; }
        internal OneNoteSection? Section { get; }
        internal OneNoteSectionGroup? Group { get; }
        internal uint? Order { get; }
        internal int Sequence { get; }
    }
}

namespace OfficeIMO.OneNote.Markdown;

/// <summary>Shared text and Markdown projection over the typed offline OneNote model.</summary>
public static class OneNoteMarkdownProjection {
    /// <summary>Projects one semantic element and its descendants to plain text.</summary>
    public static string ToText(OneNoteElement element) {
        ArgumentNullException.ThrowIfNull(element);
        OneNoteMarkdownModelValidator.ValidateElement(element, new OneNoteMarkdownExportOptions());
        var builder = new StringBuilder();
        AppendText(builder, element);
        return builder.ToString().Trim();
    }

    /// <summary>Projects one table cell to plain text.</summary>
    public static string ToText(OneNoteTableCell cell) {
        ArgumentNullException.ThrowIfNull(cell);
        OneNoteMarkdownModelValidator.ValidateCell(cell, new OneNoteMarkdownExportOptions());
        var builder = new StringBuilder();
        foreach (OneNoteElement element in cell.Content) AppendText(builder, element);
        return builder.ToString().Trim();
    }

    /// <summary>Projects one semantic element and its descendants to Markdown.</summary>
    public static string ToMarkdown(
        OneNoteElement element,
        Func<OneNoteBinaryElement, string?>? assetUriResolver = null) {
        ArgumentNullException.ThrowIfNull(element);
        OneNoteMarkdownExportOptions operation = new OneNoteMarkdownExportOptions { AssetUriResolver = assetUriResolver };
        OneNoteMarkdownModelValidator.ValidateElement(element, operation);
        using ProjectionScope scope = new ProjectionScope(operation);
        var builder = new StringBuilder();
        AppendMarkdown(builder, element, operation.AssetUriResolver);
        return builder.ToString().TrimEnd();
    }

    /// <summary>Projects one page to plain text.</summary>
    public static string ToText(OneNotePage page) {
        ArgumentNullException.ThrowIfNull(page);
        OneNoteMarkdownModelValidator.ValidatePageContent(page, new OneNoteMarkdownExportOptions());
        var builder = new StringBuilder();
        builder.AppendLine(PageTitle(page));
        foreach (OneNoteElement element in OneNoteInkGroups.Group(PageRoots(page))) AppendText(builder, element);
        return builder.ToString().Trim();
    }

    /// <summary>Projects one page to Markdown.</summary>
    public static string ToMarkdown(
        OneNotePage page,
        int headingLevel = 1,
        Func<OneNoteBinaryElement, string?>? assetUriResolver = null) {
        ArgumentNullException.ThrowIfNull(page);
        OneNoteMarkdownExportOptions operation = OneNoteMarkdownExportOptions.CreateEffective(new OneNoteMarkdownExportOptions {
            HeadingLevel = headingLevel,
            AssetUriResolver = assetUriResolver
        });
        OneNoteMarkdownModelValidator.ValidatePageContent(page, operation);
        using ProjectionScope scope = new ProjectionScope(operation);
        var builder = new StringBuilder();
        AppendPage(builder, page, operation.HeadingLevel, null, operation.AssetUriResolver);
        return builder.ToString().TrimEnd();
    }

    /// <summary>Projects a section, optionally including conflict and historical pages.</summary>
    /// <remarks><see cref="OfficeOutputOptions.LossPolicy"/> and <see cref="OfficeOutputOptions.MaxOutputBytes"/> apply to the text as they do to a save.</remarks>
    public static string ToMarkdown(OneNoteSection section, OneNoteMarkdownExportOptions? options = null) =>
        OneNoteMarkdownConverterExtensions.ConvertToMarkdownText(section, options);

    internal static string Project(OneNoteSection section, OneNoteMarkdownExportOptions options) {
        OneNoteMarkdownExportOptions operation = WithEmbedding(OneNoteMarkdownExportOptions.CreateEffective(options));
        OneNoteMarkdownModelValidator.ValidateSection(section, operation);
        if (operation.LinkPagesWithinExport) operation.LinkTargets = CreateLinkTargets(new OneNoteLinkTargets(new[] { section },
            operation.IncludeConflictPages, operation.IncludeVersionHistory, RelationshipDepth(operation)));
        using ProjectionScope scope = new ProjectionScope(operation);
        var builder = new StringBuilder();
        AppendAnchor(builder, section, operation);
        AppendHeading(builder, operation.HeadingLevel, string.IsNullOrWhiteSpace(section.Name) ? "OneNote section" : section.Name);
        foreach (OneNotePage page in section.Pages) {
            AppendPageWithRelated(builder, page, Math.Min(6, operation.HeadingLevel + 1), operation);
        }
        return builder.ToString().TrimEnd();
    }

    /// <summary>Projects a notebook and its section-group hierarchy.</summary>
    /// <remarks><see cref="OfficeOutputOptions.LossPolicy"/> and <see cref="OfficeOutputOptions.MaxOutputBytes"/> apply to the text as they do to a save.</remarks>
    public static string ToMarkdown(OneNoteNotebook notebook, OneNoteMarkdownExportOptions? options = null) =>
        OneNoteMarkdownConverterExtensions.ConvertToMarkdownText(notebook, options);

    internal static string Project(OneNoteNotebook notebook, OneNoteMarkdownExportOptions options) {
        OneNoteMarkdownExportOptions operation = WithEmbedding(OneNoteMarkdownExportOptions.CreateEffective(options));
        OneNoteMarkdownModelValidator.ValidateNotebook(notebook, operation);
        if (operation.LinkPagesWithinExport) operation.LinkTargets = CreateLinkTargets(OneNoteLinkTargets.ForNotebook(notebook, operation.MaxSectionGroupDepth,
            operation.IncludeConflictPages, operation.IncludeVersionHistory, RelationshipDepth(operation)));
        using ProjectionScope scope = new ProjectionScope(operation);
        var builder = new StringBuilder();
        AppendHeading(builder, operation.HeadingLevel, string.IsNullOrWhiteSpace(notebook.Name) ? "OneNote notebook" : notebook.Name);
        AppendHierarchy(builder, notebook.Sections, notebook.SectionGroups, Math.Min(6, operation.HeadingLevel + 1), operation);
        return builder.ToString().TrimEnd();
    }

    private static OneNoteLinkTargets CreateLinkTargets(OneNoteLinkTargets targets) => targets.ResolveAll(targets.Hyperlinks().ToList());

    // The Markdown projection writes related pages down to MaxPageRelationshipDepth itself; link targets count depth from 0.
    private static int RelationshipDepth(OneNoteMarkdownExportOptions options) =>
        options.MaxPageRelationshipDepth == int.MaxValue ? int.MaxValue : options.MaxPageRelationshipDepth + 1;

    private static void AppendAnchor(StringBuilder builder, object target, OneNoteMarkdownExportOptions options) {
        string? anchor = options.LinkTargets?.AnchorFor(target);
        if (anchor != null) builder.Append("<a id=\"").Append(anchor).AppendLine("\"></a>").AppendLine();
    }

    /// <summary>Writes a hyperlink destination, pointing links to pages and sections in this export at their anchors.</summary>
    private static string LinkDestination(string href) =>
        t_linkRewrites != null && t_linkRewrites.TryGetValue(href, out string? anchor) ? anchor : EscapeDestination(href);

    private static OneNoteMarkdownExportOptions WithEmbedding(OneNoteMarkdownExportOptions operation) {
        operation.AssetUriResolver = OneNoteEmbeddedAssets.Compose(operation.AssetUriResolver, operation.EmbedsImages);
        operation.ImageExportMode = OfficeImageExportMode.Placeholder;
        return operation;
    }

    private static void AppendGroup(StringBuilder builder, OneNoteSectionGroup group, int headingLevel, OneNoteMarkdownExportOptions options) {
        AppendHeading(builder, headingLevel, string.IsNullOrWhiteSpace(group.Name) ? "Section group" : group.Name);
        AppendHierarchy(builder, group.Sections, group.SectionGroups, Math.Min(6, headingLevel + 1), options);
    }

    private static void AppendHierarchy(
        StringBuilder builder,
        IList<OneNoteSection> sections,
        IList<OneNoteSectionGroup> groups,
        int headingLevel,
        OneNoteMarkdownExportOptions options) {
        foreach (OneNoteNotebookHierarchyItem item in OneNoteNotebookHierarchy.Order(sections, groups)) {
            if (item.Section != null) {
                AppendSection(builder, item.Section, headingLevel, options);
            } else {
                AppendGroup(builder, item.Group!, headingLevel, options);
            }
        }
    }

    private static void AppendSection(StringBuilder builder, OneNoteSection section, int headingLevel, OneNoteMarkdownExportOptions options) {
        AppendAnchor(builder, section, options);
        AppendHeading(builder, headingLevel, string.IsNullOrWhiteSpace(section.Name) ? "OneNote section" : section.Name);
        foreach (OneNotePage page in section.Pages) AppendPageWithRelated(builder, page, Math.Min(6, headingLevel + 1), options);
    }

    private static void AppendPageWithRelated(StringBuilder builder, OneNotePage page, int headingLevel, OneNoteMarkdownExportOptions options) {
        AppendPageWithRelated(builder, page, headingLevel, null, options);
    }

    private static void AppendPageWithRelated(
        StringBuilder builder,
        OneNotePage page,
        int headingLevel,
        string? prefix,
        OneNoteMarkdownExportOptions options) {
        AppendAnchor(builder, page, options);
        AppendPage(builder, page, headingLevel, prefix, options.AssetUriResolver);
        int relatedHeadingLevel = Math.Min(6, headingLevel + 1);
        if (options.IncludeConflictPages) {
            foreach (OneNotePage conflict in page.ConflictPages) {
                AppendPageWithRelated(builder, conflict, relatedHeadingLevel, "Conflict", options);
            }
        }
        if (options.IncludeVersionHistory) {
            foreach (OneNotePage version in page.VersionHistory) {
                AppendPageWithRelated(builder, version, relatedHeadingLevel, "Version", options);
            }
        }
    }

    private static void AppendPage(
        StringBuilder builder,
        OneNotePage page,
        int headingLevel,
        string? prefix,
        Func<OneNoteBinaryElement, string?>? assetUriResolver) {
        string title = PageTitle(page);
        AppendHeading(builder, headingLevel, string.IsNullOrEmpty(prefix) ? title : prefix + ": " + title);
        foreach (OneNoteElement element in OneNoteInkGroups.Group(PageRoots(page))) AppendMarkdown(builder, element, assetUriResolver);
    }

    private static void AppendHeading(StringBuilder builder, int level, string title) {
        builder.Append(new string('#', Math.Max(1, Math.Min(6, level))));
        builder.Append(' ');
        builder.AppendLine(Escape(title));
        builder.AppendLine();
    }

    private static void AppendText(StringBuilder builder, OneNoteElement element) {
        if (element is OneNoteParagraph paragraph) {
            string text = OneNoteTextProjection.Normalize(string.Concat(OneNoteFieldCodes.ResolveRuns(paragraph.Runs).Select(run => run.Text)));
            if (!string.IsNullOrWhiteSpace(text) || paragraph.Tags.Count > 0) {
                if (paragraph.List != null) builder.Append(paragraph.List.Ordered ? "1. " : "- ");
                builder.Append(TextTagPrefix(paragraph));
                builder.AppendLine(text);
            }
            foreach (OneNoteElement child in OneNoteInkGroups.Group(paragraph.Children)) AppendText(builder, child);
        } else if (element is OneNoteOutline outline) {
            foreach (OneNoteElement child in OneNoteInkGroups.Group(outline.Children)) AppendText(builder, child);
        } else if (element is OneNoteTable table) {
            foreach (OneNoteTableRow row in table.Rows) builder.AppendLine(string.Join(" | ", row.Cells.Select(CellText)));
        } else if (element is OneNoteImage image) {
            builder.AppendLine("[Image: " + OneNoteTextProjection.Normalize(image.AltText ?? image.FileName ?? "image") + "]");
        } else if (element is OneNoteEmbeddedFile file) {
            builder.AppendLine("[Embedded file: " + OneNoteTextProjection.Normalize(file.FileName ?? "attachment") + "]");
        } else if (element is OneNoteMath math && !string.IsNullOrWhiteSpace(math.Text)) {
            builder.AppendLine(OneNoteTextProjection.Normalize(math.Text));
        } else if (element is OneNoteMedia media) {
            builder.AppendLine("[Media: " + OneNoteTextProjection.Normalize(media.FileName ?? "recording") + "]");
        } else if (element is OneNoteInk ink) {
            builder.AppendLine("[" + InkLabel(ink) + "]");
        }
    }

    private static void AppendMarkdown(
        StringBuilder builder,
        OneNoteElement element,
        Func<OneNoteBinaryElement, string?>? assetUriResolver) {
        if (element is OneNoteParagraph paragraph) {
            string content = string.Concat(OneNoteFieldCodes.ResolveRuns(paragraph.Runs).Select(FormatRun));
            if (!string.IsNullOrWhiteSpace(content) || paragraph.Tags.Count > 0) {
                OneNoteTag? task = TaskTag(paragraph);
                if (paragraph.List != null) {
                    int level = Math.Min(OneNoteListInfo.MaxLevel, Math.Max(0, paragraph.List.Level));
                    builder.Append(new string(' ', level * 2));
                    builder.Append(paragraph.List.Ordered ? "1. " : "- ");
                } else if (task != null) {
                    builder.Append("- ");
                }
                if (task != null) builder.Append(task.IsCompleted ? "[x] " : "[ ] ");
                builder.AppendLine(MarkdownTagPrefix(paragraph, task) + HighlightTagged(paragraph, content));
                builder.AppendLine();
            }
            foreach (OneNoteElement child in OneNoteInkGroups.Group(paragraph.Children)) AppendMarkdown(builder, child, assetUriResolver);
        } else if (element is OneNoteOutline outline) {
            foreach (OneNoteElement child in OneNoteInkGroups.Group(outline.Children)) AppendMarkdown(builder, child, assetUriResolver);
        } else if (element is OneNoteTable table) {
            AppendTable(builder, table, assetUriResolver);
        } else if (element is OneNoteImage image) {
            string label = Escape(image.AltText ?? image.FileName ?? "image");
            string? uri = ResolveAssetUri(image, assetUriResolver);
            string value = uri == null ? "[Image: " + label + "]" : "![" + label + "](" + EscapeDestination(uri) + ")";
            if (!string.IsNullOrWhiteSpace(image.Hyperlink)) value = "[" + value + "](" + LinkDestination(image.Hyperlink!) + ")";
            builder.AppendLine(value);
            builder.AppendLine();
        } else if (element is OneNoteEmbeddedFile file) {
            AppendBinaryLink(builder, file, file.FileName ?? "attachment", assetUriResolver);
        } else if (element is OneNoteMath math) {
            string value = OneNoteTextProjection.Normalize(math.Latex ?? math.Text ?? math.MathMl);
            string fence = CreateCodeFence(value);
            builder.Append(fence).AppendLine("math");
            builder.AppendLine(value);
            builder.AppendLine(fence);
            builder.AppendLine();
        } else if (element is OneNoteMedia media) {
            AppendBinaryLink(builder, media, media.FileName ?? "recording", assetUriResolver);
        } else if (element is OneNoteInk ink) {
            string label = Escape(InkLabel(ink));
            string? uri = ResolveAssetUri(ink, assetUriResolver);
            builder.AppendLine(uri == null ? "[" + label + "]" : "![" + label + "](" + EscapeDestination(uri) + ")");
            builder.AppendLine();
        }
    }

    private static void AppendBinaryLink(
        StringBuilder builder,
        OneNoteBinaryElement element,
        string label,
        Func<OneNoteBinaryElement, string?>? assetUriResolver) {
        string? uri = ResolveAssetUri(element, assetUriResolver);
        builder.Append('[');
        builder.Append(Escape(label));
        if (uri == null) builder.AppendLine("]");
        else builder.AppendLine("](" + EscapeDestination(uri) + ")");
        builder.AppendLine();
    }

    private static void AppendTable(
        StringBuilder builder,
        OneNoteTable table,
        Func<OneNoteBinaryElement, string?>? assetUriResolver) {
        int columns = table.Rows.Count == 0 ? table.ColumnWidths.Count : table.Rows.Max(row => row.Cells.Count);
        if (columns == 0) return;
        builder.Append('|');
        for (int column = 0; column < columns; column++) builder.Append(" Column " + (column + 1) + " |");
        builder.AppendLine();
        builder.Append('|');
        for (int column = 0; column < columns; column++) builder.Append(" --- |");
        builder.AppendLine();
        foreach (OneNoteTableRow row in table.Rows) {
            builder.Append('|');
            for (int column = 0; column < columns; column++) {
                string value = column < row.Cells.Count ? CellMarkdown(row.Cells[column], assetUriResolver) : string.Empty;
                builder.Append(' ');
                builder.Append(value.Replace("\r", " ").Replace("\n", "<br>"));
                builder.Append(" |");
            }
            builder.AppendLine();
        }
        builder.AppendLine();
    }

    private static string CellMarkdown(OneNoteTableCell cell, Func<OneNoteBinaryElement, string?>? resolver) {
        var parts = new List<string>();
        foreach (OneNoteElement element in OneNoteInkGroups.Group(cell.Content)) {
            string value = InlineMarkdown(element, resolver);
            if (!string.IsNullOrWhiteSpace(value)) parts.Add(value);
        }
        return string.Join("<br>", parts);
    }

    private static string InlineMarkdown(OneNoteElement element, Func<OneNoteBinaryElement, string?>? resolver) {
        if (element is OneNoteParagraph paragraph) {
            var parts = new List<string>();
            string text = string.Concat(OneNoteFieldCodes.ResolveRuns(paragraph.Runs).Select(FormatRun));
            if (!string.IsNullOrWhiteSpace(text) || paragraph.Tags.Count > 0) parts.Add(MarkdownTagPrefix(paragraph, null) + HighlightTagged(paragraph, text));
            foreach (OneNoteElement child in OneNoteInkGroups.Group(paragraph.Children)) {
                string nested = InlineMarkdown(child, resolver);
                if (!string.IsNullOrWhiteSpace(nested)) parts.Add(nested);
            }
            return string.Join("<br>", parts);
        }
        if (element is OneNoteOutline outline) return string.Join("<br>", OneNoteInkGroups.Group(outline.Children).Select(child => InlineMarkdown(child, resolver)).Where(value => !string.IsNullOrWhiteSpace(value)));
        if (element is OneNoteTable table) return string.Join("; ", table.Rows.SelectMany(row => row.Cells).Select(cell => CellMarkdown(cell, resolver)));
        if (element is OneNoteImage image) {
            string label = Escape(image.AltText ?? image.FileName ?? "image");
            string? uri = ResolveAssetUri(image, resolver);
            string value = uri == null ? "[Image: " + label + "]" : "![" + label + "](" + EscapeDestination(uri) + ")";
            return string.IsNullOrWhiteSpace(image.Hyperlink) ? value : "[" + value + "](" + LinkDestination(image.Hyperlink!) + ")";
        }
        if (element is OneNoteInk ink) {
            string label = Escape(InkLabel(ink));
            string? uri = ResolveAssetUri(ink, resolver);
            return uri == null ? "[" + label + "]" : "![" + label + "](" + EscapeDestination(uri) + ")";
        }
        if (element is OneNoteBinaryElement binary) {
            string label = Escape(binary.FileName ?? "attachment");
            string? uri = ResolveAssetUri(binary, resolver);
            return uri == null ? "[" + label + "]" : "[" + label + "](" + EscapeDestination(uri) + ")";
        }
        if (element is OneNoteMath math) return Escape(math.Latex ?? math.Text ?? math.MathMl ?? string.Empty);
        return string.Empty;
    }

    private static string CellText(OneNoteTableCell cell) {
        var builder = new StringBuilder();
        foreach (OneNoteElement element in OneNoteInkGroups.Group(cell.Content)) AppendText(builder, element);
        return builder.ToString().Trim();
    }

    private static string FormatRun(OneNoteTextRun run) {
        string value = Escape(run.Text);
        if (run.Style.Bold == true) value = "**" + value + "**";
        if (run.Style.Italic == true) value = "*" + value + "*";
        if (run.Style.Strikethrough == true) value = "~~" + value + "~~";
        if (run.Style.IsMath == true) value = "$" + value + "$";
        if (!string.IsNullOrWhiteSpace(run.Hyperlink)) value = "[" + value + "](" + LinkDestination(run.Hyperlink!) + ")";
        return value;
    }

    private static OneNoteTag? TaskTag(OneNoteParagraph paragraph) =>
        paragraph.Tags.FirstOrDefault(static tag => tag.IsCheckable || tag.IsTask);

    // A checkable tag that is not rendered as GFM task syntax keeps its ballot-box symbol.
    // The projection runs synchronously on one thread, so the marker style is carried in a thread-local scope rather than
    // through every helper that formats a paragraph.
    [ThreadStatic] private static ISet<string>? t_textMarkerSymbols;
    [ThreadStatic] private static ISet<string>? t_writtenSymbols;
    [ThreadStatic] private static IReadOnlyDictionary<string, string>? t_linkRewrites;

    /// <summary>Makes the operation's tag markers and link anchors available to the static formatting helpers.</summary>
    private readonly struct ProjectionScope : IDisposable {
        private readonly ISet<string>? _previousMarkers;
        private readonly ISet<string>? _previousWritten;
        private readonly IReadOnlyDictionary<string, string>? _previousLinks;
        internal ProjectionScope(OneNoteMarkdownExportOptions operation) {
            _previousMarkers = t_textMarkerSymbols;
            _previousWritten = t_writtenSymbols;
            _previousLinks = t_linkRewrites;
            t_textMarkerSymbols = operation.TextMarkerTagSymbols;
            t_writtenSymbols = operation.WrittenTagSymbols;
            t_linkRewrites = operation.LinkTargets?.Rewrites;
        }
        public void Dispose() {
            t_textMarkerSymbols = _previousMarkers;
            t_writtenSymbols = _previousWritten;
            t_linkRewrites = _previousLinks;
        }
    }

    private static string MarkdownTagPrefix(OneNoteParagraph paragraph, OneNoteTag? taskSyntax) {
        if (paragraph.Tags.Count == 0) return string.Empty;
        var prefix = new StringBuilder();
        foreach (OneNoteTag tag in paragraph.Tags) {
            if (ReferenceEquals(tag, taskSyntax)) continue;
            string? marker = tag.Symbol;
            if (marker != null && t_textMarkerSymbols?.Contains(marker) == true) {
                if (tag.IsCheckable || tag.IsTask) prefix.Append(tag.IsCompleted ? "\\[x\\] " : "\\[ \\] ");
                else prefix.Append("\\[").Append(Escape(tag.Name)).Append("\\] ");
                continue;
            }
            if (marker == null) {
                if (tag.HighlightColorArgb.HasValue || tag.TextColorArgb.HasValue) continue;
                marker = "\\[" + Escape(tag.Name) + "\\]";
            } else {
                t_writtenSymbols?.Add(marker);
            }
            prefix.Append(marker).Append(' ');
        }
        return prefix.ToString();
    }

    private static string HighlightTagged(OneNoteParagraph paragraph, string content) {
        if (string.IsNullOrWhiteSpace(content)) return content;
        foreach (OneNoteTag tag in paragraph.Tags) {
            if (tag.HighlightColorArgb.HasValue || tag.TextColorArgb.HasValue) return "<mark>" + content + "</mark>";
        }
        return content;
    }

    private static string TextTagPrefix(OneNoteParagraph paragraph) {
        if (paragraph.Tags.Count == 0) return string.Empty;
        var prefix = new StringBuilder();
        foreach (OneNoteTag tag in paragraph.Tags) {
            if (tag.IsCheckable || tag.IsTask) prefix.Append(tag.IsCompleted ? "[x] " : "[ ] ");
            else prefix.Append(tag.Symbol ?? "[" + OneNoteTextProjection.Normalize(tag.Name) + "]").Append(' ');
        }
        return prefix.ToString();
    }

    // Ink carries decoded strokes rather than a payload, so a resolver can still place a rendering of it (see OneNoteInk.ToSvg).
    private static string? ResolveAssetUri(OneNoteBinaryElement element, Func<OneNoteBinaryElement, string?>? resolver) =>
        resolver == null || (element.Payload == null && element is not OneNoteInk) ? null : resolver(element);

    internal static string InkLabel(OneNoteInk ink) {
        string recognized = string.Join(" ", ink.Strokes
            .Select(stroke => stroke.RecognizedText)
            .Where(text => !string.IsNullOrWhiteSpace(text))
            .Distinct(StringComparer.Ordinal));
        return string.IsNullOrWhiteSpace(recognized) ? "Ink" : "Ink: " + OneNoteTextProjection.Normalize(recognized);
    }

    private static IEnumerable<OneNoteElement> PageRoots(OneNotePage page) => page.Outlines.Cast<OneNoteElement>().Concat(page.DirectContent);
    private static string PageTitle(OneNotePage page) => string.IsNullOrWhiteSpace(page.Title) ? "Untitled page" : OneNoteTextProjection.Normalize(page.Title);
    private static string Escape(string? value) => OneNoteTextProjection.Normalize(value)
        .Replace("\\", "\\\\")
        .Replace("`", "\\`")
        .Replace("~", "\\~")
        .Replace("*", "\\*")
        .Replace("_", "\\_")
        .Replace("[", "\\[")
        .Replace("]", "\\]")
        .Replace("|", "\\|")
        .Replace("<", "&lt;")
        .Replace(">", "&gt;")
        .Replace("\r\n", "<br>")
        .Replace("\r", "<br>")
        .Replace("\n", "<br>");
    private static string EscapeDestination(string value) {
        value = OneNoteTextProjection.Normalize(value);
        var builder = new StringBuilder(value.Length);
        foreach (char character in value) {
            if (MustEncodeDestinationCharacter(character)) {
                foreach (byte item in Encoding.UTF8.GetBytes(character.ToString())) {
                    builder.Append('%').Append(item.ToString("X2"));
                }
            } else {
                builder.Append(character);
            }
        }
        return builder.ToString();
    }

    private static bool MustEncodeDestinationCharacter(char character) =>
        char.IsControl(character) ||
        char.IsWhiteSpace(character) ||
        character == '(' ||
        character == ')' ||
        character == '<' ||
        character == '>' ||
        character == '"' ||
        character == '\'' ||
        character == '\\' ||
        character == '|';

    private static string CreateCodeFence(string value) {
        int backtickRun = LongestRun(value, '`');
        int tildeRun = LongestRun(value, '~');
        char delimiter = backtickRun <= tildeRun ? '`' : '~';
        int longestRun = delimiter == '`' ? backtickRun : tildeRun;
        return new string(delimiter, Math.Max(3, longestRun + 1));
    }

    private static int LongestRun(string value, char delimiter) {
        int longest = 0;
        int current = 0;
        foreach (char character in value) {
            if (character == delimiter) {
                current++;
                if (current > longest) longest = current;
            } else {
                current = 0;
            }
        }
        return longest;
    }
}

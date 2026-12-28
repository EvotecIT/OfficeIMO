namespace OfficeIMO.AsciiDoc.Markdown;

/// <summary>Canonical, loss-aware Markdown-to-AsciiDoc conversion.</summary>
internal static class MarkdownToAsciiDocConverter {
    /// <summary>Converts the OfficeIMO Markdown semantic model to dependency-free AsciiDoc.</summary>
    internal static MarkdownToAsciiDocResult Convert(
        MarkdownDocument document,
        MarkdownAsciiDocExportOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        cancellationToken.ThrowIfCancellationRequested();
        options = MarkdownAsciiDocExportOptions.CreateEffective(options);

        var diagnostics = new List<MarkdownAsciiDocConversionDiagnostic>();
        var blocks = new List<string>();
        if (document.DocumentHeader != null) {
            string attributes = ConvertFrontMatter(document.DocumentHeader, options, diagnostics);
            if (attributes.Length > 0) blocks.Add(attributes);
        }

        bool documentTitleWritten = false;
        for (int index = 0; index < document.Blocks.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            IMarkdownBlock block = document.Blocks[index];
            string converted = ConvertBlock(block, options, diagnostics, ref documentTitleWritten);
            if (converted.Length > 0) blocks.Add(converted);
        }

        string source = string.Join(options.LineBreak + options.LineBreak, blocks);
        if (source.Length > 0) source += options.LineBreak;
        cancellationToken.ThrowIfCancellationRequested();
        AsciiDocDocument parsed = AsciiDocDocument.Parse(source);
        return new MarkdownToAsciiDocResult(source, parsed, diagnostics);
    }

    private static string ConvertBlock(
        IMarkdownBlock block,
        MarkdownAsciiDocExportOptions options,
        List<MarkdownAsciiDocConversionDiagnostic> diagnostics,
        ref bool documentTitleWritten) {
        switch (block) {
            case HeadingBlock heading:
                bool documentTitle = options.FirstLevelOneHeadingIsDocumentTitle && !documentTitleWritten && heading.Level == 1;
                if (documentTitle) documentTitleWritten = true;
                string headingMetadata = ConvertMetadata(heading, null, options.LineBreak);
                int markerLength = documentTitle ? 1 : Math.Min(6, Math.Max(2, heading.Level));
                return headingMetadata + new string('=', markerLength) + " " +
                    MarkdownInlineToAsciiDocConverter.Convert(heading.Inlines, diagnostics, heading);
            case ParagraphBlock paragraph:
                return ConvertMetadata(paragraph, null, options.LineBreak) +
                    AsciiDocLiteralText.EscapeBlockStarts(MarkdownInlineToAsciiDocConverter.Convert(paragraph.Inlines, diagnostics, paragraph));
            case UnorderedListBlock unordered:
                return ConvertList(unordered.Items, false, unordered, options, diagnostics, ref documentTitleWritten);
            case OrderedListBlock ordered:
                return ConvertList(ordered.Items, true, ordered, options, diagnostics, ref documentTitleWritten);
            case DefinitionListBlock definitions:
                return ConvertDefinitionList(definitions, options, diagnostics, ref documentTitleWritten);
            case CodeBlock code:
                return ConvertCode(code, options, diagnostics);
            case SemanticFencedBlock semantic when string.Equals(semantic.SemanticKind, MarkdownSemanticKinds.Math, StringComparison.OrdinalIgnoreCase):
                string math = Normalize(semantic.Content, options.LineBreak);
                string mathDelimiter = ChooseDelimiter(math, '+');
                return ConvertMetadata(semantic, semantic.Caption, options.LineBreak) +
                    "[stem]" + options.LineBreak + mathDelimiter + options.LineBreak +
                    math + EnsureEnding(math, options.LineBreak) + mathDelimiter;
            case TableBlock table:
                return ConvertTable(table, options, diagnostics, ref documentTitleWritten);
            case CalloutBlock callout:
                return ConvertCallout(callout, options, diagnostics, ref documentTitleWritten);
            case QuoteBlock quote:
                return ConvertQuote(quote, options, diagnostics, ref documentTitleWritten);
            case ImageBlock image:
                return ConvertImage(image, options);
            default:
                return ConvertUnsupported(block, options, diagnostics);
        }
    }

    private static string ConvertList(
        IReadOnlyList<ListItem> items,
        bool ordered,
        MarkdownObject owner,
        MarkdownAsciiDocExportOptions options,
        List<MarkdownAsciiDocConversionDiagnostic> diagnostics,
        ref bool documentTitleWritten) {
        var output = new System.Text.StringBuilder();
        output.Append(ConvertMetadata(owner, null, options.LineBreak));
        for (int index = 0; index < items.Count; index++) {
            ListItem item = items[index];
            if (index > 0) output.Append(options.LineBreak);
            string marker = new string(ordered ? '.' : '*', Math.Max(1, item.Level + 1));
            output.Append(marker).Append(' ');
            if (item.IsTask) output.Append(item.Checked ? "[x] " : "[ ] ");
            output.Append(MarkdownInlineToAsciiDocConverter.Convert(item.Content, diagnostics, item));
            for (int childIndex = 0; childIndex < item.NestedBlocks.Count; childIndex++) {
                output.Append(options.LineBreak).Append('+').Append(options.LineBreak);
                output.Append(ConvertBlock(item.NestedBlocks[childIndex], options, diagnostics, ref documentTitleWritten));
            }
        }
        return output.ToString();
    }

    private static string ConvertDefinitionList(
        DefinitionListBlock source,
        MarkdownAsciiDocExportOptions options,
        List<MarkdownAsciiDocConversionDiagnostic> diagnostics,
        ref bool documentTitleWritten) {
        var output = new System.Text.StringBuilder();
        output.Append(ConvertMetadata(source, null, options.LineBreak));
        for (int index = 0; index < source.Entries.Count; index++) {
            DefinitionListEntry entry = source.Entries[index];
            if (index > 0) output.Append(options.LineBreak);
            output.Append(MarkdownInlineToAsciiDocConverter.Convert(entry.Term, diagnostics, entry)).Append("::");
            if (entry.DefinitionBlocks.Count == 1 && entry.DefinitionBlocks[0] is ParagraphBlock paragraph) {
                output.Append(' ').Append(MarkdownInlineToAsciiDocConverter.Convert(paragraph.Inlines, diagnostics, paragraph));
            } else {
                for (int blockIndex = 0; blockIndex < entry.DefinitionBlocks.Count; blockIndex++) {
                    output.Append(options.LineBreak).Append('+').Append(options.LineBreak);
                    output.Append(ConvertBlock(entry.DefinitionBlocks[blockIndex], options, diagnostics, ref documentTitleWritten));
                }
            }
        }
        return output.ToString();
    }

    private static string ConvertCode(
        CodeBlock source,
        MarkdownAsciiDocExportOptions options,
        List<MarkdownAsciiDocConversionDiagnostic> diagnostics) {
        string metadata = ConvertMetadata(source, source.Caption, options.LineBreak);
        var attributes = new List<string> { "source" };
        if (!string.IsNullOrWhiteSpace(source.Language)) attributes.Add(EscapeAttribute(source.Language));
        string content = Normalize(source.Content, options.LineBreak);
        string delimiter = ChooseDelimiter(content, '-');
        return metadata + "[" + string.Join(",", attributes) + "]" + options.LineBreak +
            delimiter + options.LineBreak + content + EnsureEnding(content, options.LineBreak) + delimiter;
    }

    private static string ConvertTable(
        TableBlock source,
        MarkdownAsciiDocExportOptions options,
        List<MarkdownAsciiDocConversionDiagnostic> diagnostics,
        ref bool documentTitleWritten) {
        TableRow[] rows = source.EnumerateRows().ToArray();
        IReadOnlyList<IReadOnlyList<TableBlock.PlacedCell>>? placedRows = source.PlaceMergedCells()?.ToArray();
        int columns = placedRows != null ? placedRows[0].Sum(static cell => cell.ColumnSpan)
            : rows.Length == 0
            ? 1
            : Math.Max(1, rows.Max(static row => row.Cells.Sum(static cell => Math.Max(1, cell.ColumnSpan))));
        bool header = rows.Length > 0 && rows[0].IsHeader;
        var attributes = new List<string> { "cols=" + columns + "*" };
        if (header) attributes.Add("%header");
        var output = new System.Text.StringBuilder();
        output.Append(ConvertMetadata(source, null, options.LineBreak));
        output.Append('[').Append(string.Join(",", attributes)).Append(']').Append(options.LineBreak);
        output.Append("|===").Append(options.LineBreak);
        for (int rowIndex = 0; rowIndex < rows.Length; rowIndex++) {
            if (placedRows != null) {
                foreach (TableBlock.PlacedCell placed in placedRows[rowIndex]) {
                    AppendTableCell(output, placed.Cell ?? new TableCell(), placed.ColumnSpan, placed.RowSpan, options, diagnostics, ref documentTitleWritten);
                }
            } else {
                foreach (TableCell cell in rows[rowIndex].Cells) {
                    AppendTableCell(output, cell, cell.ColumnSpan, cell.RowSpan, options, diagnostics, ref documentTitleWritten);
                }
            }
            if (rowIndex + 1 < rows.Length) output.Append(options.LineBreak);
        }
        output.Append("|===");
        return output.ToString();
    }

    private static void AppendTableCell(
        System.Text.StringBuilder output,
        TableCell cell,
        int columnSpan,
        int rowSpan,
        MarkdownAsciiDocExportOptions options,
        List<MarkdownAsciiDocConversionDiagnostic> diagnostics,
        ref bool documentTitleWritten) {
        string content = ConvertTableCell(cell, options, diagnostics, ref documentTitleWritten).Replace("|", "\\|");
        output.Append(BuildCellSpecifier(cell, columnSpan, rowSpan)).Append('|').Append(content).Append(options.LineBreak);
    }

    private static string ConvertTableCell(
        TableCell cell,
        MarkdownAsciiDocExportOptions options,
        List<MarkdownAsciiDocConversionDiagnostic> diagnostics,
        ref bool documentTitleWritten) {
        if (cell.ChildBlocks.Count == 1 && cell.ChildBlocks[0] is ParagraphBlock paragraph) {
            return MarkdownInlineToAsciiDocConverter.Convert(paragraph.Inlines, diagnostics, paragraph);
        }
        var blocks = new List<string>();
        for (int index = 0; index < cell.ChildBlocks.Count; index++) {
            blocks.Add(ConvertBlock(cell.ChildBlocks[index], options, diagnostics, ref documentTitleWritten));
        }
        return string.Join(options.LineBreak + options.LineBreak, blocks);
    }

    private static string BuildCellSpecifier(TableCell cell, int columnSpan, int rowSpan) {
        var output = new System.Text.StringBuilder();
        if (columnSpan > 1 || rowSpan > 1) {
            if (columnSpan > 1) output.Append(columnSpan);
            if (rowSpan > 1) output.Append('.').Append(rowSpan);
            output.Append('+');
        }
        if (cell.Bold) output.Append('s');
        else if (cell.Italic) output.Append('e');
        else if (cell.ChildBlocks.Count > 1) output.Append('a');
        return output.ToString();
    }

    private static string ConvertCallout(
        CalloutBlock source,
        MarkdownAsciiDocExportOptions options,
        List<MarkdownAsciiDocConversionDiagnostic> diagnostics,
        ref bool documentTitleWritten) {
        string kind = NormalizeAdmonitionKind(source.Kind);
        if (string.IsNullOrWhiteSpace(source.Title) && source.ChildBlocks.Count == 1 && source.ChildBlocks[0] is ParagraphBlock paragraph) {
            return ConvertMetadata(source, null, options.LineBreak) + kind + ": " +
                MarkdownInlineToAsciiDocConverter.Convert(paragraph.Inlines, diagnostics, paragraph);
        }
        var body = new List<string>();
        for (int index = 0; index < source.ChildBlocks.Count; index++) {
            body.Add(ConvertBlock(source.ChildBlocks[index], options, diagnostics, ref documentTitleWritten));
        }
        string content = string.Join(options.LineBreak + options.LineBreak, body);
        string delimiter = ChooseDelimiter(content, '=');
        string title = string.IsNullOrWhiteSpace(source.Title) ? string.Empty : "." + source.Title + options.LineBreak;
        return ConvertMetadata(source, null, options.LineBreak) + title + "[" + kind + "]" + options.LineBreak +
            delimiter + options.LineBreak + content + options.LineBreak + delimiter;
    }

    private static string ConvertQuote(
        QuoteBlock source,
        MarkdownAsciiDocExportOptions options,
        List<MarkdownAsciiDocConversionDiagnostic> diagnostics,
        ref bool documentTitleWritten) {
        string body;
        if (source.ChildBlocks.Count > 0) {
            var blocks = new List<string>();
            for (int index = 0; index < source.ChildBlocks.Count; index++) {
                blocks.Add(ConvertBlock(source.ChildBlocks[index], options, diagnostics, ref documentTitleWritten));
            }
            body = string.Join(options.LineBreak + options.LineBreak, blocks);
        } else {
            body = string.Join(options.LineBreak, source.Lines);
        }
        string delimiter = ChooseDelimiter(body, '_');
        return ConvertMetadata(source, null, options.LineBreak) + delimiter + options.LineBreak + body + options.LineBreak + delimiter;
    }

    private static string ConvertImage(ImageBlock source, MarkdownAsciiDocExportOptions options) {
        string metadata = ConvertMetadata(source, source.Caption, options.LineBreak);
        return metadata + "image::" + source.Path.Replace("[", "\\[").Replace("]", "\\]") +
            "[" + EscapeAttribute(source.AltText ?? string.Empty) +
            (string.IsNullOrEmpty(source.Title) ? string.Empty : ",\"" + EscapeAttribute(source.Title!) + "\"") + "]";
    }

    private static string ConvertUnsupported(
        IMarkdownBlock source,
        MarkdownAsciiDocExportOptions options,
        List<MarkdownAsciiDocConversionDiagnostic> diagnostics) {
        MarkdownObject? markdownObject = source as MarkdownObject;
        if (options.UnsupportedContent == OfficeUnsupportedContentMode.Omit) {
            diagnostics.Add(new MarkdownAsciiDocConversionDiagnostic(
                "MDADOC099", OfficeDiagnosticSeverity.Warning, AsciiDocMarkdownConversionOutcome.Omitted,
                source.GetType().Name, "Unsupported Markdown block omitted by conversion options.", markdownObject?.SourceSpan));
            return string.Empty;
        }
        string markdown = Normalize(source.RenderMarkdown(), options.LineBreak);
        string delimiter = ChooseDelimiter(markdown, '-');
        diagnostics.Add(new MarkdownAsciiDocConversionDiagnostic(
            "MDADOC098", OfficeDiagnosticSeverity.Warning, AsciiDocMarkdownConversionOutcome.SourceFallback,
            source.GetType().Name, "Unsupported Markdown block retained in a Markdown source listing.", markdownObject?.SourceSpan));
        return "[source,markdown]" + options.LineBreak + delimiter + options.LineBreak + markdown +
            EnsureEnding(markdown, options.LineBreak) + delimiter;
    }

    private static string ConvertFrontMatter(
        FrontMatterBlock source,
        MarkdownAsciiDocExportOptions options,
        List<MarkdownAsciiDocConversionDiagnostic> diagnostics) {
        if (source.Yaml == null) {
            diagnostics.Add(new MarkdownAsciiDocConversionDiagnostic(
                "MDADOC002", OfficeDiagnosticSeverity.Warning, AsciiDocMarkdownConversionOutcome.Omitted,
                "front-matter-invalid-yaml", "Front matter that is not valid YAML has no document attribute equivalent.", source.BodySourceSpan));
            return string.Empty;
        }

        var output = new System.Text.StringBuilder();
        for (int index = 0; index < source.Entries.Count; index++) {
            FrontMatterBlock.Entry entry = source.Entries[index];
            AppendFrontMatterAttribute(output, entry.Key, entry.Value, entry, options, diagnostics);
        }
        return output.ToString();
    }

    /// <summary>Writes one attribute per scalar; nested mappings become hyphen-joined names such as <c>author-name</c>.</summary>
    private static void AppendFrontMatterAttribute(
        System.Text.StringBuilder output,
        string name,
        OfficeIMO.Yaml.YamlNode value,
        FrontMatterBlock.Entry entry,
        MarkdownAsciiDocExportOptions options,
        List<MarkdownAsciiDocConversionDiagnostic> diagnostics) {
        if (((value as OfficeIMO.Yaml.YamlAlias)?.Target ?? value) is OfficeIMO.Yaml.YamlMapping mapping && mapping.Count > 0) {
            diagnostics.Add(new MarkdownAsciiDocConversionDiagnostic(
                "MDADOC001", OfficeDiagnosticSeverity.Warning, AsciiDocMarkdownConversionOutcome.Simplified,
                "front-matter-nested", "Nested front-matter mapping flattened to hyphen-joined document attribute names.", entry.SourceSpan));
            for (int index = 0; index < mapping.Count; index++) {
                OfficeIMO.Yaml.YamlMappingEntry child = mapping[index];
                AppendFrontMatterAttribute(output, name + "-" + FrontMatterBlock.KeyText(child.Key), child.Value, entry, options, diagnostics);
            }
            return;
        }

        string text = FrontMatterBlock.FormatValue(value) ?? string.Empty;
        if (text.IndexOf('\r') >= 0 || text.IndexOf('\n') >= 0) {
            text = text.Replace("\r\n", " ").Replace('\r', ' ').Replace('\n', ' ');
            diagnostics.Add(new MarkdownAsciiDocConversionDiagnostic(
                "MDADOC001", OfficeDiagnosticSeverity.Warning, AsciiDocMarkdownConversionOutcome.Simplified,
                "front-matter-multiline", "Multiline front-matter value flattened to one document attribute line.", entry.SourceSpan));
        }
        if (output.Length > 0) output.Append(options.LineBreak);
        output.Append(':').Append(name.Replace(":", "-")).Append(':');
        if (text.Length > 0) output.Append(' ').Append(text);
    }

    private static string ConvertMetadata(MarkdownObject source, string? caption, string lineEnding) {
        var output = new System.Text.StringBuilder();
        if (!string.IsNullOrWhiteSpace(caption)) output.Append('.').Append(caption).Append(lineEnding);
        if (!string.IsNullOrWhiteSpace(source.Attributes.ElementId)) {
            output.Append("[[").Append(source.Attributes.ElementId).Append("]]").Append(lineEnding);
        }
        var values = new List<string>();
        values.AddRange(source.Attributes.Classes.Select(static role => "." + role));
        values.AddRange(source.Attributes.Attributes.Select(static pair => pair.Key + "=\"" + EscapeAttribute(pair.Value ?? string.Empty) + "\""));
        if (values.Count > 0) output.Append('[').Append(string.Join(",", values)).Append(']').Append(lineEnding);
        return output.ToString();
    }

    private static string NormalizeAdmonitionKind(string kind) {
        string value = (kind ?? string.Empty).Trim().ToUpperInvariant();
        switch (value) {
            case "TIP":
            case "IMPORTANT":
            case "WARNING":
            case "CAUTION": return value;
            default: return "NOTE";
        }
    }

    private static string EscapeAttribute(string value) => value.Replace("\\", "\\\\").Replace("]", "\\]").Replace(",", "\\,").Replace("\"", "\\\"");

    private static string Normalize(string value, string lineEnding) =>
        value.Replace("\r\n", "\n").Replace('\r', '\n').Replace("\n", lineEnding);

    private static string EnsureEnding(string value, string lineEnding) =>
        value.Length == 0 || value.EndsWith("\n", StringComparison.Ordinal) || value.EndsWith("\r", StringComparison.Ordinal)
            ? string.Empty
            : lineEnding;

    private static string ChooseDelimiter(string value, char marker) {
        int length = 4;
        string[] lines = Normalize(value, "\n").Split('\n');
        for (int index = 0; index < lines.Length; index++) {
            string line = lines[index];
            if (line.Length < length || line.Any(character => character != marker)) continue;
            length = line.Length + 1;
        }
        return new string(marker, length);
    }

    private static void Report(
        List<MarkdownAsciiDocConversionDiagnostic> diagnostics,
        MarkdownObject owner,
        string code,
        string feature,
        string message) {
        diagnostics.Add(new MarkdownAsciiDocConversionDiagnostic(
            code,
            OfficeDiagnosticSeverity.Warning,
            AsciiDocMarkdownConversionOutcome.Simplified,
            feature,
            message,
            owner.SourceSpan));
    }
}

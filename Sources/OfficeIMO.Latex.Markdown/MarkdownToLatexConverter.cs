namespace OfficeIMO.Latex.Markdown;

/// <summary>Generates canonical bounded-profile LaTeX from typed Markdown.</summary>
internal static class MarkdownToLatexConverter {
    /// <summary>Converts a Markdown semantic document and reparses generated LaTeX losslessly.</summary>
    internal static MarkdownToLatexResult Convert(
        MarkdownDocument document,
        MarkdownLatexExportOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        cancellationToken.ThrowIfCancellationRequested();
        options = MarkdownLatexExportOptions.CreateEffective(options);
        var diagnostics = new List<LatexMarkdownConversionDiagnostic>();
        var state = new ConversionState(options, document.Blocks.OfType<FootnoteDefinitionBlock>());

        string? title = GetFrontMatter(document, "title");
        HeadingBlock? firstHeading = options.FirstHeadingIsTitle
            ? document.Blocks.OfType<HeadingBlock>().FirstOrDefault(static heading => heading.Level == 1)
            : null;
        HeadingBlock? titleHeading = null;
        if (title == null && firstHeading != null) {
            title = firstHeading.Text;
            titleHeading = firstHeading;
        } else if (title != null && firstHeading != null && string.Equals(title, firstHeading.Text, StringComparison.Ordinal)) {
            titleHeading = firstHeading;
        }
        string? author = GetFrontMatter(document, "author");
        string? date = GetFrontMatter(document, "date");
        string? titleSource = titleHeading == null ? (title == null ? null : MarkdownInlineToLatexConverter.EscapeText(title))
            : MarkdownInlineToLatexConverter.Convert(titleHeading.Inlines, state, diagnostics, titleHeading);

        var body = new List<string>();
        for (int index = 0; index < document.Blocks.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            IMarkdownBlock block = document.Blocks[index];
            if (title != null && !state.TitleConsumed && ReferenceEquals(block, titleHeading)) {
                state.TitleConsumed = true;
                body.Add("\\maketitle" + Label(titleHeading!, diagnostics));
                continue;
            }
            string converted = ConvertBlock(block, options, state, diagnostics);
            if (converted.Length > 0) body.Add(converted);
        }
        if (title != null && !state.TitleConsumed) body.Insert(0, "\\maketitle");

        var source = new StringBuilder();
        source.Append("\\documentclass{").Append(options.DocumentClass).Append('}').Append(options.LineBreak);
        foreach (string package in state.Packages.OrderBy(static package => package, StringComparer.Ordinal)) {
            source.Append(package == "ulem" ? "\\usepackage[normalem]{" : "\\usepackage{")
                .Append(package).Append('}').Append(options.LineBreak);
        }
        foreach (string theorem in state.TheoremEnvironments.OrderBy(static value => value, StringComparer.Ordinal)) {
            source.Append("\\newtheorem{").Append(theorem).Append("}{").Append(TheoremDisplayName(theorem)).Append('}').Append(options.LineBreak);
        }
        if (titleSource != null) source.Append("\\title{").Append(titleSource).Append('}').Append(options.LineBreak);
        if (author != null) source.Append("\\author{").Append(MarkdownInlineToLatexConverter.EscapeText(author)).Append('}').Append(options.LineBreak);
        if (date != null) source.Append("\\date{").Append(MarkdownInlineToLatexConverter.EscapeText(date)).Append('}').Append(options.LineBreak);
        source.Append("\\begin{document}").Append(options.LineBreak);
        if (body.Count > 0) source.Append(options.LineBreak).Append(string.Join(options.LineBreak + options.LineBreak, body)).Append(options.LineBreak);
        source.Append("\\end{document}").Append(options.LineBreak);

        string value = source.ToString();
        cancellationToken.ThrowIfCancellationRequested();
        LatexDocument parsed = LatexDocument.Parse(value);
        return new MarkdownToLatexResult(value, parsed, diagnostics);
    }

    private static string ConvertBlock(
        IMarkdownBlock block,
        MarkdownLatexExportOptions options,
        ConversionState state,
        List<LatexMarkdownConversionDiagnostic> diagnostics) {
        switch (block) {
            case HeadingBlock heading:
                string command = HeadingCommand(heading.Level, options.FirstHeadingIsTitle);
                return "\\" + command + "{" + MarkdownInlineToLatexConverter.Convert(heading.Inlines, state, diagnostics, heading) + "}" + Label(heading, diagnostics);
            case ParagraphBlock paragraph:
                return MarkdownInlineToLatexConverter.Convert(paragraph.Inlines, state, diagnostics, paragraph) + Label(paragraph, diagnostics);
            case UnorderedListBlock unordered:
                return ConvertList("itemize", unordered.Items, options, state, diagnostics);
            case OrderedListBlock ordered:
                if (ordered.Start != 1 || ordered.Reversed || ordered.MarkerStyle != MarkdownOrderedListMarkerStyle.Decimal || ordered.MarkerDelimiter != '.' ||
                    ordered.Items.Where((item, index) => !string.IsNullOrEmpty(item.MarkerText) &&
                        item.MarkerText != (index + 1).ToString(System.Globalization.CultureInfo.InvariantCulture) + ".").Any()) {
                    diagnostics.Add(new LatexMarkdownConversionDiagnostic("MDLATEX022", LatexMarkdownConversionOutcome.Simplified,
                        "ordered-list-numbering", "Custom ordered-list numbering was reduced to standard enumerate numbering.", null, ordered.SourceSpan));
                }
                return ConvertList("enumerate", ordered.Items, options, state, diagnostics);
            case DefinitionListBlock definitions:
                return ConvertDefinitions(definitions, options, state, diagnostics);
            case CodeBlock code:
                return ConvertVerbatim(code.Content, code, diagnostics, options.LineBreak);
            case SemanticFencedBlock semantic when string.Equals(semantic.SemanticKind, MarkdownSemanticKinds.Math, StringComparison.OrdinalIgnoreCase):
                state.Packages.Add("amsmath");
                // An environment that is display math itself can't stand in another one.
                if (MathBlock.IsDisplayEnvironment(semantic.Content.Replace("\r\n", "\n").Trim())) return semantic.Content.Trim();
                return "\\begin{equation*}" + options.LineBreak + semantic.Content + Ending(semantic.Content, options.LineBreak) + "\\end{equation*}";
            case TableBlock table:
                return ConvertTable(table, options, state, diagnostics);
            case ImageBlock image:
                return ConvertImage(image, options, state, diagnostics);
            case CalloutBlock callout:
                return ConvertCallout(callout, options, state, diagnostics);
            case QuoteBlock quote:
                return ConvertQuote(quote, options, state, diagnostics);
            case FootnoteDefinitionBlock:
                return string.Empty;
            default:
                return ConvertUnsupported(block, options, diagnostics);
        }
    }

    internal static string ConvertFootnoteReference(
        FootnoteRefInline source,
        MarkdownObject owner,
        ConversionState state,
        List<LatexMarkdownConversionDiagnostic> diagnostics) {
        if (!state.TryBeginFootnote(source.Label, out FootnoteDefinitionBlock? definition)) {
            diagnostics.Add(new LatexMarkdownConversionDiagnostic(
                "MDLATEX104", LatexMarkdownConversionOutcome.SourceFallback, "footnote-reference",
                "Markdown footnote reference has no resolvable definition and was retained as visible source.", null, owner.SourceSpan));
            return "\\texttt{" + MarkdownInlineToLatexConverter.EscapeText("[^" + source.Label + "]") + "}";
        }

        try {
            IReadOnlyList<IMarkdownBlock> blocks = definition!.ChildBlocks;
            if (blocks.Count == 0) return MarkdownInlineToLatexConverter.EscapeText(definition.Text);
            return string.Join(state.LineEnding + state.LineEnding,
                blocks.Select(block => ConvertBlock(block, state.Options, state, diagnostics)).Where(static value => value.Length > 0));
        } finally {
            state.EndFootnote(source.Label);
        }
    }

    private static string ConvertList(
        string environment,
        IReadOnlyList<ListItem> items,
        MarkdownLatexExportOptions options,
        ConversionState state,
        List<LatexMarkdownConversionDiagnostic> diagnostics) {
        var output = new StringBuilder();
        output.Append("\\begin{").Append(environment).Append('}').Append(options.LineBreak);
        for (int index = 0; index < items.Count; index++) {
            ListItem item = items[index];
            output.Append("\\item ").Append(Label(item, diagnostics));
            if (item.IsTask) {
                output.Append(item.Checked ? "\\texttt{[x]} " : "\\texttt{[ ]} ");
                diagnostics.Add(new LatexMarkdownConversionDiagnostic("MDLATEX023", LatexMarkdownConversionOutcome.Simplified,
                    "task-list", "Task state was retained as a visible text marker.", null, item.SourceSpan));
            }
            if (item.Level != 0) diagnostics.Add(new LatexMarkdownConversionDiagnostic("MDLATEX024", LatexMarkdownConversionOutcome.Simplified,
                "list-level", "Flat list-item indentation was reduced to the current list environment; nested child lists remain structured.", null, item.SourceSpan));
            IReadOnlyList<IMarkdownBlock> children = item.ChildBlocks;
            for (int childIndex = 0; childIndex < children.Count; childIndex++) {
                if (childIndex > 0) output.Append(options.LineBreak).Append(options.LineBreak);
                output.Append(ConvertBlock(children[childIndex], options, state, diagnostics));
            }
            output.Append(options.LineBreak);
        }
        output.Append("\\end{").Append(environment).Append('}');
        return output.ToString();
    }

    private static string ConvertDefinitions(
        DefinitionListBlock source,
        MarkdownLatexExportOptions options,
        ConversionState state,
        List<LatexMarkdownConversionDiagnostic> diagnostics) {
        var output = new StringBuilder("\\begin{description}").Append(options.LineBreak);
        foreach (DefinitionListEntry entry in source.Entries) {
            output.Append("\\item[").Append(MarkdownInlineToLatexConverter.ProtectOptionalArgument(MarkdownInlineToLatexConverter.Convert(entry.Term, state, diagnostics, entry))).Append("] ");
            for (int index = 0; index < entry.DefinitionBlocks.Count; index++) {
                if (index > 0) output.Append(options.LineBreak).Append(options.LineBreak);
                output.Append(ConvertBlock(entry.DefinitionBlocks[index], options, state, diagnostics));
            }
            output.Append(options.LineBreak);
        }
        output.Append("\\end{description}");
        return output.ToString();
    }

    private static string ConvertTable(
        TableBlock source,
        MarkdownLatexExportOptions options,
        ConversionState state,
        List<LatexMarkdownConversionDiagnostic> diagnostics) {
        TableRow[] rows = source.EnumerateRows().ToArray();
        IReadOnlyList<IReadOnlyList<TableBlock.PlacedCell>>? placedRows = source.PlaceMergedCells()?.ToArray();
        int columns = placedRows != null ? placedRows[0].Sum(static cell => cell.ColumnSpan)
            : rows.Length == 0
            ? 1
            : Math.Max(1, rows.Max(static row => row.Cells.Sum(static cell => Math.Max(1, cell.ColumnSpan))));
        string? caption = source.Attributes.GetAttribute("caption");
        bool useTableEnvironment = !string.IsNullOrWhiteSpace(caption) || !string.IsNullOrWhiteSpace(source.Attributes.ElementId);
        var output = new StringBuilder();
        if (useTableEnvironment) {
            output.Append("\\begin{table}").Append(options.LineBreak);
            if (!string.IsNullOrWhiteSpace(caption)) {
                output.Append("\\caption{").Append(MarkdownInlineToLatexConverter.EscapeText(caption!)).Append('}').Append(options.LineBreak);
            }
            output.Append(Label(source, diagnostics));
            if (!string.IsNullOrWhiteSpace(source.Attributes.ElementId)) output.Append(options.LineBreak);
        }
        output.Append("\\begin{tabular}{");
        for (int column = 0; column < columns; column++) {
            OfficeAlignment? alignment = column < source.Alignments.Count ? source.Alignments[column] : null;
            output.Append(alignment == OfficeAlignment.Center ? 'c' : alignment == OfficeAlignment.Right ? 'r' : 'l');
        }
        output.Append('}').Append(options.LineBreak);
        int headerRowCount = source.HeaderRowCount;
        for (int rowIndex = 0; rowIndex < rows.Length; rowIndex++) {
            bool isHeader = rowIndex < headerRowCount;
            int logicalColumn = 0;
            if (placedRows != null) {
                foreach (TableBlock.PlacedCell placed in placedRows[rowIndex]) {
                    // A tabular row has an empty cell in each column that a cell from above covers.
                    for (; logicalColumn < placed.Column; logicalColumn++) output.Append(logicalColumn > 0 ? " & " : string.Empty);
                    if (logicalColumn > 0) output.Append(" & ");
                    AppendCell(placed.Cell ?? new TableCell(), placed.ColumnSpan, placed.RowSpan);
                }
                for (; logicalColumn < columns; logicalColumn++) output.Append(logicalColumn > 0 ? " & " : string.Empty);
            } else {
                foreach (TableCell cell in rows[rowIndex].Cells) {
                    if (logicalColumn > 0) output.Append(" & ");
                    AppendCell(cell, cell.ColumnSpan, cell.RowSpan);
                }
            }
            output.Append(" \\\\").Append(options.LineBreak);
            if (rowIndex + 1 == headerRowCount) output.Append("\\hline").Append(options.LineBreak);

            void AppendCell(TableCell cell, int columnSpan, int rowSpan) {
                string content = ConvertCell(cell, isHeader, options, state, diagnostics);
                if (rowSpan > 1) { state.Packages.Add("multirow"); content = "\\multirow{" + rowSpan + "}{*}{" + content + "}"; }
                if (columnSpan > 1 || cell.Alignment != null) {
                    OfficeAlignment? alignment = cell.Alignment != null ? cell.Alignment
                        : logicalColumn < source.Alignments.Count ? source.Alignments[logicalColumn] : null;
                    char specifier = alignment == OfficeAlignment.Center ? 'c' : alignment == OfficeAlignment.Right ? 'r' : 'l';
                    content = "\\multicolumn{" + columnSpan + "}{" + specifier + "}{" + content + "}";
                }
                output.Append(content);
                logicalColumn += columnSpan;
            }
        }
        output.Append("\\end{tabular}");
        if (useTableEnvironment) output.Append(options.LineBreak).Append("\\end{table}");
        return output.ToString();
    }

    private static string ConvertCell(
        TableCell cell,
        bool isHeader,
        MarkdownLatexExportOptions options,
        ConversionState state,
        List<LatexMarkdownConversionDiagnostic> diagnostics) {
        if (cell.ChildBlocks.Count == 1 && cell.ChildBlocks[0] is ParagraphBlock paragraph) {
            string value = MarkdownInlineToLatexConverter.Convert(paragraph.Inlines, state, diagnostics, paragraph);
            if (value.Length > 0 && (cell.Bold || isHeader)) value = "\\textbf{" + value + "}";
            if (cell.Italic) value = "\\emph{" + value + "}";
            return value;
        }
        return string.Join(" ", cell.ChildBlocks.Select(block => ConvertBlock(block, options, state, diagnostics)));
    }

    private static string ConvertImage(
        ImageBlock source,
        MarkdownLatexExportOptions options,
        ConversionState state,
        List<LatexMarkdownConversionDiagnostic> diagnostics) {
        state.Packages.Add("graphicx");
        if (!string.IsNullOrEmpty(source.PlainAltText) || !string.IsNullOrEmpty(source.Title) || source.Width != null || source.Height != null ||
            !string.IsNullOrEmpty(source.Hyperlink) || !string.IsNullOrEmpty(source.LinkTitle) || !string.IsNullOrEmpty(source.LinkTarget) ||
            !string.IsNullOrEmpty(source.LinkRel) || source.PictureSources.Count > 0 || !string.IsNullOrEmpty(source.PictureFallbackPath)) {
            diagnostics.Add(new LatexMarkdownConversionDiagnostic("MDLATEX025", LatexMarkdownConversionOutcome.Omitted,
                "image-metadata", "Image alternate text, title, link and layout metadata have no bounded LaTeX representation and were omitted.", null, source.SourceSpan));
        }
        var output = new StringBuilder("\\begin{figure}").Append(options.LineBreak)
            .Append("\\includegraphics{").Append(MarkdownInlineToLatexConverter.EscapeArgument(source.Path)).Append('}').Append(options.LineBreak);
        if (!string.IsNullOrWhiteSpace(source.Caption)) output.Append("\\caption{").Append(MarkdownInlineToLatexConverter.EscapeText(source.Caption!)).Append('}').Append(options.LineBreak);
        if (!string.IsNullOrWhiteSpace(source.Attributes.ElementId)) output.Append(Label(source, diagnostics)).Append(options.LineBreak);
        output.Append("\\end{figure}");
        return output.ToString();
    }

    private static string ConvertCallout(
        CalloutBlock source,
        MarkdownLatexExportOptions options,
        ConversionState state,
        List<LatexMarkdownConversionDiagnostic> diagnostics) {
        string theoremKind = source.Kind.ToLowerInvariant();
        if (IsTheorem(theoremKind)) {
            state.Packages.Add("amsthm");
            if (!string.Equals(theoremKind, "proof", StringComparison.Ordinal)) state.TheoremEnvironments.Add(theoremKind);
            var output = new StringBuilder("\\begin{").Append(theoremKind).Append('}');
            if (!string.IsNullOrWhiteSpace(source.Title)) output.Append('[').Append(MarkdownInlineToLatexConverter.ProtectOptionalArgument(
                MarkdownInlineToLatexConverter.Convert(source.TitleInlines, state, diagnostics, source))).Append(']');
            output.Append(options.LineBreak);
            if (!string.IsNullOrWhiteSpace(source.Attributes.ElementId)) output.Append(Label(source, diagnostics)).Append(options.LineBreak);
            foreach (IMarkdownBlock child in source.ChildBlocks) output.Append(ConvertBlock(child, options, state, diagnostics)).Append(options.LineBreak);
            output.Append("\\end{").Append(theoremKind).Append('}');
            return output.ToString();
        }
        var quote = new StringBuilder("\\begin{quote}").Append(options.LineBreak)
            .Append("\\textbf{").Append(MarkdownInlineToLatexConverter.EscapeText(source.Kind.ToUpperInvariant())).Append(":} ");
        quote.Append(MarkdownInlineToLatexConverter.Convert(source.TitleInlines, state, diagnostics, source)).Append(options.LineBreak)
            .Append(Label(source, diagnostics));
        diagnostics.Add(new LatexMarkdownConversionDiagnostic("MDLATEX026", LatexMarkdownConversionOutcome.Simplified,
            "callout", "The callout kind, title and body were retained in a quote environment.", null, source.SourceSpan));
        foreach (IMarkdownBlock child in source.ChildBlocks) quote.Append(ConvertBlock(child, options, state, diagnostics)).Append(options.LineBreak);
        quote.Append("\\end{quote}");
        return quote.ToString();
    }

    private static string ConvertQuote(
        QuoteBlock source,
        MarkdownLatexExportOptions options,
        ConversionState state,
        List<LatexMarkdownConversionDiagnostic> diagnostics) {
        var body = new List<string>();
        if (source.ChildBlocks.Count > 0) body.AddRange(source.ChildBlocks.Select(block => ConvertBlock(block, options, state, diagnostics)));
        else body.AddRange(source.Lines.Select(MarkdownInlineToLatexConverter.EscapeText));
        return "\\begin{quote}" + options.LineBreak + Label(source, diagnostics) + string.Join(options.LineBreak, body) + options.LineBreak + "\\end{quote}";
    }

    private static string ConvertVerbatim(
        string content,
        MarkdownObject owner,
        List<LatexMarkdownConversionDiagnostic> diagnostics,
        string lineEnding) {
        string value = content;
        var escaped = new StringBuilder();
        int cursor = 0;
        while (LatexVerbatimSyntax.TryFindEnvironmentClosing(content, cursor, "verbatim", out int closingStart, out int closingEnd)) {
            escaped.Append(content, cursor, closingStart - cursor)
                .Append(MarkdownInlineToLatexConverter.EscapeText(content.Substring(closingStart, closingEnd - closingStart)));
            cursor = closingEnd;
        }
        if (cursor > 0) {
            value = escaped.Append(content, cursor, content.Length - cursor).ToString();
            diagnostics.Add(new LatexMarkdownConversionDiagnostic(
                "MDLATEX021", LatexMarkdownConversionOutcome.Simplified, "verbatim-delimiter",
                "A verbatim closing delimiter inside code was escaped.", null, owner.SourceSpan));
        }
        return "\\begin{verbatim}" + lineEnding + value + Ending(value, lineEnding) + "\\end{verbatim}";
    }

    private static string ConvertUnsupported(
        IMarkdownBlock source,
        MarkdownLatexExportOptions options,
        List<LatexMarkdownConversionDiagnostic> diagnostics) {
        MarkdownObject? owner = source as MarkdownObject;
        diagnostics.Add(new LatexMarkdownConversionDiagnostic(
            "MDLATEX099",
            options.UnsupportedContent == OfficeUnsupportedContentMode.Keep ? LatexMarkdownConversionOutcome.SourceFallback : LatexMarkdownConversionOutcome.Omitted,
            source.GetType().Name,
            options.UnsupportedContent == OfficeUnsupportedContentMode.Keep ? "Unsupported Markdown retained in a verbatim environment." : "Unsupported Markdown omitted.",
            null,
            owner?.SourceSpan));
        return options.UnsupportedContent == OfficeUnsupportedContentMode.Keep
            ? ConvertVerbatim(source.RenderMarkdown(), owner ?? new ParagraphBlock(new InlineSequence()), diagnostics, options.LineBreak)
            : string.Empty;
    }

    private static string HeadingCommand(int level, bool firstHeadingIsTitle) {
        int adjusted = firstHeadingIsTitle ? Math.Max(1, level - 1) : level;
        switch (adjusted) {
            case 1: return "section";
            case 2: return "subsection";
            case 3: return "subsubsection";
            case 4: return "paragraph";
            default: return "subparagraph";
        }
    }

    private static string Label(
        MarkdownObject source,
        List<LatexMarkdownConversionDiagnostic> diagnostics) {
        if (string.IsNullOrWhiteSpace(source.Attributes.ElementId)) return string.Empty;
        string original = source.Attributes.ElementId!;
        string normalized = MarkdownInlineToLatexConverter.EscapeLabel(original);
        if (!string.Equals(original, normalized, StringComparison.Ordinal)) {
            diagnostics.Add(new LatexMarkdownConversionDiagnostic(
                "MDLATEX031", LatexMarkdownConversionOutcome.Simplified, "label",
                "A Markdown identifier was encoded to a TeX-safe label.", null, source.SourceSpan));
        }
        return "\\label{" + normalized + "}";
    }

    private static string? GetFrontMatter(MarkdownDocument document, string key) => FrontMatterBlock.FormatValue(document.DocumentHeader?.FindEntry(key)?.Value);

    private static bool IsTheorem(string kind) =>
        kind == "theorem" || kind == "lemma" || kind == "proposition" || kind == "corollary" ||
        kind == "definition" || kind == "remark" || kind == "proof";

    private static string TheoremDisplayName(string kind) => kind.Length == 0
        ? "Theorem"
        : char.ToUpperInvariant(kind[0]) + kind.Substring(1);

    private static string Ending(string value, string lineEnding) =>
        value.EndsWith("\n", StringComparison.Ordinal) || value.EndsWith("\r", StringComparison.Ordinal) || value.Length == 0 ? string.Empty : lineEnding;
}

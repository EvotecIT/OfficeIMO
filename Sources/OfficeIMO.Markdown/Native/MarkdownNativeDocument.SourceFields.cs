namespace OfficeIMO.Markdown;

public sealed partial class MarkdownNativeDocument {
    /// <summary>Enumerates source-backed block fields in document order.</summary>
    public IEnumerable<MarkdownNativeBlockSourceField> EnumerateBlockSourceFields() {
        foreach (var block in DescendantBlocksAndSelf()) {
            foreach (var field in EnumerateBlockSourceFields(block)) {
                yield return field;
            }
        }
    }

    /// <summary>Enumerates source-backed block fields with the supplied field name in document order.</summary>
    public IEnumerable<MarkdownNativeBlockSourceField> EnumerateBlockSourceFields(string name) {
        if (string.IsNullOrWhiteSpace(name)) {
            yield break;
        }

        foreach (var field in EnumerateBlockSourceFields()) {
            if (string.Equals(field.Name, name, StringComparison.OrdinalIgnoreCase)) {
                yield return field;
            }
        }
    }

    /// <summary>Finds the first source-backed block field whose span contains the supplied 1-based line and column.</summary>
    public MarkdownNativeBlockSourceField? FindBlockSourceFieldAtPosition(int lineNumber, int columnNumber) {
        MarkdownNativeBlockSourceField? bestMatch = null;
        foreach (var field in EnumerateBlockSourceFields()) {
            if (field.SourceSpan.ContainsPosition(lineNumber, columnNumber)) {
                if (bestMatch == null || IsBetterSourceFieldMatch(field, bestMatch)) {
                    bestMatch = field;
                }
            }
        }

        return bestMatch;
    }

    private static bool IsBetterSourceFieldMatch(MarkdownNativeBlockSourceField candidate, MarkdownNativeBlockSourceField current) {
        int candidatePriority = GetSourceFieldSelectionPriority(candidate);
        int currentPriority = GetSourceFieldSelectionPriority(current);
        if (candidatePriority != currentPriority) {
            return candidatePriority > currentPriority;
        }

        return IsNarrowerSourceSpan(candidate.SourceSpan, current.SourceSpan);
    }

    private static int GetSourceFieldSelectionPriority(MarkdownNativeBlockSourceField field) {
        if (string.Equals(field.Name, "definitionBlankLine", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(field.Name, "definitionContinuationIndent", StringComparison.OrdinalIgnoreCase)) {
            return 2;
        }

        if (string.Equals(field.Name, "attributes", StringComparison.OrdinalIgnoreCase)) {
            return 2;
        }

        if (string.Equals(field.Name, "frontMatterBody", StringComparison.OrdinalIgnoreCase)) {
            return 0;
        }

        if (string.Equals(field.Name, "frontMatterEntry", StringComparison.OrdinalIgnoreCase)) {
            return 0;
        }

        return field.Name.EndsWith("Body", StringComparison.OrdinalIgnoreCase) ? 1 : 0;
    }

    /// <summary>Creates a non-mutating source edit that replaces a native block source field.</summary>
    public MarkdownNativeSourceEdit CreateReplaceEdit(MarkdownNativeBlockSourceField field, string replacementMarkdown) {
        ArgumentNullException.ThrowIfNull(field);

        return CreateReplaceEdit(
            field.SourceSpan,
            FormatBlockSourceFieldReplacement(field, replacementMarkdown),
            GetOriginalSourceFailureReason(field.Block.SyntaxNode));
    }

    internal static IEnumerable<MarkdownNativeBlockSourceField> EnumerateBlockSourceFields(MarkdownNativeBlock block) {
        switch (block) {
            case MarkdownNativeParagraphBlock paragraph:
                if (paragraph.TextSourceSpan.HasValue) {
                    yield return new MarkdownNativeBlockSourceField("paragraphText", paragraph.Text, paragraph.TextSourceSpan.Value, paragraph);
                }

                break;
            case MarkdownNativeHeadingBlock heading:
                foreach (var field in EnumerateHeadingFields(heading)) {
                    yield return field;
                }

                break;
            case MarkdownNativeCodeBlock code:
                foreach (var field in EnumerateCodeFields(code)) {
                    yield return field;
                }

                break;
            case MarkdownNativeVisualBlock visual:
                foreach (var field in EnumerateVisualFields(visual)) {
                    yield return field;
                }

                break;
            case MarkdownNativeThematicBreakBlock thematicBreak:
                if (thematicBreak.MarkerSourceSpan.HasValue) {
                    yield return new MarkdownNativeBlockSourceField("marker", thematicBreak.MarkerText, thematicBreak.MarkerSourceSpan.Value, thematicBreak);
                }

                break;
            case MarkdownNativeTableBlock table:
                foreach (var field in EnumerateTableFields(table)) {
                    yield return field;
                }

                break;
            case MarkdownNativeListBlock list:
                foreach (var field in EnumerateListFields(list)) {
                    yield return field;
                }

                break;
            case MarkdownNativeImageBlock image:
                foreach (var field in EnumerateImageFields(image)) {
                    yield return field;
                }

                break;
            case MarkdownNativeDefinitionListBlock definitionList:
                foreach (var field in EnumerateDefinitionListFields(definitionList)) {
                    yield return field;
                }

                break;
            case MarkdownNativeQuoteBlock quote:
                for (var i = 0; i < quote.MarkerSourceSpans.Count; i++) {
                    yield return new MarkdownNativeBlockSourceField("quoteMarker", ">", quote.MarkerSourceSpans[i], quote, i);
                }

                if (quote.BodySourceSpan.HasValue) {
                    yield return new MarkdownNativeBlockSourceField("quoteBody", null, quote.BodySourceSpan.Value, quote);
                }

                break;
            case MarkdownNativeCalloutBlock callout:
                if (callout.OpeningMarkerSourceSpan.HasValue) {
                    yield return new MarkdownNativeBlockSourceField("calloutOpeningMarker", "[!", callout.OpeningMarkerSourceSpan.Value, callout);
                }

                if (callout.KindSourceSpan.HasValue) {
                    yield return new MarkdownNativeBlockSourceField("calloutKind", callout.CalloutKind, callout.KindSourceSpan.Value, callout);
                }

                if (callout.ClosingMarkerSourceSpan.HasValue) {
                    yield return new MarkdownNativeBlockSourceField("calloutClosingMarker", "]", callout.ClosingMarkerSourceSpan.Value, callout);
                }

                if (callout.TitleSourceSpan.HasValue) {
                    yield return new MarkdownNativeBlockSourceField("calloutTitle", callout.Title, callout.TitleSourceSpan.Value, callout);
                    yield return new MarkdownNativeBlockSourceField("title", callout.Title, callout.TitleSourceSpan.Value, callout);
                }

                if (callout.BodySourceSpan.HasValue) {
                    yield return new MarkdownNativeBlockSourceField("calloutBody", callout.Body, callout.BodySourceSpan.Value, callout);
                }

                break;
            case MarkdownNativeCustomContainerBlock customContainer:
                if (customContainer.OpeningFenceSourceSpan.HasValue) {
                    yield return new MarkdownNativeBlockSourceField("customContainerOpeningFence", customContainer.OpeningFence, customContainer.OpeningFenceSourceSpan.Value, customContainer);
                }

                if (customContainer.InfoSourceSpan.HasValue) {
                    yield return new MarkdownNativeBlockSourceField("customContainerInfo", customContainer.Info, customContainer.InfoSourceSpan.Value, customContainer);
                }

                if (customContainer.NameSourceSpan.HasValue) {
                    yield return new MarkdownNativeBlockSourceField("customContainerName", customContainer.Name, customContainer.NameSourceSpan.Value, customContainer);
                }

                if (customContainer.BodySourceSpan.HasValue) {
                    yield return new MarkdownNativeBlockSourceField("customContainerBody", null, customContainer.BodySourceSpan.Value, customContainer);
                }

                if (customContainer.ClosingFenceSourceSpan.HasValue) {
                    yield return new MarkdownNativeBlockSourceField("customContainerClosingFence", customContainer.ClosingFence, customContainer.ClosingFenceSourceSpan.Value, customContainer);
                }

                break;
            case MarkdownNativeDetailsBlock details:
                if (details.OpeningTagSourceSpan.HasValue) {
                    yield return new MarkdownNativeBlockSourceField("detailsOpeningTag", details.OpeningTag, details.OpeningTagSourceSpan.Value, details);
                }

                if (details.SummarySourceSpan.HasValue) {
                    yield return new MarkdownNativeBlockSourceField("summary", details.Summary, details.SummarySourceSpan.Value, details);
                }

                if (details.SummaryOpeningTagSourceSpan.HasValue) {
                    yield return new MarkdownNativeBlockSourceField("summaryOpeningTag", details.SummaryOpeningTag, details.SummaryOpeningTagSourceSpan.Value, details);
                }

                if (details.SummaryTextSourceSpan.HasValue) {
                    yield return new MarkdownNativeBlockSourceField("summaryText", details.SummaryText ?? details.Summary, details.SummaryTextSourceSpan.Value, details);
                }

                if (details.SummaryClosingTagSourceSpan.HasValue) {
                    yield return new MarkdownNativeBlockSourceField("summaryClosingTag", details.SummaryClosingTag, details.SummaryClosingTagSourceSpan.Value, details);
                }

                if (details.BodySourceSpan.HasValue) {
                    yield return new MarkdownNativeBlockSourceField("detailsBody", null, details.BodySourceSpan.Value, details);
                }

                if (details.ClosingTagSourceSpan.HasValue) {
                    yield return new MarkdownNativeBlockSourceField("detailsClosingTag", details.ClosingTag, details.ClosingTagSourceSpan.Value, details);
                }

                break;
            case MarkdownNativeFootnoteDefinitionBlock footnote:
                if (footnote.SourceSpan.HasValue) {
                    yield return new MarkdownNativeBlockSourceField("footnoteDefinition", null, footnote.SourceSpan.Value, footnote);
                }

                if (footnote.OpeningMarkerSourceSpan.HasValue) {
                    yield return new MarkdownNativeBlockSourceField("footnoteOpeningMarker", "[^", footnote.OpeningMarkerSourceSpan.Value, footnote);
                }

                if (footnote.LabelSourceSpan.HasValue) {
                    yield return new MarkdownNativeBlockSourceField("label", footnote.Label, footnote.LabelSourceSpan.Value, footnote);
                }

                if (footnote.SeparatorMarkerSourceSpan.HasValue) {
                    yield return new MarkdownNativeBlockSourceField("footnoteSeparatorMarker", "]:", footnote.SeparatorMarkerSourceSpan.Value, footnote);
                }

                if (footnote.BodySourceSpan.HasValue) {
                    yield return new MarkdownNativeBlockSourceField("footnoteBody", footnote.Text, footnote.BodySourceSpan.Value, footnote);
                }

                break;
            case MarkdownNativeFrontMatterBlock frontMatter:
                foreach (var field in EnumerateFrontMatterFields(frontMatter)) {
                    yield return field;
                }

                break;
            case MarkdownNativeHtmlBlock html:
                foreach (var field in EnumerateHtmlFields(html)) {
                    yield return field;
                }

                break;
        }

        foreach (var field in EnumerateGenericAttributeFields(block)) {
            yield return field;
        }
    }

    private static IEnumerable<MarkdownNativeBlockSourceField> EnumerateGenericAttributeFields(MarkdownNativeBlock block) {
        if (block?.SourceBlock is not MarkdownObject markdownObject || markdownObject.Attributes.IsEmpty) {
            yield break;
        }

        var sourceSpan = MarkdownGenericAttributeSourceSpans.GetSourceSpan(markdownObject);
        if (!sourceSpan.HasValue) {
            yield break;
        }

        yield return new MarkdownNativeBlockSourceField(
            "attributes",
            MarkdownGenericAttributeSourceSpans.GetSourceText(markdownObject),
            sourceSpan.Value,
            block);
    }

    private static IEnumerable<MarkdownNativeBlockSourceField> EnumerateTableFields(MarkdownNativeTableBlock table) {
        var fields = new List<MarkdownNativeBlockSourceField>();

        if (table.AlignmentRowSourceSpan.HasValue) {
            fields.Add(new MarkdownNativeBlockSourceField("alignmentRow", null, table.AlignmentRowSourceSpan.Value, table));
        }

        for (var i = 0; i < table.AlignmentCells.Count; i++) {
            var cell = table.AlignmentCells[i];
            fields.Add(new MarkdownNativeBlockSourceField("alignmentCell", cell.Markdown, cell.SourceSpan, table, i));
        }

        var rowIndex = 0;
        AddTableRowField(fields, table, table.HeaderRow, ref rowIndex);
        for (var bodyRowIndex = 0; bodyRowIndex < table.BodyRows.Count; bodyRowIndex++) {
            AddTableRowField(fields, table, table.BodyRows[bodyRowIndex], ref rowIndex);
        }

        var cellIndex = 0;
        AddTableCellFields(fields, table, table.HeaderCells, ref cellIndex);
        for (var bodyCellRowIndex = 0; bodyCellRowIndex < table.Rows.Count; bodyCellRowIndex++) {
            AddTableCellFields(fields, table, table.Rows[bodyCellRowIndex], ref cellIndex);
        }

        for (var i = 0; i < table.Pipes.Count; i++) {
            fields.Add(new MarkdownNativeBlockSourceField("tablePipe", "|", table.Pipes[i].SourceSpan, table, i));
        }

        foreach (var field in fields
            .OrderBy(field => field.SourceSpan.StartLine)
            .ThenBy(field => field.SourceSpan.StartColumn ?? 0)
            .ThenBy(field => field.SourceSpan.EndLine)
            .ThenBy(field => field.SourceSpan.EndColumn ?? 0)
            .ThenBy(field => GetTableSourceFieldSortWeight(field.Name))) {
            yield return field;
        }
    }

    private static void AddTableRowField(
        ICollection<MarkdownNativeBlockSourceField> fields,
        MarkdownNativeTableBlock table,
        MarkdownNativeTableRow? row,
        ref int rowIndex) {
        if (row == null) {
            return;
        }

        if (row.SourceSpan.HasValue) {
            fields.Add(new MarkdownNativeBlockSourceField("tableRow", row.Markdown, row.SourceSpan.Value, table, rowIndex));
        }

        rowIndex++;
    }

    private static void AddTableCellFields(
        ICollection<MarkdownNativeBlockSourceField> fields,
        MarkdownNativeTableBlock table,
        IReadOnlyList<MarkdownNativeTableCell> cells,
        ref int cellIndex) {
        if (cells == null || cells.Count == 0) {
            return;
        }

        for (var i = 0; i < cells.Count; i++) {
            var cell = cells[i];
            if (cell.SourceSpan.HasValue) {
                fields.Add(new MarkdownNativeBlockSourceField("tableCell", cell.Markdown, cell.SourceSpan.Value, table, cellIndex));
            }

            cellIndex++;
        }
    }

    private static int GetTableSourceFieldSortWeight(string name) {
        if (string.Equals(name, "tablePipe", StringComparison.OrdinalIgnoreCase)) {
            return 0;
        }

        if (string.Equals(name, "tableCell", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(name, "alignmentCell", StringComparison.OrdinalIgnoreCase)) {
            return 1;
        }

        return 2;
    }

    private static bool IsNarrowerSourceSpan(MarkdownSourceSpan candidate, MarkdownSourceSpan current) {
        if (current.Contains(candidate) && !candidate.Contains(current)) {
            return true;
        }

        if (candidate.Contains(current) && !current.Contains(candidate)) {
            return false;
        }

        var candidateLength = GetComparableSourceSpanLength(candidate);
        var currentLength = GetComparableSourceSpanLength(current);
        return candidateLength < currentLength;
    }

    private static int GetComparableSourceSpanLength(MarkdownSourceSpan span) {
        if (span.StartOffset.HasValue && span.EndOffset.HasValue) {
            return Math.Max(0, span.EndOffset.Value - span.StartOffset.Value);
        }

        if (span.StartColumn.HasValue && span.EndColumn.HasValue) {
            var lineDistance = Math.Max(0, span.EndLine - span.StartLine);
            return lineDistance * 100000 + Math.Max(0, span.EndColumn.Value - span.StartColumn.Value);
        }

        return Math.Max(0, span.EndLine - span.StartLine) * 100000;
    }

    private static IEnumerable<MarkdownNativeBlockSourceField> EnumerateHtmlFields(MarkdownNativeHtmlBlock html) {
        if (!html.IsComment) {
            if (html.OpeningTagSourceSpan.HasValue) {
                yield return new MarkdownNativeBlockSourceField("htmlOpeningTag", html.OpeningTag, html.OpeningTagSourceSpan.Value, html);
            }

            if (html.RawOpeningMarkerSourceSpan.HasValue) {
                yield return new MarkdownNativeBlockSourceField("htmlOpeningMarker", html.OpeningMarker, html.RawOpeningMarkerSourceSpan.Value, html);
            }

            if (html.RawBodySourceSpan.HasValue) {
                yield return new MarkdownNativeBlockSourceField("htmlBody", html.Body, html.RawBodySourceSpan.Value, html);
            }

            if (html.RawClosingMarkerSourceSpan.HasValue) {
                yield return new MarkdownNativeBlockSourceField("htmlClosingMarker", html.ClosingMarker, html.RawClosingMarkerSourceSpan.Value, html);
            }

            if (html.ClosingTagSourceSpan.HasValue) {
                yield return new MarkdownNativeBlockSourceField("htmlClosingTag", html.ClosingTag, html.ClosingTagSourceSpan.Value, html);
            }

            if (html.SourceSpan.HasValue) {
                yield return new MarkdownNativeBlockSourceField("html", html.Html, html.SourceSpan.Value, html);
            }

            yield break;
        }

        if (html.OpeningMarkerSourceSpan.HasValue) {
            yield return new MarkdownNativeBlockSourceField("htmlCommentOpeningMarker", "<!--", html.OpeningMarkerSourceSpan.Value, html);
        }

        if (html.BodySourceSpan.HasValue) {
            yield return new MarkdownNativeBlockSourceField("htmlCommentBody", html.CommentBody, html.BodySourceSpan.Value, html);
        }

        if (html.ClosingMarkerSourceSpan.HasValue) {
            yield return new MarkdownNativeBlockSourceField("htmlCommentClosingMarker", "-->", html.ClosingMarkerSourceSpan.Value, html);
        }

        if (html.SourceSpan.HasValue) {
            yield return new MarkdownNativeBlockSourceField("html", html.Html, html.SourceSpan.Value, html);
        }
    }

    private static IEnumerable<MarkdownNativeBlockSourceField> EnumerateListFields(MarkdownNativeListBlock list) {
        for (var i = 0; i < list.Items.Count; i++) {
            var item = list.Items[i];
            if (item.MarkerSourceSpan.HasValue) {
                yield return new MarkdownNativeBlockSourceField("listMarker", item.MarkerText, item.MarkerSourceSpan.Value, list, i);
            }

            if (item.TaskMarkerSourceSpan.HasValue) {
                yield return new MarkdownNativeBlockSourceField("taskMarker", item.TaskMarkerText, item.TaskMarkerSourceSpan.Value, list, i);
            }

            if (!item.Item.Attributes.IsEmpty) {
                var sourceSpan = MarkdownGenericAttributeSourceSpans.GetSourceSpan(item.Item);
                if (sourceSpan.HasValue) {
                    yield return new MarkdownNativeBlockSourceField(
                        "attributes",
                        MarkdownGenericAttributeSourceSpans.GetSourceText(item.Item),
                        sourceSpan.Value,
                        list,
                        i);
                }
            }
        }
    }

    private static IEnumerable<MarkdownNativeBlockSourceField> EnumerateHeadingFields(MarkdownNativeHeadingBlock heading) {
        if (heading.LevelSourceSpan.HasValue) {
            yield return new MarkdownNativeBlockSourceField(
                "level",
                heading.Level.ToString(System.Globalization.CultureInfo.InvariantCulture),
                heading.LevelSourceSpan.Value,
                heading);
        }

        if (heading.TextSourceSpan.HasValue) {
            yield return new MarkdownNativeBlockSourceField("text", heading.Text, heading.TextSourceSpan.Value, heading);
        }

        if (heading.OpeningMarkerSourceSpan.HasValue) {
            yield return new MarkdownNativeBlockSourceField("openingMarker", heading.OpeningMarkerText, heading.OpeningMarkerSourceSpan.Value, heading);
        }

        if (heading.SetextUnderlineMarkerSourceSpan.HasValue) {
            yield return new MarkdownNativeBlockSourceField("setextUnderlineMarker", heading.SetextUnderlineMarkerText, heading.SetextUnderlineMarkerSourceSpan.Value, heading);
        }

        if (heading.ClosingMarkerSourceSpan.HasValue) {
            yield return new MarkdownNativeBlockSourceField("closingMarker", heading.ClosingMarkerText, heading.ClosingMarkerSourceSpan.Value, heading);
        }
    }

    private static IEnumerable<MarkdownNativeBlockSourceField> EnumerateCodeFields(MarkdownNativeCodeBlock code) {
        if (code.OpeningFenceSourceSpan.HasValue) {
            yield return new MarkdownNativeBlockSourceField("openingFence", code.OpeningFence, code.OpeningFenceSourceSpan.Value, code);
        }

        if (code.InfoStringSourceSpan.HasValue) {
            yield return new MarkdownNativeBlockSourceField("infoString", code.InfoString, code.InfoStringSourceSpan.Value, code);
        }

        if (code.AttributeSourceSpan.HasValue) {
            yield return new MarkdownNativeBlockSourceField(
                "attributes",
                MarkdownNativeFenceInfoSourceSpans.GetAttributeSourceText(code.FenceInfo),
                code.AttributeSourceSpan.Value,
                code);
        }

        if (code.ContentSourceSpan.HasValue) {
            yield return new MarkdownNativeBlockSourceField("content", code.Content, code.ContentSourceSpan.Value, code);
        }

        if (code.ClosingFenceSourceSpan.HasValue) {
            yield return new MarkdownNativeBlockSourceField("closingFence", code.ClosingFence, code.ClosingFenceSourceSpan.Value, code);
        }
    }

    private static IEnumerable<MarkdownNativeBlockSourceField> EnumerateVisualFields(MarkdownNativeVisualBlock visual) {
        if (visual.OpeningFenceSourceSpan.HasValue) {
            yield return new MarkdownNativeBlockSourceField("openingFence", visual.OpeningFence, visual.OpeningFenceSourceSpan.Value, visual);
        }

        if (visual.InfoStringSourceSpan.HasValue) {
            yield return new MarkdownNativeBlockSourceField("infoString", visual.InfoString, visual.InfoStringSourceSpan.Value, visual);
        }

        if (visual.AttributeSourceSpan.HasValue) {
            yield return new MarkdownNativeBlockSourceField(
                "attributes",
                MarkdownNativeFenceInfoSourceSpans.GetAttributeSourceText(visual.FenceInfo),
                visual.AttributeSourceSpan.Value,
                visual);
        }

        if (visual.ContentSourceSpan.HasValue) {
            yield return new MarkdownNativeBlockSourceField("content", visual.Content, visual.ContentSourceSpan.Value, visual);
        }

        if (visual.ClosingFenceSourceSpan.HasValue) {
            yield return new MarkdownNativeBlockSourceField("closingFence", visual.ClosingFence, visual.ClosingFenceSourceSpan.Value, visual);
        }
    }

    private static IEnumerable<MarkdownNativeBlockSourceField> EnumerateImageFields(MarkdownNativeImageBlock image) {
        if (image.AltSourceSpan.HasValue) {
            yield return new MarkdownNativeBlockSourceField("alt", image.Alt, image.AltSourceSpan.Value, image);
        }

        if (image.SourceSourceSpan.HasValue) {
            yield return new MarkdownNativeBlockSourceField("source", image.Source, image.SourceSourceSpan.Value, image);
        }

        if (image.TitleSourceSpan.HasValue) {
            yield return new MarkdownNativeBlockSourceField("title", image.Title, image.TitleSourceSpan.Value, image);
        }

        if (image.HyperlinkSourceSpan.HasValue) {
            yield return new MarkdownNativeBlockSourceField("linkUrl", image.Hyperlink, image.HyperlinkSourceSpan.Value, image);
        }

        if (image.LinkTitleSourceSpan.HasValue) {
            yield return new MarkdownNativeBlockSourceField("linkTitle", image.LinkTitle, image.LinkTitleSourceSpan.Value, image);
        }
    }

    private static IEnumerable<MarkdownNativeBlockSourceField> EnumerateFrontMatterFields(MarkdownNativeFrontMatterBlock frontMatter) {
        if (frontMatter.OpeningFenceSourceSpan.HasValue) {
            yield return new MarkdownNativeBlockSourceField("openingFence", frontMatter.FrontMatter.FenceText, frontMatter.OpeningFenceSourceSpan.Value, frontMatter);
        }

        for (var i = 0; i < frontMatter.Entries.Count; i++) {
            var entry = frontMatter.Entries[i];
            if (entry.SourceSpan.HasValue) {
                yield return new MarkdownNativeBlockSourceField("frontMatterEntry", null, entry.SourceSpan.Value, frontMatter, i);
            }

            if (entry.KeySourceSpan.HasValue) {
                yield return new MarkdownNativeBlockSourceField("frontMatterKey", entry.Key, entry.KeySourceSpan.Value, frontMatter, i);
            }

            if (entry.ValueSourceSpan.HasValue) {
                yield return new MarkdownNativeBlockSourceField("frontMatterValue", FrontMatterBlock.FormatValue(entry.Value), entry.ValueSourceSpan.Value, frontMatter, i);
            }
        }

        if (frontMatter.BodySourceSpan.HasValue) {
            yield return new MarkdownNativeBlockSourceField("frontMatterBody", frontMatter.RawText, frontMatter.BodySourceSpan.Value, frontMatter);
        }

        if (frontMatter.ClosingFenceSourceSpan.HasValue) {
            yield return new MarkdownNativeBlockSourceField("closingFence", frontMatter.FrontMatter.FenceText, frontMatter.ClosingFenceSourceSpan.Value, frontMatter);
        }
    }

    private static IEnumerable<MarkdownNativeBlockSourceField> EnumerateDefinitionListFields(MarkdownNativeDefinitionListBlock definitionList) {
        var termIndex = 0;
        var definitionIndex = 0;
        for (var groupIndex = 0; groupIndex < definitionList.Groups.Count; groupIndex++) {
            var group = definitionList.Groups[groupIndex];
            if (group.SourceSpan.HasValue) {
                yield return new MarkdownNativeBlockSourceField("definitionGroup", null, group.SourceSpan.Value, definitionList, groupIndex);
            }

            for (var termOffset = 0; termOffset < group.Terms.Count; termOffset++) {
                var term = group.Terms[termOffset];
                if (term.SourceSpan.HasValue) {
                    yield return new MarkdownNativeBlockSourceField("definitionTerm", term.Text, term.SourceSpan.Value, definitionList, termIndex);
                }

                if (!term.TermObject.Attributes.IsEmpty) {
                    var sourceSpan = MarkdownGenericAttributeSourceSpans.GetSourceSpan(term.TermObject);
                    if (sourceSpan.HasValue) {
                        yield return new MarkdownNativeBlockSourceField(
                            "attributes",
                            MarkdownGenericAttributeSourceSpans.GetSourceText(term.TermObject),
                            sourceSpan.Value,
                            definitionList,
                            termIndex);
                    }
                }

                termIndex++;
            }

            for (var definitionOffset = 0; definitionOffset < group.Definitions.Count; definitionOffset++) {
                var marker = FindDefinitionMarkerNode(group.SyntaxNode, definitionOffset);
                if (marker?.SourceSpan is { } markerSpan) {
                    yield return new MarkdownNativeBlockSourceField("definitionMarker", marker.Literal ?? ":", markerSpan, definitionList, definitionIndex);
                }

                var definition = group.Definitions[definitionOffset];
                if (definition.SourceSpan.HasValue) {
                    yield return new MarkdownNativeBlockSourceField("definitionBody", definition.Markdown, definition.SourceSpan.Value, definitionList, definitionIndex);
                }

                foreach (var field in EnumerateDefinitionListDefinitionSubfields(definition, definitionList, definitionIndex)) {
                    yield return field;
                }

                definitionIndex++;
            }
        }
    }

    private static IEnumerable<MarkdownNativeBlockSourceField> EnumerateDefinitionListDefinitionSubfields(
        MarkdownNativeDefinitionListDefinition definition,
        MarkdownNativeDefinitionListBlock definitionList,
        int definitionIndex) {
        var fields = new List<MarkdownNativeBlockSourceField>();
        for (var blankIndex = 0; blankIndex < definition.BlankLineSourceSpans.Count; blankIndex++) {
            fields.Add(new MarkdownNativeBlockSourceField(
                        "definitionBlankLine",
                        string.Empty,
                        definition.BlankLineSourceSpans[blankIndex],
                        definitionList,
                        definitionIndex));
        }

        for (var indentIndex = 0; indentIndex < definition.ContinuationIndentSourceSpans.Count; indentIndex++) {
            fields.Add(new MarkdownNativeBlockSourceField(
                "definitionContinuationIndent",
                null,
                definition.ContinuationIndentSourceSpans[indentIndex],
                definitionList,
                definitionIndex));
        }

        foreach (var field in fields
            .OrderBy(field => field.SourceSpan.StartLine)
            .ThenBy(field => field.SourceSpan.StartColumn)
            .ThenBy(field => field.SourceSpan.EndLine)
            .ThenBy(field => field.SourceSpan.EndColumn)) {
            yield return field;
        }
    }

    private static MarkdownSyntaxNode? FindDefinitionMarkerNode(MarkdownSyntaxNode? groupNode, int definitionIndex) {
        if (groupNode == null || definitionIndex < 0 || groupNode.Children.Count == 0) {
            return null;
        }

        var currentIndex = 0;
        for (var i = 0; i < groupNode.Children.Count; i++) {
            if (groupNode.Children[i].Kind != MarkdownSyntaxKind.DefinitionMarker) {
                continue;
            }

            if (currentIndex == definitionIndex) {
                return groupNode.Children[i];
            }

            currentIndex++;
        }

        return null;
    }
}

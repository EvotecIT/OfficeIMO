using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>
    /// Whether a note can be laid out in a frame narrower than its section. Pictures and tables keep their width, so they have to fit.
    /// </summary>
    private static bool FitsNativePageNoteFrame(OfficeXmlNode note, WordSection section, NativeDocumentDefaults defaults, double frameWidth) => note.DescendantElements().All(element =>
        element.IsW("tbl") ? GetNativeFixedNoteTableWidth(section, defaults, element) <= frameWidth + .001D : !element.IsW("drawing") ||
            element.DescendantElements().Where(extent => extent.Is(WordXml.Wp, "extent")).All(extent =>
                WordXml.ParseInt64(extent.Attr("cx")) is long width && width / 12700D <= frameWidth + .001D));

    /// <summary>The width of a table that does not depend on its frame or its text, from the left edge of the frame; otherwise infinity.</summary>
    private static double GetNativeFixedNoteTableWidth(WordSection section, NativeDocumentDefaults defaults, OfficeXmlNode table) {
        OfficeXmlNode properties = table.WChild("tblPr");
        WordTable view = section._document.ReadOnlyTableView(table);
        NativeTableStyleDefaults style = GetNativeTableStyleDefaults(view, defaults, ignoreFallbackTableStyle: false);
        OfficeXmlNode width = properties.WChild("tblW");
        if (width.IsNone || ResolveNativeTablePreferredWidthType(width) is not ("dxa" or "pct" or "auto")) width = style.PreferredWidth;
        if (properties.WChild("tblLayout").WAttr("type") != "fixed" || ResolveNativeTablePreferredWidthType(width) == "pct" ||
            table.ModelDescendants("tcW").Any(cell => cell.WAttr("type") == "pct") || table.ModelDescendants("tbl").Any()) return double.PositiveInfinity;
        double indent = GetNativeTableLeftIndent(properties.WChild("tblInd")) ?? style.LeftIndent ?? 0D;
        double preferred = GetNativeTablePreferredWidth(width, null) ?? 0D;
        double grid = TableLayoutCache.GetLayout(view).ColumnWidths.Sum(column => (double)column);
        return Math.Max(0D, indent) + Math.Max(preferred, grid);
    }

    // Endnotes continue over pages of ordinary flow only, without canvas or non-flow table peers.
    private static string? GetNativePageFootnoteElementProfileGap(IEnumerable<WordElement> source,
        WordPdfExportOptions? options, int structuredDepth, int tableDepth) {
        foreach (WordElement element in CollapseNativeParagraphElements(source)) {
            options?.CancellationToken.ThrowIfCancellationRequested();
            if (element is WordStructuredDocumentTag structured) {
                EnsureNativeStructuredDocumentTagDepth(structuredDepth);
                if (TryGetNativeReplacingPropertyValue(structured.Document, structured.SdtBlockNode(), out _)) continue;
                string? gap = GetNativePageFootnoteElementProfileGap(GetNativeStructuredBlockElements(
                    structured.Document, structured.SdtBlockNode()), options, structuredDepth + 1, tableDepth);
                if (gap != null) return gap;
            } else if (element is WordCoverPage cover) {
                EnsureNativeStructuredDocumentTagDepth(structuredDepth);
                if (cover.SdtBlockNode().WChild("sdtContent") is { Exists: true } content &&
                    HasNativeVmlCoverDrawing(content))
                    return "The document body contains a cover-page canvas, outside the current page-note body profile.";
                string? gap = GetNativePageFootnoteElementProfileGap(GetNativeStructuredBlockElements(
                    cover.Document, cover.SdtBlockNode()), options, structuredDepth + 1, tableDepth);
                if (gap != null) return gap;
            } else if (element is WordTable table) {
                EnsureNativeTableDepth(tableDepth);
                bool configured = options?.PdfOptions?.HasExplicitDefaultTableStyle == true;
                PdfCore.PdfTableStyle style = ResolveNativeWordTableStyle(table, configured) ?? CreateNativeDefaultTableStyle(options);
                if (table.PropertiesNode().WChild("tblpPr").Exists || style.Position != null || !style.ConsumesVerticalFlow)
                    return "The document body contains a floating or non-flow table, outside the current page-note body profile.";
                foreach (WordTableRow row in table.Rows)
                    foreach (WordTableCell cell in row.Cells) {
                        string? gap = GetNativePageFootnoteElementProfileGap(EnumerateNativeTableCellElements(cell),
                            options, structuredDepth, tableDepth + 1);
                        if (gap != null) return gap;
                    }
            } else if (element is WordParagraph paragraph && paragraph.Node().Parent.AncestorOrSelf(WordXml.W, "tc").IsNone) {
                if (CanRenderNativeParagraphFrame(paragraph) &&
                    ResolveNativeParagraphFrame(paragraph).WAttr("wrap") != "notBeside")
                    return "The document body contains a floating paragraph frame, outside the current page-note body profile.";
                // Anchored drawings paint with their paragraph and leave the note area alone. Text boxes that keep the
                // bounded flow are built from panels and rows, which page notes do not follow.
                List<WordParagraph> runs = GetNativeRuns(paragraph, includeInlineContentControls: true)
                    .Where(run => !IsNativeHiddenTextRun(run, paragraph)).ToList();
                if (GetNativeVisibleTextBoxes(paragraph, runs).Count > 0 && !CanPlaceNativeBodyTextBoxes(paragraph._document, options))
                    return "The document body contains text boxes that stay in its flow, outside the current page-note body profile.";
            }
        }
        return null;
    }

    // The narrowest frame that can hold a part of a section's notes, or null where all of them have its full width. A section
    // that starts a page finishes the notes before it; continuous sections can share a page and pass on the rest of a note.
    private static double?[] FindNativeNarrowFootnoteFrames(IReadOnlyList<WordSection> sections, WordPdfExportOptions? options) {
        var result = new double?[sections.Count];
        for (int start = 0, end; start < sections.Count; start = end) {
            for (end = start + 1; end < sections.Count && SharesPage(sections[end - 1], sections[end]); end++) { }
            // The first notes replace the unused columns of the text before them where they ask for columns of their own.
            int first = start;
            // Where all notes ask for columns of their own, they never use the text columns of a section without notes.
            bool usesTextColumns = true;
            if (end - start > 1 && sections.Skip(start).Take(end - start).Any(section => GetNativeNoteColumnCount(section) > 0)) {
                while (first < end && !HasFootnotes(sections[first])) first++;
                usesTextColumns = first == end || sections.Skip(first).Take(end - first).Any(section => GetNativeNoteColumnCount(section) == 0 && HasFootnotes(section));
                if (first == end || GetNativeNoteColumnCount(sections[first]) == 0) first = start;
            }
            // Columns of their own divide the margins of the section that starts the page, which can be any section up to the one of the note.
            double narrowest = double.PositiveInfinity, pageWidth = double.PositiveInfinity;
            for (int index = start; index < end; index++) {
                double width = GetNativeFootnoteSectionWidth(sections[index], options);
                pageWidth = Math.Min(pageWidth, width);
                if (index < first) continue;
                // Only a note of the section itself can ask for the section's note columns.
                int noteColumns = GetNativeNoteColumnCount(sections[index]);
                if (noteColumns > 0 && HasFootnotes(sections[index])) narrowest = Math.Min(narrowest, PdfCore.PdfFootnoteOptions.GetNoteColumns(pageWidth, noteColumns).Width);
                else if (usesTextColumns) narrowest = Math.Min(narrowest, GetNativeNarrowestTextColumn(sections[index], width));
            }
            for (int index = first; index < end; index++) {
                double width = GetNativeFootnoteSectionWidth(sections[index], options);
                result[index] = narrowest < width && !NativeDoubleEquals(narrowest, width) ? narrowest : null;
            }
        }
        return result;

        static bool HasFootnotes(WordSection section) => EnumerateNativeNoteParagraphs(CollapseNativeParagraphElements(section.Elements))
            .SelectMany(paragraph => EnumerateNativeVisibleNoteReferences(paragraph)).Any(reference => reference.IsW("footnoteReference"));

        // Another page size starts a new page, whatever the break asks for.
        bool SharesPage(WordSection before, WordSection section) {
            if (section.BreakType != WordSectionBreakType.Continuous) return false;
            OfficePageSize first = GetNativePageSize(before, options), second = GetNativePageSize(section, options);
            return Math.Abs(first.Width.ToPoints() - second.Width.ToPoints()) < .01D && Math.Abs(first.Height.ToPoints() - second.Height.ToPoints()) < .01D;
        }
    }

    /// <summary>The number of columns that a section asks for its notes. Zero follows the text, as the layout of Word 2010 or earlier always does.</summary>
    private static int GetNativeNoteColumnCount(WordSection section) => UsesModernNativeWordLayout(section._document) &&
        WordXml.ParseInt32(section.SectionNode.Child(WordXml.W15, "footnoteColumns").WAttr("val")) is int count ? Math.Max(0, Math.Min(count, MaximumNativeNoteColumns)) : 0;

    // As many as a section can have text columns. Word itself offers four.
    private const int MaximumNativeNoteColumns = 45;

    private static double GetNativeNarrowestTextColumn(WordSection section, double sectionWidth) {
        int count = section.ColumnCount ?? 1;
        if (count <= 1) return sectionWidth;
        IReadOnlyList<WordSectionColumn> columns = section.ColumnDefinitions;
        if (columns.Count > 0) return columns.Min(column => column.Width.ToPoints());
        double gap = section.ColumnsSpace is OfficeLength spacing && spacing >= OfficeLength.Zero ? spacing.ToPoints() : 36D;
        return (sectionWidth - gap * (count - 1)) / count;
    }

    private static double GetNativeFootnoteSectionWidth(WordSection section, WordPdfExportOptions? options) {
        global::OfficeIMO.OfficeInsets margins = GetNativeMargins(section, options, (0D, 0D));
        return Math.Max(1D, GetNativePageSize(section, options).Width.ToPoints() - margins.Left.ToPoints() - margins.Right.ToPoints());
    }
}

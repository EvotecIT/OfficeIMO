using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>
    /// Whether a note can be laid out in a frame narrower than its section. Pictures and tables keep their width, so they have to fit.
    /// </summary>
    private static bool FitsNativePageNoteFrame(OfficeXmlNode note, WordSection section, double frameWidth) => note.DescendantElements().All(element =>
        element.IsW("tbl") ? GetNativeFixedNoteTableWidth(section, element) <= frameWidth + .001D : !element.IsW("drawing") ||
            element.DescendantElements().Where(extent => extent.Is(WordXml.Wp, "extent")).All(extent =>
                WordXml.ParseInt64(extent.Attr("cx")) is long width && width / 12700D <= frameWidth + .001D));

    /// <summary>The width of a table that does not depend on its frame or its text, from the left edge of the frame; otherwise infinity.</summary>
    private static double GetNativeFixedNoteTableWidth(WordSection section, OfficeXmlNode table) {
        OfficeXmlNode properties = table.WChild("tblPr");
        if (properties.WChild("tblLayout").WAttr("type") != "fixed" || properties.WChild("tblW").WAttr("type") == "pct" ||
            table.ModelDescendants("tcW").Any(width => width.WAttr("type") == "pct") || table.ModelDescendants("tbl").Any()) return double.PositiveInfinity;
        double indent = WordXml.ParseInt64(properties.WChild("tblInd").WAttr("w")) is long start ? start / 20D : 0D;
        double preferred = WordXml.ParseInt64(properties.WChild("tblW").WAttr("w")) is long width ? width / 20D : 0D;
        double grid = TableLayoutCache.GetLayout(section._document.ReadOnlyTableView(table)).ColumnWidths.Sum(column => (double)column);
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
            double narrowest = double.PositiveInfinity;
            for (end = start; end < sections.Count && (end == start || sections[end].BreakType == WordSectionBreakType.Continuous); end++)
                narrowest = Math.Min(narrowest, GetNativeNarrowestNoteFrame(sections[end], GetNativeFootnoteSectionWidth(sections[end], options)));
            for (int index = start; index < end; index++) {
                double width = GetNativeFootnoteSectionWidth(sections[index], options);
                result[index] = narrowest < width && !NativeDoubleEquals(narrowest, width) ? narrowest : null;
            }
        }
        return result;
    }

    /// <summary>The number of columns that a section asks for its notes. Zero follows the text, as the layout of Word 2010 or earlier always does.</summary>
    private static int GetNativeNoteColumnCount(WordSection section) => UsesModernNativeWordLayout(section._document) &&
        WordXml.ParseInt32(section.SectionNode.Child(WordXml.W15, "footnoteColumns").WAttr("val")) is int count ? Math.Max(0, Math.Min(count, MaximumNativeNoteColumns)) : 0;

    // As many as a section can have text columns. Word itself offers four.
    private const int MaximumNativeNoteColumns = 45;

    private static double GetNativeNarrowestNoteFrame(WordSection section, double sectionWidth) {
        if (GetNativeNoteColumnCount(section) is int noteColumns and > 0)
            return Math.Max(1D, (sectionWidth - PdfCore.PdfFootnoteOptions.NoteColumnGap * (noteColumns - 1)) / noteColumns);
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

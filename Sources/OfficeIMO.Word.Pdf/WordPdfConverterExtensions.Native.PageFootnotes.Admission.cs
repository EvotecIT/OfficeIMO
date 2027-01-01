using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    // Word 2010 and earlier layout puts a note below the column of its reference, with a separator of its own, and not
    // in an area that the columns share. Select the fallback before attaching any definitions, also when such a section comes later.
    private static string? GetNativePageFootnoteBodyProfileGap(IReadOnlyList<WordSection> sections) =>
        sections.Any(section => (section.ColumnCount ?? 1) > 1 && !UsesModernNativeWordLayout(section._document))
            ? "The document uses the layout of Word 2010 or earlier and contains a multi-column section, where each column has notes of its own." : null;

    /// <summary>What a note cannot hold when it is laid out in a narrower frame than its section: tables and pictures that are made for one width.</summary>
    private static bool FitsNativePageNoteFrame(OfficeXmlNode note, double frameWidth) => note.DescendantElements().All(element =>
        !element.IsW("tbl") && (!element.IsW("drawing") ||
            element.DescendantElements().Where(extent => extent.Is(WordXml.Wp, "extent")).All(extent =>
                WordXml.ParseInt64(extent.Attr("cx")) is long width && width / 12700D <= frameWidth + .001D)));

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

    // The narrowest frame that holds a part of a section's notes, or null where all of them have its full width. A section
    // that starts a page finishes the notes before it; only the continuous sections that follow can receive their remainder.
    private static double?[] FindNativeNarrowFootnoteFrames(IReadOnlyList<WordSection> sections, WordPdfExportOptions? options) {
        var result = new double?[sections.Count];
        double narrowestFollowing = double.PositiveInfinity;
        for (int index = sections.Count - 1; index >= 0; index--) {
            double width = GetNativeFootnoteSectionWidth(sections[index], options);
            double narrowest = Math.Min(narrowestFollowing, GetNativeNarrowestColumnWidth(sections[index], width));
            result[index] = narrowest < width && !NativeDoubleEquals(narrowest, width) ? narrowest : null;
            narrowestFollowing = sections[index].BreakType == WordSectionBreakType.Continuous
                ? Math.Min(narrowest, width) : double.PositiveInfinity;
        }
        return result;
    }

    private static double GetNativeNarrowestColumnWidth(WordSection section, double sectionWidth) {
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

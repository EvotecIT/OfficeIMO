using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    // The PDF owner currently qualifies one single-column body without in-flow text
    // boxes or non-flow table peers. Select the existing Word fallback before attaching any
    // definitions, including when an unsupported peer is in a different section.
    private static string? GetNativePageFootnoteBodyProfileGap(IReadOnlyList<WordSection> sections,
        WordPdfExportOptions? options) {
        foreach (WordSection section in sections) {
            if ((section.ColumnCount ?? 1) > 1)
                return "The document body contains a multi-column section, outside the current page-note body profile.";
            string? gap = GetNativePageFootnoteElementProfileGap(section.Elements, options, 0, 0);
            if (gap != null) return gap;
        }
        return null;
    }

    private static string? GetNativePageFootnoteElementProfileGap(IEnumerable<WordElement> source,
        WordPdfExportOptions? options, int structuredDepth, int tableDepth) {
        foreach (WordElement element in CollapseNativeParagraphElements(source)) {
            options?.CancellationToken.ThrowIfCancellationRequested();
            if (element is WordStructuredDocumentTag structured) {
                EnsureNativeStructuredDocumentTagDepth(structuredDepth);
                if (TryGetNativeStructuredBlockPropertyValue(structured.Document, structured.SdtBlockNode(), out _)) continue;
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

    // A note can continue through every later section. Compare the source with
    // both extremes, since equal adjacent widths can still drift beyond tolerance.
    private static bool[] GetNativeStableFootnoteWidths(IReadOnlyList<WordSection> sections,
        WordPdfExportOptions? options) {
        var stable = new bool[sections.Count];
        double minimum = double.PositiveInfinity;
        double maximum = double.NegativeInfinity;
        for (int index = sections.Count - 1; index >= 0; index--) {
            options?.CancellationToken.ThrowIfCancellationRequested();
            double width = GetNativeFootnoteSectionWidth(sections[index], options);
            minimum = Math.Min(minimum, width);
            maximum = Math.Max(maximum, width);
            stable[index] = NativeDoubleEquals(width, minimum) && NativeDoubleEquals(width, maximum);
        }
        return stable;
    }

    private static double GetNativeFootnoteSectionWidth(WordSection section, WordPdfExportOptions? options) {
        global::OfficeIMO.OfficeInsets margins = GetNativeMargins(section, options, (0D, 0D));
        return Math.Max(1D, GetNativePageSize(section, options).Width.ToPoints() - margins.Left.ToPoints() - margins.Right.ToPoints());
    }
}

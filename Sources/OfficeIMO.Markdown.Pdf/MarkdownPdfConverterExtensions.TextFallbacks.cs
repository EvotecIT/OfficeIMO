using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Markdown.Pdf;

// First-party Markdown to PDF conversion helpers.
public static partial class MarkdownPdfConverterExtensions {
    private static void ApplyMarkdownTextFallbackOptions(PdfCore.PdfCreateOptions pdfOptions, MarkdownPdfExportOptions options, MarkdownDocument document, bool hasResolvedSourceTheme) {
        // Font settings the caller made on the PDF options keep their document font slots.
        bool hasCallerFontConfiguration = pdfOptions.HasDocumentFontConfiguration;
        bool hasExplicitFontFamily = !string.IsNullOrWhiteSpace(pdfOptions.FontFamily);
        if (hasExplicitFontFamily) {
            pdfOptions.TryUseOfficeFontFamily(pdfOptions.FontFamily, pdfOptions.ResourcePolicy.AllowSystemFontEmbedding);
        }

        if (pdfOptions.TextFallbacks == PdfCore.PdfTextFallbackFeatures.None) {
            return;
        }

        PdfCore.PdfTextFallbackFeatures fallbackFeatures = pdfOptions.TextFallbacks;
        fallbackFeatures = PdfCore.PdfTextDiagnostics.ResolveRequiredFallbackFeatures(
            fallbackFeatures,
            EnumerateMarkdownFallbackText(document, options));
        if (fallbackFeatures == PdfCore.PdfTextFallbackFeatures.None) {
            return;
        }

        bool preserveDocumentFontSlots = hasCallerFontConfiguration || hasExplicitFontFamily || hasResolvedSourceTheme;
        bool usesCodeFont = MarkdownDocumentUsesCodeFont(document);
        if (!usesCodeFont) {
            fallbackFeatures &= ~PdfCore.PdfTextFallbackFeatures.MonospaceFont;
        }

        if (preserveDocumentFontSlots) {
            fallbackFeatures &= ~PdfCore.PdfTextFallbackFeatures.DocumentFont;
        }

        PdfCore.PdfTextFallbackFeatures documentAndMonospaceFallbacks =
            fallbackFeatures & (PdfCore.PdfTextFallbackFeatures.DocumentFont | PdfCore.PdfTextFallbackFeatures.MonospaceFont);
        if (documentAndMonospaceFallbacks != PdfCore.PdfTextFallbackFeatures.None) {
            pdfOptions.UseTextFallbacks(
                documentAndMonospaceFallbacks,
                CreateMarkdownReservedFontSlots(pdfOptions, preserveDocumentFontSlots, reserveCourier: false),
                pdfOptions.ResourcePolicy.AllowSystemFontEmbedding,
                preserveDocumentFontSlots);
        }

        PdfCore.PdfTextFallbackFeatures runFallbacks = fallbackFeatures &
            (PdfCore.PdfTextFallbackFeatures.MultilingualFonts | PdfCore.PdfTextFallbackFeatures.SymbolAndEmojiFonts);
        if (runFallbacks != PdfCore.PdfTextFallbackFeatures.None) {
            pdfOptions.UseTextFallbacks(
                runFallbacks,
                CreateMarkdownReservedFontSlots(pdfOptions, preserveDocumentFontSlots, reserveCourier: usesCodeFont),
                pdfOptions.ResourcePolicy.AllowSystemFontEmbedding,
                preserveDocumentFontSlots,
                scriptText: EnumerateMarkdownFallbackText(document, options));
        }
    }

    private static IEnumerable<string?> EnumerateMarkdownFallbackText(MarkdownDocument document, MarkdownPdfExportOptions options) {
        yield return document.ToMarkdown();

        foreach (SemanticFencedBlock semantic in document.DescendantsOfType<SemanticFencedBlock>()) {
            if (!IsChartSemanticFence(semantic) ||
                semantic.Content.IndexOf("\\u", StringComparison.Ordinal) < 0 ||
                !TryCreateChartSnapshot(semantic, options, out OfficeChartSnapshot? snapshot, out _)) {
                continue;
            }

            yield return snapshot!.Title;
            foreach (string category in snapshot.Data.Categories) {
                yield return category;
            }

            foreach (OfficeSeries series in snapshot.Data.Series) {
                yield return series.Name;
            }

            OfficeChartLayout layout = snapshot.Layout;
            yield return layout.CategoryAxisTitle;
            yield return layout.ValueAxisTitle;
            yield return layout.HorizontalAxisDisplayUnitLabel;
            yield return layout.VerticalAxisDisplayUnitLabel;
            yield return layout.DataLabelSeparator;
            yield return layout.DataLabelNumberFormat;
            yield return layout.AxisNumberFormat;
            yield return layout.HorizontalAxisNumberFormat;
            yield return layout.VerticalAxisNumberFormat;
            yield return layout.CategoryAxisNumberFormat;
        }
    }

    private static bool MarkdownDocumentUsesCodeFont(MarkdownDocument document) {
        foreach (IMarkdownBlock block in document.DescendantsAndSelf()) {
            if (MarkdownBlockUsesCodeFont(block)) {
                return true;
            }
        }

        foreach (ListItem item in document.DescendantListItems()) {
            if (InlineSequenceUsesCodeFont(item.Content)) {
                return true;
            }

            for (int paragraphIndex = 0; paragraphIndex < item.AdditionalParagraphs.Count; paragraphIndex++) {
                if (InlineSequenceUsesCodeFont(item.AdditionalParagraphs[paragraphIndex])) {
                    return true;
                }
            }
        }

        return false;
    }

    private static bool MarkdownBlockUsesCodeFont(IMarkdownBlock block) {
        switch (block) {
            case CodeBlock:
            case SemanticFencedBlock:
                return true;
            case ParagraphBlock paragraph:
                return InlineSequenceUsesCodeFont(paragraph.Inlines);
            case HeadingBlock heading:
                return InlineSequenceUsesCodeFont(heading.Inlines);
            case CalloutBlock callout:
                return InlineSequenceUsesCodeFont(callout.TitleInlines);
            case DetailsBlock details:
                return details.Summary != null && InlineSequenceUsesCodeFont(details.Summary.Inlines);
            case DefinitionListBlock definitionList:
                return DefinitionListUsesCodeFont(definitionList);
            case TableBlock table:
                return TableUsesCodeFont(table);
            default:
                return false;
        }
    }

    private static bool DefinitionListUsesCodeFont(DefinitionListBlock definitionList) {
        IReadOnlyList<DefinitionListInlineItem> items = definitionList.InlineItems;
        for (int i = 0; i < items.Count; i++) {
            if (InlineSequenceUsesCodeFont(items[i].Term) ||
                InlineSequenceUsesCodeFont(items[i].Definition)) {
                return true;
            }
        }

        return false;
    }

    private static bool TableUsesCodeFont(TableBlock table) {
        IReadOnlyList<InlineSequence> headers = table.HeaderInlines;
        for (int i = 0; i < headers.Count; i++) {
            if (InlineSequenceUsesCodeFont(headers[i])) {
                return true;
            }
        }

        IReadOnlyList<IReadOnlyList<InlineSequence>> rows = table.RowInlines;
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
            IReadOnlyList<InlineSequence> row = rows[rowIndex];
            for (int columnIndex = 0; columnIndex < row.Count; columnIndex++) {
                if (InlineSequenceUsesCodeFont(row[columnIndex])) {
                    return true;
                }
            }
        }

        return false;
    }

    private static bool InlineSequenceUsesCodeFont(InlineSequence sequence) {
        for (int i = 0; i < sequence.Nodes.Count; i++) {
            if (InlineUsesCodeFont(sequence.Nodes[i])) {
                return true;
            }
        }

        return false;
    }

    private static bool InlineUsesCodeFont(IMarkdownInline inline) {
        switch (inline) {
            case CodeSpanInline:
                return true;
            case IInlineContainerMarkdownInline container when container.NestedInlines != null:
                return InlineSequenceUsesCodeFont(container.NestedInlines);
            default:
                return false;
        }
    }

    private static IReadOnlyList<PdfCore.PdfStandardFont> CreateMarkdownReservedFontSlots(PdfCore.PdfCreateOptions pdfOptions, bool includeDocumentFontSlots, bool reserveCourier) {
        var slots = new List<PdfCore.PdfStandardFont>();
        if (reserveCourier) {
            slots.Add(PdfCore.PdfStandardFont.Courier);
        }

        if (includeDocumentFontSlots) {
            slots.Add(pdfOptions.DefaultFont);
            slots.Add(pdfOptions.PageSetup.Header.StandardFont);
            slots.Add(pdfOptions.PageSetup.Footer.StandardFont);
        }

        return slots;
    }
}

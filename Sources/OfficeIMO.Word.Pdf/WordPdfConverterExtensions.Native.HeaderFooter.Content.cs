using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        private static void ApplyNativeHeaderFooterPageNumberStyle(PdfCore.PdfPageBuilder page, params NativeHeaderFooterText?[] parts) {
            // Fields that differ in format, or that leave out the dashes of their section, each keep their own.
            List<PdfCore.PdfPageNumberStyle?> fields = parts.SelectMany(part => part?.PageNumberStyles ?? Enumerable.Empty<PdfCore.PdfPageNumberStyle?>()).Distinct().ToList();
            if (fields.Count > 1 || page.Options.PageNumberInDashes && fields.Any(field => field.HasValue)) {
                foreach (NativeHeaderFooterText? part in parts) part?.KeepFieldNumberFormats();
                return;
            }

            PdfCore.PdfPageNumberStyle? style = null;
            foreach (NativeHeaderFooterText? part in parts) {
                if (part?.PageNumberStyle == null) {
                    continue;
                }

                if (style.HasValue && style.Value != part.PageNumberStyle.Value) {
                    return;
                }

                style = part.PageNumberStyle.Value;
            }

            if (style.HasValue) {
                page.PageNumberStyle(style.Value);
            }
        }

        private static NativeHeaderFooterText? WithNativeFooterPageNumber(NativeHeaderFooterText? footer, bool includePageNumber, string pageNumberFormat) {
            if (!includePageNumber) {
                return footer;
            }

            if (footer?.HasPageTokens == true) {
                return footer;
            }

            NativeHeaderFooterText result = footer?.Clone() ?? new NativeHeaderFooterText();
            result.AppendRight(pageNumberFormat);
            return result;
        }

        private static NativeHeaderFooterText? GetNativeHeaderFooterText(WordHeaderFooter? headerFooter, IReadOnlyDictionary<WordParagraph, (int Level, string Marker)> listMarkers, NativeFontMap? nativeFontMap = null, WordPdfExportOptions? options = null) {
            if (headerFooter == null) {
                return null;
            }

            ValidateNativeHeaderFooterTextBoxNesting(headerFooter);
            var parts = new NativeHeaderFooterText();
            List<WordElement> elements = CollapseNativeParagraphElements(ExpandNativeHeaderFooterStructuredBlocks(headerFooter)).ToList();
            int rejectedJoinUntil = -1;
            for (int index = 0; index < elements.Count; index++) {
                WordElement element = elements[index];
                switch (element) {
                    case WordParagraph paragraph:
                        if (TryAddNativeHeaderFooterJoinedParagraphText(parts, elements, ref index, ref rejectedJoinUntil, listMarkers, nativeFontMap, options)) break;
                        AddNativeHeaderFooterParagraphText(parts, paragraph, listMarkers, nativeFontMap: nativeFontMap);
                        break;
                    case WordTable table:
                        AddNativeHeaderFooterTableText(parts, table, listMarkers, nativeFontMap, options);
                        break;
                    case WordHyperlink link when !string.IsNullOrWhiteSpace(link.Text):
                        parts.AppendLeft(link.Text);
                        break;
                }
            }

            // This projection holds text only, so a bullet picture becomes its text marker. The options are only
            // given when the projection is what the page shows.
            if (options != null)
                foreach (OfficeXmlNode source in EnumerateNativeRunningStoryParagraphs(headerFooter))
                    if (WordDocumentTraversal.GetListInfo(headerFooter.Document.ParagraphView(source))?.PictureBulletId is { } pictureBulletId)
                        nativeFontMap?.PictureBullets?.ReportTextFallback(pictureBulletId);
            return parts.HasContent ? parts : null;
        }

        // Page-number galleries and other paragraph-only block content controls
        // contribute their paragraphs to the flat header/footer projection.
        private static List<WordElement> ExpandNativeHeaderFooterStructuredBlocks(WordHeaderFooter headerFooter) {
            return headerFooter.Elements.SelectMany(Expand).ToList();

            // A control can hold other controls at any depth, and a page number in any of them counts.
            IEnumerable<WordElement> Expand(WordElement element) =>
                element is WordStructuredDocumentTag tag && tag.SdtBlockNode() is { Exists: true } block &&
                IsNativeParagraphOnlyRunningBlock(block)
                    ? GetNativeStructuredBlockElements(headerFooter.Document, block).SelectMany(Expand)
                    : new[] { element };
        }

        private static void AddNativeHeaderFooterTableText(NativeHeaderFooterText parts, WordTable table, IReadOnlyDictionary<WordParagraph, (int Level, string Marker)> listMarkers, NativeFontMap? nativeFontMap, WordPdfExportOptions? options) {
            foreach (WordTableRow row in table.Rows) {
                IReadOnlyList<WordTableCell> cells = row.Cells;
                if (cells.Count == 1) {
                    AddNativeHeaderFooterTableCellText(parts, cells[0], NativeHeaderFooterZone.Left, listMarkers, nativeFontMap, options);
                    continue;
                }

                for (int cellIndex = 0; cellIndex < cells.Count; cellIndex++) {
                    NativeHeaderFooterZone zone = cellIndex == 0
                        ? NativeHeaderFooterZone.Left
                        : cellIndex == cells.Count - 1
                            ? NativeHeaderFooterZone.Right
                            : NativeHeaderFooterZone.Center;

                    AddNativeHeaderFooterTableCellText(parts, cells[cellIndex], zone, listMarkers, nativeFontMap, options);
                }
            }
        }

        private static void AddNativeHeaderFooterTableCellText(NativeHeaderFooterText parts, WordTableCell cell, NativeHeaderFooterZone zone, IReadOnlyDictionary<WordParagraph, (int Level, string Marker)> listMarkers, NativeFontMap? nativeFontMap, WordPdfExportOptions? options) {
            List<WordParagraph> paragraphs = EnumerateNativeTableCellParagraphs(cell).ToList();
            int lastContentIndex = -1;
            for (int index = 0; index < paragraphs.Count; index++) {
                string? text = GetNativeHeaderFooterParagraphText(paragraphs[index], listMarkers, out _);
                if (!string.IsNullOrWhiteSpace(text)) lastContentIndex = index;
            }

            List<WordElement> elements = paragraphs.Take(lastContentIndex + 1).Cast<WordElement>().ToList();
            int rejectedJoinUntil = -1;
            for (int index = 0; index <= lastContentIndex; index++) {
                if (TryAddNativeHeaderFooterJoinedParagraphText(parts, elements, ref index, ref rejectedJoinUntil, listMarkers, nativeFontMap, options, zone)) continue;
                AddNativeHeaderFooterParagraphText(parts, paragraphs[index], listMarkers, zone, nativeFontMap);
            }
        }

    }
}

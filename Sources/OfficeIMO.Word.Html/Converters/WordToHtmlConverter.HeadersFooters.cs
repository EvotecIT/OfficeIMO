using AngleSharp.Dom;
using System.Globalization;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        private delegate void AppendWordParagraphHtml(IElement parent, WordParagraph paragraph);

        private delegate void AppendWordTableHtml(IElement parent, WordTable table);

        private static void AppendHeaderFooterRegions(
            IDocument htmlDoc,
            IElement parent,
            WordSection section,
            int sectionIndex,
            bool headers,
            AppendWordParagraphHtml appendParagraph,
            AppendWordTableHtml appendTable,
            Action resetParagraphFlow,
            WordHtmlExportOptions options,
            CancellationToken cancellationToken) {
            if (!options.IncludeHeadersAndFooters) {
                return;
            }

            // Word shows a first-page variant only when the section has a different first page, and even-page
            // variants only when the document has different odd and even pages; a part left over from an
            // earlier setting is not shown. A section with no reference of its own shows the previous
            // section's header or footer of that kind.
            bool firstPage = section.PageSetup.DifferentFirstPage;
            bool evenPages = section.DocumentOddEvenSettingEnabled;
            if (headers) {
                AppendHeaderFooterRegion(htmlDoc, parent, section.ResolveDefaultHeader(), "header", "default", sectionIndex, appendParagraph, appendTable, resetParagraphFlow, options, cancellationToken);
                if (firstPage) {
                    AppendHeaderFooterRegion(htmlDoc, parent, section.ResolveFirstHeader(), "header", "first", sectionIndex, appendParagraph, appendTable, resetParagraphFlow, options, cancellationToken);
                }
                if (evenPages) {
                    AppendHeaderFooterRegion(htmlDoc, parent, section.ResolveEvenHeader(), "header", "even", sectionIndex, appendParagraph, appendTable, resetParagraphFlow, options, cancellationToken);
                }
            } else {
                AppendHeaderFooterRegion(htmlDoc, parent, section.ResolveDefaultFooter(), "footer", "default", sectionIndex, appendParagraph, appendTable, resetParagraphFlow, options, cancellationToken);
                if (firstPage) {
                    AppendHeaderFooterRegion(htmlDoc, parent, section.ResolveFirstFooter(), "footer", "first", sectionIndex, appendParagraph, appendTable, resetParagraphFlow, options, cancellationToken);
                }
                if (evenPages) {
                    AppendHeaderFooterRegion(htmlDoc, parent, section.ResolveEvenFooter(), "footer", "even", sectionIndex, appendParagraph, appendTable, resetParagraphFlow, options, cancellationToken);
                }
            }
        }

        private static void AppendHeaderFooterRegion(
            IDocument htmlDoc,
            IElement parent,
            WordHeaderFooter? headerFooter,
            string tagName,
            string type,
            int sectionIndex,
            AppendWordParagraphHtml appendParagraph,
            AppendWordTableHtml appendTable,
            Action resetParagraphFlow,
            WordHtmlExportOptions options,
            CancellationToken cancellationToken) {
            if (headerFooter == null) return;
            IReadOnlyList<WordElement> stored = headerFooter.Elements;
            IReadOnlyList<WordElement> elements = WordDocumentTraversal.ExpandBlockContentControls(stored, cancellationToken, includeGalleries: true);
            if (!HasRenderableHeaderFooterContent(elements)) {
                return;
            }

            OfficeXmlNode contentRoot = headerFooter.Node();
            if (contentRoot.Exists) {
                ReserveOutputCharacters(
                    htmlDoc,
                    MeasureOutputContentCharacters(contentRoot, options.TrackedChangePolicy),
                    "Repeated Word header or footer content exceeds the configured HTML output-character limit before DOM construction.",
                    "HeaderFooter:" + tagName + ":" + type + ":section-" + sectionIndex.ToString(CultureInfo.InvariantCulture));
            }

            var element = CreateOutputElement(htmlDoc, tagName);
            var kind = string.Equals(tagName, "header", StringComparison.OrdinalIgnoreCase) ? "header" : "footer";
            SetOutputAttribute(element, "class", $"word-{kind} word-{kind}-{type}", "HeaderFooter:class");
            SetOutputAttribute(element, "data-section-index", sectionIndex.ToString(CultureInfo.InvariantCulture), "HeaderFooter:section-index");
            SetOutputAttribute(element, "data-type", type, "HeaderFooter:type");

            resetParagraphFlow();
            // Elements holds one object per run or content control of a paragraph, and each one writes the whole paragraph.
            // The one that carries the paragraph's bookmark is preferred, as in the document body.
            var appendedParagraphs = new HashSet<WordParagraph>(ParagraphElementComparer.Instance);
            if (!ReferenceEquals(elements, stored)) {
                AddExportDiagnostic(options, "block-content-control-flattened",
                    "Word block content controls were exported as static content. Their editing behavior is not represented in HTML.",
                    OfficeConversionLossKind.Approximation);
            }
            for (int index = 0; index < elements.Count; index++) {
                var child = elements[index];
                cancellationToken.ThrowIfCancellationRequested();
                if (child is WordParagraph paragraph) {
                    if (appendedParagraphs.Contains(paragraph) || !IsRenderableHeaderFooterParagraph(paragraph)) {
                        continue;
                    }
                    for (int next = index + 1; !paragraph.IsBookmark && next < elements.Count &&
                        elements[next] is WordParagraph sibling && SameParagraphElement(sibling, paragraph); next++) {
                        if (sibling.IsBookmark) paragraph = sibling;
                    }
                    appendedParagraphs.Add(paragraph);
                    appendParagraph(element, paragraph);
                } else if (child is WordTable table) {
                    resetParagraphFlow();
                    appendTable(element, table);
                }
            }
            resetParagraphFlow();

            parent.AppendChild(element);
        }

        private static bool HasRenderableHeaderFooterContent(IReadOnlyList<WordElement> elements) {
            foreach (var element in elements) {
                if (element is WordParagraph paragraph) {
                    if (IsRenderableHeaderFooterParagraph(paragraph)) {
                        return true;
                    }
                } else if (element is WordTable table && table.Rows.Count > 0) {
                    return true;
                }
            }

            return false;
        }

        private static bool IsRenderableHeaderFooterParagraph(WordParagraph paragraph) =>
            !string.IsNullOrWhiteSpace(paragraph.Text) ||
            paragraph.IsListItem ||
            paragraph.GetRuns().Any(run => run.IsChart || HasExtendedChart(run.RunNode()) || run.IsImage || run.IsStructuredDocumentTag || run.IsCheckBox || run.IsDropDownList || run.IsComboBox || run.IsDatePicker);
    }
}

using AngleSharp.Dom;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        private static bool TryAppendNoteReference(
            IDocument htmlDoc,
            WordParagraph run,
            WordHtmlExportOptions options,
            bool processNotes,
            List<INode> nodes,
            List<(int Number, WordFootNote Note)> footnotes,
            Dictionary<long, int> footnoteMap,
            List<(int Number, WordEndNote Note)> endnotes,
            Dictionary<long, int> endnoteMap,
            OfficeXmlNode artifactElement = default) {
            if (!processNotes) {
                return false;
            }

            WordFootNote? footnote = artifactElement.IsW("footnoteReference") && artifactElement.IsModelElement()
                ? run.FootNoteForReference(artifactElement)
                : artifactElement.IsNone ? run.FootNote : null;
            if (options.IncludeFootnotes && footnote != null) {
                if (IsBlockquoteCiteReference(run.CharacterStyleId)) {
                    return true;
                }

                var note = footnote;
                if (!TryReplaceLastNodeWithAbbreviation(run.CharacterStyleId, htmlDoc, nodes, note.Paragraphs, options)) {
                    long id = note.ReferenceId ?? 0;
                    if (!footnoteMap.TryGetValue(id, out int number)) {
                        number = footnotes.Count + 1;
                        footnoteMap[id] = number;
                        footnotes.Add((number, note));
                    }
                    var sup = CreateOutputElement(htmlDoc, "sup");
                    var a = CreateOutputElement(htmlDoc, "a");
                    string numberText = number.ToString(System.Globalization.CultureInfo.InvariantCulture);
                    SetOutputAttribute(htmlDoc, a, "href", "#fn" + numberText, "FootnoteReference:href");
                    SetOutputAttribute(htmlDoc, a, "id", "fnref" + numberText, "FootnoteReference:id");
                    SetOutputText(htmlDoc, a, numberText, "FootnoteReference:text");
                    sup.AppendChild(a);
                    nodes.Add(sup);
                }

                return true;
            }

            WordEndNote? endnote = artifactElement.IsW("endnoteReference") && artifactElement.IsModelElement()
                ? run.EndNoteForReference(artifactElement)
                : artifactElement.IsNone ? run.EndNote : null;
            if (options.IncludeEndnotes && endnote != null) {
                if (IsBlockquoteCiteReference(run.CharacterStyleId)) {
                    return true;
                }

                var note = endnote;
                if (!TryReplaceLastNodeWithAbbreviation(run.CharacterStyleId, htmlDoc, nodes, note.Paragraphs, options)) {
                    long id = note.ReferenceId ?? 0;
                    if (!endnoteMap.TryGetValue(id, out int number)) {
                        number = endnotes.Count + 1;
                        endnoteMap[id] = number;
                        endnotes.Add((number, note));
                    }
                    var sup = CreateOutputElement(htmlDoc, "sup");
                    var a = CreateOutputElement(htmlDoc, "a");
                    string numberText = number.ToString(System.Globalization.CultureInfo.InvariantCulture);
                    SetOutputAttribute(htmlDoc, a, "href", "#en" + numberText, "EndnoteReference:href");
                    SetOutputAttribute(htmlDoc, a, "id", "enref" + numberText, "EndnoteReference:id");
                    SetOutputText(htmlDoc, a, numberText, "EndnoteReference:text");
                    sup.AppendChild(a);
                    nodes.Add(sup);
                }

                return true;
            }

            return false;
        }

        private static bool IsBlockquoteCiteReference(string? characterStyleId) {
            return string.Equals(characterStyleId, HtmlSemanticStyleIds.BlockquoteCite, StringComparison.Ordinal);
        }

        /// <summary>
        /// A paragraph is a quotation when its style says so, when it was imported from an HTML
        /// blockquote, or when it has the quotation shape: a left indent with only a left rule
        /// and no fill. Other indented paragraphs, including headings, stay paragraphs with margins.
        /// </summary>
        private static bool IsBlockQuoteParagraph(WordParagraph paragraph, int headingLevel) {
            string? styleId = paragraph.BuiltInStyleId;
            if (!string.IsNullOrEmpty(styleId) &&
                (string.Equals(styleId, "Quote", StringComparison.Ordinal) ||
                 string.Equals(styleId, "IntenseQuote", StringComparison.Ordinal))) {
                return true;
            }

            if (HtmlSemanticMetadata.IsMarkedBlockquote(paragraph)) {
                return true;
            }

            // An imported blockquote citation is stored as a cite-reference note and survives a save.
            if (paragraph.IndentationBefore > OfficeLength.Zero && headingLevel == 0 && (HtmlSemanticMetadata.TryGetBlockquoteCite(paragraph, out _) ||
                paragraph.GetRuns().Any(run => IsBlockquoteCiteReference(run.CharacterStyleId)))) {
                return true;
            }

            if (headingLevel > 0 || !(paragraph.IndentationBefore > OfficeLength.Zero) || paragraph.IndentationAfter > OfficeLength.Zero) {
                return false;
            }

            var borders = paragraph.Borders;
            return borders.LeftStyle != null && borders.TopStyle == null && borders.RightStyle == null &&
                borders.BottomStyle == null && string.IsNullOrEmpty(paragraph.ShadingFillValue);
        }

        private static bool TryGetBlockquoteCiteAttribute(IDocument htmlDoc, WordParagraph paragraph, WordHtmlExportOptions options, out string cite) {
            if (HtmlSemanticMetadata.TryGetBlockquoteCite(paragraph, out cite)) {
                return true;
            }

            foreach (var run in VisibleRuns(htmlDoc, paragraph.GetRuns(), options)) {
                if (!IsBlockquoteCiteReference(run.CharacterStyleId)) {
                    continue;
                }

                if (run.FootNote != null && TryGetNoteCitation(htmlDoc, options, run.FootNote.Paragraphs, out cite)) {
                    return true;
                }

                if (run.EndNote != null && TryGetNoteCitation(htmlDoc, options, run.EndNote.Paragraphs, out cite)) {
                    return true;
                }
            }

            cite = string.Empty;
            return false;
        }

        private static bool TryGetNoteCitation(IDocument htmlDoc, WordHtmlExportOptions options, IEnumerable<WordParagraph>? noteParagraphs, out string cite) {
            foreach (var paragraph in (noteParagraphs ?? Enumerable.Empty<WordParagraph>()).Skip(1).Distinct(ParagraphElementComparer.Instance)) {
                var runs = VisibleRuns(htmlDoc, paragraph.GetRuns(WordContentControlExpansion.AllButPictures), options).ToList();
                foreach (var run in runs) {
                    if (run.Hyperlink?.Uri != null) {
                        cite = run.Hyperlink.Uri.ToString();
                        return true;
                    }
                }
                string text = string.Concat(runs.Select(r => VisibleRunText(htmlDoc, r, options))).Trim();
                if (text.Length > 0) {
                    cite = text;
                    return true;
                }
            }

            cite = string.Empty;
            return false;
        }

        private static void DiscoverTransitiveNotes(
            IDocument htmlDoc,
            List<(int Number, WordFootNote Note)> footnotes, Dictionary<long, int> footnoteMap,
            List<(int Number, WordEndNote Note)> endnotes, Dictionary<long, int> endnoteMap,
            WordHtmlExportOptions options, CancellationToken cancellationToken) {
            int footIndex = 0, endIndex = 0;
            while (footIndex < footnotes.Count || endIndex < endnotes.Count) {
                cancellationToken.ThrowIfCancellationRequested();
                if (footIndex < footnotes.Count)
                    Scan(footnotes[footIndex++].Note.Paragraphs?.Skip(1));
                if (endIndex < endnotes.Count)
                    Scan(endnotes[endIndex++].Note.Paragraphs?.Skip(1));
            }

            void Scan(IEnumerable<WordParagraph>? paragraphs) {
                foreach (WordParagraph paragraph in (paragraphs ?? Enumerable.Empty<WordParagraph>())
                    .Distinct(ParagraphElementComparer.Instance)) {
                    foreach (WordParagraph run in VisibleRuns(htmlDoc, paragraph.GetRuns(), options)) {
                        if (IsBlockquoteCiteReference(run.CharacterStyleId) ||
                            string.Equals(run.CharacterStyleId, "HtmlAbbr", StringComparison.Ordinal))
                            continue;
                        IEnumerable<OfficeXmlNode> children = run.VisibleRunSourceChildNodes() ?? run.RunNode().Elements();
                        foreach (OfficeXmlNode child in children) {
                            foreach (OfficeXmlNode reference in child.IsW("footnoteReference") && child.IsModelElement()
                                ? new[] { child } : child.ModelDescendants("footnoteReference")) {
                                if (!options.IncludeFootnotes) continue;
                                var note = run.FootNoteForReference(reference);
                                long id = note.ReferenceId ?? 0;
                                if (footnoteMap.ContainsKey(id)) continue;
                                int number = footnotes.Count + 1;
                                footnoteMap.Add(id, number);
                                footnotes.Add((number, note));
                            }
                            foreach (OfficeXmlNode reference in child.IsW("endnoteReference") && child.IsModelElement()
                                ? new[] { child } : child.ModelDescendants("endnoteReference")) {
                                if (!options.IncludeEndnotes) continue;
                                var note = run.EndNoteForReference(reference);
                                long id = note.ReferenceId ?? 0;
                                if (endnoteMap.ContainsKey(id)) continue;
                                int number = endnotes.Count + 1;
                                endnoteMap.Add(id, number);
                                endnotes.Add((number, note));
                            }
                        }
                    }
                }
            }
        }

        private static bool TryReplaceLastNodeWithAbbreviation(string? characterStyleId, IDocument htmlDoc, List<INode> nodes, IEnumerable<WordParagraph>? noteParagraphs, WordHtmlExportOptions options) {
            if (!string.Equals(characterStyleId, "HtmlAbbr", StringComparison.Ordinal) || nodes.Count == 0) {
                return false;
            }

            string text = noteParagraphs == null ? string.Empty : VisibleText(htmlDoc, ExpandedStoryRuns(noteParagraphs.Skip(1)), options);
            var abbr = CreateOutputElement(htmlDoc, "abbr");
            SetOutputAttribute(htmlDoc, abbr, "title", text, "NoteAbbreviation:title");
            var lastNode = nodes[nodes.Count - 1];
            abbr.AppendChild(lastNode);
            nodes[nodes.Count - 1] = abbr;
            return true;
        }

        private static void AppendFootnotes(
            IDocument htmlDoc,
            IElement body,
            List<(int Number, WordFootNote Note)> footnotes,
            WordHtmlExportOptions options,
            CancellationToken cancellationToken, AppendWordParagraphHtml appendParagraph, Action resetParagraphFlow) {
            if (!options.IncludeFootnotes || footnotes.Count == 0) {
                return;
            }

            foreach (var (number, note) in footnotes) {
                cancellationToken.ThrowIfCancellationRequested();
                foreach (var paragraph in note.Paragraphs?.Skip(1).GroupBy(item => item.Node()).Select(group => group.First()) ?? Enumerable.Empty<WordParagraph>())
                    ReserveOutputCharacters(htmlDoc, MeasureOutputContentCharacters(paragraph.Node(), options.TrackedChangePolicy),
                        "Referenced footnote content exceeds the configured HTML output-character limit before DOM construction.",
                        "Footnote:" + number.ToString(System.Globalization.CultureInfo.InvariantCulture));
            }

            var footSection = CreateOutputElement(htmlDoc, "section");
            SetOutputAttribute(htmlDoc, footSection, "class", "footnotes", "Footnotes:class");
            var hr = CreateOutputElement(htmlDoc, "hr");
            footSection.AppendChild(hr);
            var ol = CreateOutputElement(htmlDoc, "ol");
            foreach (var (number, note) in footnotes) {
                cancellationToken.ThrowIfCancellationRequested();
                var li = CreateOutputElement(htmlDoc, "li");
                SetOutputAttribute(htmlDoc, li, "id", "fn" + number.ToString(System.Globalization.CultureInfo.InvariantCulture), "Footnote:id");
                AppendNoteParagraphs(htmlDoc, li, note.Paragraphs?.Skip(1), appendParagraph, resetParagraphFlow);
                AppendNoteBackLink(htmlDoc, li, "fnref" + number.ToString(System.Globalization.CultureInfo.InvariantCulture), number, "Footnote");
                ol.AppendChild(li);
            }
            footSection.AppendChild(ol);
            body.AppendChild(footSection);
        }

        private static void AppendEndnotes(
            IDocument htmlDoc,
            IElement body,
            List<(int Number, WordEndNote Note)> endnotes,
            WordHtmlExportOptions options,
            CancellationToken cancellationToken, AppendWordParagraphHtml appendParagraph, Action resetParagraphFlow) {
            if (!options.IncludeEndnotes || endnotes.Count == 0) {
                return;
            }

            foreach (var (number, note) in endnotes) {
                cancellationToken.ThrowIfCancellationRequested();
                foreach (var paragraph in note.Paragraphs?.Skip(1).GroupBy(item => item.Node()).Select(group => group.First()) ?? Enumerable.Empty<WordParagraph>())
                    ReserveOutputCharacters(htmlDoc, MeasureOutputContentCharacters(paragraph.Node(), options.TrackedChangePolicy),
                        "Referenced endnote content exceeds the configured HTML output-character limit before DOM construction.",
                        "Endnote:" + number.ToString(System.Globalization.CultureInfo.InvariantCulture));
            }

            var endSection = CreateOutputElement(htmlDoc, "section");
            SetOutputAttribute(htmlDoc, endSection, "class", "endnotes", "Endnotes:class");
            var hr = CreateOutputElement(htmlDoc, "hr");
            endSection.AppendChild(hr);
            var ol = CreateOutputElement(htmlDoc, "ol");
            foreach (var (number, note) in endnotes) {
                cancellationToken.ThrowIfCancellationRequested();
                var li = CreateOutputElement(htmlDoc, "li");
                SetOutputAttribute(htmlDoc, li, "id", "en" + number.ToString(System.Globalization.CultureInfo.InvariantCulture), "Endnote:id");
                AppendNoteParagraphs(htmlDoc, li, note.Paragraphs?.Skip(1), appendParagraph, resetParagraphFlow);
                AppendNoteBackLink(htmlDoc, li, "enref" + number.ToString(System.Globalization.CultureInfo.InvariantCulture), number, "Endnote");
                ol.AppendChild(li);
            }
            endSection.AppendChild(ol);
            body.AppendChild(endSection);
        }

        /// <summary>
        /// Ends a note with a link back to its reference, inside its last paragraph so it reads as part of the note.
        /// </summary>
        private static void AppendNoteBackLink(IDocument htmlDoc, IElement li, string referenceId, int number, string kind) {
            IElement backLink = CreateOutputElement(htmlDoc, "a");
            SetOutputAttribute(htmlDoc, backLink, "href", "#" + referenceId, kind + "BackLink:href");
            SetOutputAttribute(htmlDoc, backLink, "class", HtmlWordRoundTripMarkers.NoteBackLinkClass, kind + "BackLink:class");
            SetOutputAttribute(htmlDoc, backLink, "role", "doc-backlink", kind + "BackLink:role");
            SetOutputAttribute(htmlDoc, backLink, "aria-label", "Back to reference " + number.ToString(System.Globalization.CultureInfo.InvariantCulture), kind + "BackLink:label");
            SetOutputText(htmlDoc, backLink, "↩", kind + "BackLink:text");
            IElement target = li.LastElementChild is { } last && last.LocalName == "p" ? last : li;
            ReserveOutputCharacters(htmlDoc, 1, "Generated HTML text exceeds the configured output-character limit before DOM construction.", kind + "BackLink:space");
            target.AppendChild(htmlDoc.CreateTextNode(" "));
            target.AppendChild(backLink);
        }

        private static void AppendNoteParagraphs(IDocument htmlDoc, IElement li, IEnumerable<WordParagraph>? noteParagraphs,
            AppendWordParagraphHtml appendParagraph, Action resetParagraphFlow) {
            var paragraphs = noteParagraphs?.GroupBy(paragraph => paragraph.Node()).Select(group => group.First()).ToArray() ?? Array.Empty<WordParagraph>();
            resetParagraphFlow();
            if (paragraphs.Length == 0) {
                li.AppendChild(CreateOutputElement(htmlDoc, "p"));
            }
            foreach (var paragraph in paragraphs) appendParagraph(li, paragraph);
            resetParagraphFlow();
        }
    }
}

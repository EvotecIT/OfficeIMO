using AngleSharp.Dom;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        /// <summary>The labels Word shows for the notes of one conversion, by note id.</summary>
        private sealed class NoteMarks {
            private readonly Dictionary<(bool Endnote, long Id), (string Label, WordNoteLabels Section)> marks = new();

            internal NoteMarks(WordDocument document) => Labels = new WordNoteLabels(document);

            internal WordNoteLabels Labels { get; set; }

            /// <summary>
            /// The label of a note, numbered at its first reference. A custom mark replaces the number and
            /// takes none; an empty one keeps a number so the reference stays a usable link.
            /// </summary>
            internal string Assign(bool endnote, long id, OfficeXmlNode reference, Func<OfficeXmlNode, bool>? visible,
                WordNoteLabels? section = null) {
                if (marks.TryGetValue((endnote, id), out var existing)) return existing.Label;
                section ??= Labels;
                string? custom = reference.Exists && WordNoteLabels.HasCustomMark(reference) ? WordNoteLabels.CustomMarkText(reference, visible) : null;
                string label = string.IsNullOrEmpty(custom) ? section.Next(endnote) : custom!;
                marks[(endnote, id)] = (label, section);
                return label;
            }

            internal WordNoteLabels SectionFor(bool endnote, long id) => marks[(endnote, id)].Section;

            internal string Label(bool endnote, long id, int number) =>
                marks.TryGetValue((endnote, id), out var mark)
                    ? mark.Label
                    : number.ToString(System.Globalization.CultureInfo.InvariantCulture);
        }

        private static bool TryAppendNoteReference(
            IDocument htmlDoc,
            WordParagraph run,
            WordHtmlExportOptions options,
            bool processNotes,
            List<INode> nodes,
            List<(int Number, WordFootnote Note)> footnotes,
            Dictionary<long, int> footnoteMap,
            List<(int Number, WordEndnote Note)> endnotes,
            Dictionary<long, int> endnoteMap,
            NoteMarks noteMarks,
            OfficeXmlNode artifactElement, Func<OfficeXmlNode, bool>? visible) {
            if (!processNotes) {
                return false;
            }

            WordFootnote? footnote = artifactElement.IsW("footnoteReference") && artifactElement.IsModelElement()
                ? run.FootNoteForReference(artifactElement)
                : artifactElement.IsNone ? run.Footnote : null;
            if (options.IncludeFootnotes && footnote != null) {
                if (IsBlockquoteCiteReference(run.CharacterStyleId)) {
                    return true;
                }

                var note = footnote;
                if (!TryReplaceLastNodeWithAbbreviation(run.CharacterStyleId, htmlDoc, nodes, note.ContentParagraphs, options)) {
                    long id = note.ReferenceId ?? 0;
                    OfficeXmlNode reference = artifactElement.IsW("footnoteReference") ? artifactElement : run.RunNode().WChild("footnoteReference");
                    string label = noteMarks.Assign(false, id, reference, visible);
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
                    SetOutputText(htmlDoc, a, label, "FootnoteReference:text");
                    sup.AppendChild(a);
                    nodes.Add(sup);
                }

                return true;
            }

            WordEndnote? endnote = artifactElement.IsW("endnoteReference") && artifactElement.IsModelElement()
                ? run.EndNoteForReference(artifactElement)
                : artifactElement.IsNone ? run.Endnote : null;
            if (options.IncludeEndnotes && endnote != null) {
                if (IsBlockquoteCiteReference(run.CharacterStyleId)) {
                    return true;
                }

                var note = endnote;
                if (!TryReplaceLastNodeWithAbbreviation(run.CharacterStyleId, htmlDoc, nodes, note.ContentParagraphs, options)) {
                    long id = note.ReferenceId ?? 0;
                    OfficeXmlNode reference = artifactElement.IsW("endnoteReference") ? artifactElement : run.RunNode().WChild("endnoteReference");
                    string label = noteMarks.Assign(true, id, reference, visible);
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
                    SetOutputText(htmlDoc, a, label, "EndnoteReference:text");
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
            if (paragraph.IndentStart > OfficeLength.Zero && headingLevel == 0 && (HtmlSemanticMetadata.TryGetBlockquoteCite(paragraph, out _) ||
                paragraph.GetRuns().Any(run => IsBlockquoteCiteReference(run.CharacterStyleId)))) {
                return true;
            }

            if (headingLevel > 0 || !(paragraph.IndentStart > OfficeLength.Zero) || paragraph.IndentEnd > OfficeLength.Zero) {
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

                if (run.Footnote != null && TryGetNoteCitation(htmlDoc, options, run.Footnote.ContentParagraphs, out cite)) {
                    return true;
                }

                if (run.Endnote != null && TryGetNoteCitation(htmlDoc, options, run.Endnote.ContentParagraphs, out cite)) {
                    return true;
                }
            }

            cite = string.Empty;
            return false;
        }

        private static bool TryGetNoteCitation(IDocument htmlDoc, WordHtmlExportOptions options, IReadOnlyList<WordParagraph>? noteParagraphs, out string cite) {
            foreach (var paragraph in NoteBody(noteParagraphs).Distinct(ParagraphElementComparer.Instance)) {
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
            List<(int Number, WordFootnote Note)> footnotes, Dictionary<long, int> footnoteMap,
            List<(int Number, WordEndnote Note)> endnotes, Dictionary<long, int> endnoteMap,
            NoteMarks noteMarks, WordHtmlExportOptions options, CancellationToken cancellationToken) {
            int footIndex = 0, endIndex = 0;
            while (footIndex < footnotes.Count || endIndex < endnotes.Count) {
                cancellationToken.ThrowIfCancellationRequested();
                if (footIndex < footnotes.Count) {
                    var note = footnotes[footIndex++].Note;
                    Scan(NoteBody(note.ContentParagraphs), noteMarks.SectionFor(false, note.ReferenceId ?? 0));
                }
                if (endIndex < endnotes.Count) {
                    var note = endnotes[endIndex++].Note;
                    Scan(NoteBody(note.ContentParagraphs), noteMarks.SectionFor(true, note.ReferenceId ?? 0));
                }
            }

            void Scan(IEnumerable<WordParagraph> paragraphs, WordNoteLabels section) {
                foreach (WordParagraph paragraph in paragraphs
                    .Distinct(ParagraphElementComparer.Instance)) {
                    foreach (WordParagraph run in VisibleRuns(htmlDoc, paragraph.GetRuns(), options)) {
                        if (IsBlockquoteCiteReference(run.CharacterStyleId) ||
                            string.Equals(run.CharacterStyleId, "HtmlAbbr", StringComparison.Ordinal))
                            continue;
                        var selected = run.VisibleRunSourceChildNodes();
                        IEnumerable<OfficeXmlNode> children = selected ?? (IEnumerable<OfficeXmlNode>)run.RunNode().Elements();
                        Func<OfficeXmlNode, bool>? visible = selected == null ? null : new HashSet<OfficeXmlNode>(selected).Contains;
                        foreach (OfficeXmlNode child in children) {
                            foreach (OfficeXmlNode reference in child.IsW("footnoteReference") && child.IsModelElement()
                                ? new[] { child } : child.ModelDescendants("footnoteReference")) {
                                if (!options.IncludeFootnotes) continue;
                                var note = run.FootNoteForReference(reference);
                                long id = note.ReferenceId ?? 0;
                                if (footnoteMap.ContainsKey(id)) continue;
                                noteMarks.Assign(false, id, reference, visible, section);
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
                                noteMarks.Assign(true, id, reference, visible, section);
                                int number = endnotes.Count + 1;
                                endnoteMap.Add(id, number);
                                endnotes.Add((number, note));
                            }
                        }
                    }
                }
            }
        }

        private static bool TryReplaceLastNodeWithAbbreviation(string? characterStyleId, IDocument htmlDoc, List<INode> nodes, IReadOnlyList<WordParagraph>? noteParagraphs, WordHtmlExportOptions options) {
            if (!string.Equals(characterStyleId, "HtmlAbbr", StringComparison.Ordinal) || nodes.Count == 0) {
                return false;
            }

            string text = VisibleText(htmlDoc, ExpandedStoryRuns(NoteBody(noteParagraphs)), options);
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
            List<(int Number, WordFootnote Note)> footnotes,
            NoteMarks noteMarks,
            WordHtmlExportOptions options,
            CancellationToken cancellationToken, AppendWordParagraphHtml appendParagraph, Action resetParagraphFlow) {
            if (!options.IncludeFootnotes || footnotes.Count == 0) {
                return;
            }

            foreach (var (number, note) in footnotes) {
                cancellationToken.ThrowIfCancellationRequested();
                foreach (var paragraph in NoteBody(note.ContentParagraphs).GroupBy(item => item.Node()).Select(group => group.First()))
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
                string label = noteMarks.Label(false, note.ReferenceId ?? 0, number);
                ReportFlattenedNoteTables(options, note.ContentParagraphs, "Footnote");
                SetNoteListMark(htmlDoc, li, label, number, "Footnote");
                AppendNoteParagraphs(htmlDoc, li, NoteBody(note.ContentParagraphs), appendParagraph, resetParagraphFlow);
                AppendNoteBackLink(htmlDoc, li, "fnref" + number.ToString(System.Globalization.CultureInfo.InvariantCulture), label, "Footnote");
                ol.AppendChild(li);
            }
            footSection.AppendChild(ol);
            body.AppendChild(footSection);
        }

        private static void AppendEndnotes(
            IDocument htmlDoc,
            IElement body,
            List<(int Number, WordEndnote Note)> endnotes,
            NoteMarks noteMarks,
            WordHtmlExportOptions options,
            CancellationToken cancellationToken, AppendWordParagraphHtml appendParagraph, Action resetParagraphFlow) {
            if (!options.IncludeEndnotes || endnotes.Count == 0) {
                return;
            }

            foreach (var (number, note) in endnotes) {
                cancellationToken.ThrowIfCancellationRequested();
                foreach (var paragraph in NoteBody(note.ContentParagraphs).GroupBy(item => item.Node()).Select(group => group.First()))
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
                string label = noteMarks.Label(true, note.ReferenceId ?? 0, number);
                ReportFlattenedNoteTables(options, note.ContentParagraphs, "Endnote");
                SetNoteListMark(htmlDoc, li, label, number, "Endnote");
                AppendNoteParagraphs(htmlDoc, li, NoteBody(note.ContentParagraphs), appendParagraph, resetParagraphFlow);
                AppendNoteBackLink(htmlDoc, li, "enref" + number.ToString(System.Globalization.CultureInfo.InvariantCulture), label, "Endnote");
                ol.AppendChild(li);
            }
            endSection.AppendChild(ol);
            body.AppendChild(endSection);
        }

        private static void ReportFlattenedNoteTables(WordHtmlExportOptions options, IReadOnlyList<WordParagraph>? paragraphs, string kind) {
            if (paragraphs?.Any(paragraph => paragraph.Node().Ancestor(WordXml.W, "tc").Exists) != true) return;
            AddExportDiagnostic(options, "note-table-flattened", "A table in a Word " + kind.ToLowerInvariant() + " was exported as the paragraphs of its cells.",
                OfficeConversionLossKind.Approximation);
        }

        /// <summary>
        /// A note list numbers its items 1, 2, 3. A note whose Word label is anything else (another
        /// format, another start, a custom mark) shows that label as its own list marker.
        /// </summary>
        private static void SetNoteListMark(IDocument htmlDoc, IElement li, string label, int number, string kind) {
            if (label == number.ToString(System.Globalization.CultureInfo.InvariantCulture)) return;
            // Numbers and letters end with a period like the list's own marks; symbols stand alone.
            string suffix = label.Length > 0 && char.IsLetterOrDigit(label[label.Length - 1]) ? ". " : " ";
            SetOutputAttribute(htmlDoc, li, "style", "list-style-type:" + global::OfficeIMO.Html.OfficeHtmlText.QuoteCssString(label + suffix), kind + ":mark");
        }

        /// <summary>
        /// Ends a note with a link back to its reference, inside its last paragraph so it reads as part of the note.
        /// </summary>
        private static void AppendNoteBackLink(IDocument htmlDoc, IElement li, string referenceId, string label, string kind) {
            IElement backLink = CreateOutputElement(htmlDoc, "a");
            SetOutputAttribute(htmlDoc, backLink, "href", "#" + referenceId, kind + "BackLink:href");
            SetOutputAttribute(htmlDoc, backLink, "class", HtmlWordRoundTripMarkers.NoteBackLinkClass, kind + "BackLink:class");
            SetOutputAttribute(htmlDoc, backLink, "role", "doc-backlink", kind + "BackLink:role");
            SetOutputAttribute(htmlDoc, backLink, "aria-label", "Back to reference " + label, kind + "BackLink:label");
            SetOutputText(htmlDoc, backLink, "↩", kind + "BackLink:text");
            IElement target = li.LastElementChild is { } last && last.LocalName == "p" ? last : li;
            ReserveOutputCharacters(htmlDoc, 1, "Generated HTML text exceeds the configured output-character limit before DOM construction.", kind + "BackLink:space");
            target.AppendChild(htmlDoc.CreateTextNode(" "));
            target.AppendChild(backLink);
        }

        /// <summary>
        /// The note's content after its own reference mark, which the list number stands for. A note with a custom mark
        /// has no mark of its own and starts with its text.
        /// </summary>
        private static IEnumerable<WordParagraph> NoteBody(IReadOnlyList<WordParagraph>? paragraphs) {
            if (paragraphs == null || paragraphs.Count == 0) return Enumerable.Empty<WordParagraph>();
            OfficeXmlNode first = paragraphs[0].RunNode();
            bool mark = first.WChild("footnoteRef").Exists || first.WChild("endnoteRef").Exists;
            return mark ? paragraphs.Skip(1) : paragraphs;
        }

        private static void AppendNoteParagraphs(IDocument htmlDoc, IElement li, IEnumerable<WordParagraph> noteParagraphs,
            AppendWordParagraphHtml appendParagraph, Action resetParagraphFlow) {
            var paragraphs = noteParagraphs.GroupBy(paragraph => paragraph.Node()).Select(group => group.First()).ToArray();
            resetParagraphFlow();
            if (paragraphs.Length == 0) {
                li.AppendChild(CreateOutputElement(htmlDoc, "p"));
            }
            foreach (var paragraph in paragraphs) appendParagraph(li, paragraph);
            resetParagraphFlow();
        }
    }
}

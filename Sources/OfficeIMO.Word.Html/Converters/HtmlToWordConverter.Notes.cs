using AngleSharp.Dom;
using System.Text;

namespace OfficeIMO.Word.Html {
    internal partial class HtmlToWordConverter {
        private const string LegacyNoteSectionSelector = "section.footnotes, section.endnotes";
        private const string DpubNoteRoleSelector = "[role~='doc-footnote'], [role~='doc-endnote']";

        private bool TryProcessNoteAnchor(
            string anchor,
            WordSection section,
            HtmlWordExportOptions options,
            ref WordParagraph? currentParagraph,
            WordTableCell? cell,
            WordHeaderFooter? headerFooter) {
            if (_footnoteMap.TryGetValue(anchor, out var fnText)) {
                currentParagraph ??= AddParagraphInScope(section, cell, headerFooter);
                var noteRef = AddNoteReference(currentParagraph!, fnText, options, WordHtmlNoteReferenceType.Footnote);
                TryLinkNoteReference(noteRef, string.Join(Environment.NewLine, fnText), options, WordHtmlNoteReferenceType.Footnote);
                return true;
            }

            if (_endnoteMap.TryGetValue(anchor, out var enText)) {
                currentParagraph ??= AddParagraphInScope(section, cell, headerFooter);
                var noteRef = AddNoteReference(currentParagraph!, enText, options, WordHtmlNoteReferenceType.Endnote);
                TryLinkNoteReference(noteRef, string.Join(Environment.NewLine, enText), options, WordHtmlNoteReferenceType.Endnote);
                return true;
            }

            return false;
        }

        private void CaptureNoteSections(IDocument document, CancellationToken cancellationToken = default) {
            const string noteSelector = "[role~='doc-footnote'][id], [role~='doc-endnote'][id]";
            var referencedNotes = new HashSet<string>(document.QuerySelectorAll("a[href^='#']")
                .Where(link => link.Closest(noteSelector) == null)
                .GroupBy(link => link.GetAttribute("href")!.Substring(1), StringComparer.Ordinal)
                .Where(group => group.All(link => (link.GetAttribute("role") ?? string.Empty).Split(' ').Contains("doc-noteref")))
                .Select(group => group.Key), StringComparer.Ordinal);
            foreach (IElement note in document.QuerySelectorAll(noteSelector)) {
                cancellationToken.ThrowIfCancellationRequested();
                string id = note.GetAttribute("id")!;
                if (!referencedNotes.Contains(id)) continue;
                var notes = (note.GetAttribute("role") ?? string.Empty).Split(' ').Contains("doc-endnote")
                    ? _endnoteMap : _footnoteMap;
                notes[id] = ReadDpubNoteText(note, cancellationToken);
                if (note.QuerySelector(":not(p, [role~='doc-backlink'])") != null) {
                    AddDiagnostic(_options, "html-note-content-approximated",
                        "Rich content within an HTML note was projected as native Word note text.", id,
                        lossKind: OfficeConversionLossKind.Approximation);
                }
                note.Remove();
            }
            HashSet<string>? legacyTargets = null;
            var noteSections = document.QuerySelectorAll(LegacyNoteSectionSelector);
            IElement? firstFootnoteSection = noteSections.FirstOrDefault(section => section.ClassList.Contains("footnotes"));
            IElement? firstEndnoteSection = noteSections.FirstOrDefault(section => section.ClassList.Contains("endnotes"));
            foreach (IElement noteSection in noteSections) {
                cancellationToken.ThrowIfCancellationRequested();
                bool isFootnoteSection = noteSection.ClassList.Contains("footnotes");
                IElement? firstSection = isFootnoteSection ? firstFootnoteSection : firstEndnoteSection;
                bool preserveUncaptured = noteSection != firstSection ||
                    noteSection.QuerySelector(DpubNoteRoleSelector + ", " + LegacyNoteSectionSelector) != null;
                if (preserveUncaptured) {
                    // Links inside notes can disappear when their source is projected as note text.
                    // Only references from the reading order should trigger removal in a retained section.
                    legacyTargets ??= new HashSet<string>(document.QuerySelectorAll("a[href]")
                        .Where(link => link.Closest(LegacyNoteSectionSelector + ", " + DpubNoteRoleSelector) == null)
                        .Select(link => NormalizeHref(link.GetAttribute("href")!))
                        .Where(href => href.StartsWith("#", StringComparison.Ordinal) && !IsInvalidHref(href, _options))
                        .Select(href => href.TrimStart('#')), StringComparer.Ordinal);
                }
                var noteMap = isFootnoteSection ? _footnoteMap : _endnoteMap;
                CaptureNoteSection(noteSection, noteMap, preserveUncaptured ? legacyTargets : null, cancellationToken);
            }
        }

        private static string[] ReadDpubNoteText(IElement note, CancellationToken token) {
            var paragraphs = new List<string>();
            var current = new StringBuilder();
            Read(note);
            Flush();
            return paragraphs.ToArray();

            void Read(INode node) {
                token.ThrowIfCancellationRequested();
                if (node is IText text) {
                    current.Append(text.Data);
                } else if (node is IElement element) {
                    if ((element.GetAttribute("role") ?? string.Empty).Split(' ').Contains("doc-backlink")) return;
                    bool boundary = element.LocalName is "p" or "div" or "li" or "br" or "blockquote" or "dd" or "dt" or "tr";
                    if (boundary) Flush();
                    if (element.LocalName == "img") current.Append(element.GetAttribute("alt"));
                    foreach (INode child in element.ChildNodes) Read(child);
                    if (boundary) Flush();
                }
            }

            void Flush() {
                string paragraph = current.ToString().Trim();
                if (paragraph.Length > 0) paragraphs.Add(paragraph);
                current.Clear();
            }
        }

        private static string[] ReadNoteParagraphs(IElement note) {
            var paragraphs = note.QuerySelectorAll("p")
                .Select(paragraph => paragraph.TextContent?.Trim() ?? string.Empty)
                .ToArray();
            return paragraphs.Length == 0 ? new[] { note.TextContent?.Trim() ?? string.Empty } : paragraphs;
        }

        private static void CaptureNoteSection(IElement noteSection, Dictionary<string, string[]> noteMap,
            HashSet<string>? referencedTargets, CancellationToken cancellationToken) {
            foreach (var li in noteSection.QuerySelectorAll("li[id]")) {
                cancellationToken.ThrowIfCancellationRequested();
                string id = li.GetAttribute("id")!;
                if (id.Length == 0 || li.Closest(LegacyNoteSectionSelector) != noteSection) continue;
                if (referencedTargets != null && (!referencedTargets.Contains(id) ||
                    li.Closest(DpubNoteRoleSelector) != null || li.QuerySelector(DpubNoteRoleSelector) != null))
                    continue;

                // The exported link back to the reference is navigation, not note text.
                foreach (IElement backLink in li.QuerySelectorAll("a[role~='doc-backlink']").ToArray()) backLink.Remove();
                noteMap[id] = ReadNoteParagraphs(li);
                if (referencedTargets != null) li.Remove();
            }

            if (referencedTargets == null ||
                (noteSection.QuerySelector(":not(ol, ul)") == null && string.IsNullOrWhiteSpace(noteSection.TextContent))) {
                noteSection.Remove();
            }
        }
    }
}

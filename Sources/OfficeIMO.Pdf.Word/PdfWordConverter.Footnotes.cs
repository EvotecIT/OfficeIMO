using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Globalization;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Pdf.Word {
    internal static partial class PdfWordConverter {
        /// <summary>A footnote of the PDF as Word writes it.</summary>
        private sealed class SourceFootnote {
            internal SourceFootnote(PdfCore.PdfPlacedNote<ImportItem> placed, FootnoteNumbering numbering) {
                Placed = placed;
                Numbering = numbering;
            }

            internal PdfCore.PdfPlacedNote<ImportItem> Placed { get; }
            internal FootnoteNumbering Numbering { get; }
            /// <summary>The number of the note in Word, once it is written.</summary>
            internal int Number;
            /// <summary>The bookmark that the later marks of the note refer to.</summary>
            internal string? Bookmark;
        }

        /// <summary>A mark of a footnote in the text of an item.</summary>
        private sealed class FootnoteMark {
            internal FootnoteMark(SourceFootnote note, int offset, int length) {
                Note = note;
                Offset = offset;
                Length = length;
            }

            internal SourceFootnote Note { get; }
            internal int Offset { get; set; }
            internal int Length { get; }
        }

        /// <summary>Counts the footnotes as Word does, in the order they are written.</summary>
        private sealed class FootnoteNumbering {
            internal int Last;
        }

        /// <summary>
        /// Turns tagged footnotes into Word footnotes: the body leaves the page text and the printed mark becomes the
        /// note reference. A note without a mark in the text, or with a table or list in its body, stays in the page text.
        /// </summary>
        private static void PlaceFootnotes(PdfCore.PdfDocumentReadResult source, List<ImportItem>[] pageItems, PdfWordExportOptions options) {
            var notes = new Dictionary<int, PdfCore.PdfPlacedNote<ImportItem>>();
            for (int pageIndex = 0; pageIndex < pageItems.Length; pageIndex++) {
                options.CancellationToken.ThrowIfCancellationRequested();
                PdfCore.PdfLogicalPage page = source.Pages[pageIndex];
                if (page.Analysis.TaggedNotes.Count == 0) continue;
                PdfCore.PdfPlacedNote<ImportItem>.Collect(page, pageIndex, pageItems[pageIndex]
                    .Select(static item => (item, string.Concat(item.Segments.Select(static segment => segment.Text)), item.ListItem?.Lines ?? item.Lines, item.ListItem != null))
                    .Where(static entry => entry.Item3.Count > 0 && entry.item.ListItem?.IsContentsEntry != true), notes);
            }

            var removed = new HashSet<ImportItem>();
            var numbering = new FootnoteNumbering();
            foreach (PdfCore.PdfPlacedNote<ImportItem> placed in notes.Values) {
                if (!placed.IsComplete) continue;
                var note = new SourceFootnote(placed, numbering);
                foreach ((ImportItem item, int start, int end) in placed.References) item.Footnotes.Add(new FootnoteMark(note, start, end - start));
                removed.UnionWith(placed.Body.Select(static entry => entry.Item));
                removed.UnionWith(placed.RepeatedBody);
                removed.UnionWith(placed.SeparateMarks);
            }
            if (removed.Count == 0) return;
            foreach (List<ImportItem> items in pageItems) items.RemoveAll(removed.Contains);
        }

        /// <summary>Cuts the item's text at its footnote marks; each note follows the segment it is listed under.</summary>
        private static IReadOnlyList<PdfCore.PdfLogicalInlineSegment> SplitAtFootnotes(ImportItem item, out Dictionary<int, List<SourceFootnote>> notes) {
            IReadOnlyList<PdfCore.PdfLogicalInlineSegment> segments = item.Segments;
            string text = string.Concat(segments.Select(static segment => segment.Text));
            var result = new List<PdfCore.PdfLogicalInlineSegment>();
            notes = new Dictionary<int, List<SourceFootnote>>();
            int position = 0, segmentIndex = 0, consumed = 0;
            foreach (FootnoteMark mark in item.Footnotes.OrderBy(static mark => mark.Offset)) {
                int start = Math.Min(mark.Offset, text.Length);
                int end = Math.Min(start + mark.Length, text.Length);
                // The space read between a word and its raised mark is the mark's own gap, not a word space.
                if (end > start && start > position && text[start - 1] == ' ' && (end == text.Length || text[end] == ' ' || char.IsPunctuation(text[end]))) start--;
                Copy(start, keep: true);
                Copy(end, keep: false);
                int after = result.Count - 1;
                if (!notes.TryGetValue(after, out List<SourceFootnote>? list)) notes.Add(after, list = new List<SourceFootnote>());
                list.Add(mark.Note);
            }
            Copy(text.Length, keep: true);
            return result;

            void Copy(int target, bool keep) {
                while (position < target && segmentIndex < segments.Count) {
                    PdfCore.PdfLogicalInlineSegment segment = segments[segmentIndex];
                    int take = Math.Min(target - position, segment.Text.Length - consumed);
                    if (keep && take > 0) result.Add(new PdfCore.PdfLogicalInlineSegment(segment.Text.Substring(consumed, take), segment.Run, segment.Link, segment.Quad));
                    position += take;
                    consumed += take;
                    if (consumed < segment.Text.Length) continue;
                    segmentIndex++;
                    consumed = 0;
                }
            }
        }

        private static void AddFootnotes(WordParagraph paragraph, List<SourceFootnote> notes, PdfWordExportOptions options,
            ImportNavigationMap navigation, double typographyScale, HashSet<PdfCore.PdfLogicalLinkAnnotation> reported) {
            foreach (SourceFootnote note in notes) {
                if (note.Number > 0) {
                    AddNoteReference(paragraph, note);
                    continue;
                }
                WordFootnote footnote = paragraph.AddFootnote(string.Empty);
                note.Number = ++note.Numbering.Last;
                if (note.Placed.References.Count > 1) {
                    string prefix = string.IsNullOrWhiteSpace(options.BookmarkPrefix) ? "OfficeIMO_Pdf" : options.BookmarkPrefix;
                    note.Bookmark = NormalizeBookmarkName(prefix + "_Note_" + note.Number.ToString(CultureInfo.InvariantCulture));
                    footnote.Paragraph.AddBookmark(note.Bookmark);
                }
                WordParagraph target = footnote.Paragraphs![0];
                bool started = false;
                int previousPage = -1;
                string previousText = string.Empty;
                foreach ((int page, ImportItem item, _) in note.Placed.Body.OrderBy(static entry => entry.Page)) {
                    // A sentence broken by the page end is one paragraph.
                    bool continues = started && page != previousPage && ContinuesSentence(previousText, item.Lines[0].Text);
                    previousPage = page;
                    previousText = item.Lines[item.Lines.Count - 1].Text;
                    IReadOnlyList<PdfCore.PdfLogicalInlineSegment> segments = item.Segments;
                    // Word prints the number itself.
                    if (!started) segments = TrimMark(segments, note.Placed.Mark, item.Lines);
                    if (segments.Count == 0) continue;
                    if (continues) target.AddText(" ");
                    else if (started) {
                        target = target.AddParagraph();
                        ApplyCompactSpacing(target);
                    }
                    foreach (PdfCore.PdfLogicalInlineSegment segment in segments) {
                        AddInlineSegment(target, segment, item.Lines[0].FontSize, options, navigation, typographyScale, reported);
                    }
                    started = true;
                }
            }
        }

        /// <summary>Refers to a note that is already written with a field that shows its number, as Word does.</summary>
        private static void AddNoteReference(WordParagraph paragraph, SourceFootnote note) {
            const int W = OfficeXmlNamespaces.WordprocessingML;
            WordField field = paragraph.AddField(WordFieldType.NoteRef, parameters: new List<string> { note.Bookmark!, "\\f", "\\h", string.Empty });
            field.Text = note.Number.ToString(CultureInfo.InvariantCulture);
            OfficeXmlNode run = paragraph.ParagraphNode.Elements().Last(static node => node.IsW("fldSimple")).Child(W, "r");
            OfficeXmlNode properties = run.Child(W, "rPr");
            if (properties.IsNone) properties = run.InsertBefore(run.CreateElement(W, "rPr"), run.FirstChild);
            properties.Append(properties.CreateElement(W, "vertAlign")).SetAttribute(W, "val", "superscript");
        }

        private static bool ContinuesSentence(string before, string after) {
            before = before.TrimEnd();
            after = after.TrimStart();
            return before.Length > 0 && after.Length > 0 && char.IsLower(after[0]) &&
                (char.IsLetterOrDigit(before[before.Length - 1]) || before[before.Length - 1] is ',' or '-' or ';');
        }

        private static IReadOnlyList<PdfCore.PdfLogicalInlineSegment> TrimMark(IReadOnlyList<PdfCore.PdfLogicalInlineSegment> segments, string mark,
            IReadOnlyList<PdfCore.PdfLogicalTextBlock> lines) {
            string text = string.Concat(segments.Select(static segment => segment.Text));
            int skip = PdfCore.PdfTaggedNoteSource.FindLabelEnd(text, lines, mark);
            var result = new List<PdfCore.PdfLogicalInlineSegment>(segments.Count);
            foreach (PdfCore.PdfLogicalInlineSegment segment in segments) {
                int cut = Math.Min(skip, segment.Text.Length);
                skip -= cut;
                if (cut < segment.Text.Length) result.Add(new PdfCore.PdfLogicalInlineSegment(segment.Text.Substring(cut), segment.Run, segment.Link, segment.Quad));
            }
            return result;
        }
    }
}

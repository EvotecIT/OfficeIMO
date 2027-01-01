using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Globalization;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Pdf.Word {
    internal static partial class PdfWordConverter {
        /// <summary>A footnote of the PDF: where its marks stand in the text and the paragraphs of its body.</summary>
        private sealed class SourceFootnote {
            internal string Mark = string.Empty;
            internal bool Unsupported;
            internal readonly List<(int Page, ImportItem Item)> Body = new();
            internal readonly List<(int Page, ImportItem Item)> SeparateMarks = new();
            internal readonly List<FootnoteMark> Marks = new();
            internal FootnoteNumbering? Numbering;
            /// <summary>The number of the note in Word, once it is written.</summary>
            internal int Number;
            /// <summary>The bookmark that the later marks of the note refer to.</summary>
            internal string? Bookmark;
        }

        /// <summary>A mark of a footnote in the text of an item.</summary>
        private sealed class FootnoteMark {
            internal FootnoteMark(SourceFootnote note, ImportItem item, int offset, int length) {
                Note = note;
                Item = item;
                Offset = offset;
                Length = length;
            }

            internal SourceFootnote Note { get; }
            internal ImportItem Item { get; }
            internal int Offset { get; set; }
            internal int Length { get; }
        }

        /// <summary>Counts the footnotes as Word does, in the order they are written.</summary>
        private sealed class FootnoteNumbering {
            internal int Last;
        }

        /// <summary>
        /// Turns tagged footnotes into Word footnotes: the body leaves the page text and the printed mark becomes the
        /// note reference. A note without a mark in paragraph text, or with a table or list in its body, stays in the page text.
        /// </summary>
        private static void PlaceFootnotes(PdfCore.PdfDocumentReadResult source, List<ImportItem>[] pageItems, PdfWordExportOptions options) {
            var notes = new Dictionary<int, SourceFootnote>();
            for (int pageIndex = 0; pageIndex < pageItems.Length; pageIndex++) {
                options.CancellationToken.ThrowIfCancellationRequested();
                PdfCore.PdfLogicalPage page = source.Pages[pageIndex];
                if (page.Analysis.TaggedNotes.Count == 0) continue;
                var owners = new Dictionary<PdfCore.PdfTextSpan, (SourceFootnote Note, bool IsBody)>();
                var parts = new List<(SourceFootnote Note, PdfCore.PdfNoteReferencePart Part)>();
                foreach (PdfCore.PdfTaggedNoteSource tagged in page.Analysis.TaggedNotes) {
                    if (!notes.TryGetValue(tagged.ObjectNumber, out SourceFootnote? note)) notes.Add(tagged.ObjectNumber, note = new SourceFootnote());
                    foreach (PdfCore.PdfTextSpan span in tagged.BodyRuns) owners[span] = (note, true);
                    foreach (PdfCore.PdfTextSpan span in tagged.ReferenceRuns) owners[span] = (note, false);
                    if (tagged.FindMark() is { Length: > 0 } mark) note.Mark = mark;
                    foreach (PdfCore.PdfNoteReferencePart part in tagged.ReferenceParts) parts.Add((note, part));
                }
                CollectFootnotes(page, pageIndex, pageItems[pageIndex], owners, parts);
            }

            var removed = new HashSet<ImportItem>();
            var numbering = new FootnoteNumbering();
            foreach (SourceFootnote note in notes.Values) {
                if (note.Unsupported || note.Marks.Count == 0 || note.Mark.Length == 0) continue;
                if (!note.Body.Any(entry => entry.Item.Lines.Any(line => line.Text.Trim() != note.Mark))) continue;
                note.Numbering = numbering;
                foreach (FootnoteMark mark in note.Marks) mark.Item.Footnotes.Add(mark);
                foreach ((_, ImportItem item) in note.Body) removed.Add(item);
                foreach ((_, ImportItem item) in note.SeparateMarks) removed.Add(item);
            }
            if (removed.Count == 0) return;
            foreach (List<ImportItem> items in pageItems) items.RemoveAll(removed.Contains);
        }

        private static void CollectFootnotes(
            PdfCore.PdfLogicalPage page,
            int pageIndex,
            List<ImportItem> items,
            Dictionary<PdfCore.PdfTextSpan, (SourceFootnote Note, bool IsBody)> owners,
            List<(SourceFootnote Note, PdfCore.PdfNoteReferencePart Part)> parts) {
            foreach (PdfCore.PdfLogicalTextBlock block in page.TextBlocks) {
                if (!block.IsTableContent && block.Kind != PdfCore.PdfLogicalElementKind.ListItem) continue;
                foreach (PdfCore.PdfTextSpan span in block.Spans) {
                    if (owners.TryGetValue(span, out (SourceFootnote Note, bool IsBody) owner) && owner.IsBody) owner.Note.Unsupported = true;
                }
            }

            var text = new List<(ImportItem Item, PdfCore.PdfLogicalTextBlock Line, int Start)>();
            foreach (ImportItem item in items) {
                SourceFootnote? single = null;
                bool allBody = true, allMark = true, any = false;
                var marks = new List<(SourceFootnote Note, PdfCore.PdfLogicalTextBlock Line, PdfCore.PdfTextSpan Span, int LineStart, int Group)>();
                // A note can have several marks in one text; the runs of one mark follow each other.
                int group = 0;
                SourceFootnote? previous = null;
                int lineStart = 0;
                for (int lineIndex = 0; lineIndex < item.Lines.Count; lineIndex++) {
                    PdfCore.PdfLogicalTextBlock line = item.Lines[lineIndex];
                    foreach (PdfCore.PdfTextSpan span in line.Spans) {
                        if (string.IsNullOrWhiteSpace(span.Text)) continue;
                        any = true;
                        if (!owners.TryGetValue(span, out (SourceFootnote Note, bool IsBody) owner)) {
                            allBody = allMark = false;
                            previous = null;
                            continue;
                        }
                        if (previous != owner.Note) group++;
                        previous = owner.Note;
                        if (single != null && single != owner.Note) allBody = false;
                        single = owner.Note;
                        if (owner.IsBody) allMark = false;
                        else {
                            allBody = false;
                            marks.Add((owner.Note, line, span, lineStart, group));
                        }
                    }
                    if (lineIndex + 1 < item.Lines.Count) lineStart += item.GetJoinedLength(lineIndex);
                }
                if (!any) continue;
                if (allBody) {
                    single!.Body.Add((pageIndex, item));
                    continue;
                }
                if (allMark) {
                    foreach (SourceFootnote note in marks.Select(static mark => mark.Note).Distinct()) {
                        if (marks.Any(mark => mark.Note != note)) note.Unsupported = true;
                        note.SeparateMarks.Add((pageIndex, item));
                    }
                    continue;
                }

                lineStart = 0;
                for (int lineIndex = 0; lineIndex < item.Lines.Count; lineIndex++) {
                    PdfCore.PdfLogicalTextBlock line = item.Lines[lineIndex];
                    foreach (PdfCore.PdfTextSpan span in line.Spans) {
                        if (owners.TryGetValue(span, out (SourceFootnote Note, bool IsBody) owner) && owner.IsBody) owner.Note.Unsupported = true;
                    }
                    text.Add((item, line, lineStart));
                    if (lineIndex + 1 < item.Lines.Count) lineStart += item.GetJoinedLength(lineIndex);
                }
                foreach (var pieces in marks.GroupBy(static mark => mark.Group)) {
                    var first = pieces.First();
                    if (PdfCore.PdfTaggedNoteSource.TryLocateMark(item.Lines, first.Line, pieces.Select(static mark => mark.Span).ToArray(), out int from, out int to)) {
                        first.Note.Marks.Add(new FootnoteMark(first.Note, item, first.LineStart + from, to - from));
                        continue;
                    }
                    int offset = FindSpanEnd(first.Line, span => ReferenceEquals(span, first.Span), out int start);
                    if (offset < 0) continue;
                    foreach (var mark in pieces.Skip(1)) {
                        if (ReferenceEquals(mark.Line, first.Line)) offset = Math.Max(offset, FindSpanEnd(mark.Line, span => ReferenceEquals(span, mark.Span), out _));
                    }
                    first.Note.Marks.Add(new FootnoteMark(first.Note, item, first.LineStart + start, offset - start));
                }
            }

            foreach ((SourceFootnote note, PdfCore.PdfNoteReferencePart part) in parts) {
                foreach ((ImportItem item, PdfCore.PdfLogicalTextBlock line, int lineStart) in text) {
                    if (!line.Spans.Contains(part.Run)) continue;
                    int spanEnd = FindSpanEnd(line, span => ReferenceEquals(span, part.Run), out int spanStart);
                    if (spanEnd >= 0 && part.TryLocate(line.Text, spanStart, spanEnd, out int start, out int end)) {
                        note.Marks.Add(new FootnoteMark(note, item, lineStart + start, end - start));
                    }
                    break;
                }
            }

            // A raised mark often reads as a line of its own; it belongs where it stands on the line beside it.
            foreach (SourceFootnote note in owners.Values.Select(static owner => owner.Note).Distinct()) {
                foreach ((int markPage, ImportItem item) in note.SeparateMarks.ToArray()) {
                    if (markPage != pageIndex) continue;
                    PdfCore.PdfLogicalTextBlock mark = item.Lines[0];
                    (ImportItem Item, PdfCore.PdfLogicalTextBlock Line, int Start)? best = null;
                    double bestDistance = double.MaxValue;
                    foreach (var candidate in text) {
                        double distance = Math.Abs(candidate.Line.BaselineY - mark.BaselineY);
                        if (distance > candidate.Line.FontSize * 0.8D || distance >= bestDistance ||
                            mark.XEnd < candidate.Line.XStart - candidate.Line.FontSize || mark.XStart > candidate.Line.XEnd + candidate.Line.FontSize) continue;
                        best = candidate;
                        bestDistance = distance;
                    }
                    if (best == null) {
                        // A mark without a place in the text stays where it is.
                        note.SeparateMarks.Remove((markPage, item));
                        continue;
                    }
                    bool rightToLeft = PdfCore.PdfTaggedNoteSource.ReadsRightToLeft(best.Value.Line);
                    int offset = FindSpanEnd(best.Value.Line, span => PdfCore.PdfTaggedNoteSource.ReadsBefore(span, mark, rightToLeft), out _);
                    note.Marks.Add(new FootnoteMark(note, best.Value.Item, best.Value.Start + Math.Max(0, offset), 0));
                }
            }
        }

        /// <summary>Returns where the last matching span ends in the line text, or -1 when none is found.</summary>
        private static int FindSpanEnd(PdfCore.PdfLogicalTextBlock line, Func<PdfCore.PdfTextSpan, bool> match, out int start) {
            int cursor = 0, result = -1;
            start = -1;
            foreach (PdfCore.PdfTextSpan span in line.Spans) {
                if (string.IsNullOrWhiteSpace(span.Text) ||
                    !PdfCore.PdfLogicalTextBlock.TryFindNormalizedSpan(line.Text, span.Text, cursor, out int index, out int end)) continue;
                cursor = end;
                if (!match(span)) continue;
                start = index;
                result = end;
            }
            return result;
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
                note.Number = ++note.Numbering!.Last;
                if (note.Marks.Count > 1) {
                    string prefix = string.IsNullOrWhiteSpace(options.BookmarkPrefix) ? "OfficeIMO_Pdf" : options.BookmarkPrefix;
                    note.Bookmark = NormalizeBookmarkName(prefix + "_Note_" + note.Number.ToString(CultureInfo.InvariantCulture));
                    footnote.Paragraph.AddBookmark(note.Bookmark);
                }
                WordParagraph target = footnote.Paragraphs![0];
                bool started = false;
                int previousPage = -1;
                string previousText = string.Empty;
                foreach ((int page, ImportItem item) in note.Body.OrderBy(static entry => entry.Page)) {
                    // A sentence broken by the page end is one paragraph.
                    bool continues = started && page != previousPage && ContinuesSentence(previousText, item.Lines[0].Text);
                    previousPage = page;
                    previousText = item.Lines[item.Lines.Count - 1].Text;
                    IReadOnlyList<PdfCore.PdfLogicalInlineSegment> segments = item.Segments;
                    // Word prints the number itself.
                    if (!started) segments = TrimMark(segments, note.Mark, item.Lines);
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

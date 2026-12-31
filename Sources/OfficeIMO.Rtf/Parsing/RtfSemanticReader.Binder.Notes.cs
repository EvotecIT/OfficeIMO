using OfficeIMO.Rtf.Syntax;

namespace OfficeIMO.Rtf;

internal static partial class RtfSemanticReader {
    private sealed partial class Binder {
        private void ReadNote(RtfGroup group, RtfNoteKind kind, CharacterState state, int depth) {
            if (kind == RtfNoteKind.Footnote && group.Children.OfType<RtfControlWord>().Any(control => control.Name == "ftnalt")) kind = RtfNoteKind.Endnote;
            RtfParagraph savedParagraph = _currentParagraph;
            RtfTable? savedTable = _currentTable;
            RtfTableRow? savedRow = _currentRow;
            RtfHeaderFooter? savedHeaderFooter = _currentHeaderFooter;
            RtfNote? savedNote = _currentNote;
            int savedCellIndex = _currentCellIndex;
            bool savedParagraphIsInTable = _currentParagraphIsInTable;
            int savedInlineCaptureDepth = _inlineCaptureDepth;

            var note = new RtfNote(kind);
            _currentNote = note;
            _currentParagraph = new RtfParagraph();
            _currentTable = null;
            _currentRow = null;
            _currentCellIndex = 0;
            _currentParagraphIsInTable = false;
            // The note has its own paragraphs, also when it stands in the result of a field.
            _inlineCaptureDepth = 0;

            var childState = state.Clone();
            if (kind == RtfNoteKind.Annotation) {
                ReadAnnotationMetadata(group, note, childState.AnsiCodePage, childState.UnicodeSkipCount);
                if (_annotationId != null) note.Id ??= EmptyToNull(_annotationId.Trim());
                if (_annotationAuthor != null) note.Author ??= EmptyToNull(_annotationAuthor.Trim());
                _annotationId = _annotationAuthor = null;
            }

            int? paragraphsAtLastStart = null;
            foreach (RtfNode node in group.Children) {
                switch (node) {
                    case RtfControlWord control when control.Name == group.Destination:
                        break;
                    case RtfControlWord control when control.Name == "ftnalt":
                        break;
                    case RtfControlWord control when control.Name == "pard":
                        paragraphsAtLastStart = note.Paragraphs.Count;
                        ApplyControlWord(control, childState);
                        break;
                    case RtfControlWord control when kind == RtfNoteKind.Annotation && control.Name == "chatn":
                        break;
                    case RtfGroup childGroup when kind == RtfNoteKind.Annotation && IsAnnotationMetadataDestination(childGroup.Destination):
                        break;
                    case RtfGroup { Destination: "pn" } numbering:
                        ReadLegacyNumbering(numbering, childState);
                        break;
                    case RtfGroup { Destination: "listtext" } marker:
                        ReadListText(marker, childState, depth + 1);
                        break;
                    case RtfGroup childGroup:
                        WalkGroup(childGroup, childState.Clone(), depth + 1, allowDestinationSkip: true);
                        break;
                    case RtfText text:
                        AppendAnsiText(text.Text, childState);
                        break;
                    case RtfControlWord control:
                        ApplyControlWord(control, childState);
                        break;
                    case RtfControlSymbol symbol:
                        ApplyControlSymbol(symbol, childState);
                        break;
                }
            }

            bool preserveParagraphAfterBreak =
                (kind == RtfNoteKind.Footnote || kind == RtfNoteKind.Endnote) && note.Paragraphs.Count > 0;
            FlushParagraphIfNeeded(force: paragraphsAtLastStart == note.Paragraphs.Count || preserveParagraphAfterBreak, childState);
            _document.AddParsedNote(note);

            _currentParagraph = savedParagraph;
            _currentTable = savedTable;
            _currentRow = savedRow;
            _currentHeaderFooter = savedHeaderFooter;
            _currentNote = savedNote;
            _currentCellIndex = savedCellIndex;
            _currentParagraphIsInTable = savedParagraphIsInTable;
            _inlineCaptureDepth = savedInlineCaptureDepth;

            AttachNoteToCurrentInline(note);
        }

        /// <summary>The inlines of a paragraph that can still take a note, so many notes in one paragraph do not search it again each time.</summary>
        private sealed class NoteAnchors {
            internal Stack<IRtfInline> Free { get; } = new Stack<IRtfInline>();
            internal int Searched { get; set; }
        }

        private readonly Dictionary<RtfParagraph, NoteAnchors> _noteAnchors = new Dictionary<RtfParagraph, NoteAnchors>();

        private void AttachNoteToCurrentInline(RtfNote note) {
            if (!_noteAnchors.TryGetValue(_currentParagraph, out NoteAnchors? anchors)) {
                _noteAnchors.Add(_currentParagraph, anchors = new NoteAnchors());
            }
            IReadOnlyList<IRtfInline> inlines = _currentParagraph.Inlines;
            for (; anchors.Searched < inlines.Count; anchors.Searched++) {
                if (inlines[anchors.Searched] is RtfRun or RtfGeneratedText) anchors.Free.Push(inlines[anchors.Searched]);
            }

            while (anchors.Free.Count > 0) {
                switch (anchors.Free.Pop()) {
                    case RtfGeneratedText { Note: null } generatedText:
                        generatedText.Note = note;
                        return;
                    case RtfRun { Note: null } run:
                        run.Note = note;
                        return;
                }
            }

            if (note.Kind == RtfNoteKind.Footnote || note.Kind == RtfNoteKind.Endnote) {
                _currentParagraph.AddNoteReference(note);
            }
        }

        private static RtfNoteKind? TryGetNoteKind(string? destination) {
            switch (destination) {
                case "footnote":
                    return RtfNoteKind.Footnote;
                case "endnote":
                    return RtfNoteKind.Endnote;
                case "annotation":
                    return RtfNoteKind.Annotation;
                default:
                    return null;
            }
        }

        private static void ReadAnnotationMetadata(RtfGroup group, RtfNote note, int ansiCodePage, int unicodeSkipCount) {
            foreach (RtfGroup childGroup in group.Children.OfType<RtfGroup>()) {
                switch (childGroup.Destination) {
                    case "atnid":
                        note.Id = EmptyToNull(CollectPlainText(childGroup, ansiCodePage, unicodeSkipCount).Trim());
                        break;
                    case "atnauthor":
                        note.Author = EmptyToNull(CollectPlainText(childGroup, ansiCodePage, unicodeSkipCount).Trim());
                        break;
                    case "atntime":
                        note.Created = ReadPropertyTimestamp(childGroup);
                        break;
                }
            }
        }

        private static bool IsAnnotationMetadataDestination(string? destination) =>
            destination == "atnid" || destination == "atnauthor" || destination == "atntime";
    }
}

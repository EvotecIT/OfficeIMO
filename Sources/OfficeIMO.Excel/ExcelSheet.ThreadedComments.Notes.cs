using System.Globalization;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    // Excel shows a thread only when its cell also has a note whose author is tc={thread id}, with a note shape. Versions
    // without threads show that note instead. A cell with a note that someone wrote cannot show a thread as well.
    public partial class ExcelSheet {
        private const string ThreadNoteAuthorPrefix = "tc=";
        private const string ThreadNoteLink = "https://go.microsoft.com/fwlink/?linkid=870924";
        private const string RevisionNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision";
        private const string CommentsRelationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "comments";
        private const string CommentsContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml";
        private const string VmlDrawingRelationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "vmlDrawing";

        /// <summary>Refuses messages on a cell with a note that someone wrote: Excel would hide the thread and drop it on its next save.</summary>
        private static void RequireRoomForThreads(IEnumerable<string> cells, OfficeXmlNode comments, string sheetName) {
            if (comments.IsNone) return;
            var pending = new HashSet<string>(cells, StringComparer.OrdinalIgnoreCase);
            List<string> authors = ReadCommentAuthors(comments.Child(WorksheetMarkup, "authors"));
            foreach (OfficeXmlNode comment in comments.Child(WorksheetMarkup, "commentList").Children(WorksheetMarkup, "comment")) {
                if (comment.Attribute("ref") is not string reference || !pending.Contains(reference)
                    || CreateCommentInfo(comment, authors) is not { } note || GivesWayToThread(note)) continue;
                throw new InvalidOperationException($"Cell {reference} on worksheet '{sheetName}' has a note, and Excel shows either a note or a thread on a cell. "
                    + "To discuss the note, remove it with ClearComment and add its text as the first message of the thread.");
            }
        }

        // The note of a thread that is gone names an id; Excel does not show it.
        private static bool GivesWayToThread(ExcelCommentInfo note) => IsThreadPlaceholder(note) && (string.IsNullOrWhiteSpace(note.Text)
            || note.Author?.StartsWith(ThreadNoteAuthorPrefix, StringComparison.OrdinalIgnoreCase) != true
            || Guid.TryParse(note.Author.Substring(ThreadNoteAuthorPrefix.Length), out _));

        /// <summary>Refuses a note on a cell with a thread, which Excel would hide.</summary>
        private void RequireNoThreadAt(string cell) {
            if (HasThreadAt(cell)) throw new InvalidOperationException($"Cell {cell} on worksheet '{Name}' has a threaded comment, and Excel shows either a note or a thread on a cell. "
                + "Add to the thread with ReplyToThreadedComment, or remove it with RemoveThreadedCommentsAt first.");
        }

        private bool HasThreadAt(string cell) => ThreadedPartRoots(ExcelPartRef.WorksheetForMetadata(this), ThreadedRelationship)
            .Any(root => ThreadedChildren(root, "threadedComment").Any(message => string.Equals(message.Attribute("ref"), cell, StringComparison.OrdinalIgnoreCase)));

        /// <summary>Fails before threads are added to cells without a note, when the drawing could not take the shapes of their notes.</summary>
        private void RequireDrawingForThreadNotes(IEnumerable<string> cells) {
            var noted = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (OfficeXmlNode note in GetCommentsPart().Root.Child(WorksheetMarkup, "commentList").Children(WorksheetMarkup, "comment")) {
                if (note.Attribute("ref") is string reference) noted.Add(reference);
            }
            if (cells.Any(cell => !noted.Contains(cell))) RequireReadableCommentDrawing();
        }

        /// <summary>The cells whose note stands behind one of their messages. Read before an edit changes the messages.</summary>
        private HashSet<string> BoundThreadNoteCells(IEnumerable<string> cells) => ThreadNoteCells(cells, GetCommentsPart().Root,
            ThreadedPartRoots(ExcelPartRef.WorksheetForMetadata(this), ThreadedRelationship));

        /// <summary>Does the work of <see cref="BoundThreadNoteCells"/> in a package whose sheets are not loaded.</summary>
        private static HashSet<string> OwnedThreadNoteCells(OfficeOpcEditablePackage package, ExcelDeferredSheet sheet, IEnumerable<string> cells) {
            string? comments = package.GetRelatedPartName(sheet.PartName, CommentsRelationship);
            return ThreadNoteCells(cells, comments == null || !package.PartExists(comments) ? OfficeXmlNode.None : OwnedThreadedRoot(package, comments),
                OwnedThreadedParts(package, sheet.PartName, ThreadedRelationship).Select(part => OwnedThreadedRoot(package, part.Target)));
        }

        private static HashSet<string> ThreadNoteCells(IEnumerable<string> cells, OfficeXmlNode comments, IEnumerable<OfficeXmlNode> threads) {
            var pending = new HashSet<string>(cells, StringComparer.OrdinalIgnoreCase);
            var found = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (comments.IsNone) return found;
            List<string> authors = ReadCommentAuthors(comments.Child(WorksheetMarkup, "authors"));
            Func<ExcelCommentInfo, bool> isBehindMessage = NotesBehind(ReadThreadedComments(threads, new Dictionary<string, string>(), string.Empty));
            foreach (OfficeXmlNode comment in comments.Child(WorksheetMarkup, "commentList").Children(WorksheetMarkup, "comment")) {
                if (comment.Attribute("ref") is string reference && pending.Contains(reference)
                    && CreateCommentInfo(comment, authors) is { } note && isBehindMessage(note)) found.Add(reference);
            }
            return found;
        }

        /// <summary>
        /// Brings the notes behind the threads of these cells up to date, and removes them with the last message. A note that did
        /// not belong to a thread before the edit stays.
        /// </summary>
        private void WriteBoundThreadNotes(IEnumerable<string> cells, HashSet<string> noteCells) {
            var pending = new HashSet<string>(cells, StringComparer.OrdinalIgnoreCase);
            ExcelPartRef worksheet = ExcelPartRef.WorksheetForMetadata(this);
            var threads = ThreadsAt(pending, ThreadedPartRoots(worksheet, ThreadedRelationship));
            ExcelPartRef commentsPart = GetCommentsPart();
            if (commentsPart.IsNone && threads.Count == 0) return;
            if (commentsPart.IsNone) commentsPart = GetOrCreateCommentsPart();
            bool removed = WriteThreadNotes(commentsPart.Root, pending, noteCells, threads,
                (row, column) => EnsureCommentVmlShape(row, column), (row, column) => RemoveCommentVmlShape(row, column));
            DeferPartSave(commentsPart);
            if (removed) CleanupCommentArtifacts();
        }

        /// <summary>Does the work of <see cref="WriteBoundThreadNotes"/> in a package whose sheets are not loaded.</summary>
        private static void WriteOwnedThreadNotes(OfficeOpcEditablePackage package, string sheetPart, string sheetName, IEnumerable<string> cells, HashSet<string> noteCells) {
            var pending = new HashSet<string>(cells, StringComparer.OrdinalIgnoreCase);
            var threads = ThreadsAt(pending, OwnedThreadedParts(package, sheetPart, ThreadedRelationship)
                .Select(part => OwnedThreadedRoot(package, part.Target)));
            string? commentsPart = package.GetRelatedPartName(sheetPart, CommentsRelationship);
            if (commentsPart != null && !package.PartExists(commentsPart)) commentsPart = null;
            if (commentsPart == null) {
                if (threads.Count == 0) return;
                commentsPart = package.FreePartName("/xl/comments", ".xml", firstNumber: 1);
                package.CreateXmlPart(commentsPart, CommentsContentType, WorksheetMarkup, "comments");
                package.AddRelationship(sheetPart, CommentsRelationship, OfficeOpcPartNames.GetRelativeTarget(sheetPart, commentsPart));
            }

            var drawing = new OwnedNoteDrawing(package, sheetPart, sheetName);
            OfficeXmlNode comments = OwnedThreadedRoot(package, commentsPart);
            bool removed = WriteThreadNotes(comments, pending, noteCells, threads, drawing.SetShape, (row, column) => drawing.Shapes.RemoveCell(row, column));
            drawing.Save();
            if (!removed || comments.Child(WorksheetMarkup, "commentList").FirstChild.Exists) return;

            if (CanRemoveEmptyCommentsPart(comments)) RemoveOwnedRelatedPart(package, sheetPart, commentsPart);
            drawing.RemoveIfEmpty();
        }

        /// <summary>The drawing with the note shapes of a sheet that is not loaded.</summary>
        private sealed class OwnedNoteDrawing {
            private readonly OfficeOpcEditablePackage _package;
            private readonly string _sheetPart;
            private readonly string _sheetName;
            private readonly OfficeXmlNode _worksheet;
            private OfficeXmlNode _legacy;
            private string? _part;
            private CommentVmlShapeIndex? _shapes;

            internal OwnedNoteDrawing(OfficeOpcEditablePackage package, string sheetPart, string sheetName) {
                _package = package;
                _sheetPart = sheetPart;
                _sheetName = sheetName;
                _worksheet = OwnedThreadedRoot(package, sheetPart);
                _legacy = _worksheet.Child(WorksheetMarkup, "legacyDrawing");
                string? relationship = _legacy.Attribute(OfficeXmlNamespaces.Relationships, "id");
                _part = string.IsNullOrWhiteSpace(relationship) ? null : package.GetRelationshipTarget(sheetPart, relationship!);
                if (_part != null && !package.PartExists(_part)) _part = null;
            }

            // Read only when a note comes or goes; a changed text leaves the shapes alone.
            internal CommentVmlShapeIndex Shapes {
                get {
                    if (_shapes != null) return _shapes;
                    XDocument vml = _part == null ? CreateCommentVmlDocument()
                        : ReadCommentVmlDocument(() => new MemoryStream(_package.ReadPartBytes(_part), writable: false), _sheetName);
                    return _shapes = new CommentVmlShapeIndex(vml, vml.Root ?? throw new InvalidDataException("Comment drawing has no root element."));
                }
            }

            internal void SetShape(int row, int column) {
                Shapes.RemoveCell(row, column);
                Shapes.Add(AppendCommentVmlShape(Shapes.Document.Root!, row, column, visible: false, commentAnchor: null, Shapes.NextShapeId));
            }

            internal void Save() {
                if (_shapes == null) return;
                if (_part == null) {
                    _part = _package.FreePartName("/xl/drawings/vmldrawing", ".vml", firstNumber: 1);
                    _package.CreateBinaryPart(_part, HeaderFooterVmlContentType, Array.Empty<byte>());
                    string relationship = _package.AddRelationship(_sheetPart, VmlDrawingRelationship,
                        OfficeOpcPartNames.GetRelativeTarget(_sheetPart, _part));
                    if (_legacy.IsNone) {
                        _legacy = _worksheet.InsertBefore(_worksheet.CreateElement(WorksheetMarkup, "legacyDrawing"), FirstChildAfterLegacyDrawing(_worksheet));
                    }
                    _legacy.SetAttribute(OfficeXmlNamespaces.Relationships, "id", relationship);
                }
                using var output = new MemoryStream();
                _shapes.Document.Save(output);
                byte[] payload = output.ToArray();
                _package.ReplacePart(_part, payload, payload.Length);
            }

            internal void RemoveIfEmpty() {
                if (_part == null || _shapes == null || HasOtherVmlContent(_shapes.Document.Root!)) return;
                _legacy.Remove();
                RemoveOwnedRelatedPart(_package, _sheetPart, _part);
            }
        }

        private static OfficeXmlNode FirstChildAfterLegacyDrawing(OfficeXmlNode worksheet) {
            foreach (OfficeXmlNode child in worksheet.Children()) {
                if (child.NamespaceId == WorksheetMarkup && child.LocalName is "legacyDrawingHF" or "drawingHF" or "picture"
                    or "oleObjects" or "controls" or "webPublishItems" or "tableParts" or "extLst") return child;
            }
            return default;
        }

        private static void RemoveOwnedRelatedPart(OfficeOpcEditablePackage package, string owner, string target) {
            string identity = OfficeOpcPackage.GetPartIdentity(target);
            string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(owner);
            OfficeXmlNode relationships = OwnedThreadedRoot(package, relationshipsPart);
            foreach (OfficeXmlNode link in relationships.Children(OfficeXmlNamespaces.PackageRelationships, "Relationship").ToList()) {
                if (link.Attribute("TargetMode") != "External"
                    && OfficeOpcPartNames.ResolveRelationshipTarget(relationshipsPart, link.Attribute("Target")) is string part
                    && OfficeOpcPackage.GetPartIdentity(part) == identity) link.Remove();
            }
            if (relationships.FirstChild.IsNone) package.DeletePart(relationshipsPart);
            if (!HasOwnedPartReference(package, target)) package.DeletePart(target);
        }

        private static Dictionary<string, List<ExcelThreadedCommentInfo>> ThreadsAt(HashSet<string> cells, IEnumerable<OfficeXmlNode> roots) =>
            ReadThreadedComments(roots, new Dictionary<string, string>(), string.Empty)
                .Where(message => cells.Contains(message.CellReference))
                .GroupBy(message => message.CellReference, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(group => group.Key, group => group.ToList(), StringComparer.OrdinalIgnoreCase);

        private static bool WriteThreadNotes(OfficeXmlNode comments, HashSet<string> pending, HashSet<string> noteCells,
            Dictionary<string, List<ExcelThreadedCommentInfo>> threads, Action<int, int> ensureShape, Action<int, int> removeShape) {
            OfficeXmlNode authors = GetOrCreateCommentAuthors(comments);
            OfficeXmlNode list = GetOrCreateCommentList(comments);
            List<string> authorNames = ReadCommentAuthors(authors);
            var authorIds = new Dictionary<string, uint>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < authorNames.Count; i++) {
                if (!authorIds.ContainsKey(authorNames[i])) authorIds.Add(authorNames[i], (uint)i);
            }
            var notes = new Dictionary<string, OfficeXmlNode>(StringComparer.OrdinalIgnoreCase);
            foreach (OfficeXmlNode note in list.Children(WorksheetMarkup, "comment")) {
                if (note.Attribute("ref") is string reference && pending.Contains(reference)) notes[reference] = note;
            }

            bool removed = false;
            foreach (string cell in pending) {
                bool hasNote = notes.TryGetValue(cell, out OfficeXmlNode note);
                if (hasNote && !noteCells.Contains(cell) && !string.IsNullOrWhiteSpace(CreateCommentInfo(note, authorNames)!.Text)) continue;
                (int row, int column) = ExcelA1.ParseCellRef(cell);
                if (!threads.TryGetValue(cell, out List<ExcelThreadedCommentInfo>? messages)) {
                    if (!hasNote) continue;
                    note.Remove();
                    removeShape(row, column);
                    removed = true;
                    continue;
                }

                ExcelThreadedCommentInfo first = messages.FirstOrDefault(message => message.ParentId == null) ?? messages[0];
                string author = ThreadNoteAuthorPrefix + first.Id;
                if (!authorIds.TryGetValue(author, out uint authorId)) {
                    authorId = (uint)authorNames.Count;
                    authors.Append(authors.CreateElement(WorksheetMarkup, "author")).SetInnerText(author);
                    authorNames.Add(author);
                    authorIds.Add(author, authorId);
                }
                OfficeXmlNode text = BuildCommentText(FormatThreadNote(first, messages));
                if (hasNote) {
                    note.SetUInt32Attribute("authorId", authorId);
                    OfficeXmlNode previous = note.Child(WorksheetMarkup, "text");
                    note.InsertBefore(text, previous.IsNone ? note.FirstChild : previous);
                    if (previous.Exists) previous.Remove();
                } else {
                    AppendComment(list, cell, authorId, text);
                    note = list.LastChild;
                    ensureShape(row, column);
                }
                if (first.Id == null) continue;
                DeclareRevisionIds(comments);
                ExcelPartRef.SetQualifiedAttribute(note, RevisionNamespace, "uid", first.Id);
            }
            return removed;
        }

        // Versions that do not know revision ids refuse the part unless it marks them as ignorable.
        private static void DeclareRevisionIds(OfficeXmlNode comments) {
            string ignorable = string.Empty;
            foreach (OfficeXmlAttribute attribute in comments.Attributes()) {
                if (attribute.NamespaceUri == MarkupCompatibilityNamespaceUri && attribute.LocalName == "Ignorable") ignorable = attribute.Value;
            }
            string revision = DeclareFreePrefix(comments, "xr", RevisionNamespace);
            if (ignorable.Split(' ').Contains(revision)) return;
            DeclareFreePrefix(comments, "mc", MarkupCompatibilityNamespaceUri);
            ExcelPartRef.SetQualifiedAttribute(comments, MarkupCompatibilityNamespaceUri, "Ignorable", (ignorable + " " + revision).Trim());
        }

        // The part may already use the usual prefix for another namespace.
        private static string DeclareFreePrefix(OfficeXmlNode element, string preferred, string namespaceUri) {
            string prefix = preferred;
            for (int number = 1; element.Attribute(OfficeXmlNamespaces.Xmlns, prefix) is string bound && bound != namespaceUri; number++) {
                prefix = preferred + number.ToString(CultureInfo.InvariantCulture);
            }
            element.DeclareNamespace(prefix, namespaceUri);
            return prefix;
        }

        /// <summary>
        /// Recognizes the notes Excel keeps behind threads, for callers that show notes and threads together. One without its
        /// thread, as after a save by an application that drops threads, is an ordinary note.
        /// </summary>
        private Func<ExcelCommentInfo, bool> NotesBehindThreads() {
            Func<ExcelCommentInfo, bool>? isBehindThread = null;
            return note => IsThreadPlaceholder(note) && (isBehindThread ??= NotesBehind(ReadThreadedComments(
                ThreadedPartRoots(ExcelPartRef.WorksheetForMetadata(this), ThreadedRelationship), new Dictionary<string, string>(), string.Empty)))(note);
        }

        /// <summary>Recognizes the notes behind these threads: they name a message of their cell, or carry Excel's text without naming any.</summary>
        internal static Func<ExcelCommentInfo, bool> NotesBehind(IEnumerable<ExcelThreadedCommentInfo> messages) {
            Dictionary<string, HashSet<string>> threads = messages
                .GroupBy(message => message.CellReference, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(group => group.Key, group => new HashSet<string>(group.Select(message => message.Id ?? string.Empty),
                    StringComparer.OrdinalIgnoreCase), StringComparer.OrdinalIgnoreCase);
            return note => IsThreadPlaceholder(note) && threads.TryGetValue(note.CellReference, out HashSet<string>? ids)
                && (string.IsNullOrWhiteSpace(note.Text) || note.Author?.StartsWith(ThreadNoteAuthorPrefix, StringComparison.OrdinalIgnoreCase) != true
                    || ids.Contains(note.Author!.Substring(ThreadNoteAuthorPrefix.Length)));
        }

        /// <summary>The notes of the sheet without those behind its threads.</summary>
        internal IReadOnlyList<ExcelCommentInfo> GetNotesOutsideThreads() {
            Func<ExcelCommentInfo, bool> isBehindThread = NotesBehindThreads();
            return GetComments().Where(note => !isBehindThread(note)).ToArray();
        }

        private static string FormatThreadNote(ExcelThreadedCommentInfo first, List<ExcelThreadedCommentInfo> messages) {
            var text = new StringBuilder("[Threaded comment]\n\nYour version of Excel allows you to read this threaded comment; ")
                .Append("however, any edits to it will get removed if the file is opened in a newer version of Excel. ")
                .Append("Learn more: ").Append(ThreadNoteLink).Append("\n\nComment:\n    ").Append(first.Text);
            foreach (ExcelThreadedCommentInfo message in messages) {
                if (!ReferenceEquals(message, first)) text.Append("\nReply:\n    ").Append(message.Text);
            }
            return text.ToString();
        }
    }
}

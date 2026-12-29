using System.Globalization;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    // Excel shows a thread only when its cell also has a note whose author is tc={thread id}, with a note shape. Versions
    // without threads show that note instead. A note someone wrote on the cell stays as it is.
    public partial class ExcelSheet {
        private const string ThreadNoteAuthorPrefix = "tc=";
        private const string ThreadNoteLink = "https://go.microsoft.com/fwlink/?linkid=870924";
        private const string RevisionNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision";
        private const string CommentsRelationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "comments";
        private const string CommentsContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml";
        private const string VmlDrawingRelationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "vmlDrawing";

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
            Func<ExcelCommentInfo, bool> isBehindMessage = NotesBehind(ReadThreadedComments(threads, new Dictionary<string, string>(), string.Empty), includeReplies: true);
            foreach (OfficeXmlNode comment in comments.Child(WorksheetMarkup, "commentList").Children(WorksheetMarkup, "comment")) {
                if (comment.Attribute("ref") is string reference && pending.Contains(reference)
                    && CreateCommentInfo(comment, authors) is { } note && isBehindMessage(note)) found.Add(reference);
            }
            return found;
        }

        /// <summary>
        /// Brings the notes behind the threads of these cells up to date, and removes them with the last message. A note that did
        /// not belong to a thread before the edit stays, also when it was left behind by a thread that is gone.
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
        private void WriteOwnedThreadNotes(OfficeOpcEditablePackage package, ExcelDeferredSheet sheet, IEnumerable<string> cells, HashSet<string> noteCells) {
            var pending = new HashSet<string>(cells, StringComparer.OrdinalIgnoreCase);
            var threads = ThreadsAt(pending, OwnedThreadedParts(package, sheet.PartName, ThreadedRelationship)
                .Select(part => OwnedThreadedRoot(package, part.Target)));
            string? commentsPart = package.GetRelatedPartName(sheet.PartName, CommentsRelationship);
            if (commentsPart != null && !package.PartExists(commentsPart)) commentsPart = null;
            if (commentsPart == null) {
                if (threads.Count == 0) return;
                commentsPart = package.FreePartName("/xl/comments", ".xml", firstNumber: 1);
                package.CreateXmlPart(commentsPart, CommentsContentType, WorksheetMarkup, "comments");
                package.AddRelationship(sheet.PartName, CommentsRelationship, OfficeOpcPartNames.GetRelativeTarget(sheet.PartName, commentsPart));
            }

            OfficeXmlNode worksheet = OwnedThreadedRoot(package, sheet.PartName);
            OfficeXmlNode legacy = worksheet.Child(WorksheetMarkup, "legacyDrawing");
            string? relationship = legacy.Attribute(OfficeXmlNamespaces.Relationships, "id");
            string? drawing = string.IsNullOrWhiteSpace(relationship) ? null : package.GetRelationshipTarget(sheet.PartName, relationship!);
            if (drawing != null && !package.PartExists(drawing)) drawing = null;
            // Read only when a note comes or goes; a changed text leaves the shapes alone.
            CommentVmlShapeIndex? loadedShapes = null;
            CommentVmlShapeIndex Shapes() {
                if (loadedShapes != null) return loadedShapes;
                XDocument vml = drawing == null ? CreateCommentVmlDocument()
                    : ReadCommentVmlDocument(() => new MemoryStream(package.ReadPartBytes(drawing), writable: false), Name);
                return loadedShapes = new CommentVmlShapeIndex(vml, vml.Root ?? throw new InvalidDataException("Comment drawing has no root element."));
            }
            OfficeXmlNode comments = OwnedThreadedRoot(package, commentsPart);
            bool removed = WriteThreadNotes(comments, pending, noteCells, threads, (row, column) => {
                CommentVmlShapeIndex shapes = Shapes();
                shapes.RemoveCell(row, column);
                shapes.Add(AppendCommentVmlShape(shapes.Document.Root!, row, column, visible: false, commentAnchor: null, shapes.NextShapeId));
            }, (row, column) => Shapes().RemoveCell(row, column));

            if (loadedShapes != null) {
                if (drawing == null) {
                    drawing = package.FreePartName("/xl/drawings/vmldrawing", ".vml", firstNumber: 1);
                    package.CreateBinaryPart(drawing, HeaderFooterVmlContentType, Array.Empty<byte>());
                    relationship = package.AddRelationship(sheet.PartName, VmlDrawingRelationship,
                        OfficeOpcPartNames.GetRelativeTarget(sheet.PartName, drawing));
                    if (legacy.IsNone) {
                        legacy = worksheet.InsertBefore(worksheet.CreateElement(WorksheetMarkup, "legacyDrawing"), FirstChildAfterLegacyDrawing(worksheet));
                    }
                    legacy.SetAttribute(OfficeXmlNamespaces.Relationships, "id", relationship);
                }
                using var output = new MemoryStream();
                loadedShapes.Document.Save(output);
                byte[] payload = output.ToArray();
                package.ReplacePart(drawing, payload, payload.Length);
            }
            if (!removed || comments.Child(WorksheetMarkup, "commentList").FirstChild.Exists) return;

            if (CanRemoveEmptyCommentsPart(comments)) RemoveOwnedRelatedPart(package, sheet.PartName, commentsPart);
            if (drawing != null && loadedShapes != null && !HasOtherVmlContent(loadedShapes.Document.Root!)) {
                legacy.Remove();
                RemoveOwnedRelatedPart(package, sheet.PartName, drawing);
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

        private bool WriteThreadNotes(OfficeXmlNode comments, HashSet<string> pending, HashSet<string> noteCells,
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

        /// <summary>Recognizes the notes behind these threads: they name a thread of their cell, or carry Excel's text without naming any.</summary>
        internal static Func<ExcelCommentInfo, bool> NotesBehind(IEnumerable<ExcelThreadedCommentInfo> messages, bool includeReplies = false) {
            Dictionary<string, HashSet<string>> threads = messages.Where(message => includeReplies || message.ParentId == null)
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

using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;
using System.Xml.Linq;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Immutable worksheet comment metadata.
    /// </summary>
    public sealed class ExcelCommentInfo {
        internal ExcelCommentInfo(string cellReference, int row, int column, string? author, string text, IReadOnlyList<ExcelRichTextRun>? richTextRuns = null) {
            CellReference = cellReference;
            Row = row;
            Column = column;
            Author = author;
            Text = text;
            RichTextRuns = richTextRuns ?? Array.Empty<ExcelRichTextRun>();
        }

        /// <summary>A1 cell reference where the comment is attached.</summary>
        public string CellReference { get; }

        /// <summary>1-based row index where the comment is attached.</summary>
        public int Row { get; }

        /// <summary>1-based column index where the comment is attached.</summary>
        public int Column { get; }

        /// <summary>Comment author display name, when available.</summary>
        public string? Author { get; }

        /// <summary>Comment text content.</summary>
        public string Text { get; }

        /// <summary>Rich text runs stored in the legacy comment text.</summary>
        public IReadOnlyList<ExcelRichTextRun> RichTextRuns { get; }
    }

    /// <summary>
    /// Filters worksheet comments by author, text, and A1 range.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelCommentFilter {
        /// <summary>Only match comments whose author equals this value, ignoring case.</summary>
        public string? Author { get; set; }

        /// <summary>Only match comments whose text contains this value, ignoring case.</summary>
        public string? TextContains { get; set; }

        /// <summary>Only match comments attached to cells inside this A1 cell or range.</summary>
        public string? A1Range { get; set; }
    }

    internal sealed class ExcelCommentAnchor {
        internal ExcelCommentAnchor(int startColumn, int startDx, int startRow, int startDy, int endColumn, int endDx, int endRow, int endDy) {
            StartColumn = startColumn;
            StartDx = startDx;
            StartRow = startRow;
            StartDy = startDy;
            EndColumn = endColumn;
            EndDx = endDx;
            EndRow = endRow;
            EndDy = endDy;
        }

        internal int StartColumn { get; }

        internal int StartDx { get; }

        internal int StartRow { get; }

        internal int StartDy { get; }

        internal int EndColumn { get; }

        internal int EndDx { get; }

        internal int EndRow { get; }

        internal int EndDy { get; }
    }

    // Helpers for worksheet cell comments (notes).
    public partial class ExcelSheet {
        /// <summary>
        /// Adds or replaces a comment on the specified cell.
        /// </summary>
        /// <param name="row">1-based row index.</param>
        /// <param name="column">1-based column index.</param>
        /// <param name="text">Comment text.</param>
        /// <param name="author">Author name; null writes "OfficeIMO".</param>
        /// <param name="initials">Author initials (optional).</param>
        /// <exception cref="InvalidOperationException">The cell has a thread, beside which Excel does not show a note.</exception>
        #pragma warning disable RS0026, RS0027 // 4.0 replaces the earlier overloads; optional parameters stay last.
        public ExcelComment AddComment(int row, int column, string text, string? author = null, string? initials = null) {
        #pragma warning restore RS0026, RS0027
            if (row <= 0) throw new ArgumentOutOfRangeException(nameof(row), "Row and column are 1-based and must be positive.");
            if (column <= 0) throw new ArgumentOutOfRangeException(nameof(column), "Row and column are 1-based and must be positive.");
            ArgumentException.ThrowIfNullOrEmpty(text);
            SetCommentInternal(row, column, BuildCommentText(text), author ?? DefaultCommentAuthor, initials, visible: false);
            return new ExcelComment(this, row, column);
        }

        /// <summary>
        /// Adds or replaces a rich-text comment on the specified cell.
        /// </summary>
        /// <param name="row">1-based row index.</param>
        /// <param name="column">1-based column index.</param>
        /// <param name="runs">Rich text runs that make up the comment text.</param>
        /// <param name="author">Author name; null writes "OfficeIMO".</param>
        /// <param name="initials">Author initials (optional).</param>
        /// <exception cref="InvalidOperationException">The cell has a thread, beside which Excel does not show a note.</exception>
        #pragma warning disable RS0026, RS0027 // 4.0 replaces the earlier overloads; optional parameters stay last.
        public ExcelComment AddComment(int row, int column, IEnumerable<ExcelRichTextRun> runs, string? author = null, string? initials = null) {
        #pragma warning restore RS0026, RS0027
            if (row <= 0) throw new ArgumentOutOfRangeException(nameof(row), "Row and column are 1-based and must be positive.");
            if (column <= 0) throw new ArgumentOutOfRangeException(nameof(column), "Row and column are 1-based and must be positive.");
            SetCommentInternal(row, column, BuildCommentText(runs), author ?? DefaultCommentAuthor, initials, visible: false);
            return new ExcelComment(this, row, column);
        }

        internal void SetLegacyComment(int row, int column, string text, string author, bool visible, ExcelCommentAnchor? anchor = null) {
            if (row <= 0) throw new ArgumentOutOfRangeException(nameof(row), "Row and column are 1-based and must be positive.");
            if (column <= 0) throw new ArgumentOutOfRangeException(nameof(column), "Row and column are 1-based and must be positive.");
            ArgumentException.ThrowIfNullOrEmpty(text);
            SetCommentInternal(row, column, BuildCommentText(text), author, initials: null, visible, anchor);
        }

        internal void SetLegacyCommentRichText(int row, int column, IEnumerable<ExcelRichTextRun> runs, string author, bool visible, ExcelCommentAnchor? anchor = null) {
            if (row <= 0) throw new ArgumentOutOfRangeException(nameof(row), "Row and column are 1-based and must be positive.");
            if (column <= 0) throw new ArgumentOutOfRangeException(nameof(column), "Row and column are 1-based and must be positive.");
            SetCommentInternal(row, column, BuildCommentText(runs), author, initials: null, visible, anchor);
        }

        private void SetCommentInternal(int row, int column, OfficeXmlNode commentText, string author, string? initials, bool visible, ExcelCommentAnchor? anchor = null) {
            WriteLock(() => {
                string reference = ExcelA1.CellReference(row, column);
                string authorDisplay = NormalizeAuthor(author, initials);

                RequireNoThreadAt(reference);
                RequireReadableCommentDrawing();
                ExcelPartRef commentsPart = GetOrCreateCommentsPart();
                OfficeXmlNode comments = commentsPart.Root;
                OfficeXmlNode authors = GetOrCreateCommentAuthors(comments);
                OfficeXmlNode list = GetOrCreateCommentList(comments);

                uint authorId = EnsureAuthorId(authors, authorDisplay);
                RemoveCommentInternal(list, reference);

                AppendComment(list, reference, authorId, commentText);
                DeferPartSave(commentsPart);

                EnsureCommentVmlShape(row, column, visible, anchor);
            });
        }

        /// <summary>Adds notes to cells that have none yet. Unlike <see cref="AddComment(int, int, string, string?, string?)"/>, it looks for no note to replace.</summary>
        internal void AddImportedComments(IReadOnlyList<(int Row, int Column, string Text, string Author)> imported, CancellationToken cancellationToken) {
            if (imported.Count == 0) return;
            cancellationToken.ThrowIfCancellationRequested();
            WriteLock(() => {
                RequireReadableCommentDrawing();
                ExcelPartRef commentsPart = GetOrCreateCommentsPart();
                OfficeXmlNode comments = commentsPart.Root;
                OfficeXmlNode authors = GetOrCreateCommentAuthors(comments);
                OfficeXmlNode list = GetOrCreateCommentList(comments);
                var authorIds = new Dictionary<string, uint>(StringComparer.Ordinal);
                var vmlPart = GetOrCreateCommentVmlPart();
                var document = LoadOrCreateVmlDocument(vmlPart);
                var root = document.Root ?? throw new InvalidDataException("Comment drawing has no root element.");
                int shapeId = NextVmlShapeId(root);
                foreach (var item in imported) {
                    cancellationToken.ThrowIfCancellationRequested();
                    string reference = ExcelA1.CellReference(item.Row, item.Column);
                    if (!authorIds.TryGetValue(item.Author, out uint authorId)) {
                        authorId = EnsureAuthorId(authors, NormalizeAuthor(item.Author, null));
                        authorIds.Add(item.Author, authorId);
                    }
                    AppendComment(list, reference, authorId, BuildCommentText(item.Text));
                    AppendCommentVmlShape(root, item.Row, item.Column, false, null, shapeId++);
                }
                DeferPartSave(commentsPart);
                SaveVmlDocument(vmlPart, document);
                cancellationToken.ThrowIfCancellationRequested();
            });
        }

        /// <summary>
        /// Adds or replaces a comment on the specified A1 cell reference.
        /// </summary>
        /// <param name="a1">A1 cell reference (e.g., "B5").</param>
        /// <param name="text">Comment text.</param>
        /// <param name="author">Author name; null writes "OfficeIMO".</param>
        /// <param name="initials">Author initials (optional).</param>
        /// <exception cref="InvalidOperationException">The cell has a thread, beside which Excel does not show a note.</exception>
        #pragma warning disable RS0026, RS0027 // 4.0 replaces the earlier overloads; optional parameters stay last.
        public ExcelComment AddComment(string a1, string text, string? author = null, string? initials = null) {
        #pragma warning restore RS0026, RS0027
            var (row, col) = ExcelA1.ParseCellRef(a1);
            if (row <= 0 || col <= 0) throw new ArgumentException($"Address '{a1}' is not a valid A1 reference.", nameof(a1));
            return AddComment(row, col, text, author, initials);
        }

        /// <summary>
        /// Adds or replaces a rich-text comment on the specified A1 cell reference.
        /// </summary>
        /// <param name="a1">A1 cell reference (e.g., "B5").</param>
        /// <param name="runs">Rich text runs that make up the comment text.</param>
        /// <param name="author">Author name; null writes "OfficeIMO".</param>
        /// <param name="initials">Author initials (optional).</param>
        /// <exception cref="InvalidOperationException">The cell has a thread, beside which Excel does not show a note.</exception>
        #pragma warning disable RS0026, RS0027 // 4.0 replaces the earlier overloads; optional parameters stay last.
        public ExcelComment AddComment(string a1, IEnumerable<ExcelRichTextRun> runs, string? author = null, string? initials = null) {
        #pragma warning restore RS0026, RS0027
            var (row, col) = ExcelA1.ParseCellRef(a1);
            if (row <= 0 || col <= 0) throw new ArgumentException($"Address '{a1}' is not a valid A1 reference.", nameof(a1));
            return AddComment(row, col, runs, author, initials);
        }

        private const string DefaultCommentAuthor = "OfficeIMO";

        internal ExcelCommentInfo ReadComment(int row, int column) {
            foreach (ExcelCommentInfo comment in GetComments()) {
                if (comment.Row == row && comment.Column == column) return comment;
            }
            throw new InvalidOperationException($"{Name}!{ExcelA1.CellReference(row, column)} has no comment.");
        }

        // Edits the text or author of an existing legacy comment in place, keeping its note shape.
        internal void UpdateComment(int row, int column, IEnumerable<ExcelRichTextRun>? runs, string? author) {
            OfficeXmlNode? text = runs == null ? null : BuildCommentText(runs);
            WriteLock(() => {
                string reference = ExcelA1.CellReference(row, column);
                ExcelPartRef commentsPart = GetCommentsPart();
                OfficeXmlNode comments = commentsPart.Root;
                OfficeXmlNode list = comments.Child(WorksheetMarkup, "commentList");
                OfficeXmlNode comment = default;
                if (!list.IsNone) {
                    foreach (OfficeXmlNode candidate in list.Children(WorksheetMarkup, "comment")) {
                        if (string.Equals(candidate.Attribute("ref"), reference, StringComparison.OrdinalIgnoreCase)) {
                            comment = candidate;
                            break;
                        }
                    }
                }
                if (comment.IsNone) throw new InvalidOperationException($"{Name}!{reference} has no comment.");
                if (CreateCommentInfo(comment, ReadCommentAuthors(comments.Child(WorksheetMarkup, "authors"))) is { } info && NotesBehindThreads()(info)) RequireNoThreadAt(reference);
                if (text.HasValue) {
                    OfficeXmlNode previous = comment.Child(WorksheetMarkup, "text");
                    // The text comes first in a comment; any comment properties follow it.
                    comment.InsertBefore(text.Value, previous.IsNone ? comment.FirstChild : previous);
                    if (!previous.IsNone) previous.Remove();
                }
                if (author != null) {
                    uint authorId = EnsureAuthorId(GetOrCreateCommentAuthors(comments), NormalizeAuthor(author, null));
                    comment.SetUInt32Attribute("authorId", authorId);
                }
                DeferPartSave(commentsPart);
            });
        }

        /// <summary>
        /// Removes a note from the specified cell (if present). The note Excel keeps behind a threaded comment stays with its
        /// thread; <see cref="RemoveThreadedCommentsAt"/> removes both.
        /// </summary>
        /// <param name="row">1-based row index.</param>
        /// <param name="column">1-based column index.</param>
        public void ClearComment(int row, int column) {
            if (row <= 0) throw new ArgumentOutOfRangeException(nameof(row), "Row and column are 1-based and must be positive.");
            if (column <= 0) throw new ArgumentOutOfRangeException(nameof(column), "Row and column are 1-based and must be positive.");

            WriteLock(() => {
                string reference = ExcelA1.CellReference(row, column);

                ExcelPartRef commentsPart = GetCommentsPart();
                OfficeXmlNode list = commentsPart.Root.Child(WorksheetMarkup, "commentList");
                if (list.IsNone) {
                    RemoveCommentVmlShape(row, column);
                    return;
                }

                bool hasThread = HasThreadAt(reference);
                if (hasThread && BoundThreadNoteCells(new[] { reference }).Count > 0) return;
                if (HasNotesIn(row, column, row, column)) RequireReadableCommentDrawing();
                bool removedComment = RemoveCommentInternal(list, reference);
                if (removedComment) {
                    DeferPartSave(commentsPart);
                }

                RemoveCommentVmlShape(row, column);
                // Without the other note, the thread can show again.
                if (hasThread) WriteBoundThreadNotes(new[] { reference }, new HashSet<string>());
                CleanupCommentArtifacts();
            });
        }

        /// <summary>
        /// Removes a note from the specified A1 cell reference (if present). The note Excel keeps behind a threaded comment stays
        /// with its thread; <see cref="RemoveThreadedCommentsAt"/> removes both.
        /// </summary>
        /// <param name="a1">A1 cell reference (e.g., "B5").</param>
        public void ClearComment(string a1) {
            var (row, col) = ExcelA1.ParseCellRef(a1);
            if (row <= 0 || col <= 0) throw new ArgumentException($"Address '{a1}' is not a valid A1 reference.", nameof(a1));
            ClearComment(row, col);
        }

        /// <summary>
        /// Returns true when a comment exists for the specified cell.
        /// </summary>
        /// <param name="row">1-based row index.</param>
        /// <param name="column">1-based column index.</param>
        public bool HasComment(int row, int column) {
            if (row <= 0) throw new ArgumentOutOfRangeException(nameof(row), "Row and column are 1-based and must be positive.");
            if (column <= 0) throw new ArgumentOutOfRangeException(nameof(column), "Row and column are 1-based and must be positive.");
            string reference = ExcelA1.CellReference(row, column);
            return _excelDocument.ExecuteReadWithoutMaterializing(() => {
                const string relationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "comments";
                if (DeferredEntry is { } entry && _excelDocument.TryReadWorksheetPackage(entry, (package, sheet) => {
                    string? target = package.GetRelatedPartName(sheet.PartName, relationship);
                    if (target == null || !package.PartExists(target)) return false;
                    using OfficePooledBytes bytes = package.ReadPart(target);
                    OfficeXmlTree tree = OfficeXmlTree.Parse(bytes.Array, bytes.Length, package.Namespaces);
                    return ContainsNote(new OfficeXmlNode(tree, tree.Root), reference);
                }, out bool found)) return found;

                ExcelPartRef part = ExcelPartRef.WorksheetForMetadata(this).Parts.Select(item => item.Part)
                    .FirstOrDefault(item => item.RelationshipType == relationship);
                return ContainsNote(part.Root, reference);
            });
        }

        private static bool ContainsNote(OfficeXmlNode root, string reference) {
            foreach (OfficeXmlNode comment in root.Child(WorksheetMarkup, "commentList").Children(WorksheetMarkup, "comment")) {
                if (string.Equals(comment.Attribute("ref"), reference, StringComparison.OrdinalIgnoreCase)) return true;
            }
            return false;
        }

        /// <summary>
        /// Gets all legacy worksheet comments (notes) on this sheet, including the note Excel keeps behind each threaded comment.
        /// </summary>
        public IReadOnlyList<ExcelCommentInfo> GetComments() {
            return FindComments(null);
        }

        /// <summary>
        /// Finds legacy worksheet comments (notes) that match the supplied filter.
        /// </summary>
        /// <param name="filter">Optional author, text, and A1 range filter.</param>
        public IReadOnlyList<ExcelCommentInfo> FindComments(ExcelCommentFilter? filter) {
            OfficeXmlNode comments = GetCommentsPart().Root;
            OfficeXmlNode list = comments.Child(WorksheetMarkup, "commentList");
            if (list.IsNone) {
                return Array.Empty<ExcelCommentInfo>();
            }

            List<string> authors = ReadCommentAuthors(comments.Child(WorksheetMarkup, "authors"));
            var results = new List<ExcelCommentInfo>();
            foreach (var comment in list.Children(WorksheetMarkup, "comment")) {
                var info = CreateCommentInfo(comment, authors);
                if (info != null && CommentMatchesFilter(info, filter)) {
                    results.Add(info);
                }
            }

            return results;
        }

        /// <summary>
        /// Replaces the text, and optionally author, for comments that match the supplied filter. Leaves out the notes Excel keeps
        /// behind threaded comments, which follow their thread.
        /// </summary>
        /// <param name="filter">Author, text, and/or A1 range filter used to choose comments.</param>
        /// <param name="text">Replacement comment text.</param>
        /// <param name="author">Optional replacement author.</param>
        /// <param name="initials">Optional replacement author initials.</param>
        /// <returns>Number of comments updated.</returns>
        public int UpdateComments(ExcelCommentFilter filter, string text, string? author = null, string? initials = null) {
            ArgumentNullException.ThrowIfNull(filter);
            ArgumentException.ThrowIfNullOrEmpty(text);

            return UpdateCommentsInternal(filter, BuildCommentText(text), author, initials);
        }

        /// <summary>
        /// Replaces rich text, and optionally author, for comments that match the supplied filter. Leaves out the notes Excel keeps
        /// behind threaded comments, which follow their thread.
        /// </summary>
        /// <param name="filter">Author, text, and/or A1 range filter used to choose comments.</param>
        /// <param name="runs">Replacement rich text runs.</param>
        /// <param name="author">Optional replacement author.</param>
        /// <param name="initials">Optional replacement author initials.</param>
        /// <returns>Number of comments updated.</returns>
        public int UpdateCommentsRichText(ExcelCommentFilter filter, IEnumerable<ExcelRichTextRun> runs, string? author = null, string? initials = null) {
            ArgumentNullException.ThrowIfNull(filter);

            return UpdateCommentsInternal(filter, BuildCommentText(runs), author, initials);
        }

        private int UpdateCommentsInternal(ExcelCommentFilter filter, OfficeXmlNode commentText, string? author, string? initials) {
            int updated = 0;
            WriteLock(() => {
                ExcelPartRef commentsPart = GetCommentsPart();
                OfficeXmlNode comments = commentsPart.Root;
                OfficeXmlNode list = comments.Child(WorksheetMarkup, "commentList");
                if (list.IsNone) {
                    return;
                }

                OfficeXmlNode authorList = GetOrCreateCommentAuthors(comments);
                List<string> authors = ReadCommentAuthors(authorList);
                uint? newAuthorId = string.IsNullOrWhiteSpace(author)
                    ? null
                    : EnsureAuthorId(authorList, NormalizeAuthor(author!, initials));

                Func<ExcelCommentInfo, bool> isBehindThread = NotesBehindThreads();
                foreach (var comment in list.Children(WorksheetMarkup, "comment")) {
                    var info = CreateCommentInfo(comment, authors);
                    if (info == null || !CommentMatchesFilter(info, filter) || isBehindThread(info)) {
                        continue;
                    }

                    List<OfficeXmlNode> oldTexts = comment.Children(WorksheetMarkup, "text").ToList();
                    comment.InsertBefore(commentText.Clone(), oldTexts.Count > 0 ? oldTexts[0] : comment.FirstChild);
                    foreach (OfficeXmlNode oldText in oldTexts) oldText.Remove();
                    if (newAuthorId.HasValue) comment.SetUInt32Attribute("authorId", newAuthorId);

                    updated++;
                }

                if (updated > 0) {
                    DeferPartSave(commentsPart);
                }
            });

            return updated;
        }

        /// <summary>
        /// Removes comments that match the supplied filter. Leaves out the notes Excel keeps behind threaded comments, which go
        /// with their thread.
        /// </summary>
        /// <param name="filter">Author, text, and/or A1 range filter used to choose comments.</param>
        /// <returns>Number of comments removed.</returns>
        public int ClearComments(ExcelCommentFilter filter) {
            ArgumentNullException.ThrowIfNull(filter);

            int removed = 0;
            WriteLock(() => {
                ExcelPartRef commentsPart = GetCommentsPart();
                OfficeXmlNode comments = commentsPart.Root;
                OfficeXmlNode list = comments.Child(WorksheetMarkup, "commentList");
                if (list.IsNone) {
                    return;
                }

                List<string> authors = ReadCommentAuthors(comments.Child(WorksheetMarkup, "authors"));
                Func<ExcelCommentInfo, bool> isBehindThread = NotesBehindThreads();
                var removals = new List<(OfficeXmlNode Comment, int Row, int Column)>();
                foreach (var comment in list.Children(WorksheetMarkup, "comment")) {
                    var info = CreateCommentInfo(comment, authors);
                    if (info != null && CommentMatchesFilter(info, filter) && !isBehindThread(info)) {
                        removals.Add((comment, info.Row, info.Column));
                    }
                }

                if (removals.Count > 0) RequireReadableCommentDrawing();
                foreach (var removal in removals) {
                    removal.Comment.Remove();
                    RemoveCommentVmlShape(removal.Row, removal.Column);
                }

                removed = removals.Count;
                if (removed > 0) {
                    DeferPartSave(commentsPart);
                    string[] threads = removals.Select(removal => ExcelA1.CellReference(removal.Row, removal.Column)).Where(HasThreadAt).ToArray();
                    if (threads.Length > 0) WriteBoundThreadNotes(threads, new HashSet<string>());
                    CleanupCommentArtifacts();
                }
            });

            return removed;
        }

        private static string NormalizeAuthor(string author, string? initials) {
            string name = string.IsNullOrWhiteSpace(author) ? "OfficeIMO" : author.Trim();
            if (string.IsNullOrWhiteSpace(initials)) return name;
            return $"{name} ({initials!.Trim()})";
        }

        private static List<string> ReadCommentAuthors(OfficeXmlNode authors) {
            var names = new List<string>();
            foreach (OfficeXmlNode author in authors.Children(WorksheetMarkup, "author")) names.Add(author.InnerText);
            return names;
        }

        private static uint EnsureAuthorId(OfficeXmlNode authors, string authorDisplay) {
            uint index = 0;
            foreach (OfficeXmlNode author in authors.Children(WorksheetMarkup, "author")) {
                if (string.Equals(author.InnerText, authorDisplay, StringComparison.OrdinalIgnoreCase)) return index;
                index++;
            }
            authors.Append(authors.CreateElement(WorksheetMarkup, "author")).SetInnerText(authorDisplay);
            return index;
        }

        private static void AppendComment(OfficeXmlNode list, string reference, uint authorId, OfficeXmlNode text) {
            OfficeXmlNode comment = list.Append(list.CreateElement(WorksheetMarkup, "comment"));
            comment.SetAttribute("ref", reference);
            comment.SetUInt32Attribute("authorId", authorId);
            comment.Append(text);
        }

        private static bool RemoveCommentInternal(OfficeXmlNode list, string reference) {
            foreach (OfficeXmlNode comment in list.Children(WorksheetMarkup, "comment")) {
                if (!string.Equals(comment.Attribute("ref"), reference, StringComparison.OrdinalIgnoreCase)) continue;
                comment.Remove();
                return true;
            }
            return false;
        }

        private static OfficeXmlNode BuildCommentText(string text) {
            ArgumentException.ThrowIfNullOrEmpty(text);
            OfficeXmlTree tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), WorksheetMarkup, "text", 8);
            var note = new OfficeXmlNode(tree, tree.Root);
            OfficeXmlNode run = note.Append(note.CreateElement(WorksheetMarkup, "r"));
            OfficeXmlNode value = run.Append(run.CreateElement(WorksheetMarkup, "t"));
            value.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
            value.SetInnerText(NormalizeCommentText(text));
            return note;
        }

        private OfficeXmlNode BuildCommentText(IEnumerable<ExcelRichTextRun> runs) {
            IReadOnlyList<ExcelRichTextRun> normalizedRuns = NormalizeCommentRuns(runs);
            OfficeXmlTree tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), WorksheetMarkup, "text", 8);
            var text = new OfficeXmlNode(tree, tree.Root);
            foreach (ExcelRichTextRun run in normalizedRuns) AppendRichInlineRun(text, NormalizeCommentText(run.Text), run, encodeText: false);
            return text;
        }

        private static IReadOnlyList<ExcelRichTextRun> NormalizeCommentRuns(IEnumerable<ExcelRichTextRun> runs) {
            ArgumentNullException.ThrowIfNull(runs);
            var normalized = new List<ExcelRichTextRun>();
            foreach (var run in runs) {
                if (run == null) continue;
                normalized.Add(run.Clone(run.Text ?? string.Empty));
            }

            if (normalized.Count == 0 || normalized.All(run => string.IsNullOrEmpty(run.Text))) {
                throw new ArgumentException("At least one comment text run is required.", nameof(runs));
            }

            return normalized;
        }

        private static string NormalizeCommentText(string? text) {
            return (text ?? string.Empty).Replace("\r\n", "\n").Replace('\r', '\n');
        }

        private static ExcelCommentInfo? CreateCommentInfo(OfficeXmlNode comment, IReadOnlyList<string> authors) {
            string? reference = comment.Attribute("ref");
            if (string.IsNullOrWhiteSpace(reference)) {
                return null;
            }

            var parsed = ExcelA1.ParseCellRef(reference!);
            if (parsed.Row <= 0 || parsed.Col <= 0) {
                return null;
            }

            uint? authorId = comment.UInt32Attribute("authorId");
            string? author = authorId is uint index && index < authors.Count ? authors[(int)index] : null;
            OfficeXmlNode text = comment.Child(WorksheetMarkup, "text");
            string plainText = string.Concat(text.ContentDescendants(WorksheetMarkup, "t").Select(item => item.InnerText));
            IReadOnlyList<ExcelRichTextRun> runs = ReadInlineRichText(text, workbook: null, decode: false);
            if (runs.Count == 0 && plainText.Length > 0) runs = new[] { new ExcelRichTextRun(plainText) };
            return new ExcelCommentInfo(reference!, parsed.Row, parsed.Col, author, plainText, runs);
        }

        private static bool CommentMatchesFilter(ExcelCommentInfo info, ExcelCommentFilter? filter) {
            if (filter == null) {
                return true;
            }

            if (!string.IsNullOrWhiteSpace(filter.Author)
                && !string.Equals(info.Author, filter.Author!.Trim(), StringComparison.OrdinalIgnoreCase)) {
                return false;
            }

            if (!string.IsNullOrWhiteSpace(filter.TextContains)
                && info.Text.IndexOf(filter.TextContains!.Trim(), StringComparison.OrdinalIgnoreCase) < 0) {
                return false;
            }

            if (!string.IsNullOrWhiteSpace(filter.A1Range)) {
                var bounds = ParseCommentFilterRange(filter.A1Range!);
                if (info.Row < bounds.FirstRow
                    || info.Row > bounds.LastRow
                    || info.Column < bounds.FirstColumn
                    || info.Column > bounds.LastColumn) {
                    return false;
                }
            }

            return true;
        }

        private static (int FirstRow, int FirstColumn, int LastRow, int LastColumn) ParseCommentFilterRange(string a1Range) {
            if (ExcelA1.TryParseRange(a1Range, out int r1, out int c1, out int r2, out int c2)) {
                return (r1, c1, r2, c2);
            }

            var cell = ExcelA1.ParseCellRef(a1Range);
            if (cell.Row > 0 && cell.Col > 0) {
                return (cell.Row, cell.Col, cell.Row, cell.Col);
            }

            throw new ArgumentException($"Address '{a1Range}' is not a valid A1 cell or range.", nameof(a1Range));
        }

        private ExcelPartRef GetCommentsPart() =>
            ExcelPartRef.WorksheetForMetadata(this).FirstPartOfKind(ExcelPartKind.WorksheetComments);

        private ExcelPartRef GetOrCreateCommentsPart() {
            ExcelPartRef part = GetCommentsPart();
            if (part.IsNone) part = ExcelPartRef.WorksheetForMetadata(this).AddNewPart(ExcelPartKind.WorksheetComments);
            if (part.Root.IsNone) {
                OfficeXmlTree tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), WorksheetMarkup, "comments");
                part.SetRootMarkup(new OfficeXmlNode(tree, tree.Root).OuterXml());
            }
            return part;
        }

        private static OfficeXmlNode GetOrCreateCommentAuthors(OfficeXmlNode comments) {
            OfficeXmlNode authors = comments.Child(WorksheetMarkup, "authors");
            if (authors.Exists) return authors;
            return comments.InsertBefore(comments.CreateElement(WorksheetMarkup, "authors"), comments.FirstChild);
        }

        private static OfficeXmlNode GetOrCreateCommentList(OfficeXmlNode comments) {
            OfficeXmlNode list = comments.Child(WorksheetMarkup, "commentList");
            if (list.Exists) return list;
            return comments.InsertBefore(comments.CreateElement(WorksheetMarkup, "commentList"),
                comments.Child(WorksheetMarkup, "extLst"));
        }

        private void EnsureCommentVmlShape(int row, int column, bool visible = false, ExcelCommentAnchor? commentAnchor = null) {
            var vmlPart = GetOrCreateCommentVmlPart();
            var doc = LoadCommentVmlDocument(vmlPart);
            var root = doc.Root;
            if (root == null) return;

            CommentVmlShapeIndex shapes = GetCommentVmlShapeIndex(doc, root);
            shapes.RemoveCell(row, column);
            shapes.Add(AppendCommentVmlShape(root, row, column, visible, commentAnchor, shapes.NextShapeId));
            KeepVmlDocument(vmlPart, doc);
        }

        private static XElement AppendCommentVmlShape(XElement root, int row, int column, bool visible, ExcelCommentAnchor? commentAnchor, int shapeId) {
            var v = XNamespace.Get("urn:schemas-microsoft-com:vml");
            var o = XNamespace.Get("urn:schemas-microsoft-com:office:office");
            var x = XNamespace.Get("urn:schemas-microsoft-com:office:excel");

            string anchor = BuildAnchor(row, column, commentAnchor);
            string visibility = visible ? "visible" : "hidden";

            var shape = new XElement(v + "shape",
                new XAttribute("id", $"_x0000_s{shapeId}"),
                new XAttribute("type", "#_x0000_t202"),
                new XAttribute("style", $"position:absolute;margin-left:0pt;margin-top:0pt;width:108pt;height:59pt;z-index:1;visibility:{visibility}"),
                new XAttribute("fillcolor", "#ffffe1"),
                new XAttribute(o + "insetmode", "auto"),
                new XElement(v + "fill", new XAttribute("color2", "#ffffe1")),
                new XElement(v + "shadow", new XAttribute("on", "t"), new XAttribute("color", "black"), new XAttribute("obscured", "t")),
                new XElement(v + "path", new XAttribute(o + "connecttype", "none")),
                new XElement(v + "textbox", new XAttribute("style", "mso-direction-alt:auto"),
                    new XElement("div", new XAttribute("style", "text-align:left"))),
                new XElement(x + "ClientData",
                    new XAttribute("ObjectType", "Note"),
                    new XElement(x + "MoveWithCells"),
                    new XElement(x + "SizeWithCells"),
                    new XElement(x + "Anchor", anchor),
                    new XElement(x + "AutoFill", "False"),
                    visible ? new XElement(x + "Visible") : null,
                    new XElement(x + "Row", (row - 1).ToString(CultureInfo.InvariantCulture)),
                    new XElement(x + "Column", (column - 1).ToString(CultureInfo.InvariantCulture))
                )
            );

            root.Add(shape);
            return shape;
        }

        private bool RemoveCommentVmlShape(int row, int column) {
            var vmlPart = TryGetCommentVmlPart();
            if (vmlPart.IsNone) return false;

            var doc = LoadOrCreateVmlDocument(vmlPart);
            var root = doc.Root;
            if (root == null) return false;

            bool removed = RemoveVmlShape(root, row, column);
            if (removed) {
                SaveVmlDocument(vmlPart, doc);
            }

            return removed;
        }

        private void RemapCommentVmlShapes(
            IReadOnlyCollection<(int Row, int Col)> removed,
            IReadOnlyCollection<((int Row, int Col) OldCell, (int Row, int Col) NewCell)> moved,
            int? firstAffectedRow = null,
            int structuralRowDelta = 0,
            int? lastDeletedRow = null) {
            var removedCells = new HashSet<(int Row, int Col)>(removed);
            var movedCells = new Dictionary<(int Row, int Col), (int Row, int Col)>();
            foreach (var pair in moved) {
                if (!movedCells.ContainsKey(pair.OldCell)) {
                    movedCells.Add(pair.OldCell, pair.NewCell);
                }
            }
            var movedShapes = new HashSet<(int Row, int Col)>();
            ExcelPartRef vmlPart = TryGetCommentVmlPart();
            if (vmlPart.Exists) {
                XDocument document = LoadOrCreateVmlDocument(vmlPart);
                XElement? root = document.Root;
                if (root != null) {
                    XNamespace v = XNamespace.Get("urn:schemas-microsoft-com:vml");
                    XNamespace x = XNamespace.Get("urn:schemas-microsoft-com:office:excel");
                    bool changed = false;
                    foreach (XElement shape in root.Elements(v + "shape").ToList()) {
                        XElement? clientData = shape.Element(x + "ClientData");
                        if (clientData == null || (string?)clientData.Attribute("ObjectType") != "Note"
                            || !TryParseVmlCoordinate(clientData.Element(x + "Row")?.Value, out int zeroBasedRow)
                            || !TryParseVmlCoordinate(clientData.Element(x + "Column")?.Value, out int zeroBasedColumn)) {
                            continue;
                        }

                        var oldCell = (Row: zeroBasedRow + 1, Col: zeroBasedColumn + 1);
                        if (removedCells.Contains(oldCell)) {
                            shape.Remove();
                            changed = true;
                            continue;
                        }

                        int columnDelta = 0;
                        int commentRowDelta = 0;
                        if (movedCells.TryGetValue(oldCell, out var newCell)) {
                            clientData.SetElementValue(
                                x + "Row",
                                (newCell.Row - 1).ToString(CultureInfo.InvariantCulture));
                            clientData.SetElementValue(
                                x + "Column",
                                (newCell.Col - 1).ToString(CultureInfo.InvariantCulture));
                            columnDelta = newCell.Col - oldCell.Col;
                            commentRowDelta = newCell.Row - oldCell.Row;
                            movedShapes.Add(oldCell);
                            changed = true;
                        }

                        XElement? anchor = clientData.Element(x + "Anchor");
                        VmlAnchorPlacement placement = GetVmlAnchorPlacement(clientData, x);
                        if (firstAffectedRow.HasValue) {
                            changed |= RemapVmlAnchorRows(
                                anchor,
                                firstAffectedRow.Value,
                                structuralRowDelta,
                                lastDeletedRow,
                                columnDelta,
                                placement);
                        } else if (placement != VmlAnchorPlacement.Absolute) {
                            changed |= ShiftVmlAnchor(anchor, commentRowDelta, columnDelta);
                        }
                    }

                    if (changed) {
                        SaveVmlDocument(vmlPart, document);
                    }
                }
            }

            foreach (var pair in moved) {
                if (!movedShapes.Contains(pair.OldCell)) {
                    EnsureCommentVmlShape(pair.NewCell.Row, pair.NewCell.Col);
                }
            }
        }

        private static bool ShiftVmlAnchor(XElement? anchor, int rowDelta, int columnDelta) {
            if (!TryParseVmlAnchor(anchor, out int[] values)) {
                return false;
            }

            values[0] += columnDelta;
            values[2] += rowDelta;
            values[4] += columnDelta;
            values[6] += rowDelta;
            if (values[0] < 0
                || values[2] < 0
                || values[4] < 0
                || values[6] < 0
                || values[0] >= ExcelA1.MaxColumns
                || values[4] >= ExcelA1.MaxColumns
                || values[2] >= ExcelA1.MaxRows
                || values[6] >= ExcelA1.MaxRows) {
                throw new InvalidOperationException("Moving the comment would place its VML anchor outside worksheet limits.");
            }

            anchor!.Value = string.Join(
                ", ",
                values.Select(value => value.ToString(CultureInfo.InvariantCulture)));
            return rowDelta != 0 || columnDelta != 0;
        }

        private static bool RemapVmlAnchorRows(
            XElement? anchor,
            int firstAffectedRow,
            int rowDelta,
            int? lastDeletedRow,
            int columnDelta,
            VmlAnchorPlacement placement) {
            if (!TryParseVmlAnchor(anchor, out int[] values)) {
                return false;
            }
            if (placement == VmlAnchorPlacement.Absolute) {
                return false;
            }

            int originalFromColumn = values[0];
            int originalFromRow = values[2];
            int originalToColumn = values[4];
            int originalToRow = values[6];
            values[0] += columnDelta;
            values[4] += columnDelta;

            if (placement == VmlAnchorPlacement.OneCell) {
                int oneBasedFromRow = values[2] + 1;
                if (TryRemapShiftedReferenceRows(
                        (oneBasedFromRow, 1, oneBasedFromRow, 1),
                        firstAffectedRow,
                        rowDelta,
                        lastDeletedRow,
                        out var remappedFrom)) {
                    int newFromRow = remappedFrom?.r1 - 1 ?? firstAffectedRow - 1;
                    int actualRowDelta = newFromRow - values[2];
                    values[2] = newFromRow;
                    values[6] += actualRowDelta;
                }
            } else {
                int firstSpannedRow = values[2] + 1;
                int lastSpannedRow = values[6];
                if (lastSpannedRow >= firstSpannedRow
                    && TryRemapShiftedReferenceRows(
                        (firstSpannedRow, 1, lastSpannedRow, 1),
                        firstAffectedRow,
                        rowDelta,
                        lastDeletedRow,
                        out var remappedRows)) {
                    if (remappedRows == null) {
                        values[2] = firstAffectedRow - 1;
                        values[6] = firstAffectedRow - 1;
                    } else {
                        values[2] = remappedRows.Value.r1 - 1;
                        values[6] = remappedRows.Value.r2;
                    }
                }
            }

            if (values[0] < 0
                || values[2] < 0
                || values[4] < 0
                || values[6] < 0
                || values[2] >= ExcelA1.MaxRows
                || values[6] >= ExcelA1.MaxRows) {
                return false;
            }

            bool changed = values[0] != originalFromColumn
                || values[2] != originalFromRow
                || values[4] != originalToColumn
                || values[6] != originalToRow;
            if (!changed) {
                return false;
            }
            anchor!.Value = string.Join(
                ", ",
                values.Select(value => value.ToString(CultureInfo.InvariantCulture)));
            return true;
        }

        private static bool RemapVmlAnchorColumns(
            XElement? anchor,
            int firstAffectedColumn,
            int count,
            bool deleting,
            VmlAnchorPlacement placement) {
            if (!TryParseVmlAnchor(anchor, out int[] values)
                || placement == VmlAnchorPlacement.Absolute) return false;

            int originalFromColumn = values[0];
            int originalToColumn = values[4];
            if (placement == VmlAnchorPlacement.OneCell) {
                ExcelReference point = ExcelReference.Parse(ExcelA1.CellReference(1, values[0] + 1));
                ExcelReference? mapped = ExcelDocument.TransformColumnReference(
                    point,
                    firstAffectedColumn,
                    firstAffectedColumn + count - 1,
                    count,
                    deleting);
                int newFromColumn = mapped?.Start.Column - 1 ?? firstAffectedColumn - 1;
                int actualDelta = newFromColumn - values[0];
                values[0] = newFromColumn;
                values[4] += actualDelta;
            } else {
                int firstSpannedColumn = values[0] + 1;
                int lastSpannedColumn = values[4];
                if (lastSpannedColumn >= firstSpannedColumn) {
                    ExcelReference span = ExcelReference.Parse(
                        ExcelA1.CellReference(1, firstSpannedColumn) + ":" +
                        ExcelA1.CellReference(1, lastSpannedColumn));
                    ExcelReference? mapped = ExcelDocument.TransformColumnReference(
                        span,
                        firstAffectedColumn,
                        firstAffectedColumn + count - 1,
                        count,
                        deleting);
                    if (mapped == null) {
                        values[0] = firstAffectedColumn - 1;
                        values[4] = firstAffectedColumn - 1;
                    } else {
                        mapped.GetBounds(out _, out int firstColumn, out _, out int lastColumn);
                        values[0] = firstColumn - 1;
                        values[4] = lastColumn;
                    }
                }
            }

            if (values[0] < 0 || values[4] < 0
                || values[0] >= ExcelA1.MaxColumns || values[4] >= ExcelA1.MaxColumns) return false;
            if (values[0] == originalFromColumn && values[4] == originalToColumn) return false;
            anchor!.Value = string.Join(", ", values.Select(value => value.ToString(CultureInfo.InvariantCulture)));
            return true;
        }

        private enum VmlAnchorPlacement {
            Absolute,
            OneCell,
            TwoCell
        }

        private static VmlAnchorPlacement GetVmlAnchorPlacement(
            XElement clientData,
            XNamespace excelNamespace) {
            bool movesWithCells = clientData.Element(excelNamespace + "MoveWithCells") != null;
            bool sizesWithCells = clientData.Element(excelNamespace + "SizeWithCells") != null;
            if (sizesWithCells) {
                return VmlAnchorPlacement.TwoCell;
            }
            return movesWithCells
                ? VmlAnchorPlacement.OneCell
                : VmlAnchorPlacement.Absolute;
        }

        private static bool TryParseVmlAnchor(XElement? anchor, out int[] values) {
            values = Array.Empty<int>();
            if (anchor?.Value is not string anchorText) {
                return false;
            }

            string[] parts = anchorText.Split(',');
            if (parts.Length != 8) {
                return false;
            }

            values = new int[parts.Length];
            for (int index = 0; index < parts.Length; index++) {
                if (!int.TryParse(
                    parts[index].Trim(),
                    NumberStyles.Integer,
                    CultureInfo.InvariantCulture,
                    out values[index])) {
                    values = Array.Empty<int>();
                    return false;
                }
            }
            return true;
        }

        private static bool RemoveVmlShape(XElement root, int row, int column) {
            var v = XNamespace.Get("urn:schemas-microsoft-com:vml");
            var x = XNamespace.Get("urn:schemas-microsoft-com:office:excel");
            string rowText = (row - 1).ToString(CultureInfo.InvariantCulture);
            string colText = (column - 1).ToString(CultureInfo.InvariantCulture);

            if (!VmlShapesContainCell(root, v, x, rowText, colText)) {
                return false;
            }

            var shapes = root.Elements(v + "shape").ToList();
            bool removed = false;
            foreach (var shape in shapes) {
                if (VmlShapeMatchesCell(shape, x, rowText, colText)) {
                    shape.Remove();
                    removed = true;
                }
            }
            return removed;
        }

        private static bool VmlShapesContainCell(XElement root, XNamespace v, XNamespace x, string rowText, string colText) {
            foreach (var shape in root.Elements(v + "shape")) {
                if (VmlShapeMatchesCell(shape, x, rowText, colText)) {
                    return true;
                }
            }

            return false;
        }

        private static bool VmlShapeMatchesCell(XElement shape, XNamespace x, string rowText, string colText) {
            var clientData = shape.Element(x + "ClientData");
            if (clientData == null || (string?)clientData.Attribute("ObjectType") != "Note") return false;
            var rowEl = clientData.Element(x + "Row");
            var colEl = clientData.Element(x + "Column");
            return rowEl != null
                && colEl != null
                && string.Equals(rowEl.Value?.Trim(), rowText, StringComparison.OrdinalIgnoreCase)
                && string.Equals(colEl.Value?.Trim(), colText, StringComparison.OrdinalIgnoreCase);
        }

        private bool RemoveCommentVmlShapesInRange(int firstRow, int firstColumn, int lastRow, int lastColumn) {
            var vmlPart = TryGetCommentVmlPart();
            if (vmlPart.IsNone) return false;

            var doc = LoadOrCreateVmlDocument(vmlPart);
            var root = doc.Root;
            if (root == null) return false;

            if (RemoveVmlShapesInRange(root, firstRow, firstColumn, lastRow, lastColumn)) {
                SaveVmlDocument(vmlPart, doc);
                return true;
            }

            return false;
        }

        private static bool RemoveVmlShapesInRange(XElement root, int firstRow, int firstColumn, int lastRow, int lastColumn) {
            var v = XNamespace.Get("urn:schemas-microsoft-com:vml");
            var x = XNamespace.Get("urn:schemas-microsoft-com:office:excel");
            int firstZeroBasedRow = firstRow - 1;
            int lastZeroBasedRow = lastRow - 1;
            int firstZeroBasedColumn = firstColumn - 1;
            int lastZeroBasedColumn = lastColumn - 1;
            bool removed = false;

            if (!VmlShapesOverlapRange(root, firstZeroBasedRow, firstZeroBasedColumn, lastZeroBasedRow, lastZeroBasedColumn)) {
                return false;
            }

            foreach (var shape in root.Elements(v + "shape").ToList()) {
                var clientData = shape.Element(x + "ClientData");
                if (clientData == null || (string?)clientData.Attribute("ObjectType") != "Note") continue;

                if (!TryParseVmlCoordinate(clientData.Element(x + "Row")?.Value, out int row)
                    || !TryParseVmlCoordinate(clientData.Element(x + "Column")?.Value, out int column)) {
                    continue;
                }

                if (row >= firstZeroBasedRow
                    && row <= lastZeroBasedRow
                    && column >= firstZeroBasedColumn
                    && column <= lastZeroBasedColumn) {
                    shape.Remove();
                    removed = true;
                }
            }

            return removed;
        }

        private static bool VmlShapesOverlapRange(XElement root, int firstZeroBasedRow, int firstZeroBasedColumn, int lastZeroBasedRow, int lastZeroBasedColumn) {
            var v = XNamespace.Get("urn:schemas-microsoft-com:vml");
            var x = XNamespace.Get("urn:schemas-microsoft-com:office:excel");

            foreach (var shape in root.Elements(v + "shape")) {
                var clientData = shape.Element(x + "ClientData");
                if (clientData == null || (string?)clientData.Attribute("ObjectType") != "Note") continue;

                if (!TryParseVmlCoordinate(clientData.Element(x + "Row")?.Value, out int row)
                    || !TryParseVmlCoordinate(clientData.Element(x + "Column")?.Value, out int column)) {
                    continue;
                }

                if (row >= firstZeroBasedRow
                    && row <= lastZeroBasedRow
                    && column >= firstZeroBasedColumn
                    && column <= lastZeroBasedColumn) {
                    return true;
                }
            }

            return false;
        }

        private static bool TryParseVmlCoordinate(string? text, out int value) {
            value = 0;
            return int.TryParse(text?.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out value);
        }

        internal bool CleanupCommentArtifacts() {
            OfficeXmlNode worksheet = WorksheetMetadataRoot;
            ExcelPartRef owner = ExcelPartRef.WorksheetForMetadata(this);
            ExcelPartRef comments = owner.FirstPartOfKind(ExcelPartKind.WorksheetComments);
            bool hasComments = comments.Root.Child(WorksheetMarkup, "commentList").Child(WorksheetMarkup, "comment").Exists;
            bool changed = false;

            if (!hasComments && comments.Exists && CanRemoveEmptyCommentsPart(comments.Root)) {
                owner.DeletePart(comments);
                changed = true;
            }

            OfficeXmlNode legacy = worksheet.Child(WorksheetMarkup, "legacyDrawing");
            string? id = legacy.Attribute(OfficeXmlNamespaces.Relationships, "id");
            if (string.IsNullOrWhiteSpace(id)) return changed;

            ExcelPartRef drawing = owner.GetPartById(id);
            if (drawing.IsNone || !hasComments && drawing.Kind == ExcelPartKind.VmlDrawing) {
                if (drawing.Exists) {
                    // Controls and pictures may share the worksheet's legacy drawing with notes.
                    if (LoadOrCreateVmlDocument(drawing).Root is not { } root || HasOtherVmlContent(root)) return changed;
                    owner.DeletePart(drawing);
                }
                legacy.Remove();
                return true;
            }
            return changed;
        }

        private static bool HasOtherVmlContent(XElement root) {
            XNamespace v = "urn:schemas-microsoft-com:vml";
            XNamespace office = "urn:schemas-microsoft-com:office:office";
            return root.Elements().Any(element => element.Name != v + "shapetype" && element.Name != office + "shapelayout");
        }

        private static bool CanRemoveEmptyCommentsPart(OfficeXmlNode root) {
            foreach (OfficeXmlNode child in root.Children()) {
                if (child.Is(WorksheetMarkup, "authors")) continue;
                if (!child.Is(WorksheetMarkup, "commentList") || child.FirstChild.Exists
                    || child.HasAttributes || ExcelDocument.HasMiscellaneousPartChildren(child)) return false;
            }
            // Excel marks its comments part mc:Ignorable="xr"; that declaration alone does not keep an empty part.
            return root.Attributes().All(static attribute => attribute.NamespaceUri == MarkupCompatibilityNamespaceUri)
                && !ExcelDocument.HasMiscellaneousPartChildren(root);
        }

        private const string MarkupCompatibilityNamespaceUri = "http://schemas.openxmlformats.org/markup-compatibility/2006";

        private ExcelPartRef GetOrCreateCommentVmlPart() {
            OfficeXmlNode worksheet = WorksheetMetadataRoot;
            ExcelPartRef owner = ExcelPartRef.WorksheetForMetadata(this);
            OfficeXmlNode legacy = worksheet.Child(WorksheetMarkup, "legacyDrawing");
            if (legacy.Attribute(OfficeXmlNamespaces.Relationships, "id") is string id && !string.IsNullOrWhiteSpace(id)) {
                return GetCommentVmlPart(owner, id);
            }

            ExcelPartRef part = owner.AddNewPart(ExcelPartKind.VmlDrawing);
            legacy = worksheet.InsertBefore(worksheet.CreateElement(WorksheetMarkup, "legacyDrawing"),
                worksheet.Child(WorksheetMarkup, "legacyDrawingHF"));
            legacy.SetAttribute(OfficeXmlNamespaces.Relationships, "id", owner.GetIdOfPart(part));
            return part;
        }

        private ExcelPartRef TryGetCommentVmlPart() {
            string? id = WorksheetMetadataRoot.Child(WorksheetMarkup, "legacyDrawing")
                .Attribute(OfficeXmlNamespaces.Relationships, "id");
            return string.IsNullOrWhiteSpace(id) ? default : GetCommentVmlPart(ExcelPartRef.WorksheetForMetadata(this), id!);
        }

        private static ExcelPartRef GetCommentVmlPart(ExcelPartRef owner, string id) {
            ExcelPartRef part = owner.GetPartById(id);
            if (part.IsNone) throw new ArgumentOutOfRangeException(nameof(id), "The note drawing relationship does not exist.");
            if (part.Kind != ExcelPartKind.VmlDrawing) throw new InvalidCastException("The note drawing relationship does not target a VML drawing.");
            return part;
        }

        private static int NextVmlShapeId(XElement root) {
            var v = XNamespace.Get("urn:schemas-microsoft-com:vml");
            int max = 1024;
            foreach (var shape in root.Elements(v + "shape")) {
                var idAttr = shape.Attribute("id")?.Value;
                if (idAttr == null || idAttr.Length == 0) {
                    continue;
                }
                if (!idAttr.StartsWith("_x0000_s", StringComparison.OrdinalIgnoreCase)) {
                    continue;
                }

                var numPart = idAttr.Substring("_x0000_s".Length);
                if (int.TryParse(numPart, NumberStyles.Integer, CultureInfo.InvariantCulture, out int id)) {
                    if (id > max) max = id;
                }
            }
            return max + 1;
        }

        private static string BuildAnchor(int row, int column, ExcelCommentAnchor? anchor = null) {
            if (anchor != null) {
                return string.Format(
                    CultureInfo.InvariantCulture,
                    "{0}, {1}, {2}, {3}, {4}, {5}, {6}, {7}",
                    anchor.StartColumn,
                    anchor.StartDx,
                    anchor.StartRow,
                    anchor.StartDy,
                    anchor.EndColumn,
                    anchor.EndDx,
                    anchor.EndRow,
                    anchor.EndDy);
            }

            int col1 = Math.Max(0, column - 1);
            int row1 = Math.Max(0, row - 1);
            int col2 = col1 + 2;
            int row2 = row1 + 3;
            return string.Format(CultureInfo.InvariantCulture, "{0}, 15, {1}, 2, {2}, 15, {3}, 4", col1, row1, col2, row2);
        }
    }
}

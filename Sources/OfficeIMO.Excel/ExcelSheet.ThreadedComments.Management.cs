using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using System.Xml;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Options used when updating an existing threaded comment.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelThreadedCommentUpdateOptions {
        /// <summary>Threaded comment id.</summary>
        public string Id { get; set; } = string.Empty;

        /// <summary>Replacement text. Null preserves the current text.</summary>
        public string? Text { get; set; }

        /// <summary>Replacement author. Null preserves the current person.</summary>
        public string? Author { get; set; }

        /// <summary>Replacement timestamp. Null preserves the current timestamp.</summary>
        public DateTimeOffset? Created { get; set; }

        /// <summary>Replacement resolved/done state. Null preserves the current state.</summary>
        public bool? Done { get; set; }
    }

    public partial class ExcelSheet {
        /// <summary>
        /// Gets all threaded comments and replies on this worksheet.
        /// </summary>
        public IReadOnlyList<ExcelThreadedCommentInfo> GetThreadedComments() {
            return Locking.ExecuteRead(_excelDocument.EnsureLock(), () => {
                if (DeferredEntry is { } entry && _excelDocument.TryReadWorksheetPackage(entry, ReadOwnedThreadedComments,
                    out IReadOnlyList<ExcelThreadedCommentInfo> owned)) return owned;
                return ReadThreadedComments(ExcelPartRef.WorksheetForMetadata(this), ReadThreadedPeople(ExcelPartRef.Workbook(_excelDocument)), Name);
            });
        }

        /// <summary>
        /// Gets a threaded comment or reply by id, or null when it is not present on this worksheet.
        /// </summary>
        public ExcelThreadedCommentInfo? GetThreadedComment(string id) {
            string normalizedId = NormalizeThreadedId(id, nameof(id), generateIfMissing: false);
            return GetThreadedComments()
                .FirstOrDefault(comment => string.Equals(comment.Id, normalizedId, StringComparison.OrdinalIgnoreCase));
        }

        /// <summary>
        /// Adds a reply using the worksheet and cell of an existing root threaded comment.
        /// </summary>
        public ExcelThreadedCommentResult ReplyToThreadedComment(
            string parentId,
            string text,
            string author = "OfficeIMO",
            DateTimeOffset? created = null,
            string? id = null) {
            ExcelThreadedCommentInfo parent = GetThreadedComment(parentId)
                ?? throw new KeyNotFoundException($"Threaded comment '{parentId}' was not found on worksheet '{Name}'.");
            if (!string.IsNullOrWhiteSpace(parent.ParentId)) {
                throw new ArgumentException("A threaded reply must reference the root comment rather than another reply.", nameof(parentId));
            }

            return AddThreadedComment(new ExcelThreadedCommentOptions {
                Address = parent.CellReference,
                Text = text,
                Author = author,
                ParentId = parent.Id,
                Created = created,
                Id = id
            });
        }

        /// <summary>
        /// Updates the text, author, timestamp, or resolved state of an existing threaded comment.
        /// </summary>
        public ExcelThreadedCommentResult UpdateThreadedComment(ExcelThreadedCommentUpdateOptions options) {
            ArgumentNullException.ThrowIfNull(options);
            string id = NormalizeThreadedId(options.Id, nameof(options.Id), generateIfMissing: false);
            if (options.Text != null && string.IsNullOrWhiteSpace(options.Text)) {
                throw new ArgumentException("Threaded comment text cannot be empty.", nameof(options));
            }
            if (options.Author != null && string.IsNullOrWhiteSpace(options.Author)) {
                throw new ArgumentException("Threaded comment author cannot be empty.", nameof(options));
            }

            if (options.Text != null) XmlConvert.VerifyXmlChars(options.Text);
            if (options.Author != null) XmlConvert.VerifyXmlChars(options.Author.Trim());

            ExcelThreadedCommentResult? result = null;
            WriteLock(() => {
                if (DeferredEntry is { } entry && _excelDocument.TryEditWorksheetPackage(entry, (package, worksheet) => {
                    result = UpdateOwnedThreadedComment(package, worksheet, id, options);
                    string[] cells = { result.CellReference };
                    WriteOwnedThreadNotes(package, worksheet.PartName, Name, cells, OwnedThreadNoteCells(package, worksheet, cells));
                    return true;
                })) return;
                var worksheet = ExcelPartRef.WorksheetForMetadata(this);
                ExcelPartRef commentsPart = ExcelPartRef.None;
                OfficeXmlNode comment = default;
                foreach (ExcelPartRef part in worksheet.PartsOfKind(ExcelPartKind.ThreadedComments)) {
                    comment = ThreadedChildren(part.Root, "threadedComment")
                        .FirstOrDefault(candidate => string.Equals(candidate.Attribute("id"), id, StringComparison.OrdinalIgnoreCase));
                    if (comment.IsNone) continue;
                    commentsPart = part;
                    break;
                }
                if (comment.Attribute("ref") is string cell) RequireDrawingForThreadNotes(new[] { cell });
                ExcelPartRef workbook = ExcelPartRef.Workbook(_excelDocument);
                var people = ThreadedPartRoots(workbook, PersonRelationship).SelectMany(root => ThreadedChildren(root, "person"));
                ExcelPartRef peoplePart = ExcelPartRef.None;
                result = UpdateThreadedCommentMarkup(Name, comment, people,
                    () => (peoplePart = GetOrCreateBoundPersonPart(workbook)).Root, id, options,
                    () => peoplePart.SaveRoot());
                commentsPart.SaveRoot();
                string[] cells = { result.CellReference };
                WriteBoundThreadNotes(cells, BoundThreadNoteCells(cells));
                _excelDocument.MarkPackageDirty();
            });

            return result!;
        }

        /// <summary>
        /// Marks a threaded comment resolved or reopens it.
        /// </summary>
        public ExcelThreadedCommentResult SetThreadedCommentResolved(string id, bool resolved = true) {
            return UpdateThreadedComment(new ExcelThreadedCommentUpdateOptions {
                Id = id,
                Done = resolved
            });
        }

        /// <summary>
        /// Removes a threaded comment. Root-comment removal includes its reply tree by default.
        /// </summary>
        /// <param name="id">Threaded comment id.</param>
        /// <param name="removeReplies">Whether replies and imported descendant replies should be removed with the comment.</param>
        public bool RemoveThreadedComment(string id, bool removeReplies = true) {
            string normalizedId = NormalizeThreadedId(id, nameof(id), generateIfMissing: false);
            bool removed = false;
            WriteLock(() => {
                ExcelThreadedCommentInfo? comment = GetThreadedComment(normalizedId);
                string[] cells = comment == null ? Array.Empty<string>() : new[] { comment.CellReference };
                if (DeferredEntry is { } entry && _excelDocument.TryEditWorksheetPackage(entry, (package, worksheet) => {
                    HashSet<string> owned = OwnedThreadNoteCells(package, worksheet, cells);
                    removed = RemoveOwnedThreadedComments(package, worksheet, normalizedId, null, removeReplies) != 0;
                    if (removed) WriteOwnedThreadNotes(package, worksheet.PartName, Name, cells, owned);
                    return removed;
                })) return;
                HashSet<string> noteCells = BoundThreadNoteCells(cells);
                // Another thread of the cell keeps the note and its shape.
                if (noteCells.Count > 0 && !GetThreadedComments().Any(other => other.ParentId == null && other.Id != comment!.Id
                    && string.Equals(other.CellReference, comment.CellReference, StringComparison.OrdinalIgnoreCase))) RequireReadableCommentDrawing();
                removed = RemoveBoundThreadedComments(normalizedId, null, removeReplies) != 0;
                if (removed) WriteBoundThreadNotes(cells, noteCells);
            });

            return removed;
        }

        /// <summary>
        /// Removes every threaded comment and reply attached to a worksheet cell.
        /// </summary>
        public int RemoveThreadedCommentsAt(string address) {
            string cellReference = NormalizeThreadedCommentAddress(address, nameof(address));
            string[] cells = { cellReference };
            int removed = 0;
            WriteLock(() => {
                if (DeferredEntry is { } entry && _excelDocument.TryEditWorksheetPackage(entry, (package, worksheet) => {
                    HashSet<string> owned = OwnedThreadNoteCells(package, worksheet, cells);
                    removed = RemoveOwnedThreadedComments(package, worksheet, null, cellReference, removeReplies: false);
                    if (removed != 0) WriteOwnedThreadNotes(package, worksheet.PartName, Name, cells, owned);
                    return removed != 0;
                })) return;
                HashSet<string> noteCells = BoundThreadNoteCells(cells);
                if (noteCells.Count > 0) RequireReadableCommentDrawing();
                removed = RemoveBoundThreadedComments(null, cellReference, removeReplies: false);
                if (removed != 0) WriteBoundThreadNotes(cells, noteCells);
            });

            return removed;
        }

        private int RemoveBoundThreadedComments(string? id, string? reference, bool removeReplies) {
            var worksheet = ExcelPartRef.WorksheetForMetadata(this);
            ExcelPartRef[] parts = worksheet.PartsOfKind(ExcelPartKind.ThreadedComments).ToArray();
            int removed = RemoveThreadedCommentMarkup(parts, part => part.Root, (part, _) => SaveOrDeleteThreads(worksheet, part), id, reference, removeReplies);
            if (removed != 0) _excelDocument.MarkPackageDirty();
            return removed;
        }

        /// <summary>Saves threads after a removal, and deletes their part when it holds nothing else either.</summary>
        private static void SaveOrDeleteThreads(ExcelPartRef worksheet, ExcelPartRef part) {
            if (part.Root.FirstChild.IsNone) {
                byte[] markup = part.Root.OuterXml();
                if (!OfficeXmlTree.HasCommentsOrInstructions(markup, 0, markup.Length)) {
                    worksheet.DeletePart(part);
                    return;
                }
            }
            part.SaveRoot();
        }

        private static ExcelPartRef GetOrCreateBoundThreadedCommentsPart(ExcelPartRef worksheet) =>
            ExcelDocument.GetOrCreateMarkupPart(worksheet, ExcelPartKind.ThreadedComments, ThreadedNamespace, "ThreadedComments", "xltc");

        private static ExcelPartRef GetOrCreateBoundPersonPart(ExcelPartRef workbook) =>
            ExcelDocument.GetOrCreateMarkupPart(workbook, ExcelPartKind.WorkbookPeople, ThreadedNamespace, "personList", "xltc");
    }
}

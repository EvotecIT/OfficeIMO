using OfficeIMO.Excel.OpenXml;
using System.Xml;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Options used when authoring a threaded comment.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelThreadedCommentOptions {
        /// <summary>Cell address in A1 notation.</summary>
        public string Address { get; set; } = "A1";

        /// <summary>Comment text.</summary>
        public string Text { get; set; } = string.Empty;

        /// <summary>Display author stored in workbook person metadata.</summary>
        public string Author { get; set; } = "OfficeIMO";

        /// <summary>Optional parent threaded-comment id when adding a reply.</summary>
        public string? ParentId { get; set; }

        /// <summary>Optional stable comment id. A new GUID is generated when omitted.</summary>
        public string? Id { get; set; }

        /// <summary>Optional timestamp. UTC now is used when omitted.</summary>
        public DateTimeOffset? Created { get; set; }

        /// <summary>Marks the threaded comment as resolved/done.</summary>
        public bool Done { get; set; }
    }

    /// <summary>
    /// Result returned after authoring a threaded comment.
    /// </summary>
    public sealed class ExcelThreadedCommentResult {
        internal ExcelThreadedCommentResult(string sheetName, string cellReference, string id, string personId, string author, bool isReply, bool done) {
            SheetName = sheetName;
            CellReference = cellReference;
            Id = id;
            PersonId = personId;
            Author = author;
            IsReply = isReply;
            Done = done;
        }

        /// <summary>Worksheet name.</summary>
        public string SheetName { get; }

        /// <summary>Cell address in A1 notation.</summary>
        public string CellReference { get; }

        /// <summary>Threaded comment id.</summary>
        public string Id { get; }

        /// <summary>Workbook person id used by the threaded comment.</summary>
        public string PersonId { get; }

        /// <summary>Resolved author display name.</summary>
        public string Author { get; }

        /// <summary>True when the comment references a parent threaded comment.</summary>
        public bool IsReply { get; }

        /// <summary>True when the comment is marked resolved/done.</summary>
        public bool Done { get; }
    }

    public partial class ExcelSheet {
        /// <summary>
        /// Adds a threaded comment or threaded reply to the worksheet while maintaining workbook person metadata.
        /// </summary>
        /// <param name="options">Threaded comment options.</param>
        /// <exception cref="InvalidOperationException">The cell has a note, beside which Excel does not show a thread.</exception>
        public ExcelThreadedCommentResult AddThreadedComment(ExcelThreadedCommentOptions options) {
            ArgumentNullException.ThrowIfNull(options);
            return AddThreadedComments(new[] { options })[0];
        }

        /// <summary>
        /// Adds comments and replies as one prevalidated batch, indexing workbook identities and saving each part once.
        /// Replies must refer to an existing root or an earlier root in the batch, on this worksheet and cell.
        /// </summary>
        /// <param name="options">Comment options, captured before package mutation.</param>
        /// <returns>Results in input order.</returns>
        /// <exception cref="InvalidOperationException">A cell has a note, beside which Excel does not show a thread.</exception>
        public IReadOnlyList<ExcelThreadedCommentResult> AddThreadedComments(IEnumerable<ExcelThreadedCommentOptions> options) {
            ArgumentNullException.ThrowIfNull(options);
            var prepared = new List<(string Address, string Text, string Author, string Id, string? ParentId, DateTimeOffset Created, bool Done)>();
            foreach (ExcelThreadedCommentOptions item in options) {
                if (item == null) throw new ArgumentException("Comment options cannot contain null.", nameof(options));
                if (string.IsNullOrWhiteSpace(item.Address)) throw new ArgumentException("Threaded comment address is required.", nameof(options));
                if (string.IsNullOrWhiteSpace(item.Text)) throw new ArgumentException("Threaded comment text is required.", nameof(options));
                string author = string.IsNullOrWhiteSpace(item.Author) ? "OfficeIMO" : item.Author.Trim();
                prepared.Add((NormalizeThreadedCommentAddress(item.Address, nameof(options)), XmlConvert.VerifyXmlChars(item.Text),
                    XmlConvert.VerifyXmlChars(author),
                    NormalizeThreadedId(item.Id, nameof(item.Id), generateIfMissing: true),
                    string.IsNullOrWhiteSpace(item.ParentId) ? null : NormalizeThreadedId(item.ParentId, nameof(item.ParentId), generateIfMissing: false),
                    item.Created ?? DateTimeOffset.UtcNow, item.Done));
            }
            if (prepared.Count == 0) return Array.Empty<ExcelThreadedCommentResult>();
            var results = new List<ExcelThreadedCommentResult>(prepared.Count);
            string[] cells = prepared.Select(item => item.Address).ToArray();
            WriteLock(() => {
                if (DeferredEntry is { } entry && _excelDocument.TryEditWorksheetPackage(entry, (package, worksheet) => {
                    if (package.GetRelatedPartName(worksheet.PartName, CommentsRelationship) is string notes && package.PartExists(notes)) {
                        RequireRoomForThreads(cells, OwnedThreadedRoot(package, notes), Name);
                    }
                    AddOwnedThreadedComments(package, worksheet, prepared, results, nameof(options));
                    WriteOwnedThreadNotes(package, worksheet.PartName, Name, cells, new HashSet<string>(cells, StringComparer.OrdinalIgnoreCase));
                    return true;
                })) return;
                RequireRoomForThreads(cells, GetCommentsPart().Root, Name);
                RequireDrawingForThreadNotes(cells);
                var worksheet = ExcelPartRef.WorksheetForMetadata(this);
                var workbook = ExcelPartRef.Workbook(_excelDocument);
                var roots = ExcelPartRef.WorksheetParts(_excelDocument).SelectMany(part =>
                    ThreadedPartRoots(part, ThreadedRelationship).Select(root => (part.Name, root)));
                var people = ThreadedPartRoots(workbook, PersonRelationship)
                    .SelectMany(root => ThreadedChildren(root, "person"));
                ExcelPartRef commentsPart = ExcelPartRef.None;
                AddThreadedCommentsToRoots(Name, worksheet.Name, roots, people,
                    () => (commentsPart = GetOrCreateBoundThreadedCommentsPart(worksheet)).Root,
                    () => GetOrCreateBoundPersonPart(workbook).Root,
                    prepared, results, nameof(options));
                commentsPart.SaveRoot();
                foreach (ExcelPartRef part in workbook.PartsOfKind(ExcelPartKind.WorkbookPeople)) part.SaveRoot();
                WriteBoundThreadNotes(cells, new HashSet<string>(cells, StringComparer.OrdinalIgnoreCase));
                _excelDocument.MarkPackageDirty();
            });
            return results.AsReadOnly();
        }

        /// <summary>
        /// Adds a threaded comment or threaded reply to the worksheet.
        /// </summary>
        /// <exception cref="InvalidOperationException">The cell has a note, beside which Excel does not show a thread.</exception>
        public ExcelThreadedCommentResult AddThreadedComment(string address, string text, string author = "OfficeIMO", string? parentId = null, bool done = false) {
            return AddThreadedComment(new ExcelThreadedCommentOptions {
                Address = address,
                Text = text,
                Author = author,
                ParentId = parentId,
                Done = done
            });
        }

        private static string NormalizeThreadedCommentAddress(string address, string parameterName) {
            var (row, column) = ExcelA1.ParseCellRef(address);
            if (row <= 0 || column <= 0 || row > ExcelA1.MaxRows || column > ExcelA1.MaxColumns) {
                throw new ArgumentException($"Address '{address}' is not a valid A1 reference.", parameterName);
            }

            return ExcelA1.CellReference(row, column);
        }

        private static string NormalizeThreadedId(string? id, string parameterName, bool generateIfMissing) {
            if (string.IsNullOrWhiteSpace(id)) {
                if (generateIfMissing) {
                    return BracedGuid();
                }

                throw new ArgumentNullException(parameterName);
            }

            if (!Guid.TryParse(id!.Trim(), out Guid guid)) {
                throw new ArgumentException("Threaded comment ids must be GUID values.", parameterName);
            }

            return "{" + guid.ToString().ToUpperInvariant() + "}";
        }

        private static string BracedGuid() {
            return "{" + Guid.NewGuid().ToString().ToUpperInvariant() + "}";
        }

    }
}

namespace OfficeIMO.Word {
    /// <summary>
    /// Describes the kind of change found while comparing two Word documents.
    /// </summary>
    public enum WordComparisonChangeKind {
        /// <summary>Content exists only in the target document.</summary>
        Inserted,

        /// <summary>Content exists only in the source document.</summary>
        Deleted,

        /// <summary>Content exists in both documents but differs.</summary>
        Modified
    }

    /// <summary>
    /// Describes the document area where a comparison finding was detected.
    /// </summary>
    public enum WordComparisonScope {
        /// <summary>A body paragraph outside a table.</summary>
        Paragraph,

        /// <summary>A paragraph run or equivalent inline text segment.</summary>
        Run,

        /// <summary>A Word field instruction, result, or field metadata item.</summary>
        Field,

        /// <summary>A structured document tag/content control.</summary>
        ContentControl,

        /// <summary>A bookmark anchor or bookmark range.</summary>
        Bookmark,

        /// <summary>An internal or external hyperlink.</summary>
        Hyperlink,

        /// <summary>A numbered or bulleted list item.</summary>
        List,

        /// <summary>A Word comment or comment reply.</summary>
        Comment,

        /// <summary>A tracked revision or tracked formatting change.</summary>
        Revision,

        /// <summary>A table as a whole.</summary>
        Table,

        /// <summary>A table row.</summary>
        TableRow,

        /// <summary>A table cell.</summary>
        TableCell,

        /// <summary>An embedded image payload.</summary>
        Image,

        /// <summary>A bounded Wordprocessing DrawingML preset shape or shape group.</summary>
        Shape
    }

    /// <summary>
    /// Represents one machine-readable difference between two Word documents.
    /// </summary>
    public sealed class WordComparisonFinding {
        // Index in the original target rows before inserting any deleted copies.
        internal int? DeletedRowTargetIndex { get; set; }

        // A modified cell reports its target location. Its source row may precede or follow that location.
        internal int? ModifiedCellSourceRow { get; set; }
        internal bool MixedCell { get; set; }

        /// <summary>Whether a changed cell only spans or merges other columns or rows, with the same content.</summary>
        internal bool ChangesOnlyCellShape { get; set; }

        // A cell deletion reports its source location. Keep the paired row even when row findings are filtered out.
        internal int? DeletedCellTargetRow { get; set; }
        internal int DeletedCellTargetIndex { get; set; }

        /// <summary>
        /// Creates a new comparison finding.
        /// </summary>
        /// <param name="scope">Document area where the change was found.</param>
        /// <param name="changeKind">Kind of change found.</param>
        /// <param name="location">Stable, human-readable path such as <c>paragraph[0]</c> or <c>table[1]/row[2]/cell[0]</c>.</param>
        /// <param name="sourceIndex">Index in the source collection when available.</param>
        /// <param name="targetIndex">Index in the target collection when available.</param>
        /// <param name="sourceText">Source text when the finding has textual content.</param>
        /// <param name="targetText">Target text when the finding has textual content.</param>
        /// <param name="message">Short diagnostic message suitable for logs and review reports.</param>
        /// <param name="detailedLocation">Optional richer location that includes the document part or feature context.</param>
        public WordComparisonFinding(
            WordComparisonScope scope,
            WordComparisonChangeKind changeKind,
            string location,
            int? sourceIndex,
            int? targetIndex,
            string? sourceText,
            string? targetText,
            string message,
            string? detailedLocation = null) {
            ArgumentException.ThrowIfNullOrWhiteSpace(location);

            ArgumentException.ThrowIfNullOrWhiteSpace(message);

            Scope = scope;
            ChangeKind = changeKind;
            Location = location;
            DetailedLocation = string.IsNullOrWhiteSpace(detailedLocation) ? location : detailedLocation!;
            SourceIndex = sourceIndex;
            TargetIndex = targetIndex;
            SourceText = sourceText;
            TargetText = targetText;
            Message = message;
        }

        /// <summary>Document area where the change was found.</summary>
        public WordComparisonScope Scope { get; }

        /// <summary>Kind of change found.</summary>
        public WordComparisonChangeKind ChangeKind { get; }

        /// <summary>Stable, human-readable path such as <c>paragraph[0]</c> or <c>table[1]/row[2]/cell[0]</c>.</summary>
        public string Location { get; }

        /// <summary>Richer stable path that may include the document part, package URI, or feature context.</summary>
        public string DetailedLocation { get; }

        /// <summary>Index in the source collection when available.</summary>
        public int? SourceIndex { get; }

        /// <summary>Index in the target collection when available.</summary>
        public int? TargetIndex { get; }

        /// <summary>Source text when the finding has textual content.</summary>
        public string? SourceText { get; }

        /// <summary>Target text when the finding has textual content.</summary>
        public string? TargetText { get; }

        /// <summary>Short diagnostic message suitable for logs and review reports.</summary>
        public string Message { get; }
    }

    /// <summary>Stable disclosure for a document shape whose semantics are only partially modeled by structured comparison or redline generation.</summary>
    public sealed class WordComparisonLimitation {
        internal WordComparisonLimitation(string code, string message, bool sourceContainsShape, bool targetContainsShape) {
            Code = code;
            Message = message;
            SourceContainsShape = sourceContainsShape;
            TargetContainsShape = targetContainsShape;
        }

        /// <summary>Gets the stable machine-readable limitation code.</summary>
        public string Code { get; }

        /// <summary>Gets the actionable explanation of the supported boundary.</summary>
        public string Message { get; }

        /// <summary>Gets whether the source document contains the affected shape.</summary>
        public bool SourceContainsShape { get; }

        /// <summary>Gets whether the target document contains the affected shape.</summary>
        public bool TargetContainsShape { get; }
    }

    /// <summary>
    /// Machine-readable comparison result produced by <see cref="WordDocumentComparer.Compare(string, string, string?, WordComparisonOptions?)"/>.
    /// </summary>
    public sealed partial class WordComparisonResult {
        private readonly List<WordComparisonFinding> _findings = new();
        private readonly Dictionary<WordComparisonFinding, int> _documentOrders = new();
        private readonly List<WordComparisonLimitation> _limitations = new();

        internal WordComparisonResult(string sourcePath, string targetPath) {
            SourcePath = sourcePath ?? string.Empty;
            TargetPath = targetPath ?? string.Empty;
        }

        /// <summary>Source document path used for the comparison.</summary>
        public string SourcePath { get; }

        /// <summary>Target document path used for the comparison.</summary>
        public string TargetPath { get; }

        /// <summary>All detected findings in deterministic document order.</summary>
        public IReadOnlyList<WordComparisonFinding> Findings => _findings;

        /// <summary>Gets whether any differences were detected.</summary>
        public bool HasChanges => _findings.Count > 0;

        /// <summary>Gets stable disclosures for encountered shapes that are not compared with complete Word layout semantics.</summary>
        public IReadOnlyList<WordComparisonLimitation> Limitations => _limitations;

        /// <summary>Gets whether comparison encountered at least one explicitly disclosed semantic boundary.</summary>
        public bool HasLimitations => _limitations.Count > 0;

        internal void Add(WordComparisonFinding finding, int documentOrder = int.MaxValue) {
            _findings.Add(finding);
            _documentOrders[finding] = documentOrder;
        }

        /// <summary>
        /// The runs of body paragraphs between two unchanged ones, as source and target index ranges (end exclusive). Each
        /// holds the changed, inserted and deleted paragraphs of one place.
        /// </summary>
        internal List<(int SourceStart, int SourceEnd, int TargetStart, int TargetEnd)> ParagraphGaps { get; } = new();

        // The target table index in a cell finding can shift when a whole table is inserted or removed.
        internal Dictionary<int, int> ModifiedTableSources { get; } = new();

        internal void AddLimitation(WordComparisonLimitation limitation) {
            if (_limitations.Any(existing => string.Equals(existing.Code, limitation.Code, StringComparison.Ordinal))) return;
            _limitations.Add(limitation);
        }

        /// <summary>Adds the limitation, or widens the one with its code to the documents either of them affects.</summary>
        internal void MergeLimitation(WordComparisonLimitation limitation) {
            int index = _limitations.FindIndex(existing => string.Equals(existing.Code, limitation.Code, StringComparison.Ordinal));
            if (index < 0) {
                _limitations.Add(limitation);
                return;
            }

            WordComparisonLimitation existing = _limitations[index];
            _limitations[index] = new WordComparisonLimitation(existing.Code, existing.Message,
                existing.SourceContainsShape || limitation.SourceContainsShape, existing.TargetContainsShape || limitation.TargetContainsShape);
        }

        private List<WordComparisonFinding>? _placements;

        /// <summary>
        /// The findings that place both documents' parts beside each other: what was added and removed, also where the
        /// comparison's scopes leave it out of <see cref="Findings"/>.
        /// </summary>
        internal IReadOnlyList<WordComparisonFinding> Placements => _placements ?? AddedAndRemoved();

        /// <summary>Remembers the additions and removals found so far as <see cref="Placements"/>.</summary>
        internal void KeepPlacements() => _placements = AddedAndRemoved();

        private List<WordComparisonFinding> AddedAndRemoved() => _findings.FindAll(finding => finding.ChangeKind != WordComparisonChangeKind.Modified);

        internal void RemoveWhere(Predicate<WordComparisonFinding> predicate) {
            for (int i = _findings.Count - 1; i >= 0; i--) {
                WordComparisonFinding finding = _findings[i];
                if (!predicate(finding)) {
                    continue;
                }

                _findings.RemoveAt(i);
                _documentOrders.Remove(finding);
            }
        }

        internal void SortFindingsByDocumentOrder() {
            _findings.Sort((left, right) => {
                int result = GetDocumentOrder(left).CompareTo(GetDocumentOrder(right));
                if (result != 0) {
                    return result;
                }

                result = left.Scope.CompareTo(right.Scope);
                if (result != 0) {
                    return result;
                }

                result = Nullable.Compare(left.TargetIndex, right.TargetIndex);
                if (result != 0) {
                    return result;
                }

                result = Nullable.Compare(left.SourceIndex, right.SourceIndex);
                if (result != 0) {
                    return result;
                }

                return string.CompareOrdinal(left.Location, right.Location);
            });
        }

        private int GetDocumentOrder(WordComparisonFinding finding) {
            return _documentOrders.TryGetValue(finding, out int order) ? order : int.MaxValue;
        }
    }
}

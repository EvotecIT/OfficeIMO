namespace OfficeIMO.Word {
    /// <summary>
    /// Selects what <see cref="WordDocumentComparer.Compare(string, string, string?, WordComparisonOptions?)"/> writes when an output path is given.
    /// </summary>
    public enum WordComparisonOutputMode {
        /// <summary>
        /// A copy of the modified document with the differences applied as tracked changes, like Word's Compare.
        /// </summary>
        TrackedChanges,

        /// <summary>
        /// A standalone review document with a summary, a findings table and tracked snippets.
        /// </summary>
        Report
    }

    /// <summary>
    /// Controls what <see cref="WordDocumentComparer.Compare(string, string, string?, WordComparisonOptions?)"/> compares and what it writes.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class WordComparisonOptions {
        /// <summary>
        /// Ignores differences caused only by whitespace runs in text-bearing comparison scopes.
        /// </summary>
        public bool IgnoreWhitespace { get; set; }

        /// <summary>
        /// Ignores character casing in text-bearing comparison scopes.
        /// </summary>
        public bool IgnoreCase { get; set; }

        /// <summary>
        /// Compares run formatting changes such as bold, italic, fonts, and other run properties.
        /// </summary>
        public bool CompareRunFormatting { get; set; } = true;

        /// <summary>
        /// Resolves document defaults, based-on style chains, paragraph styles, character styles, and direct properties before comparing formatting.
        /// </summary>
        public bool CompareEffectiveFormatting { get; set; } = true;

        /// <summary>
        /// Compares paragraph style identifiers as paragraph findings.
        /// </summary>
        public bool CompareParagraphStyleIds { get; set; } = true;

        /// <summary>
        /// Includes run style identifiers when comparing run formatting.
        /// </summary>
        public bool CompareRunStyleIds { get; set; } = true;

        /// <summary>
        /// Limits output to the specified finding scopes. When null or empty, all enabled scopes are included.
        /// </summary>
        public ISet<WordComparisonScope>? IncludedScopes { get; set; }

        /// <summary>
        /// Removes the specified finding scopes from the output after all enabled analyzers run.
        /// </summary>
        public ISet<WordComparisonScope>? ExcludedScopes { get; set; }

        /// <summary>
        /// Compares Word fields as feature-specific findings.
        /// </summary>
        public bool CompareFields { get; set; } = true;

        /// <summary>
        /// Compares structured document tags/content controls as feature-specific findings.
        /// </summary>
        public bool CompareContentControls { get; set; } = true;

        /// <summary>
        /// Compares bookmark names, range text, and locations as feature-specific findings.
        /// </summary>
        public bool CompareBookmarks { get; set; } = true;

        /// <summary>
        /// Compares internal and external hyperlinks as feature-specific findings.
        /// </summary>
        public bool CompareHyperlinks { get; set; } = true;

        /// <summary>
        /// Compares numbered and bulleted list items as feature-specific findings.
        /// </summary>
        public bool CompareLists { get; set; } = true;

        /// <summary>
        /// Compares comments, replies, target text, and resolved metadata as feature-specific findings.
        /// </summary>
        public bool CompareComments { get; set; } = true;

        /// <summary>
        /// Compares comment author and initials metadata.
        /// </summary>
        public bool CompareCommentAuthors { get; set; } = true;

        /// <summary>
        /// Compares comment body text.
        /// </summary>
        public bool CompareCommentText { get; set; } = true;

        /// <summary>
        /// Compares comment resolved/unresolved metadata.
        /// </summary>
        public bool CompareCommentResolvedState { get; set; } = true;

        /// <summary>
        /// Compares comment target text and target container flags.
        /// </summary>
        public bool CompareCommentTargets { get; set; } = true;

        /// <summary>
        /// Compares comment replies as separate review findings.
        /// </summary>
        public bool CompareCommentReplies { get; set; } = true;

        /// <summary>
        /// Compares tracked revisions and tracked formatting metadata as feature-specific findings.
        /// </summary>
        public bool CompareRevisions { get; set; } = true;

        /// <summary>
        /// Compares revision author metadata.
        /// </summary>
        public bool CompareRevisionAuthors { get; set; } = true;

        /// <summary>
        /// Compares affected and nearby revision text.
        /// </summary>
        public bool CompareRevisionText { get; set; } = true;

        /// <summary>
        /// Compares revision part and container-location metadata.
        /// </summary>
        public bool CompareRevisionLocations { get; set; } = true;

        /// <summary>
        /// Compares embedded and externally linked images.
        /// </summary>
        public bool CompareImages { get; set; } = true;

        /// <summary>
        /// Compares bounded Wordprocessing DrawingML preset shapes and native shape groups.
        /// Charts, SmartArt, pictures, and arbitrary DrawingML extensions remain separate contracts.
        /// </summary>
        public bool CompareShapes { get; set; } = true;

        /// <summary>
        /// Compares document block order when the same comparable blocks appear in a different order.
        /// </summary>
        public bool CompareBlockOrder { get; set; } = true;

        /// <summary>
        /// Compares generated identifiers such as bookmark ids, relationship ids, comment paragraph ids, and revision ids.
        /// </summary>
        public bool CompareGeneratedIds { get; set; } = true;

        /// <summary>
        /// Compares volatile metadata such as generated comment and revision timestamps.
        /// </summary>
        public bool CompareVolatileMetadata { get; set; } = true;

        /// <summary>
        /// Selects the document written when an output path is given. The default is <see cref="WordComparisonOutputMode.TrackedChanges"/>.
        /// </summary>
        public WordComparisonOutputMode OutputMode { get; set; } = WordComparisonOutputMode.TrackedChanges;

        /// <summary>
        /// Author recorded on the tracked insertions and deletions in the output document. Null, the default, uses the
        /// edited document's last author, or "Comparison" when it records none, as Word's own compare does.
        /// </summary>
        public string? RevisionAuthor { get; set; }

        /// <summary>
        /// Timestamp recorded on the tracked insertions and deletions in the output document. Null uses the current date and time.
        /// </summary>
        public DateTimeOffset? RevisionDate { get; set; }

        /// <summary>
        /// Includes a summary section in a <see cref="WordComparisonOutputMode.Report"/> document.
        /// </summary>
        public bool IncludeSummary { get; set; } = true;

        /// <summary>
        /// Includes a findings table in a <see cref="WordComparisonOutputMode.Report"/> document.
        /// </summary>
        public bool IncludeFindingsTable { get; set; } = true;

        /// <summary>
        /// Writes text differences as tracked insertions and deletions.
        /// </summary>
        public bool TrackTextFindings { get; set; } = true;

        /// <summary>
        /// Writes feature differences as tracked revisions: content controls, hyperlinks and images in place. Field,
        /// bookmark and list differences have no revision of their own and are reported in the comparison result.
        /// </summary>
        public bool TrackFeatureFindings { get; set; } = true;

        /// <summary>
        /// Lists comment and revision differences in a report document. A tracked-changes document doesn't get added
        /// text for them; they are reported in the comparison result.
        /// </summary>
        public bool TrackReviewFindings { get; set; } = true;

        /// <summary>
        /// Writes formatting-only differences as tracked revisions.
        /// </summary>
        public bool TrackFormattingFindings { get; set; } = true;

        /// <summary>
        /// Writes a paragraph that was deleted in one place and inserted unchanged in another as a tracked move
        /// (<c>w:moveFrom</c> and <c>w:moveTo</c>), as Word's Compare does, rather than as a deletion and an insertion.
        /// </summary>
        public bool DetectMoves { get; set; } = true;

        /// <summary>Default maximum paragraphs in the main story of each document (1,000,000).</summary>
        public static int DefaultMaxParagraphs => 1_000_000;

        /// <summary>Maximum paragraphs in the main story of each document, table cells included. A larger document is refused before the comparison starts. Must be positive.</summary>
        public int MaxParagraphs { get; set; } = DefaultMaxParagraphs;
    
        internal WordComparisonOptions WithRevisionAuthor(string author) {
            var copy = (WordComparisonOptions)MemberwiseClone();
            copy.RevisionAuthor = author;
            return copy;
        }
}
}

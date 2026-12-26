using OfficeIMO.Drawing;
using OfficeIMO.GoogleWorkspace;
using OfficeIMO.Word;

namespace OfficeIMO.Word.GoogleDocs {
    /// <summary>
    /// Planning-time options for Word to Google Docs export.
    /// </summary>
    /// <remarks>
    /// <see cref="OfficeOutputOptions.LossPolicy"/> decides what happens to Word content without a native Docs equivalent:
    /// <see cref="OfficeLossPolicy.Report"/> (the default) applies the fallback chosen in <see cref="UnsupportedFeatures"/> and
    /// reports it, and <see cref="OfficeLossPolicy.Fail"/> reports that content as an error, so the preflight in
    /// <see cref="FidelityPolicy"/> refuses the export before anything is sent to Google.
    /// </remarks>
    [PowerForge.Fluent.Fluent]
    public sealed partial class GoogleDocsSaveOptions : OfficeOutputOptions {
        /// <summary>Gets or sets the Drive destination or existing document target.</summary>
        public GoogleDriveFileLocation Location { get; set; } = new GoogleDriveFileLocation();
        /// <summary>Gets or sets the title when creating a document; blank uses the source title, file name, or <c>Document</c>.</summary>
        /// <remarks>Replacing an existing document does not rename it.</remarks>
        public string? Title { get; set; }
        /// <summary>Gets or sets the policy checked against fidelity notices before mutation.</summary>
        public GoogleWorkspaceFidelityPolicy FidelityPolicy { get; set; } = new GoogleWorkspaceFidelityPolicy();
        /// <summary>Gets or sets the fallback for each Word feature without a dependable native Docs equivalent.</summary>
        public GoogleDocsUnsupportedFeatureOptions UnsupportedFeatures { get; set; } = new GoogleDocsUnsupportedFeatureOptions();
        /// <summary>Gets or sets how inline images are represented; defaults to placeholders.</summary>
        public GoogleDocsInlineImageMode InlineImageMode { get; set; } = GoogleDocsInlineImageMode.Placeholder;
        /// <summary>Gets or sets the tab selection used for reads and replacement.</summary>
        public GoogleDocsTabOptions Tabs { get; set; } = new GoogleDocsTabOptions();
        /// <summary>Gets or sets the revision policy for replacing an existing document.</summary>
        public GoogleDocsReplaceOptions Replace { get; set; } = new GoogleDocsReplaceOptions();
        /// <summary>Gets or sets how Word comments are transferred; defaults to unanchored Drive comments.</summary>
        public GoogleDocsCommentMode Comments { get; set; } = GoogleDocsCommentMode.UnanchoredDriveComments;
        /// <summary>
        /// Renders every page of the document as a PNG image, for content set to <see cref="UnsupportedFeatureMode.Rasterize"/>.
        /// Export refuses rasterized content before it sends anything to Google when this is not set.
        /// </summary>
        /// <remarks>
        /// With the OfficeIMO.Word.Pdf package: <c>PageRenderer = (document, token) =&gt; document.ToImages(new WordImageExportOptions { Format = OfficeImageExportFormat.Png }, token)</c>.
        /// The image options of that call bound the page count, pixels and bytes.
        /// </remarks>
        public Func<WordDocument, CancellationToken, IReadOnlyList<OfficeImageExportResult>>? PageRenderer { get; set; }

        /// <summary>The fallback to apply, or null when <see cref="OfficeOutputOptions.LossPolicy"/> refuses the content.</summary>
        internal UnsupportedFeatureMode? FallbackFor(UnsupportedFeatureMode mode) => LossPolicy == OfficeLossPolicy.Fail ? null : mode;
    }

    /// <summary>Per-feature fallbacks when a Word feature cannot be mapped faithfully to native Docs content. They apply while <see cref="OfficeOutputOptions.LossPolicy"/> is <see cref="OfficeLossPolicy.Report"/>.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class GoogleDocsUnsupportedFeatureOptions {
        /// <summary>Gets or sets handling for floating content; defaults to skipping it with a warning.</summary>
        public UnsupportedFeatureMode FloatingContent { get; set; } = UnsupportedFeatureMode.Skip;
        /// <summary>Gets or sets handling for charts; defaults to skipping it with a warning.</summary>
        public UnsupportedFeatureMode Charts { get; set; } = UnsupportedFeatureMode.Skip;
        /// <summary>Gets or sets handling for SmartArt; defaults to skipping it with a warning.</summary>
        public UnsupportedFeatureMode SmartArt { get; set; } = UnsupportedFeatureMode.Skip;
        /// <summary>Gets or sets handling for content controls; defaults to skipping it with a warning.</summary>
        public UnsupportedFeatureMode ContentControls { get; set; } = UnsupportedFeatureMode.Skip;
        /// <summary>Gets or sets handling for embedded objects; defaults to skipping it with a warning.</summary>
        public UnsupportedFeatureMode EmbeddedObjects { get; set; } = UnsupportedFeatureMode.Skip;
        /// <summary>Gets or sets handling for watermarks; defaults to skipping it with a warning.</summary>
        public UnsupportedFeatureMode Watermarks { get; set; } = UnsupportedFeatureMode.Skip;
        /// <summary>Gets or sets handling for comments that cannot be represented as selected; defaults to skipping it with a warning.</summary>
        public UnsupportedFeatureMode Comments { get; set; } = UnsupportedFeatureMode.Skip;
        /// <summary>Gets or sets handling for equations; defaults to writing them as text on one line with a warning.</summary>
        public UnsupportedFeatureMode Equations { get; set; } = UnsupportedFeatureMode.Flatten;
    }

    /// <summary>How exporter writes inline images into a Google document.</summary>
    public enum GoogleDocsInlineImageMode {
        /// <summary>Insert a textual placeholder instead of publishing image content.</summary>
        Placeholder = 0,
        /// <summary>Stage images in temporary publicly readable Drive files so Docs can fetch them; deletion is best-effort and must be verified.</summary>
        TemporaryPublicDriveLease = 1,
    }

    /// <summary>Which document tab is targeted by an export or replacement.</summary>
    public enum GoogleDocsTabStrategy {
        /// <summary>Target the first document tab.</summary>
        FirstTab = 0,
        /// <summary>Target the tab identified by <see cref="GoogleDocsTabOptions.TabId"/>.</summary>
        SelectedTab = 1,
        /// <summary>Replace content in every document tab.</summary>
        ReplaceEveryTab = 2,
    }

    /// <summary>Explicit tab selection for reads and writes.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class GoogleDocsTabOptions {
        /// <summary>Gets or sets the tab targeting strategy; defaults to first tab.</summary>
        public GoogleDocsTabStrategy Strategy { get; set; } = GoogleDocsTabStrategy.FirstTab;
        /// <summary>Gets or sets the required tab identifier for selected-tab targeting.</summary>
        public string? TabId { get; set; }
    }

    /// <summary>Revision behavior when replacing an existing Google document.</summary>
    public enum GoogleDocsRevisionConflictMode {
        /// <summary>Require the observed revision to match before each guarded write.</summary>
        RequireRevision = 0,
        /// <summary>Use the observed revision as a Docs target revision, allowing API-managed merge when possible.</summary>
        MergeAgainstTargetRevision = 1,
        /// <summary>Write against the latest remote content without a revision guard.</summary>
        OverwriteLatest = 2,
    }

    /// <summary>Collaboration policy for replacing an existing Google document.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class GoogleDocsReplaceOptions {
        /// <summary>Gets or sets the conflict mode; defaults to requiring an exact revision.</summary>
        public GoogleDocsRevisionConflictMode ConflictMode { get; set; } = GoogleDocsRevisionConflictMode.RequireRevision;
        /// <summary>Gets or sets the revision observed during an earlier read or import.</summary>
        public string? ExpectedRevisionId { get; set; }
    }

    /// <summary>How source comments are handled during Docs export.</summary>
    public enum GoogleDocsCommentMode {
        /// <summary>Do not create Drive comments from Word comments.</summary>
        Skip = 0,
        /// <summary>Create unanchored Drive comments with available author and reply context.</summary>
        UnanchoredDriveComments = 1,
    }
}

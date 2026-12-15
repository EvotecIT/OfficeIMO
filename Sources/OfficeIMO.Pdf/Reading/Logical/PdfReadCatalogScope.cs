namespace OfficeIMO.Pdf;

/// <summary>
/// Catalog facts scoped to the pages of a logical read. Public callers read catalog facts from
/// <see cref="PdfDocumentInfo"/>; converters that receive only a <see cref="PdfDocumentReadResult"/>
/// use this page-scoped projection.
/// </summary>
internal sealed class PdfReadCatalogScope {
    private PdfReadCatalogScope(
        IReadOnlyList<PdfBookmarkItem> bookmarks,
        IReadOnlyList<PdfPageLabel> pageLabels,
        IReadOnlyList<PdfNamedDestination> namedDestinations,
        IReadOnlyList<PdfCatalogAction> catalogActions,
        IReadOnlyList<PdfAttachmentInfo> attachments,
        PdfPortfolioInfo? portfolio,
        IReadOnlyList<PdfOutputIntentInfo> outputIntents,
        PdfXmpMetadataInfo? xmpMetadata,
        PdfTaggedContentInfo? taggedContent,
        PdfOptionalContentProperties? optionalContent,
        PdfDocumentOpenAction? openAction,
        PdfViewerPreferences? viewerPreferences,
        IReadOnlyList<PdfFormField> formFields,
        bool? acroFormNeedAppearances,
        int? acroFormSignatureFlags,
        PdfAcroFormXfaInfo? acroFormXfa,
        PdfDocumentSecurityInfo security,
        string? catalogPageMode,
        string? catalogPageLayout,
        string? catalogVersion,
        string? catalogLanguage) {
        Bookmarks = bookmarks;
        PageLabels = pageLabels;
        NamedDestinations = namedDestinations;
        CatalogActions = catalogActions;
        Attachments = attachments;
        Portfolio = portfolio;
        OutputIntents = outputIntents;
        XmpMetadata = xmpMetadata;
        TaggedContent = taggedContent;
        OptionalContent = optionalContent;
        OpenAction = openAction;
        ViewerPreferences = viewerPreferences;
        FormFields = formFields;
        AcroFormNeedAppearances = acroFormNeedAppearances;
        AcroFormSignatureFlags = acroFormSignatureFlags;
        AcroFormXfa = acroFormXfa;
        Security = security;
        CatalogPageMode = catalogPageMode;
        CatalogPageLayout = catalogPageLayout;
        CatalogVersion = catalogVersion;
        CatalogLanguage = catalogLanguage;
    }

    internal IReadOnlyList<PdfBookmarkItem> Bookmarks { get; }
    internal IReadOnlyList<PdfPageLabel> PageLabels { get; }
    internal IReadOnlyList<PdfNamedDestination> NamedDestinations { get; }
    internal IReadOnlyList<PdfCatalogAction> CatalogActions { get; }
    internal int CatalogActionCount => CatalogActions.Count;
    internal IReadOnlyList<PdfAttachmentInfo> Attachments { get; }
    internal PdfPortfolioInfo? Portfolio { get; }
    internal IReadOnlyList<PdfOutputIntentInfo> OutputIntents { get; }
    internal PdfXmpMetadataInfo? XmpMetadata { get; }
    internal PdfTaggedContentInfo? TaggedContent { get; }
    internal PdfOptionalContentProperties? OptionalContent { get; }
    internal PdfDocumentOpenAction? OpenAction { get; }
    internal PdfViewerPreferences? ViewerPreferences { get; }
    internal IReadOnlyList<PdfFormField> FormFields { get; }
    internal bool? AcroFormNeedAppearances { get; }
    internal int? AcroFormSignatureFlags { get; }
    internal PdfAcroFormXfaInfo? AcroFormXfa { get; }
    internal bool HasAcroFormXfa => AcroFormXfa is not null;
    internal PdfDocumentSecurityInfo Security { get; }
    internal bool HasSecurityState => Security.HasAnyState;
    internal string? CatalogPageMode { get; }
    internal string? CatalogPageLayout { get; }
    internal string? CatalogVersion { get; }
    internal string? CatalogLanguage { get; }

    internal static PdfReadCatalogScope From(PdfReadDocument document, int[] pageNumbers, bool useDocumentWideObjects, CancellationToken cancellationToken) =>
        new(
            useDocumentWideObjects ? document.Bookmarks : PdfPageRangeObjectFilter.FilterOutlinesByPageNumbers(document.Bookmarks, pageNumbers),
            useDocumentWideObjects ? document.PageLabels : PdfPageRangeObjectFilter.FilterPageLabelsByPageNumbers(document.PageLabels, pageNumbers),
            useDocumentWideObjects ? document.NamedDestinations : PdfPageRangeObjectFilter.FilterNamedDestinationsByPageNumbers(document.NamedDestinations, pageNumbers),
            useDocumentWideObjects ? document.CatalogActions : Array.Empty<PdfCatalogAction>(),
            useDocumentWideObjects ? document.Attachments : Array.Empty<PdfAttachmentInfo>(),
            useDocumentWideObjects ? document.Portfolio : null,
            useDocumentWideObjects ? document.GetReportOutputIntents(cancellationToken) : Array.Empty<PdfOutputIntentInfo>(),
            useDocumentWideObjects ? document.XmpMetadata : null,
            useDocumentWideObjects ? document.TaggedContent : null,
            useDocumentWideObjects ? document.OptionalContent : null,
            useDocumentWideObjects ? document.OpenAction : PdfPageRangeObjectFilter.FilterOpenActionByPageNumbers(document.OpenAction, pageNumbers),
            document.ViewerPreferences,
            useDocumentWideObjects ? document.FormFields : PdfPageRangeObjectFilter.FilterFormFieldsByPageNumbers(document.FormFields, pageNumbers, preservePageDuplicates: false),
            document.AcroFormNeedAppearances,
            document.AcroFormSignatureFlags,
            document.AcroFormXfa,
            document.Security,
            document.CatalogPageMode,
            document.CatalogPageLayout,
            document.CatalogVersion,
            document.CatalogLanguage);

    internal PdfReadCatalogScope ForPageNumbers(int[] pageNumbers, int sourcePageCount) {
        if (PdfPageRangeObjectFilter.ShouldUseDocumentWideObjects(sourcePageCount, pageNumbers)) return this;
        return new(
            PdfPageRangeObjectFilter.FilterOutlinesByPageNumbers(Bookmarks, pageNumbers),
            PdfPageRangeObjectFilter.FilterPageLabelsByPageNumbers(PageLabels, pageNumbers),
            PdfPageRangeObjectFilter.FilterNamedDestinationsByPageNumbers(NamedDestinations, pageNumbers),
            Array.Empty<PdfCatalogAction>(),
            Array.Empty<PdfAttachmentInfo>(),
            null,
            Array.Empty<PdfOutputIntentInfo>(),
            null,
            null,
            null,
            PdfPageRangeObjectFilter.FilterOpenActionByPageNumbers(OpenAction, pageNumbers),
            ViewerPreferences,
            PdfPageRangeObjectFilter.FilterFormFieldsByPageNumbers(FormFields, pageNumbers, preservePageDuplicates: false),
            AcroFormNeedAppearances,
            AcroFormSignatureFlags,
            AcroFormXfa,
            Security,
            CatalogPageMode,
            CatalogPageLayout,
            CatalogVersion,
            CatalogLanguage);
    }
}

namespace OfficeIMO.Pdf;

/// <summary>
/// Provides reusable preservation checks for PDF rewrite and manipulation operations.
/// </summary>
internal static partial class PdfRewritePreservation {
    private const double GeometryTolerance = 0.01d;

    /// <summary>
    /// Compares an original PDF and a rewritten PDF using the default preservation profile.
    /// </summary>
    public static PdfRewritePreservationReport Assess(byte[] originalPdf, byte[] rewrittenPdf) {
        return Assess(originalPdf, rewrittenPdf, null);
    }

    /// <summary>
    /// Compares an original PDF and a rewritten PDF using the supplied preservation profile.
    /// </summary>
    public static PdfRewritePreservationReport Assess(byte[] originalPdf, byte[] rewrittenPdf, PdfRewritePreservationOptions? options) {
        return Assess(originalPdf, rewrittenPdf, options, originalReadOptions: null, rewrittenReadOptions: null);
    }

    internal static PdfRewritePreservationReport Assess(
        byte[] originalPdf,
        byte[] rewrittenPdf,
        PdfRewritePreservationOptions? options,
        PdfLoadOptions? originalReadOptions,
        PdfLoadOptions? rewrittenReadOptions,
        CancellationToken cancellationToken = default) =>
        AssessCore(originalPdf, rewrittenPdf, options, originalReadOptions, rewrittenReadOptions, null, cancellationToken);

    private static PdfRewritePreservationReport AssessCore(byte[] originalPdf, byte[] rewrittenPdf,
        PdfRewritePreservationOptions? options, PdfLoadOptions? originalReadOptions, PdfLoadOptions? rewrittenReadOptions,
        PdfMutationPlan? authorizedMutation, CancellationToken cancellationToken) =>
        AssessCore(originalPdf, null, rewrittenPdf, null, options, originalReadOptions, rewrittenReadOptions, authorizedMutation, cancellationToken);

    private static PdfRewritePreservationReport AssessCore(byte[] originalPdf, PdfReadDocument? originalDocument, byte[] rewrittenPdf,
        PdfReadDocument? rewrittenDocument, PdfRewritePreservationOptions? options, PdfLoadOptions? originalReadOptions, PdfLoadOptions? rewrittenReadOptions,
        PdfMutationPlan? authorizedMutation, CancellationToken cancellationToken) {
        Guard.NotNull(originalPdf, nameof(originalPdf));
        Guard.NotNull(rewrittenPdf, nameof(rewrittenPdf));
        cancellationToken.ThrowIfCancellationRequested();

        options ??= new PdfRewritePreservationOptions();
        PdfLoadOptions? effectiveOriginalReadOptions = options.OriginalReadOptions ?? originalReadOptions;
        PdfLoadOptions? effectiveRewrittenReadOptions = options.RewrittenReadOptions ?? rewrittenReadOptions;
        if (authorizedMutation is { CanExecute: false }) throw new InvalidOperationException("Preservation proof requires an authorized mutation.");
        PdfDocumentInfo original = InspectReportInput(originalPdf, effectiveOriginalReadOptions, "original", authorizedMutation is not null, originalDocument, cancellationToken);
        PdfDocumentInfo rewritten = InspectReportInput(rewrittenPdf, effectiveRewrittenReadOptions, "rewritten", authorizedMutation is not null, rewrittenDocument, cancellationToken);
        var issues = new List<PdfRewritePreservationIssue>();

        cancellationToken.ThrowIfCancellationRequested();
        CompareCounts(issues, "PageCount", original.PageCount, rewritten.PageCount, options.PreservePageCount);
        ComparePageGeometry(issues, original, rewritten, options);
        CompareMetadata(issues, original.Properties, rewritten.Properties, options);
        CompareCounts(issues, "Outlines", original.Bookmarks.Count, rewritten.Bookmarks.Count, options.PreserveOutlines);
        CompareCounts(issues, "NamedDestinations", original.NamedDestinations.Count, rewritten.NamedDestinations.Count, options.PreserveNamedDestinations);
        CompareCounts(issues, "PageLabels", original.PageLabels.Count, rewritten.PageLabels.Count, options.PreservePageLabels);
        CompareCounts(issues, "LinkAnnotations", CountPreservedLinkAnnotations(original, options), CountPreservedLinkAnnotations(rewritten, options), options.PreserveLinkAnnotations);
        CompareCounts(issues, "Annotations", CountPreservedAnnotations(original, options), CountPreservedAnnotations(rewritten, options), options.PreserveAnnotations);
        CompareCounts(issues, "FormFields", original.FormFields.Count, rewritten.FormFields.Count, options.PreserveForms);
        CompareCounts(issues, "EmbeddedFiles", original.Attachments.Count, rewritten.Attachments.Count, options.PreserveEmbeddedFiles);
        CompareCounts(issues, "OutputIntents", original.OutputIntents.Count, rewritten.OutputIntents.Count, options.PreserveOutputIntents);
        CompareNavigationMetadata(issues, original, rewritten, options);
        CompareViewerActionState(issues, original, rewritten, options);
        CompareBooleanMarker(issues, "Forms", original.HasForms, rewritten.HasForms, options.PreserveForms);
        CompareBooleanMarker(issues, "XmpMetadata", original.HasXmpMetadata, rewritten.HasXmpMetadata, options.PreserveXmpMetadata);
        CompareBooleanMarker(issues, "OptionalContent", original.HasOptionalContent, rewritten.HasOptionalContent, options.PreserveOptionalContent);
        CompareBooleanMarker(issues, "TaggedContent", original.HasTaggedContent, rewritten.HasTaggedContent, options.PreserveTaggedContent);
        CompareAttachments(issues, original.Attachments, rewritten.Attachments, options);
        CompareOutputIntents(issues, original.OutputIntents, rewritten.OutputIntents, options);
        CompareXmpMetadata(issues, original.XmpMetadata, rewritten.XmpMetadata, options);
        CompareOptionalContent(issues, original.OptionalContent, rewritten.OptionalContent, options);
        CompareTaggedContent(issues, original.TaggedContent, rewritten.TaggedContent, options);
        cancellationToken.ThrowIfCancellationRequested();
        CompareSourceStructure(issues, original, rewritten, options);
        CompareSecurityState(issues, original.Security, rewritten.Security, options);
        CompareCatalogViewSettings(issues, original, rewritten, options);
        CompareTextMarkers(issues, rewrittenPdf, options.RequiredTextMarkers, effectiveRewrittenReadOptions, cancellationToken);

        cancellationToken.ThrowIfCancellationRequested();
        return new PdfRewritePreservationReport(original, rewritten, issues.AsReadOnly(),
            effectiveOriginalReadOptions?.PermissionPolicy ?? PdfPermissionPolicy.Enforce,
            effectiveRewrittenReadOptions?.PermissionPolicy ?? PdfPermissionPolicy.Enforce);
    }

    private static PdfDocumentInfo InspectReportInput(
        byte[] pdf,
        PdfLoadOptions? readOptions,
        string inputName,
        bool authorizedMutation, PdfReadDocument? openedDocument, CancellationToken cancellationToken) {
        PdfReadDocument document = openedDocument ?? PdfReadDocument.Open(pdf, readOptions, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        if (!authorizedMutation) document.DemandContentExtraction(inputName + " rewrite-preservation report");
        return PdfInspector.Inspect(pdf, document, cancellationToken);
    }

    /// <summary>
    /// Compares two PDFs and throws when the rewritten PDF violates the default preservation profile.
    /// </summary>
    public static PdfRewritePreservationReport AssertPreserved(byte[] originalPdf, byte[] rewrittenPdf) {
        return AssertPreserved(originalPdf, rewrittenPdf, null);
    }

    /// <summary>Compares two PDFs that the caller has already opened from exactly these bytes.</summary>
    internal static PdfRewritePreservationReport AssertPreserved(byte[] originalPdf, PdfReadDocument original, byte[] rewrittenPdf,
        PdfReadDocument rewritten, PdfRewritePreservationOptions options, CancellationToken cancellationToken) {
        PdfRewritePreservationReport report = AssessCore(originalPdf, original, rewrittenPdf, rewritten, options,
            options.OriginalReadOptions, options.RewrittenReadOptions, authorizedMutation: null, cancellationToken);
        report.ThrowIfFailed();
        return report;
    }

    /// <summary>Runs internal proof after operation authorization; report inspection snapshots retain their own extraction guards.</summary>
    internal static PdfRewritePreservationReport AssertPreservedForMutation(byte[] originalPdf, byte[] rewrittenPdf,
        PdfRewritePreservationOptions options, PdfMutationPlan plan, CancellationToken cancellationToken = default) {
        PdfRewritePreservationReport report = AssessCore(originalPdf, rewrittenPdf, options, options.OriginalReadOptions,
            options.RewrittenReadOptions, plan, cancellationToken);
        report.ThrowIfFailed();
        return report;
    }

    /// <summary>
    /// Compares two PDFs and throws when the rewritten PDF violates the supplied preservation profile.
    /// </summary>
    public static PdfRewritePreservationReport AssertPreserved(byte[] originalPdf, byte[] rewrittenPdf, PdfRewritePreservationOptions? options) {
        PdfRewritePreservationReport report = Assess(originalPdf, rewrittenPdf, options);
        report.ThrowIfFailed();
        return report;
    }

    internal static PdfRewritePreservationReport AssertPreserved(
        byte[] originalPdf,
        byte[] rewrittenPdf,
        PdfRewritePreservationOptions? options,
        CancellationToken cancellationToken) {
        PdfRewritePreservationReport report = Assess(
            originalPdf,
            rewrittenPdf,
            options,
            originalReadOptions: null,
            rewrittenReadOptions: null,
            cancellationToken: cancellationToken);
        report.ThrowIfFailed();
        return report;
    }

    internal static PdfRewritePreservationReport AssertPreserved(
        byte[] originalPdf,
        byte[] rewrittenPdf,
        PdfRewritePreservationOptions? options,
        PdfLoadOptions? originalReadOptions,
        PdfLoadOptions? rewrittenReadOptions,
        CancellationToken cancellationToken = default) {
        PdfRewritePreservationReport report = Assess(
            originalPdf,
            rewrittenPdf,
            options,
            originalReadOptions,
            rewrittenReadOptions,
            cancellationToken);
        report.ThrowIfFailed();
        return report;
    }

    private static void CompareCounts(List<PdfRewritePreservationIssue> issues, string feature, long expected, long actual, bool enabled) {
        if (!enabled || expected == actual) {
            return;
        }

        issues.Add(CreateIssue(feature, expected.ToString(System.Globalization.CultureInfo.InvariantCulture), actual.ToString(System.Globalization.CultureInfo.InvariantCulture)));
    }

    private static void CompareBooleanMarker(List<PdfRewritePreservationIssue> issues, string feature, bool expected, bool actual, bool enabled) {
        if (!enabled || !expected || actual) {
            return;
        }

        issues.Add(CreateIssue(feature, "present", "missing"));
    }

    private static int CountPreservedAnnotations(PdfDocumentInfo document, PdfRewritePreservationOptions options) =>
        options.ExcludedAnnotationSubtypes.Count == 0
            ? document.AnnotationCount
            : document.Annotations.Count(annotation => !options.ExcludedAnnotationSubtypes.Contains(annotation.Subtype));

    private static int CountPreservedLinkAnnotations(PdfDocumentInfo document, PdfRewritePreservationOptions options) =>
        options.ExcludedLinkAnnotationUris.Count == 0
            ? document.LinkAnnotationCount
            : document.LinkAnnotations.Count(link => link.Uri is null || !options.ExcludedLinkAnnotationUris.Contains(link.Uri));

    private static void ComparePageGeometry(List<PdfRewritePreservationIssue> issues, PdfDocumentInfo original, PdfDocumentInfo rewritten, PdfRewritePreservationOptions options) {
        if (!options.PreservePageGeometry || original.PageCount != rewritten.PageCount) {
            return;
        }

        for (int i = 0; i < original.Pages.Count; i++) {
            PdfPageInfo before = original.Pages[i];
            PdfPageInfo after = rewritten.Pages[i];
            string prefix = "PageGeometry[" + before.PageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture) + "]";

            CompareDouble(issues, prefix + ".Width", before.Width, after.Width);
            CompareDouble(issues, prefix + ".Height", before.Height, after.Height);
            CompareCounts(issues, prefix + ".Rotation", before.RotationDegrees, after.RotationDegrees, true);
        }
    }

    private static void CompareMetadata(List<PdfRewritePreservationIssue> issues, PdfDocumentProperties original, PdfDocumentProperties rewritten, PdfRewritePreservationOptions options) {
        if (!options.PreserveMetadata) {
            return;
        }

        CompareMetadataField(issues, options, "Title", original.Title, rewritten.Title);
        CompareMetadataField(issues, options, "Author", original.Author, rewritten.Author);
        CompareMetadataField(issues, options, "Subject", original.Subject, rewritten.Subject);
        CompareMetadataField(issues, options, "Keywords", original.Keywords, rewritten.Keywords);
    }

    private static void CompareMetadataField(List<PdfRewritePreservationIssue> issues, PdfRewritePreservationOptions options, string fieldName, string? expected, string? actual) {
        if (options.AllowedMetadataChanges.Contains(fieldName) || string.Equals(expected, actual, StringComparison.Ordinal)) {
            return;
        }

        issues.Add(CreateIssue("Metadata." + fieldName, expected ?? "(null)", actual ?? "(null)"));
    }

    private static void CompareAttachments(List<PdfRewritePreservationIssue> issues, IReadOnlyList<PdfAttachmentInfo> original, IReadOnlyList<PdfAttachmentInfo> rewritten, PdfRewritePreservationOptions options) {
        if (!options.PreserveEmbeddedFiles || original.Count != rewritten.Count) {
            return;
        }

        for (int i = 0; i < original.Count; i++) {
            PdfAttachmentInfo before = original[i];
            PdfAttachmentInfo after = rewritten[i];
            string prefix = "EmbeddedFiles[" + i.ToString(System.Globalization.CultureInfo.InvariantCulture) + "]";

            CompareString(issues, prefix + ".Name", before.Name, after.Name);
            CompareString(issues, prefix + ".FileName", before.FileName, after.FileName);
            CompareString(issues, prefix + ".UnicodeFileName", before.UnicodeFileName, after.UnicodeFileName);
            CompareString(issues, prefix + ".Description", before.Description, after.Description);
            CompareString(issues, prefix + ".MimeType", before.ContentType, after.ContentType);
            CompareString(issues, prefix + ".Relationship", before.Relationship.ToString(), after.Relationship.ToString());
            CompareString(issues, prefix + ".Filter", before.Filter, after.Filter);
            CompareCounts(issues, prefix + ".SizeBytes", before.Length, after.Length, true);
            CompareNullableInt(issues, prefix + ".DeclaredSizeBytes", before.DeclaredLength, after.DeclaredLength);
            CompareString(issues, prefix + ".Source", before.Source, after.Source);
        }
    }

    private static void CompareOutputIntents(List<PdfRewritePreservationIssue> issues, IReadOnlyList<PdfOutputIntentInfo> original, IReadOnlyList<PdfOutputIntentInfo> rewritten, PdfRewritePreservationOptions options) {
        if (!options.PreserveOutputIntents || original.Count != rewritten.Count) {
            return;
        }

        for (int i = 0; i < original.Count; i++) {
            PdfOutputIntentInfo before = original[i];
            PdfOutputIntentInfo after = rewritten[i];
            string prefix = "OutputIntents[" + i.ToString(System.Globalization.CultureInfo.InvariantCulture) + "]";

            CompareString(issues, prefix + ".Subtype", before.Subtype, after.Subtype);
            CompareString(issues, prefix + ".OutputConditionIdentifier", before.OutputConditionIdentifier, after.OutputConditionIdentifier);
            CompareString(issues, prefix + ".OutputCondition", before.OutputCondition, after.OutputCondition);
            CompareString(issues, prefix + ".RegistryName", before.RegistryName, after.RegistryName);
            CompareString(issues, prefix + ".Info", before.Info, after.Info);
            CompareNullableInt(issues, prefix + ".DestinationOutputProfileColorComponents", before.DestinationOutputProfileColorComponents, after.DestinationOutputProfileColorComponents);
            CompareString(issues, prefix + ".DestinationOutputProfileAlternateColorSpace", before.DestinationOutputProfileAlternateColorSpace, after.DestinationOutputProfileAlternateColorSpace);
            CompareString(issues, prefix + ".DestinationOutputProfileFilter", before.DestinationOutputProfileFilter, after.DestinationOutputProfileFilter);
            CompareNullableInt(issues, prefix + ".DestinationOutputProfileSizeBytes", before.DestinationOutputProfileSizeBytes, after.DestinationOutputProfileSizeBytes);
            CompareNullableInt(issues, prefix + ".DestinationOutputProfileDeclaredSizeBytes", before.DestinationOutputProfileDeclaredSizeBytes, after.DestinationOutputProfileDeclaredSizeBytes);
            CompareString(issues, prefix + ".DestinationOutputProfileColorSpace", before.DestinationOutputProfileColorSpace, after.DestinationOutputProfileColorSpace);
            CompareString(issues, prefix + ".DestinationOutputProfileDeviceClass", before.DestinationOutputProfileDeviceClass, after.DestinationOutputProfileDeviceClass);
            CompareNullableBoolean(issues, prefix + ".DestinationOutputProfileHasIccSignature", before.DestinationOutputProfileHasIccSignature, after.DestinationOutputProfileHasIccSignature);
        }
    }

    private static void CompareXmpMetadata(List<PdfRewritePreservationIssue> issues, PdfXmpMetadataInfo? original, PdfXmpMetadataInfo? rewritten, PdfRewritePreservationOptions options) {
        if (!options.PreserveXmpMetadata || original is null) {
            return;
        }

        if (rewritten is null) {
            issues.Add(CreateIssue("XmpMetadata.Readable", "present", "missing"));
            return;
        }

        CompareString(issues, "XmpMetadata.Subtype", original.Subtype, rewritten.Subtype);
        CompareString(issues, "XmpMetadata.Filter", original.Filter, rewritten.Filter);
        // An allowed field that really changed rewrites the packet, so its size can change; every property
        // outside the allowed fields must keep its value. Otherwise the packet must keep its exact size.
        System.Collections.Generic.Dictionary<string, string>? originalProperties = PdfReadDocument.GetXmpProperties(original.RawXml);
        System.Collections.Generic.Dictionary<string, string>? rewrittenProperties = PdfReadDocument.GetXmpProperties(rewritten.RawXml);
        if (HasChangedAllowedXmpField(original, rewritten, originalProperties, rewrittenProperties, options)) {
            CompareXmpProperties(issues, originalProperties, rewrittenProperties, options);
        } else {
            CompareCounts(issues, "XmpMetadata.StreamSizeBytes", original.StreamSizeBytes, rewritten.StreamSizeBytes, true);
            CompareCounts(issues, "XmpMetadata.DecodedSizeBytes", original.DecodedSizeBytes, rewritten.DecodedSizeBytes, true);
        }
        CompareStringList(issues, "XmpMetadata.UnsupportedFilters", original.UnsupportedFilters, rewritten.UnsupportedFilters);
        CompareNullableBoolean(issues, "XmpMetadata.IsWellFormedXml", original.IsWellFormedXml, rewritten.IsWellFormedXml);
        CompareXmpMetadataField(issues, options, "Title", "Title", original.Title, rewritten.Title);
        CompareXmpMetadataField(issues, options, "Creator", "Author", original.Creator, rewritten.Creator);
        CompareXmpMetadataField(issues, options, "Description", "Subject", original.Description, rewritten.Description);
        CompareStringList(issues, "XmpMetadata.Subjects", original.Subjects, rewritten.Subjects, options.AllowedMetadataChanges.Contains("Keywords"));
        CompareString(issues, "XmpMetadata.Producer", original.Producer, rewritten.Producer);
        CompareXmpMetadataField(issues, options, "Keywords", "Keywords", original.Keywords, rewritten.Keywords);
        CompareNullableInt(issues, "XmpMetadata.PdfAPart", original.PdfAPart, rewritten.PdfAPart);
        CompareString(issues, "XmpMetadata.PdfAConformance", original.PdfAConformance, rewritten.PdfAConformance);
        CompareNullableInt(issues, "XmpMetadata.PdfUaPart", original.PdfUaPart, rewritten.PdfUaPart);
        CompareString(issues, "XmpMetadata.ElectronicInvoiceDocumentType", original.ElectronicInvoiceDocumentType, rewritten.ElectronicInvoiceDocumentType);
        CompareString(issues, "XmpMetadata.ElectronicInvoiceDocumentFileName", original.ElectronicInvoiceDocumentFileName, rewritten.ElectronicInvoiceDocumentFileName);
        CompareString(issues, "XmpMetadata.ElectronicInvoiceVersion", original.ElectronicInvoiceVersion, rewritten.ElectronicInvoiceVersion);
        CompareString(issues, "XmpMetadata.ElectronicInvoiceConformanceLevel", original.ElectronicInvoiceConformanceLevel, rewritten.ElectronicInvoiceConformanceLevel);
    }

    private static bool HasChangedAllowedXmpField(PdfXmpMetadataInfo original, PdfXmpMetadataInfo rewritten,
        System.Collections.Generic.Dictionary<string, string>? originalProperties, System.Collections.Generic.Dictionary<string, string>? rewrittenProperties,
        PdfRewritePreservationOptions options) {
        bool Changed(string allowedField, string? before, string? after) =>
            options.AllowedMetadataChanges.Contains(allowedField) && !string.Equals(before, after, StringComparison.Ordinal);
        if (Changed("Title", original.Title, rewritten.Title) ||
            Changed("Author", original.Creator, rewritten.Creator) ||
            Changed("Subject", original.Description, rewritten.Description) ||
            Changed("Keywords", original.Keywords, rewritten.Keywords) ||
            options.AllowedMetadataChanges.Contains("Keywords") && !original.Subjects.SequenceEqual(rewritten.Subjects, StringComparer.Ordinal)) {
            return true;
        }
        if (originalProperties is null || rewrittenProperties is null) return false;
        // The summary fields read only the first item, so a later item of an allowed sequence (a second creator) is compared here.
        foreach (string property in originalProperties.Keys.Concat(rewrittenProperties.Keys).Distinct(StringComparer.Ordinal)) {
            if (!IsAllowedXmpProperty(property, options)) continue;
            originalProperties.TryGetValue(property, out string? before);
            rewrittenProperties.TryGetValue(property, out string? after);
            if (!string.Equals(before, after, StringComparison.Ordinal)) return true;
        }
        return false;
    }

    private static void CompareXmpProperties(List<PdfRewritePreservationIssue> issues,
        System.Collections.Generic.Dictionary<string, string>? before, System.Collections.Generic.Dictionary<string, string>? after,
        PdfRewritePreservationOptions options) {
        if (before is null) return;
        after ??= new System.Collections.Generic.Dictionary<string, string>(StringComparer.Ordinal);
        foreach (string property in before.Keys.OrderBy(static name => name, StringComparer.Ordinal)) {
            if (IsAllowedXmpProperty(property, options)) continue;
            if (!after.TryGetValue(property, out string? value)) {
                issues.Add(CreateIssue("XmpMetadata.Properties", property, "(missing)"));
            } else if (!string.Equals(before[property], value, StringComparison.Ordinal)) {
                issues.Add(CreateIssue("XmpMetadata.Properties", property, property + " (changed)"));
            }
        }
    }

    private static bool IsAllowedXmpProperty(string property, PdfRewritePreservationOptions options) => property switch {
        "{http://purl.org/dc/elements/1.1/}title" => options.AllowedMetadataChanges.Contains("Title"),
        "{http://purl.org/dc/elements/1.1/}creator" => options.AllowedMetadataChanges.Contains("Author"),
        "{http://purl.org/dc/elements/1.1/}description" => options.AllowedMetadataChanges.Contains("Subject"),
        "{http://purl.org/dc/elements/1.1/}subject" or "{http://ns.adobe.com/pdf/1.3/}Keywords" => options.AllowedMetadataChanges.Contains("Keywords"),
        _ => false
    };

    private static void CompareXmpMetadataField(List<PdfRewritePreservationIssue> issues, PdfRewritePreservationOptions options, string fieldName, string allowedMetadataFieldName, string? expected, string? actual) {
        if (options.AllowedMetadataChanges.Contains(allowedMetadataFieldName) || string.Equals(expected, actual, StringComparison.Ordinal)) {
            return;
        }

        issues.Add(CreateIssue("XmpMetadata." + fieldName, expected ?? "(null)", actual ?? "(null)"));
    }

    private static void CompareOptionalContent(List<PdfRewritePreservationIssue> issues, PdfOptionalContentProperties? original, PdfOptionalContentProperties? rewritten, PdfRewritePreservationOptions options) {
        if (!options.PreserveOptionalContent || original is null) {
            return;
        }

        if (rewritten is null) {
            issues.Add(CreateIssue("OptionalContent.Readable", "present", "missing"));
            return;
        }

        CompareString(issues, "OptionalContent.DefaultConfigurationName", original.DefaultConfigurationName, rewritten.DefaultConfigurationName);
        CompareString(issues, "OptionalContent.DefaultConfigurationCreator", original.DefaultConfigurationCreator, rewritten.DefaultConfigurationCreator);
        CompareString(issues, "OptionalContent.BaseState", original.BaseState, rewritten.BaseState);
        CompareOptionalContentReferences(issues, "OptionalContent.OnGroups", original.Groups, original.OnGroupObjectNumbers, rewritten.Groups, rewritten.OnGroupObjectNumbers);
        CompareOptionalContentReferences(issues, "OptionalContent.OffGroups", original.Groups, original.OffGroupObjectNumbers, rewritten.Groups, rewritten.OffGroupObjectNumbers);
        CompareOptionalContentReferences(issues, "OptionalContent.LockedGroups", original.Groups, original.LockedGroupObjectNumbers, rewritten.Groups, rewritten.LockedGroupObjectNumbers);
        CompareOptionalContentReferences(issues, "OptionalContent.OrderGroups", original.Groups, original.OrderGroupObjectNumbers, rewritten.Groups, rewritten.OrderGroupObjectNumbers);
        CompareCounts(issues, "OptionalContent.Groups", original.Groups.Count, rewritten.Groups.Count, true);

        int count = Math.Min(original.Groups.Count, rewritten.Groups.Count);
        for (int i = 0; i < count; i++) {
            PdfOptionalContentGroup before = original.Groups[i];
            PdfOptionalContentGroup after = rewritten.Groups[i];
            string prefix = "OptionalContent.Groups[" + i.ToString(System.Globalization.CultureInfo.InvariantCulture) + "]";

            CompareString(issues, prefix + ".Name", before.Name, after.Name);
            CompareStringList(issues, prefix + ".Intents", before.Intents, after.Intents);
            CompareNullableBoolean(issues, prefix + ".IsInitiallyVisible", before.IsInitiallyVisible, after.IsInitiallyVisible);
            CompareNullableBoolean(issues, prefix + ".IsLocked", before.IsLocked, after.IsLocked);
            CompareNullableBoolean(issues, prefix + ".IsInDefaultOrder", before.IsInDefaultOrder, after.IsInDefaultOrder);
            CompareString(issues, prefix + ".ViewState", before.ViewState, after.ViewState);
            CompareString(issues, prefix + ".PrintState", before.PrintState, after.PrintState);
            CompareString(issues, prefix + ".ExportState", before.ExportState, after.ExportState);
            CompareString(issues, prefix + ".UsageCreator", before.UsageCreator, after.UsageCreator);
            CompareString(issues, prefix + ".UsageSubtype", before.UsageSubtype, after.UsageSubtype);
        }
    }

    private static void CompareOptionalContentReferences(
        List<PdfRewritePreservationIssue> issues,
        string feature,
        IReadOnlyList<PdfOptionalContentGroup> originalGroups,
        IReadOnlyList<int> originalObjectNumbers,
        IReadOnlyList<PdfOptionalContentGroup> rewrittenGroups,
        IReadOnlyList<int> rewrittenObjectNumbers) {
        string expected = FormatOptionalContentReferences(originalGroups, originalObjectNumbers);
        string actual = FormatOptionalContentReferences(rewrittenGroups, rewrittenObjectNumbers);
        if (string.Equals(expected, actual, StringComparison.Ordinal)) {
            return;
        }

        issues.Add(CreateIssue(feature, expected, actual));
    }

    private static string FormatOptionalContentReferences(IReadOnlyList<PdfOptionalContentGroup> groups, IReadOnlyList<int> objectNumbers) {
        if (objectNumbers.Count == 0) {
            return "(empty)";
        }

        var names = new List<string>(objectNumbers.Count);
        for (int i = 0; i < objectNumbers.Count; i++) {
            names.Add(GetOptionalContentReferenceName(groups, objectNumbers[i]));
        }

        return string.Join(",", names);
    }

    private static string GetOptionalContentReferenceName(IReadOnlyList<PdfOptionalContentGroup> groups, int objectNumber) {
        for (int i = 0; i < groups.Count; i++) {
            PdfOptionalContentGroup group = groups[i];
            if (group.ObjectNumber == objectNumber && !string.IsNullOrEmpty(group.Name)) {
                return group.Name;
            }
        }

        return "#" + objectNumber.ToString(System.Globalization.CultureInfo.InvariantCulture);
    }

    private static void CompareTaggedContent(List<PdfRewritePreservationIssue> issues, PdfTaggedContentInfo? original, PdfTaggedContentInfo? rewritten, PdfRewritePreservationOptions options) {
        if (!options.PreserveTaggedContent || original is null) {
            return;
        }
        if (options.TaggedContentPruning is not null) original = options.TaggedContentPruning.Apply(original);

        if (rewritten is null) {
            issues.Add(CreateIssue("TaggedContent.Readable", "present", "missing"));
            return;
        }

        CompareNullableBoolean(issues, "TaggedContent.Marked", original.Marked, rewritten.Marked);
        CompareNullableBoolean(issues, "TaggedContent.Suspects", original.Suspects, rewritten.Suspects);
        CompareNullableBoolean(issues, "TaggedContent.UserProperties", original.UserProperties, rewritten.UserProperties);
        CompareNullableInt(issues, "TaggedContent.ParentTreeNextKey", original.ParentTreeNextKey, rewritten.ParentTreeNextKey);
        CompareStringDictionary(issues, "TaggedContent.RoleMap", original.RoleMap, rewritten.RoleMap);
        CompareCounts(issues, "TaggedContent.RootElements", original.RootElementObjectNumbers.Count, rewritten.RootElementObjectNumbers.Count, true);
        CompareCounts(issues, "TaggedContent.ParentTreeEntries", original.ParentTreeEntryCount, rewritten.ParentTreeEntryCount, true);
        CompareCounts(issues, "TaggedContent.StructureElements", original.StructureElementCount, rewritten.StructureElementCount, true);
        CompareCounts(issues, "TaggedContent.MarkedContentReferences", original.MarkedContentReferenceCount, rewritten.MarkedContentReferenceCount, true);
        CompareCounts(issues, "TaggedContent.ObjectReferences", original.ObjectReferenceCount, rewritten.ObjectReferenceCount, true);
        CompareCounts(issues, "TaggedContent.LanguageElements", original.LanguageElementCount, rewritten.LanguageElementCount, true);
        CompareCounts(issues, "TaggedContent.AlternateTextElements", original.AlternateTextElementCount, rewritten.AlternateTextElementCount, true);
        CompareCounts(issues, "TaggedContent.FiguresWithoutAlternateText", original.FigureWithoutAlternateTextCount, rewritten.FigureWithoutAlternateTextCount, true);
        // A rewrite may renumber objects, so elements are compared in structure tree order rather than object order.
        List<PdfStructureElementInfo> originalElements = InTreeOrder(original);
        List<PdfStructureElementInfo> rewrittenElements = InTreeOrder(rewritten);
        CompareStringList(issues, "TaggedContent.StructureTypes", StructureTypesOf(originalElements), StructureTypesOf(rewrittenElements));
        CompareStringIntDictionary(issues, "TaggedContent.StructureTypeCounts", original.StructureTypeCounts, rewritten.StructureTypeCounts);
        CompareNullableBoolean(issues, "TaggedContent.DeepEvidence", original.HasDeepTaggedPdfEvidence, rewritten.HasDeepTaggedPdfEvidence);
        CompareNullableBoolean(issues, "TaggedContent.FiguresHaveAlternateText", original.FiguresHaveAlternateText, rewritten.FiguresHaveAlternateText);

        int count = Math.Min(originalElements.Count, rewrittenElements.Count);
        for (int i = 0; i < count; i++) {
            CompareStructureElement(issues, originalElements[i], rewrittenElements[i], i);
        }
    }

    /// <summary>Structure elements depth-first from the roots in /K order, then any the tree does not reach, in object order.</summary>
    private static List<PdfStructureElementInfo> InTreeOrder(PdfTaggedContentInfo info) {
        var byNumber = new Dictionary<int, PdfStructureElementInfo>();
        // Walk backwards so the first element with an object number wins.
        for (int i = info.StructureElements.Count - 1; i >= 0; i--) byNumber[info.StructureElements[i].ObjectNumber] = info.StructureElements[i];
        var ordered = new List<PdfStructureElementInfo>(info.StructureElements.Count);
        var seen = new HashSet<int>();
        var pending = new Stack<int>();
        for (int i = info.RootElementObjectNumbers.Count - 1; i >= 0; i--) pending.Push(info.RootElementObjectNumbers[i]);
        while (pending.Count > 0) {
            int number = pending.Pop();
            if (!byNumber.TryGetValue(number, out PdfStructureElementInfo? element) || !seen.Add(number)) continue;
            ordered.Add(element);
            for (int i = element.ChildElementObjectNumbers.Count - 1; i >= 0; i--) pending.Push(element.ChildElementObjectNumbers[i]);
        }
        foreach (PdfStructureElementInfo element in info.StructureElements) {
            if (seen.Add(element.ObjectNumber)) ordered.Add(element);
        }
        return ordered;
    }

    private static string[] StructureTypesOf(List<PdfStructureElementInfo> elements) => elements
        .Select(static element => element.StructureType)
        .Where(static type => !string.IsNullOrEmpty(type))
        .Cast<string>()
        .Distinct(StringComparer.Ordinal)
        .ToArray();

    private static void CompareStructureElement(List<PdfRewritePreservationIssue> issues, PdfStructureElementInfo original, PdfStructureElementInfo rewritten, int index) {
        string prefix = "TaggedContent.StructureElements[" + index.ToString(System.Globalization.CultureInfo.InvariantCulture) + "]";

        CompareString(issues, prefix + ".StructureType", original.StructureType, rewritten.StructureType);
        CompareString(issues, prefix + ".Language", original.Language, rewritten.Language);
        CompareString(issues, prefix + ".AlternateText", original.AlternateText, rewritten.AlternateText);
        CompareCounts(issues, prefix + ".ChildElements", original.ChildElementObjectNumbers.Count, rewritten.ChildElementObjectNumbers.Count, true);
        CompareCounts(issues, prefix + ".MarkedContentReferences", original.MarkedContentReferenceCount, rewritten.MarkedContentReferenceCount, true);
        CompareCounts(issues, prefix + ".ObjectReferences", original.ObjectReferenceCount, rewritten.ObjectReferenceCount, true);
    }

    private static void CompareSecurityState(List<PdfRewritePreservationIssue> issues, PdfDocumentSecurityInfo original, PdfDocumentSecurityInfo rewritten, PdfRewritePreservationOptions options) {
        if (!options.PreserveSecurityState) {
            return;
        }

        CompareBooleanMarker(issues, "Security.Encryption", original.HasEncryption, rewritten.HasEncryption, true);
        CompareString(issues, "Security.EncryptionFilter", original.EncryptionFilter, rewritten.EncryptionFilter);
        CompareString(issues, "Security.EncryptionSubFilter", original.EncryptionSubFilter, rewritten.EncryptionSubFilter);
        CompareNullableInt(issues, "Security.EncryptionVersion", original.EncryptionVersion, rewritten.EncryptionVersion);
        CompareNullableInt(issues, "Security.EncryptionRevision", original.EncryptionRevision, rewritten.EncryptionRevision);
        CompareNullableInt(issues, "Security.EncryptionLengthBits", original.EncryptionLengthBits, rewritten.EncryptionLengthBits);
        CompareNullableInt(issues, "Security.EncryptionPermissions", original.EncryptionPermissions, rewritten.EncryptionPermissions);
        CompareNullableBoolean(issues, "Security.EncryptMetadata", original.EncryptMetadata, rewritten.EncryptMetadata);
        CompareBooleanMarker(issues, "Security.Signatures", original.HasSignatures, rewritten.HasSignatures, true);
        CompareCounts(issues, "Security.SignatureFields", original.SignatureFieldCount, rewritten.SignatureFieldCount, original.SignatureFieldCount > 0);
        // A full rewrite renumbers objects, which only unsigned signature fields may go through; their names identify
        // them. Once a revision is signed, its byte range covers the objects as numbered, so the numbers must stay.
        if (original.SignatureValueCount > 0 || original.HasByteRange || original.HasDocMdpPermissions) {
            CompareIntList(issues, "Security.SignatureFieldObjectNumbers", original.SignatureFieldObjectNumbers, rewritten.SignatureFieldObjectNumbers);
        }
        CompareStringList(issues, "Security.SignatureFieldNames", original.SignatureFieldNames, rewritten.SignatureFieldNames);
        CompareCounts(issues, "Security.SignatureValues", original.SignatureValueCount, rewritten.SignatureValueCount, original.SignatureValueCount > 0);
        CompareCounts(issues, "Security.Signatures.Readable", original.Signatures.Count, rewritten.Signatures.Count, original.Signatures.Count > 0);
        CompareBooleanMarker(issues, "Security.ByteRange", original.HasByteRange, rewritten.HasByteRange, true);
        CompareCounts(issues, "Security.ByteRangeValues", original.ByteRangeValueCount, rewritten.ByteRangeValueCount, original.ByteRangeValueCount > 0);
        CompareNullableInt(issues, "Security.AcroFormSignatureFlags", original.AcroFormSignatureFlags, rewritten.AcroFormSignatureFlags);
        CompareBooleanMarker(issues, "Security.DocMDP", original.HasDocMdpPermissions, rewritten.HasDocMdpPermissions, true);
        CompareNullableInt(issues, "Security.DocMDPSignatureObjectNumber", original.DocMdpSignatureObjectNumber, rewritten.DocMdpSignatureObjectNumber);
        CompareString(issues, "Security.DocMDPTransformMethod", original.DocMdpTransformMethod, rewritten.DocMdpTransformMethod);
        CompareString(issues, "Security.DocMDPTransformVersion", original.DocMdpTransformVersion, rewritten.DocMdpTransformVersion);
        CompareNullableInt(issues, "Security.DocMDPPermissionLevel", original.DocMdpPermissionLevel, rewritten.DocMdpPermissionLevel);
        CompareBooleanMarker(issues, "Security.UsageRights", original.HasUsageRights, rewritten.HasUsageRights, true);
        CompareIntList(issues, "Security.UsageRightsObjectNumbers", original.UsageRightsObjectNumbers, rewritten.UsageRightsObjectNumbers);
        CompareDssInfo(issues, original.DocumentSecurityStore, rewritten.DocumentSecurityStore);
        CompareBooleanMarker(issues, "Security.TrailerId", original.HasTrailerId, rewritten.HasTrailerId, true);

        int count = Math.Min(original.Signatures.Count, rewritten.Signatures.Count);
        for (int i = 0; i < count; i++) {
            CompareSignatureInfo(issues, original.Signatures[i], rewritten.Signatures[i], i);
        }
    }

    private static void CompareSignatureInfo(List<PdfRewritePreservationIssue> issues, PdfSignatureInfo original, PdfSignatureInfo rewritten, int index) {
        string prefix = "Security.Signatures[" + index.ToString(System.Globalization.CultureInfo.InvariantCulture) + "]";

        CompareCounts(issues, prefix + ".ObjectNumber", original.ObjectNumber, rewritten.ObjectNumber, true);
        CompareNullableInt(issues, prefix + ".FieldObjectNumber", original.FieldObjectNumber, rewritten.FieldObjectNumber);
        CompareString(issues, prefix + ".FieldName", original.FieldName, rewritten.FieldName);
        CompareString(issues, prefix + ".Filter", original.Filter, rewritten.Filter);
        CompareString(issues, prefix + ".SubFilter", original.SubFilter, rewritten.SubFilter);
        CompareString(issues, prefix + ".SignerName", original.SignerName, rewritten.SignerName);
        CompareString(issues, prefix + ".Location", original.Location, rewritten.Location);
        CompareString(issues, prefix + ".Reason", original.Reason, rewritten.Reason);
        CompareString(issues, prefix + ".ContactInfo", original.ContactInfo, rewritten.ContactInfo);
        CompareString(issues, prefix + ".SigningTimeRaw", original.SigningTimeRaw, rewritten.SigningTimeRaw);
        CompareNullableBoolean(issues, prefix + ".HasByteRange", original.HasByteRange, rewritten.HasByteRange);
        CompareLongList(issues, prefix + ".ByteRangeValues", original.ByteRangeValues, rewritten.ByteRangeValues);
        CompareCounts(issues, prefix + ".ByteRangeValueCount", original.ByteRangeValueCount, rewritten.ByteRangeValueCount, true);
        CompareNullableBoolean(issues, prefix + ".HasContents", original.HasContents, rewritten.HasContents);
        CompareNullableInt(issues, prefix + ".ContentsSizeBytes", original.ContentsSizeBytes, rewritten.ContentsSizeBytes);
        CompareNullableInt(issues, prefix + ".ContentsEncodedSizeBytes", original.ContentsEncodedSizeBytes, rewritten.ContentsEncodedSizeBytes);
        CompareCounts(issues, prefix + ".ReferenceCount", original.ReferenceCount, rewritten.ReferenceCount, true);
        CompareSignatureFieldLock(issues, original.FieldLock, rewritten.FieldLock, prefix + ".FieldLock");
        CompareSignatureSeedValue(issues, original.SeedValue, rewritten.SeedValue, prefix + ".SeedValue");
    }

    private static void CompareSignatureFieldLock(List<PdfRewritePreservationIssue> issues, PdfSignatureFieldLockInfo? original, PdfSignatureFieldLockInfo? rewritten, string prefix) {
        if (original is null) {
            return;
        }

        if (rewritten is null) {
            issues.Add(CreateIssue(prefix, "present", "missing"));
            return;
        }

        CompareString(issues, prefix + ".Action", original.Action, rewritten.Action);
        CompareStringList(issues, prefix + ".Fields", original.Fields, rewritten.Fields);
    }

    private static void CompareSignatureSeedValue(List<PdfRewritePreservationIssue> issues, PdfSignatureSeedValueInfo? original, PdfSignatureSeedValueInfo? rewritten, string prefix) {
        if (original is null) {
            return;
        }

        if (rewritten is null) {
            issues.Add(CreateIssue(prefix, "present", "missing"));
            return;
        }

        CompareString(issues, prefix + ".Filter", original.Filter, rewritten.Filter);
        CompareStringList(issues, prefix + ".SubFilters", original.SubFilters, rewritten.SubFilters);
        CompareStringList(issues, prefix + ".DigestMethods", original.DigestMethods, rewritten.DigestMethods);
        CompareStringList(issues, prefix + ".Reasons", original.Reasons, rewritten.Reasons);
        CompareNullableInt(issues, prefix + ".Flags", original.Flags, rewritten.Flags);
        CompareNullableBoolean(issues, prefix + ".AddRevInfo", original.AddRevInfo, rewritten.AddRevInfo);
        CompareNullableInt(issues, prefix + ".MdpPermissionLevel", original.MdpPermissionLevel, rewritten.MdpPermissionLevel);
    }

    private static void CompareDssInfo(List<PdfRewritePreservationIssue> issues, PdfDocumentDssInfo original, PdfDocumentDssInfo rewritten) {
        CompareBooleanMarker(issues, "Security.DSS", original.HasDss, rewritten.HasDss, true);
        CompareNullableInt(issues, "Security.DSS.ObjectNumber", original.ObjectNumber, rewritten.ObjectNumber);
        CompareStringList(issues, "Security.DSS.VriKeys", original.VriKeys, rewritten.VriKeys);
        CompareIntList(issues, "Security.DSS.CertificateObjectNumbers", original.CertificateObjectNumbers, rewritten.CertificateObjectNumbers);
        CompareIntList(issues, "Security.DSS.OcspObjectNumbers", original.OcspObjectNumbers, rewritten.OcspObjectNumbers);
        CompareIntList(issues, "Security.DSS.CrlObjectNumbers", original.CrlObjectNumbers, rewritten.CrlObjectNumbers);
        CompareIntList(issues, "Security.DSS.VriCertificateObjectNumbers", original.VriCertificateObjectNumbers, rewritten.VriCertificateObjectNumbers);
        CompareIntList(issues, "Security.DSS.VriOcspObjectNumbers", original.VriOcspObjectNumbers, rewritten.VriOcspObjectNumbers);
        CompareIntList(issues, "Security.DSS.VriCrlObjectNumbers", original.VriCrlObjectNumbers, rewritten.VriCrlObjectNumbers);
        CompareIntList(issues, "Security.DSS.TimestampObjectNumbers", original.TimestampObjectNumbers, rewritten.TimestampObjectNumbers);
    }

    private static void CompareCatalogViewSettings(List<PdfRewritePreservationIssue> issues, PdfDocumentInfo original, PdfDocumentInfo rewritten, PdfRewritePreservationOptions options) {
        if (!options.PreserveCatalogViewSettings) {
            return;
        }

        CompareString(issues, "CatalogPageMode", original.CatalogPageMode, rewritten.CatalogPageMode);
        CompareString(issues, "CatalogPageLayout", original.CatalogPageLayout, rewritten.CatalogPageLayout);
        CompareString(issues, "CatalogLanguage", original.CatalogLanguage, rewritten.CatalogLanguage);
        CompareBooleanMarker(issues, "ViewerPreferences", original.HasViewerPreferences, rewritten.HasViewerPreferences, options.PreserveViewerPreferences);
    }

    private static void CompareTextMarkers(
        List<PdfRewritePreservationIssue> issues,
        byte[] rewrittenPdf,
        IEnumerable<string> requiredTextMarkers,
        PdfLoadOptions? readOptions,
        CancellationToken cancellationToken) {
        string text = string.Empty;
        bool loaded = false;

        foreach (string marker in requiredTextMarkers) {
            cancellationToken.ThrowIfCancellationRequested();
            if (string.IsNullOrEmpty(marker)) {
                continue;
            }

            if (!loaded) {
                text = PdfReadDocument.Open(rewrittenPdf, readOptions, cancellationToken).ExtractText(cancellationToken);
                loaded = true;
            }

            if (text.IndexOf(marker, StringComparison.Ordinal) < 0) {
                issues.Add(CreateIssue("TextMarker", marker, "missing"));
            }
        }
    }

    private static void CompareDouble(List<PdfRewritePreservationIssue> issues, string feature, double expected, double actual) {
        if (Math.Abs(expected - actual) <= GeometryTolerance) {
            return;
        }

        issues.Add(CreateIssue(feature, FormatDouble(expected), FormatDouble(actual)));
    }

    private static void CompareString(List<PdfRewritePreservationIssue> issues, string feature, string? expected, string? actual) {
        if (string.Equals(expected, actual, StringComparison.Ordinal)) {
            return;
        }

        issues.Add(CreateIssue(feature, expected ?? "(null)", actual ?? "(null)"));
    }

    private static void CompareStringList(List<PdfRewritePreservationIssue> issues, string feature, IReadOnlyList<string> expected, IReadOnlyList<string> actual, bool skip = false) {
        if (skip || expected.SequenceEqual(actual, StringComparer.Ordinal)) {
            return;
        }

        issues.Add(CreateIssue(feature, FormatStringList(expected), FormatStringList(actual)));
    }

    private static void CompareIntList(List<PdfRewritePreservationIssue> issues, string feature, IReadOnlyList<int> expected, IReadOnlyList<int> actual) {
        if (expected.SequenceEqual(actual)) {
            return;
        }

        issues.Add(CreateIssue(feature, FormatIntList(expected), FormatIntList(actual)));
    }

    private static void CompareStringDictionary(List<PdfRewritePreservationIssue> issues, string feature, IReadOnlyDictionary<string, string> expected, IReadOnlyDictionary<string, string> actual) {
        string formattedExpected = FormatStringDictionary(expected);
        string formattedActual = FormatStringDictionary(actual);
        if (string.Equals(formattedExpected, formattedActual, StringComparison.Ordinal)) {
            return;
        }

        issues.Add(CreateIssue(feature, formattedExpected, formattedActual));
    }

    private static void CompareStringIntDictionary(List<PdfRewritePreservationIssue> issues, string feature, IReadOnlyDictionary<string, int> expected, IReadOnlyDictionary<string, int> actual) {
        string formattedExpected = FormatStringIntDictionary(expected);
        string formattedActual = FormatStringIntDictionary(actual);
        if (string.Equals(formattedExpected, formattedActual, StringComparison.Ordinal)) {
            return;
        }

        issues.Add(CreateIssue(feature, formattedExpected, formattedActual));
    }

    private static void CompareLongList(List<PdfRewritePreservationIssue> issues, string feature, IReadOnlyList<long> expected, IReadOnlyList<long> actual) {
        if (expected.SequenceEqual(actual)) {
            return;
        }

        issues.Add(CreateIssue(feature, FormatLongList(expected), FormatLongList(actual)));
    }

    private static void CompareNullableInt(List<PdfRewritePreservationIssue> issues, string feature, long? expected, long? actual) {
        if (expected == actual) {
            return;
        }

        issues.Add(CreateIssue(feature, FormatNullable(expected), FormatNullable(actual)));
    }

    private static void CompareMinimumCount(List<PdfRewritePreservationIssue> issues, string feature, int expectedMinimum, int actual, bool enabled) {
        if (!enabled || actual >= expectedMinimum) {
            return;
        }

        issues.Add(CreateIssue(
            feature,
            "at least " + expectedMinimum.ToString(System.Globalization.CultureInfo.InvariantCulture),
            actual.ToString(System.Globalization.CultureInfo.InvariantCulture)));
    }

    private static void CompareNullableBoolean(List<PdfRewritePreservationIssue> issues, string feature, bool? expected, bool? actual) {
        if (expected == actual) {
            return;
        }

        issues.Add(CreateIssue(feature, FormatNullable(expected), FormatNullable(actual)));
    }

    private static PdfRewritePreservationIssue CreateIssue(string feature, string expected, string actual) {
        return new PdfRewritePreservationIssue(
            feature,
            expected,
            actual,
            feature + " expected " + expected + " but was " + actual + ".");
    }

    private static string FormatDouble(double value) {
        return value.ToString("0.###", System.Globalization.CultureInfo.InvariantCulture);
    }

    private static string FormatStringList(IReadOnlyList<string> values) {
        return values.Count == 0 ? "(empty)" : string.Join(",", values);
    }

    private static string FormatIntList(IReadOnlyList<int> values) {
        return values.Count == 0 ? "(empty)" : string.Join(",", values.Select(static value => value.ToString(System.Globalization.CultureInfo.InvariantCulture)));
    }

    private static string FormatLongList(IReadOnlyList<long> values) {
        return values.Count == 0 ? "(empty)" : string.Join(",", values.Select(static value => value.ToString(System.Globalization.CultureInfo.InvariantCulture)));
    }

    private static string FormatStringDictionary(IReadOnlyDictionary<string, string> values) {
        if (values.Count == 0) {
            return "(empty)";
        }

        return string.Join(
            ",",
            values
                .OrderBy(static value => value.Key, StringComparer.Ordinal)
                .Select(static value => value.Key + "=" + value.Value));
    }

    private static string FormatStringIntDictionary(IReadOnlyDictionary<string, int> values) {
        if (values.Count == 0) {
            return "(empty)";
        }

        return string.Join(
            ",",
            values
                .OrderBy(static value => value.Key, StringComparer.Ordinal)
                .Select(static value => value.Key + "=" + value.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)));
    }

    private static string FormatNullable(long? value) {
        return value.HasValue
            ? value.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)
            : "(null)";
    }

    private static string FormatNullable(bool? value) {
        return value.HasValue
            ? value.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)
            : "(null)";
    }
}

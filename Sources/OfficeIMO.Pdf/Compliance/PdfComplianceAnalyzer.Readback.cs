namespace OfficeIMO.Pdf;

internal static partial class PdfComplianceAnalyzer {
    /// <summary>Analyzes an existing PDF byte array for profile-specific readback evidence.</summary>
    public static PdfComplianceReadinessReport AssessReadback(PdfComplianceProfile profile, byte[] pdf, PdfLoadOptions? options = null) {
        return AssessReadback(profile, pdf, System.Threading.CancellationToken.None, options);
    }

    internal static PdfComplianceReadinessReport AssessReadback(
        PdfComplianceProfile profile,
        byte[] pdf,
        System.Threading.CancellationToken cancellationToken,
        PdfLoadOptions? options = null) {
        Guard.ComplianceProfile(profile, nameof(profile));
        Guard.NotNull(pdf, nameof(pdf));
        cancellationToken.ThrowIfCancellationRequested();
        PdfDocumentProbe probe = PdfInspector.Probe(pdf, options, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        PdfReadDocument document = PdfReadDocument.Open(pdf, options, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        PdfDocumentInfo info = PdfInspector.FromReadDocument(document, probe, cancellationToken: cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        IReadOnlyList<PdfExtractedAttachment>? attachments = profile.IsElectronicInvoice()
            ? document.ExtractAttachments(cancellationToken)
            : null;
        cancellationToken.ThrowIfCancellationRequested();
        return AssessReadback(
            profile,
            info,
            attachments,
            profile.IsPdfX() ? PdfPrintProductionColorInspector.Inspect(document, cancellationToken) : null,
            profile.IsPdfX() ? PdfPrintProductionStructureInspector.Inspect(document, cancellationToken) : null,
            profile.IsPdfA1() ? PdfAConverter.Check(document, profile, cancellationToken) : null,
            cancellationToken);
    }

    /// <summary>Analyzes an existing PDF file for profile-specific readback evidence.</summary>
    public static PdfComplianceReadinessReport AssessReadback(PdfComplianceProfile profile, string path, PdfLoadOptions? options = null) {
        PdfDocumentSource source = PdfDocumentSource.FromPath(path, options);
        return AssessReadback(profile, source.Bytes, source.Options);
    }

    /// <summary>Analyzes an existing PDF stream from its current position for profile-specific readback evidence.</summary>
    public static PdfComplianceReadinessReport AssessReadback(PdfComplianceProfile profile, Stream stream, PdfLoadOptions? options = null) {
        PdfDocumentSource source = PdfDocumentSource.FromRemainingStream(stream, options);
        return AssessReadback(profile, source.Bytes, source.Options);
    }

    /// <summary>Analyzes already-inspected PDF metadata for profile-specific readback evidence.</summary>
    public static PdfComplianceReadinessReport AssessReadback(PdfComplianceProfile profile, PdfDocumentInfo info) {
        return AssessReadback(
            profile,
            info,
            extractedAttachments: null,
            printColorEvidence: null,
            printStructureEvidence: null,
            pdfA1Violations: null,
            System.Threading.CancellationToken.None);
    }

    internal static PdfComplianceReadinessReport AssessReadback(
        PdfComplianceProfile profile,
        PdfReadDocument document,
        PdfDocumentInfo info) =>
        AssessReadback(profile, document, info, System.Threading.CancellationToken.None);

    internal static PdfComplianceReadinessReport AssessReadback(
        PdfComplianceProfile profile,
        PdfReadDocument document,
        PdfDocumentInfo info,
        System.Threading.CancellationToken cancellationToken) {
        Guard.ComplianceProfile(profile, nameof(profile));
        Guard.NotNull(document, nameof(document));
        cancellationToken.ThrowIfCancellationRequested();
        IReadOnlyList<PdfExtractedAttachment>? attachments = profile.IsElectronicInvoice()
            ? document.ExtractAttachments(cancellationToken)
            : null;
        cancellationToken.ThrowIfCancellationRequested();
        return AssessReadback(
            profile,
            info,
            attachments,
            profile.IsPdfX() ? PdfPrintProductionColorInspector.Inspect(document, cancellationToken) : null,
            profile.IsPdfX() ? PdfPrintProductionStructureInspector.Inspect(document, cancellationToken) : null,
            profile.IsPdfA1() ? PdfAConverter.Check(document, profile, cancellationToken) : null,
            cancellationToken);
    }

    private static PdfComplianceReadinessReport AssessReadback(
        PdfComplianceProfile profile,
        PdfDocumentInfo info,
        IReadOnlyList<PdfExtractedAttachment>? extractedAttachments,
        PdfPrintProductionColorEvidence? printColorEvidence,
        PdfPrintProductionStructureEvidence? printStructureEvidence,
        IReadOnlyList<string>? pdfA1Violations,
        System.Threading.CancellationToken cancellationToken) {
        Guard.ComplianceProfile(profile, nameof(profile));
        Guard.NotNull(info, nameof(info));
        cancellationToken.ThrowIfCancellationRequested();

        var requirements = new List<PdfComplianceRequirement>();
        if (profile == PdfComplianceProfile.None) {
            return new PdfComplianceReadinessReport(profile, profile.DisplayName(), requirements.AsReadOnly());
        }

        if (profile.FileVersion() is PdfFileVersion requiredFileVersion) {
            string version = DescribeFileVersion(requiredFileVersion);
            int comparison = ComparePdfVersion(info.EffectiveVersion, version);
            Add(requirements, "readback-pdf-file-version", "Readback effective PDF " + version + " version",
                requiredFileVersion == PdfFileVersion.Pdf20 ? comparison >= 0 : comparison == 0,
                "The saved PDF effective version is PDF " + version + ".",
                profile.DisplayName() + " requires an effective PDF " + version + " version, from the header or the catalog /Version.");
        }

        if (profile.IsPdfA() || profile.IsElectronicInvoice()) {
            AddPdfAReadbackRequirements(requirements, profile, info, cancellationToken);
            if (profile.IsPdfA1()) AddPdfA1ReadbackRequirement(requirements, pdfA1Violations);
        }

        if (profile.RequiresAccessibility()) {
            AddAccessibilityReadbackRequirements(requirements, profile, info);
        }

        if (profile.IsElectronicInvoice()) {
            AddElectronicInvoiceReadbackRequirements(requirements, info, extractedAttachments, cancellationToken);
        }

        if (profile.IsPdfX()) {
            AddPdfXReadbackRequirements(requirements, profile, info, printColorEvidence, printStructureEvidence);
        }

        return new PdfComplianceReadinessReport(profile, profile.DisplayName(), requirements.AsReadOnly());
    }

    /// <summary>PDF/A-1 forbids so much of what PDF pages can hold that the saved file itself is checked, object by object.</summary>
    private static void AddPdfA1ReadbackRequirement(List<PdfComplianceRequirement> requirements, IReadOnlyList<string>? violations) {
        const int shown = 5;
        Add(requirements, "readback-pdfa1-content", "Readback PDF/A-1 content",
            violations is { Count: 0 },
            "The saved PDF uses no transparency, layers, attachments, JPEG 2000 images or other content that PDF/A-1 forbids.",
            violations is null ? "The PDF/A-1 content rules need the saved PDF itself, not only its inspected metadata."
                : "PDF/A-1 forbids content of the saved PDF: " + string.Join(" ", violations.Take(shown)) +
                    (violations.Count > shown ? " And " + (violations.Count - shown).ToString(System.Globalization.CultureInfo.InvariantCulture) + " more." : string.Empty));
    }

    private static void AddPdfAReadbackRequirements(List<PdfComplianceRequirement> requirements, PdfComplianceProfile profile, PdfDocumentInfo info,
        System.Threading.CancellationToken cancellationToken) {
        PdfXmpMetadataInfo? xmp = info.XmpMetadata;
        (int Part, string? Conformance) target = profile.PdfAIdentificationTarget();

        Add(requirements, "readback-xmp-metadata", "Readback catalog XMP metadata",
            xmp != null && xmp.IsXmlMetadataStream && xmp.IsWellFormedXml,
            "The saved PDF contains readable, well-formed catalog XMP metadata.",
            "The saved PDF must contain readable, well-formed catalog XMP metadata.");

        bool hasMatchingIdentification = xmp != null &&
            xmp.PdfAPart == target.Part &&
            IsPdfAConformanceMatch(xmp.PdfAConformance, target.Conformance);
        Add(requirements, "readback-pdfa-identification", "Readback PDF/A identification XMP",
            hasMatchingIdentification,
            "The saved PDF contains PDF/A identification metadata for " + profile.DisplayName() + ".",
            profile.IsElectronicInvoice()
                ? "Hybrid invoices support only PDF/A-3a, PDF/A-3b and PDF/A-3u, optionally with PDF/UA-1."
                : "The saved PDF XMP metadata must contain matching pdfaid:part and pdfaid:conformance values for " + profile.DisplayName() + ".");

        if (profile.IsElectronicInvoice()) {
            Add(requirements, "readback-einvoice-pdfua-profile", "Readback invoice PDF/UA profile",
                xmp?.PdfUaPart == null || xmp.PdfUaPart == 1,
                "The saved invoice has no PDF/UA declaration or declares PDF/UA-1.",
                "Hybrid invoices support only PDF/A-3a, PDF/A-3b and PDF/A-3u, optionally with PDF/UA-1; PDF/UA-2 is not supported.");
        }

        AddPdfIdentificationReadbackRequirements(requirements, xmp, target.Part, cancellationToken);

        Add(requirements, "readback-output-intent", "Readback catalog output intent",
            info.OutputIntentCount > 0,
            "The saved PDF contains at least one readable catalog output intent.",
            "The saved PDF must contain a readable catalog output intent.");

        requirements.Add(BuildReadbackOutputIntentPolicyRequirement(info));
        requirements.Add(BuildReadbackPdfAEmbeddedFileModificationDateRequirement(info));
        requirements.Add(new PdfComplianceRequirement(
            "verapdf-validation",
            "veraPDF validation evidence",
            PdfComplianceRequirementStatus.Unsupported,
            "Run veraPDF against the saved PDF before claiming PDF/A or PDF/A-backed e-invoice conformance."));
    }

    private static PdfComplianceRequirement BuildReadbackOutputIntentPolicyRequirement(PdfDocumentInfo info) {
        PdfOutputIntentInfo? intent = info.OutputIntents.FirstOrDefault(outputIntent =>
            string.Equals(outputIntent.OutputConditionIdentifier, PdfIccProfiles.SrgbIec6196621OutputConditionIdentifier, StringComparison.Ordinal));
        if (intent == null) {
            return new PdfComplianceRequirement(
                "readback-output-intent-policy",
                "Readback sRGB output-intent policy",
                PdfComplianceRequirementStatus.Missing,
                "The saved PDF does not contain an sRGB IEC61966-2.1 output intent.");
        }

        if (!string.Equals(intent.Subtype, "GTS_PDFA1", StringComparison.Ordinal)) {
            return new PdfComplianceRequirement(
                "readback-output-intent-policy",
                "Readback sRGB output-intent policy",
                PdfComplianceRequirementStatus.Missing,
                "The saved PDF sRGB output intent must use /S /GTS_PDFA1 for PDF/A workflows.");
        }

        if (intent.DestinationOutputProfileColorComponents != 3 ||
            intent.DestinationOutputProfileHasIccSignature != true) {
            return new PdfComplianceRequirement(
                "readback-output-intent-policy",
                "Readback sRGB output-intent policy",
                PdfComplianceRequirementStatus.Missing,
                "The saved PDF sRGB output intent must reference an RGB ICC profile with a readable ICC signature.");
        }

        return new PdfComplianceRequirement(
            "readback-output-intent-policy",
            "Readback sRGB output-intent policy",
            PdfComplianceRequirementStatus.Satisfied,
            "The saved PDF contains an sRGB IEC61966-2.1 /GTS_PDFA1 output intent with RGB ICC profile evidence.");
    }

    private static void AddPdfXReadbackRequirements(
        List<PdfComplianceRequirement> requirements,
        PdfComplianceProfile profile,
        PdfDocumentInfo info,
        PdfPrintProductionColorEvidence? colorEvidence,
        PdfPrintProductionStructureEvidence? structureEvidence) {
        PdfXmpMetadataInfo? xmp = info.XmpMetadata;
        string expectedVersion = profile.PdfXVersion()!;
        string? expectedConformance = profile.PdfXConformance();

        Add(requirements, "readback-pdfx-identification", "Readback PDF/X identification XMP",
            xmp?.IsXmlMetadataStream == true &&
            xmp.IsWellFormedXml &&
            string.Equals(xmp.PdfXVersion, expectedVersion, StringComparison.Ordinal) &&
            (expectedConformance == null || string.Equals(xmp.PdfXConformance, expectedConformance, StringComparison.Ordinal)),
            "The saved PDF contains matching " + profile.DisplayName() + " identification metadata.",
            "The saved PDF XMP metadata must contain matching pdfxid identification for " + profile.DisplayName() + ".");

        // The document information dictionary is deprecated in PDF 2.0, so PDF/X-6 keeps this metadata in XMP only.
        bool usesInfo = profile != PdfComplianceProfile.PdfX6;
        bool hasReconciledDates = !usesInfo
            ? xmp?.CreationDate.HasValue == true && xmp.ModificationDate.HasValue &&
                xmp.CreationDate.Value <= xmp.ModificationDate.Value &&
                xmp.MetadataDate.Equals(xmp.ModificationDate)
            : info.Properties.CreationDateIsProductionPrecise &&
            info.Properties.ModificationDateIsProductionPrecise &&
            info.Properties.Created.HasValue &&
            info.Properties.Modified.HasValue &&
            xmp?.CreationDate.HasValue == true &&
            xmp.ModificationDate.HasValue &&
            xmp.MetadataDate.HasValue &&
            info.Properties.Created.Value <= info.Properties.Modified.Value &&
            info.Properties.Created.Value.Equals(xmp.CreationDate.Value) &&
            info.Properties.Modified.Value.Equals(xmp.ModificationDate.Value) &&
            xmp.ModificationDate.Value.Equals(xmp.MetadataDate.Value);
        Add(requirements, "readback-pdfx-production-dates", "Readback PDF/X production dates",
            hasReconciledDates,
            usesInfo
                ? "The saved PDF contains synchronized Info and XMP creation, modification, and metadata dates."
                : "The saved PDF contains synchronized XMP creation, modification, and metadata dates.",
            !usesInfo ? "The saved PDF must contain synchronized xmp:CreateDate, xmp:ModifyDate, and xmp:MetadataDate values." :
            "The saved PDF must contain CreationDate and ModDate in Info synchronized with xmp:CreateDate, xmp:ModifyDate, and xmp:MetadataDate.");

        Add(requirements, "readback-pdfx-production-identity", "Readback PDF/X production identity",
            IsXmpUuid(xmp?.DocumentId) &&
            IsXmpUuid(xmp?.InstanceId) &&
            !string.IsNullOrWhiteSpace(xmp?.VersionId) &&
            !string.IsNullOrWhiteSpace(xmp?.RenditionClass),
            "The saved PDF contains document and instance UUIDs, a version identifier, and a rendition class.",
            "The saved PDF XMP must contain valid xmpMM:DocumentID, xmpMM:InstanceID, xmpMM:VersionID, and xmpMM:RenditionClass values.");

        if (usesInfo) {
            Add(requirements, "readback-pdfx-info-identification", "Readback PDF/X Info identification",
                string.Equals(info.Properties.PdfXVersion, expectedVersion, StringComparison.Ordinal) &&
                (expectedConformance == null || string.Equals(info.Properties.PdfXConformance, expectedConformance, StringComparison.Ordinal)),
                "The saved PDF Info dictionary contains matching PDF/X identification.",
                "The saved PDF Info dictionary must contain matching GTS_PDFXVersion and, where required, GTS_PDFXConformance values.");
        }

        PdfOutputIntentInfo? outputIntent = info.OutputIntentsAreComplete &&
            TryGetSinglePdfXOutputIntent(info.OutputIntents, out PdfOutputIntentInfo? singleOutputIntent)
            ? singleOutputIntent
            : null;
        bool hasValidOutputIntentProfile = false;
        if (outputIntent != null) {
            try {
                hasValidOutputIntentProfile =
                    outputIntent.DestinationOutputProfileSizeBytes is int actualProfileSize &&
                    outputIntent.DestinationOutputProfileDeclaredSizeBytes is int declaredProfileSize &&
                    actualProfileSize >= 128 &&
                    actualProfileSize == declaredProfileSize &&
                    outputIntent.DestinationOutputProfileColorComponents == 4 &&
                    outputIntent.DestinationOutputProfileHasIccSignature == true &&
                    string.Equals(outputIntent.DestinationOutputProfileColorSpace, "CMYK", StringComparison.Ordinal) &&
                    string.Equals(outputIntent.DestinationOutputProfileDeviceClass, "prtr", StringComparison.Ordinal) &&
                    outputIntent.DestinationOutputProfileHasSupportedOutputTransform == true;
            } catch (InvalidDataException) {
                hasValidOutputIntentProfile = false;
            }
        }
        Add(requirements, "readback-pdfx-output-intent", "Readback PDF/X CMYK output intent",
            outputIntent != null &&
            !string.IsNullOrWhiteSpace(outputIntent.OutputConditionIdentifier) &&
            hasValidOutputIntentProfile,
            "The saved PDF contains a /GTS_PDFX output intent backed by a readable CMYK output-device ICC profile.",
            "The saved PDF must contain a named /GTS_PDFX output intent backed by a size-consistent, parseable CMYK output-device ICC profile with a supported output transform and matching /N value.");

        Add(requirements, "readback-pdfx-trapping-status", "Readback PDF/X trapping status",
            xmp?.TrappingStatus is PdfTrappingStatus.False or PdfTrappingStatus.True &&
            (!usesInfo || xmp?.TrappingStatus == info.Properties.TrappingStatus),
            usesInfo
                ? "The saved PDF Info dictionary and XMP packet declare the same boolean trapping status."
                : "The saved PDF XMP packet declares a boolean trapping status.",
            !usesInfo ? "The saved PDF XMP packet must contain a pdf:Trapped True or False value." :
            "The saved PDF must contain matching /Trapped and pdf:Trapped True or False values; Unknown is not valid for a formal PDF/X claim.");

        Add(requirements, "readback-pdfx-no-encryption", "Readback PDF/X encryption policy",
            !info.Security.HasEncryption,
            "The saved PDF is not encrypted.",
            "PDF/X output cannot be encrypted.");

        Add(requirements, "readback-pdfx-no-forms", "Readback PDF/X form policy",
            !info.HasForms,
            "The saved PDF does not contain interactive forms.",
            "Flatten or remove interactive forms before PDF/X validation.");

        Add(requirements, "readback-pdfx-no-embedded-files", "Readback PDF/X embedded-file policy",
            !info.HasEmbeddedFiles,
            "The saved PDF does not contain embedded files.",
            "Remove embedded files before PDF/X validation.");

        Add(requirements, "readback-pdfx-no-annotations", "Readback PDF/X annotation policy",
            !info.HasAnnotations && info.AnnotationCount == 0,
            "The saved PDF does not contain page annotations.",
            "Remove or flatten all page annotations before PDF/X validation.");

        Add(requirements, "readback-pdfx-no-optional-content", "Readback PDF/X optional-content policy",
            !info.HasOptionalContent && info.OptionalContentGroupCount == 0,
            "The saved PDF does not contain optional-content layers.",
            "Remove optional-content groups and marked optional content before PDF/X validation.");

        Add(requirements, "readback-pdfx-no-active-content", "Readback PDF/X active-content policy",
            !info.HasActiveContent && !info.HasCatalogActions && !info.HasOpenActions,
            "The saved PDF does not contain active content or catalog actions.",
            "Remove JavaScript, launch, remote-navigation, open, page, annotation, and catalog actions before PDF/X validation.");

        Add(requirements, "readback-pdfx-no-external-references", "Readback PDF/X external-reference policy",
            !info.HasCatalogUri && info.LinkUriCount == 0 && info.LinkRemoteFileCount == 0,
            "The saved PDF does not contain URI bases, URI links, or remote-file links.",
            "Remove catalog URI bases, URI links, and remote-file references before PDF/X validation.");

        Add(requirements, "readback-pdfx-no-signatures", "Readback PDF/X signature policy",
            !info.HasSignatures,
            "The saved PDF does not contain signature fields or signed revisions.",
            "Validate the unsigned production artifact before applying any separately governed signature workflow.");

        if (structureEvidence == null) {
            requirements.Add(new PdfComplianceRequirement(
                "readback-pdfx-production-structure",
                "Readback PDF/X page-box and font proof",
                PdfComplianceRequirementStatus.Unsupported,
                "Analyze exact PDF bytes, a path, or a stream to inspect page boundary boxes and font programs."));
        } else {
            Add(requirements, "readback-pdfx-page-boxes", "Readback PDF/X production page boxes",
                structureEvidence.PageCount > 0 &&
                structureEvidence.ValidProductionPageBoxCount == structureEvidence.PageCount &&
                structureEvidence.InvalidProductionPageBoxCount == 0,
                "Every saved page has a MediaBox, exactly one TrimBox or ArtBox, and any explicit BleedBox contains that production boundary.",
                structureEvidence.InvalidProductionPageBoxCount.ToString(System.Globalization.CultureInfo.InvariantCulture) + " page(s) have missing, conflicting, or improperly nested production boxes.");
            Add(requirements, "readback-pdfx-font-inspection-complete", "Readback PDF/X font inspection completeness",
                structureEvidence.UninspectableFontResourceCount == 0,
                "Every reachable font-selection context and selected font resource was inspected for a self-contained font program.",
                structureEvidence.UninspectableFontResourceCount.ToString(System.Globalization.CultureInfo.InvariantCulture) + " reachable font-selection context(s) or selected font resource(s) could not be inspected completely.");
            Add(requirements, "readback-pdfx-fonts-embedded", "Readback PDF/X embedded-font policy",
                structureEvidence.UnembeddedFontResourceCount == 0,
                "Every font selected by reachable content contains an embedded font program or self-contained Type3 character procedures.",
                structureEvidence.UnembeddedFontResourceCount.ToString(System.Globalization.CultureInfo.InvariantCulture) + " selected font resource(s) do not contain an embedded program.");
        }

        if (colorEvidence == null) {
            requirements.Add(new PdfComplianceRequirement(
                "readback-pdfx-production-color",
                "Readback PDF/X production-color proof",
                PdfComplianceRequirementStatus.Unsupported,
                "Analyze exact PDF bytes, a path, or a stream to inspect production color and transparency objects."));
        } else {
            Add(requirements, "readback-pdfx-color-inspection-complete", "Readback PDF/X color inspection completeness",
                colorEvidence.IsComplete,
                "Every selected page, form, and pattern content stream was decoded for production-color inspection.",
                colorEvidence.UninspectableContentStreamCount.ToString(System.Globalization.CultureInfo.InvariantCulture) + " selected content stream(s) could not be decoded for production-color inspection.");
            Add(requirements, "readback-pdfx-no-device-rgb", "Readback PDF/X DeviceRGB policy",
                !colorEvidence.HasDeviceRgbUsage,
                "Inspected content operators, image XObjects, and shadings contain no DeviceRGB usage.",
                "Convert or remove DeviceRGB content operators, image XObjects, and shadings before claiming the configured CMYK PDF/X profile.");
            if (profile == PdfComplianceProfile.PdfX1A2003) {
                Add(requirements, "readback-pdfx1a-no-device-independent-color", "Readback PDF/X-1a device-independent color policy",
                    !colorEvidence.HasDeviceIndependentColorUsage,
                    "Inspected content operators, image XObjects, and shadings use only device or spot-color spaces.",
                    "Convert or remove CalGray, CalRGB, Lab, ICCBased, and device-independent Separation/DeviceN alternate color spaces for PDF/X-1a:2003.");
            }

            if (profile.ForbidsTransparency()) {
                Add(requirements, profile == PdfComplianceProfile.PdfX1A2003 ? "readback-pdfx1a-no-transparency" : "readback-pdfx3-no-transparency",
                    "Readback " + profile.DisplayName() + " transparency policy",
                    !colorEvidence.HasTransparency,
                    "Inspected image XObjects, graphics states, and groups contain no transparency.",
                    "Flatten image alpha, non-opaque graphics states, soft masks, blend modes, and transparency groups for " + profile.DisplayName() + ".");
            }
        }

        requirements.Add(new PdfComplianceRequirement(
            "pdfx-validation",
            "Qualified PDF/X preflight evidence",
            PdfComplianceRequirementStatus.Unsupported,
            "Run a qualified PDF/X preflight validator against the exact saved artifact before claiming conformance."));
    }

    private static int ComparePdfVersion(string? left, string? right) {
        if (!TryParsePdfVersion(left, out int leftMajor, out int leftMinor)) {
            return TryParsePdfVersion(right, out _, out _) ? -1 : 0;
        }

        if (!TryParsePdfVersion(right, out int rightMajor, out int rightMinor)) {
            return 1;
        }

        int majorComparison = leftMajor.CompareTo(rightMajor);
        return majorComparison != 0 ? majorComparison : leftMinor.CompareTo(rightMinor);
    }

    private static bool TryParsePdfVersion(string? version, out int major, out int minor) {
        major = 0;
        minor = 0;
        if (string.IsNullOrWhiteSpace(version)) {
            return false;
        }

        string[] parts = version!.Split('.');
        return parts.Length == 2 &&
            int.TryParse(parts[0], System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out major) &&
            int.TryParse(parts[1], System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out minor);
    }

    private static void AddAccessibilityReadbackRequirements(List<PdfComplianceRequirement> requirements, PdfComplianceProfile profile, PdfDocumentInfo info) {
        PdfXmpMetadataInfo? xmp = info.XmpMetadata;
        if (profile == PdfComplianceProfile.PdfUa1 || profile == PdfComplianceProfile.PdfUa2) {
            int expectedPart = profile == PdfComplianceProfile.PdfUa2 ? 2 : 1;
            Add(requirements, "readback-pdfua-identification", "Readback PDF/UA identification XMP",
                xmp?.PdfUaPart == expectedPart,
                "The saved PDF contains " + profile.DisplayName() + " identification metadata.",
                "The saved PDF XMP metadata must contain pdfuaid:part=" + expectedPart.ToString(System.Globalization.CultureInfo.InvariantCulture) + ".");

            if (expectedPart == 2) Add(requirements, "readback-pdfua-revision", "PDF/UA-2 revision",
                XmpIdentificationValue(xmp?.RawXml, PdfUaIdentification.NamespaceUri, "rev") == "2024",
                "PDF/UA-2 revision is 2024.", "PDF/UA-2 requires pdfuaid:rev=2024.");

            Add(requirements, "readback-document-title", "Readback document title metadata",
                !string.IsNullOrWhiteSpace(xmp?.Title),
                "The saved PDF contains a non-empty XMP dc:title.",
                "The saved PDF XMP metadata must contain a non-empty dc:title.");

            Add(requirements, "readback-display-document-title", "Readback viewer displays document title",
                info.ViewerPreferences?.GetBoolean("DisplayDocTitle") == true,
                "The saved PDF catalog ViewerPreferences dictionary sets DisplayDocTitle true.",
                "The saved PDF catalog ViewerPreferences dictionary must set DisplayDocTitle true.");

            requirements.Add(new PdfComplianceRequirement(
                "pdfua-validation",
                "PDF/UA validator evidence",
                PdfComplianceRequirementStatus.Unsupported,
                "Run a PDF/UA validator against the saved PDF before claiming " + profile.DisplayName() + " conformance."));
        }

        Add(requirements, "readback-document-language", "Readback document language",
            IsValidPdfLanguageTag(info.CatalogLanguage),
            "The saved PDF catalog contains a valid document language.",
            "The saved PDF catalog must contain a valid /Lang entry such as en-US.");

        PdfTaggedContentInfo? tagged = info.TaggedContent;
        Add(requirements, "readback-marked-catalog", "Readback marked catalog",
            tagged?.Marked == true,
            "The saved PDF catalog /MarkInfo dictionary sets /Marked true.",
            "The saved PDF catalog must contain /MarkInfo with /Marked true.");

        Add(requirements, "readback-structure-root", "Readback structure tree root",
            tagged?.StructTreeRootObjectNumber.HasValue == true,
            "The saved PDF catalog references a readable StructTreeRoot.",
            "The saved PDF catalog must reference a readable StructTreeRoot.");

        Add(requirements, "readback-parent-tree-next-key", "Readback parent-tree next key",
            tagged?.ParentTreeNextKey.HasValue == true,
            "The saved PDF StructTreeRoot contains ParentTreeNextKey.",
            "The saved PDF StructTreeRoot must contain ParentTreeNextKey for generated parent-tree entries.");

        bool hasDocumentElement = tagged != null &&
            tagged.StructureElements.Any(static element => string.Equals(element.StructureType, "Document", StringComparison.Ordinal));
        Add(requirements, "readback-document-structure-element", "Readback document structure element",
            hasDocumentElement,
            "The saved PDF contains a readable /Document structure element.",
            "The saved PDF structure tree must contain a readable /Document structure element.");

        Add(requirements, "readback-structure-element-count", "Readback structure element count",
            tagged != null && tagged.StructureElementCount > 0,
            "The saved PDF contains " + (tagged?.StructureElementCount ?? 0).ToString(System.Globalization.CultureInfo.InvariantCulture) + " readable structure element(s).",
            "The saved PDF structure tree must contain at least one readable structure element.");

        Add(requirements, "readback-marked-content-references", "Readback marked-content references",
            tagged != null && tagged.MarkedContentReferenceCount > 0,
            "The saved PDF contains " + (tagged?.MarkedContentReferenceCount ?? 0).ToString(System.Globalization.CultureInfo.InvariantCulture) + " structure-tree marked-content reference(s).",
            "The saved PDF structure tree must contain marked-content references that connect structure elements to page content.");

        bool hasReadableStructureEvidence = tagged?.Marked == true &&
            tagged.StructTreeRootObjectNumber.HasValue &&
            tagged.ParentTreeNextKey.HasValue &&
            hasDocumentElement &&
            tagged.StructureElementCount > 0 &&
            tagged.MarkedContentReferenceCount > 0;
        Add(requirements, "readback-tagged-structure-evidence", "Readback tagged-structure evidence",
            hasReadableStructureEvidence,
            "The saved PDF exposes a marked catalog, structure root, parent tree, document element, structure elements, and marked-content references for exact-artifact validation.",
            "The saved PDF must expose a marked catalog, structure root, parent tree, document element, structure elements, and marked-content references before external PDF/UA validation.");
    }

    private static void AddElectronicInvoiceReadbackRequirements(
        List<PdfComplianceRequirement> requirements,
        PdfDocumentInfo info,
        IReadOnlyList<PdfExtractedAttachment>? extractedAttachments,
        System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfXmpMetadataInfo? xmp = info.XmpMetadata;
        Add(requirements, "readback-einvoice-xmp", "Readback e-invoice XMP metadata",
            xmp?.HasElectronicInvoiceMetadata == true,
            "The saved PDF contains Factur-X/ZUGFeRD XMP extension metadata.",
            "The saved PDF XMP metadata must contain Factur-X/ZUGFeRD extension properties.");

        requirements.Add(BuildReadbackInvoiceAttachmentRequirement(extractedAttachments, cancellationToken));
        requirements.Add(BuildReadbackInvoiceProfileConsistencyRequirement(xmp, extractedAttachments, cancellationToken));

        requirements.Add(new PdfComplianceRequirement(
            "mustang-validation",
            "Mustang validation evidence",
            PdfComplianceRequirementStatus.Unsupported,
            "Run Mustang against the saved PDF before claiming Factur-X or ZUGFeRD conformance."));
    }

    private static PdfComplianceRequirement BuildReadbackInvoiceAttachmentRequirement(
        IReadOnlyList<PdfExtractedAttachment>? attachments,
        System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (attachments == null) {
            return new PdfComplianceRequirement(
                "readback-associated-invoice-file",
                "Readback associated invoice file",
                PdfComplianceRequirementStatus.Missing,
                "Analyze PDF bytes, a file path, or a stream so OfficeIMO.Pdf can validate the factur-x.xml CrossIndustryInvoice payload during readback.");
        }

        var diagnostics = new List<string>();
        for (int i = 0; i < attachments.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfExtractedAttachment attachment = attachments[i];
            if (!TryCreateReadbackEmbeddedFile(attachment, diagnostics, cancellationToken, out PdfEmbeddedFile? embeddedFile)) {
                continue;
            }

            if (IsFacturXCiiAttachment(embeddedFile!, diagnostics, cancellationToken)) {
                return new PdfComplianceRequirement(
                    "readback-associated-invoice-file",
                    "Readback associated invoice file",
                    PdfComplianceRequirementStatus.Satisfied,
                    "The saved PDF contains canonical factur-x.xml associated-file evidence with parseable UN/CEFACT CrossIndustryInvoice XML.");
            }
        }

        string diagnostic = diagnostics.Count == 0
            ? "The saved PDF must contain factur-x.xml with an associated-file relationship, XML MIME type, and parseable UN/CEFACT CrossIndustryInvoice XML."
            : string.Join(" ", diagnostics.Distinct(StringComparer.Ordinal).ToArray());
        return new PdfComplianceRequirement(
            "readback-associated-invoice-file",
            "Readback associated invoice file",
            PdfComplianceRequirementStatus.Missing,
            diagnostic);
    }

    private static bool TryCreateReadbackEmbeddedFile(
        PdfExtractedAttachment attachment,
        List<string> diagnostics,
        System.Threading.CancellationToken cancellationToken,
        out PdfEmbeddedFile? embeddedFile) {
        embeddedFile = null;
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = attachment.Bytes;
        cancellationToken.ThrowIfCancellationRequested();
        if (bytes.Length == 0) {
            diagnostics.Add("Attach non-empty UN/CEFACT CrossIndustryInvoice XML in factur-x.xml.");
            return false;
        }

        try {
            embeddedFile = new PdfEmbeddedFile(
                attachment.UnicodeFileName ?? attachment.FileName,
                bytes,
                attachment.ContentType,
                attachment.Relationship,
                attachment.Description);
            cancellationToken.ThrowIfCancellationRequested();
            return true;
        } catch (ArgumentException ex) {
            diagnostics.Add(ex.Message);
            return false;
        }
    }

    internal static bool TryGetSinglePdfXOutputIntent(
        IReadOnlyList<PdfOutputIntentInfo> outputIntents,
        out PdfOutputIntentInfo? outputIntent) {
        outputIntent = null;
        if (outputIntents.Count != 1) return false;
        PdfOutputIntentInfo candidate = outputIntents[0];
        if (!string.Equals(candidate.Type, "OutputIntent", StringComparison.Ordinal) ||
            !string.Equals(candidate.Subtype, "GTS_PDFX", StringComparison.Ordinal)) return false;
        outputIntent = candidate;
        return true;
    }

    private static PdfComplianceRequirement BuildReadbackPdfAEmbeddedFileModificationDateRequirement(PdfDocumentInfo info) {
        string[] missingDates = info.Attachments
            .Where(static attachment => !attachment.ModificationDate.HasValue)
            .Select(static attachment => attachment.FileName)
            .Distinct(StringComparer.Ordinal)
            .OrderBy(static fileName => fileName, StringComparer.Ordinal)
            .ToArray();
        if (missingDates.Length == 0) {
            return new PdfComplianceRequirement(
                "readback-pdfa-embedded-file-modification-dates",
                "Readback PDF/A embedded-file modification dates",
                PdfComplianceRequirementStatus.Satisfied,
                info.Attachments.Count == 0
                    ? "The saved PDF contains no embedded files requiring modification-date evidence."
                    : "Every saved embedded-file stream contains a readable /Params /ModDate entry.");
        }

        return new PdfComplianceRequirement(
            "readback-pdfa-embedded-file-modification-dates",
            "Readback PDF/A embedded-file modification dates",
            PdfComplianceRequirementStatus.Missing,
            "The saved PDF is missing embedded-file /Params /ModDate evidence for: " + string.Join(", ", missingDates) + ".");
    }

    private static bool IsXmpUuid(string? value) {
        if (string.IsNullOrWhiteSpace(value)) {
            return false;
        }

        string candidate = value!.Trim();
        if (candidate.StartsWith("urn:uuid:", StringComparison.OrdinalIgnoreCase)) {
            candidate = candidate.Substring("urn:uuid:".Length);
        } else if (candidate.StartsWith("uuid:", StringComparison.OrdinalIgnoreCase)) {
            candidate = candidate.Substring("uuid:".Length);
        }

        return Guid.TryParse(candidate, out Guid identifier) && identifier != Guid.Empty;
    }
}

namespace OfficeIMO.Pdf;

internal static partial class PdfComplianceAnalyzer {
    private static void AddPdfXRequirements(
        List<PdfComplianceRequirement> requirements,
        PdfComplianceProfile profile,
        PdfCreateOptions options,
        PdfStandardFont[]? generatedStandardFonts,
        PdfGeneratedFontComplianceEvidence[]? generatedFontUsages,
        PdfGeneratedDocumentComplianceEvidence? generatedEvidence) {
        PdfXIdentification? identification = options.PdfXIdentification;
        string expectedVersion = profile.PdfXVersion()!;
        string? expectedConformance = profile.PdfXConformance();

        Add(requirements, "pdfx-xmp-identification", "PDF/X identification XMP",
            identification != null &&
            string.Equals(identification.Version, expectedVersion, StringComparison.Ordinal) &&
            (expectedConformance == null || string.Equals(identification.Conformance, expectedConformance, StringComparison.Ordinal)),
            "PDF/X identification metadata matches " + profile.DisplayName() + ".",
            "Set PdfOptions.PdfXIdentification to matching " + profile.DisplayName() + " identification metadata.");

        PdfXProductionMetadata? productionMetadata = options.PdfXProductionMetadata;
        Add(requirements, "pdfx-production-metadata", "PDF/X production metadata",
            options.HasPdfXProductionMetadataConfiguration &&
            (productionMetadata == null ||
                productionMetadata.CreationDate <= productionMetadata.ModificationDate &&
                productionMetadata.DocumentId != Guid.Empty &&
                productionMetadata.InstanceId != Guid.Empty &&
                !string.IsNullOrWhiteSpace(productionMetadata.VersionId) &&
                !string.IsNullOrWhiteSpace(productionMetadata.RenditionClass)),
            "Reconciled Info/XMP dates, UUIDs, version, and rendition metadata are configured.",
            "Set PdfOptions.PdfXProductionMetadata with creation/modification dates, document and instance UUIDs, version, and rendition metadata.");

        Add(requirements, "pdfx-no-encryption", "PDF/X encryption policy",
            options.EncryptionSnapshot == null,
            "No Standard security encryption is configured.",
            "PDF/X output cannot use Standard security encryption.");

        PdfOutputIntent? outputIntent = options.OutputIntent;
        bool hasOutputDeviceProfile = outputIntent != null &&
            OfficeIMO.Drawing.OfficeIccColorProfile.TryCreate(outputIntent.IccProfileSnapshot, out OfficeIMO.Drawing.OfficeIccColorProfile? parsedOutputProfile) &&
            parsedOutputProfile != null &&
            parsedOutputProfile.ProfileClass == OfficeIMO.Drawing.OfficeIccProfileClass.OutputDevice &&
            parsedOutputProfile.ComponentCount == 4 &&
            parsedOutputProfile.HasOutputTransform;
        Add(requirements, "pdfx-output-intent", "PDF/X CMYK output intent",
            outputIntent != null &&
            outputIntent.Subtype == PdfOutputIntentSubtype.GtsPdfX &&
            outputIntent.Policy == PdfOutputIntentPolicy.PdfXPrintCondition &&
            outputIntent.ColorComponents == 4 &&
            hasOutputDeviceProfile,
            "A /GTS_PDFX output intent with a CMYK output-device print-condition ICC profile is configured.",
            "Configure a /GTS_PDFX output intent with a caller-supplied CMYK output-device print-condition ICC profile.");

        Add(requirements, "pdfx-trapping-status", "PDF/X trapping status",
            options.TrappingStatus == PdfTrappingStatus.False || options.TrappingStatus == PdfTrappingStatus.True,
            "A boolean PDF/X trapping status will be written.",
            "Set PdfOptions.TrappingStatus to False or True; Unknown is not a formal PDF/X trapping value.");

        Add(requirements, "pdfx-vector-color-conversion", "PDF/X vector and text color conversion",
            options.ConvertVectorColorsToPdfXPrintCondition,
            "Generated page-content RGB color operators will be converted through the CMYK output profile.",
            "Enable PdfOptions.ConvertVectorColorsToPdfXPrintCondition to convert generated page-content RGB color operators through the CMYK output profile.");

        Add(requirements, "pdfx-black-preservation", "PDF/X black preservation",
            options.ConvertVectorColorsToPdfXPrintCondition && options.BlackPreservationMode != PdfBlackPreservationMode.None,
            "Generated vector and text colors use the configured black-preservation policy.",
            "Select PureBlack or NeutralAxis black preservation for generated vector and text color conversion.");

        Add(requirements, "pdfx-raster-color-conversion", "PDF/X raster color conversion",
            options.ConvertRasterImagesToPdfXPrintCondition || profile == PdfComplianceProfile.PdfX3,
            options.ConvertRasterImagesToPdfXPrintCondition
                ? "Supported generated raster images will be converted through the CMYK output profile."
                : "Generated RGB raster images will carry an ICC profile, which PDF/X-3 allows.",
            "Enable PdfOptions.ConvertRasterImagesToPdfXPrintCondition to convert supported generated raster images through the CMYK output profile.");

        bool hasCompatibleRasterTransparencyPolicy =
            !profile.ForbidsTransparency() || options.FlattenRasterTransparencyForPdfX;
        Add(requirements, "pdfx-raster-transparency", "PDF/X raster transparency policy",
            hasCompatibleRasterTransparencyPolicy,
            profile.ForbidsTransparency()
                ? "Raster alpha will be flattened against the configured PDF/X background."
                : "Raster alpha is allowed for " + profile.DisplayName() + " and may be preserved or flattened.",
            profile.DisplayName() + " raster alpha must be flattened against an explicit background.");

        AddEmbeddedFontCoverageRequirement(requirements, options, generatedStandardFonts, generatedFontUsages);

        bool hasGeneratedColorPolicy = generatedEvidence != null &&
            options.ConvertVectorColorsToPdfXPrintCondition &&
            (options.ConvertRasterImagesToPdfXPrintCondition || profile == PdfComplianceProfile.PdfX3) &&
            options.BlackPreservationMode != PdfBlackPreservationMode.None &&
            hasCompatibleRasterTransparencyPolicy;
        if (generatedEvidence == null) {
            requirements.Add(new PdfComplianceRequirement(
                "pdfx-source-color-management",
                "PDF/X source color management",
                PdfComplianceRequirementStatus.Unsupported,
                "Lay out and serialize the document so exact-artifact inspection can prove its color and transparency policy."));
        } else {
            Add(requirements, "pdfx-source-color-management", "PDF/X source color management",
                hasGeneratedColorPolicy,
                "Generated colors use the configured CMYK transform and the saved artifact will be inspected before it is returned.",
                "Enable vector and raster CMYK conversion, black preservation, and, for PDF/X-1a and PDF/X-3, transparency flattening before generation.");
        }

        AddGeneratedProductionContentRequirements(requirements, options, generatedEvidence);

        requirements.Add(new PdfComplianceRequirement(
            "pdfx-validation",
            "Qualified PDF/X preflight evidence",
            PdfComplianceRequirementStatus.Unsupported,
            "Run a qualified PDF/X preflight validator against the exact saved artifact before claiming conformance."));
    }

    private static void AddGeneratedProductionContentRequirements(
        List<PdfComplianceRequirement> requirements,
        PdfCreateOptions options,
        PdfGeneratedDocumentComplianceEvidence? evidence) {
        Add(requirements, "pdfx-no-embedded-files", "PDF/X embedded-file policy",
            options.EmbeddedFileSnapshots.Count == 0 && (evidence?.StructureAssociatedFiles.Count ?? 0) == 0 && options.PortfolioSnapshot == null,
            "No embedded files or portfolio catalog are configured.",
            "Remove embedded files and portfolio configuration from PDF/X output.");
        Add(requirements, "pdfx-no-catalog-actions", "PDF/X catalog action policy",
            options.OpenActionSnapshot == null && string.IsNullOrWhiteSpace(options.CatalogUriBaseSnapshot),
            "No catalog open action or URI base is configured.",
            "Remove catalog open actions and URI bases from PDF/X output.");

        if (evidence == null) {
            requirements.Add(new PdfComplianceRequirement(
                "pdfx-generated-production-content",
                "Generated PDF/X production content",
                PdfComplianceRequirementStatus.Unsupported,
                "Lay out the generated document to verify page boxes, annotations, forms, layers, and external references."));
            return;
        }

        Add(requirements, "pdfx-page-boxes", "PDF/X TrimBox and BleedBox policy",
            evidence.PageCount > 0 && evidence.PagesWithPrintProductionBoxes == evidence.PageCount,
            "Every generated page has an explicit TrimBox and containing BleedBox policy.",
            "Configure PdfOptions.PrintProductionPageBoxes for every generated page.");
        Add(requirements, "pdfx-no-annotations", "PDF/X annotation policy",
            evidence.AnnotationCount == 0,
            "No page annotations or form widgets will be generated.",
            "Remove links, notes, unflattened visual annotations, and form widgets from PDF/X output.");
        Add(requirements, "pdfx-no-optional-content", "PDF/X optional-content policy",
            evidence.OptionalContentLayerCount == 0,
            "No optional-content layers will be generated.",
            "Remove optional-content layers from PDF/X output.");
        Add(requirements, "pdfx-no-external-references", "PDF/X external-reference policy",
            evidence.ExternalReferenceCount == 0 && string.IsNullOrWhiteSpace(options.CatalogUriBaseSnapshot),
            "No external URI references will be generated.",
            "Remove external URI links and the catalog URI base from PDF/X output.");
    }
}

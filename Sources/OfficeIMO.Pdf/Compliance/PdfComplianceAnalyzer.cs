namespace OfficeIMO.Pdf;

/// <summary>
/// Analyzes generated-PDF options against the requirements of planned formal compliance profiles.
/// </summary>
internal static partial class PdfComplianceAnalyzer {
    /// <summary>Analyzes the compliance profile requested by the supplied options.</summary>
    public static PdfComplianceReadinessReport Assess(PdfCreateOptions options) {
        Guard.NotNull(options, nameof(options));
        return Assess(options.ComplianceProfile, options);
    }

    /// <summary>Analyzes the supplied options against a requested formal compliance profile.</summary>
    public static PdfComplianceReadinessReport Assess(PdfComplianceProfile profile, PdfCreateOptions options) {
        return Assess(profile, options, generatedStandardFonts: null);
    }

    /// <summary>
    /// Analyzes the supplied options against a requested formal compliance profile, including generated standard-font usage evidence when available.
    /// </summary>
    public static PdfComplianceReadinessReport Assess(PdfComplianceProfile profile, PdfCreateOptions options, IEnumerable<PdfStandardFont>? generatedStandardFonts) {
        return AssessCore(profile, options, generatedStandardFonts, generatedFontUsages: null, documentTitle: null, hasDocumentMetadataEvidence: false, generatedImages: null, generatedDrawings: null, generatedForms: null, generatedEvidence: null);
    }

    internal static PdfComplianceReadinessReport AssessDocument(PdfComplianceProfile profile, PdfCreateOptions options, PdfGeneratedDocumentComplianceEvidence evidence, string? documentTitle) {
        Guard.NotNull(evidence, nameof(evidence));
        return AssessCore(profile, options, evidence.StandardFonts, evidence.FontUsages, documentTitle, hasDocumentMetadataEvidence: true, generatedImages: evidence.Images, generatedDrawings: evidence.Drawings, generatedForms: evidence.Forms, generatedEvidence: evidence);
    }

    private static PdfComplianceReadinessReport AssessCore(PdfComplianceProfile profile, PdfCreateOptions options, IEnumerable<PdfStandardFont>? generatedStandardFonts, IEnumerable<PdfGeneratedFontComplianceEvidence>? generatedFontUsages, string? documentTitle, bool hasDocumentMetadataEvidence, IEnumerable<PdfGeneratedImageAccessibilityEvidence>? generatedImages, IEnumerable<PdfGeneratedDrawingAccessibilityEvidence>? generatedDrawings, IEnumerable<PdfGeneratedFormAccessibilityEvidence>? generatedForms, PdfGeneratedDocumentComplianceEvidence? generatedEvidence) {
        Guard.ComplianceProfile(profile, nameof(profile));
        Guard.NotNull(options, nameof(options));

        PdfStandardFont[]? generatedFontSnapshot = SnapshotGeneratedStandardFonts(generatedStandardFonts);
        PdfGeneratedFontComplianceEvidence[]? generatedFontUsageSnapshot = SnapshotGeneratedFontUsages(generatedFontUsages);
        PdfGeneratedImageAccessibilityEvidence[]? generatedImageSnapshot = SnapshotGeneratedImages(generatedImages);
        PdfGeneratedDrawingAccessibilityEvidence[]? generatedDrawingSnapshot = SnapshotGeneratedDrawings(generatedDrawings);
        PdfGeneratedFormAccessibilityEvidence[]? generatedFormSnapshot = SnapshotGeneratedForms(generatedForms);
        var requirements = new List<PdfComplianceRequirement>();
        if (profile == PdfComplianceProfile.None) {
            return new PdfComplianceReadinessReport(profile, GetDisplayName(profile), requirements.AsReadOnly());
        }

        PdfFileVersion effectiveFileVersion = generatedEvidence?.EffectiveFileVersion ?? options.FileVersion;
        if (RequiresPdf17FileVersion(profile)) {
            AddFileVersionRequirement(requirements, effectiveFileVersion);
        }

        if (RequiresPdf20FileVersion(profile)) {
            AddPdf20FileVersionRequirement(requirements, effectiveFileVersion);
        }

        if (profile == PdfComplianceProfile.PdfX1A2003) {
            Add(requirements, "pdf-file-version", "PDF 1.4 file header",
                effectiveFileVersion == PdfFileVersion.Pdf14,
                "Generated output is configured for a PDF 1.4 file header.",
                "Set PdfOptions.FileVersion to Pdf14 for PDF/X-1a:2003.");
        } else if (profile == PdfComplianceProfile.PdfX4) {
            Add(requirements, "pdf-file-version", "PDF 1.6 file header",
                effectiveFileVersion == PdfFileVersion.Pdf16,
                "Generated output is configured for a PDF 1.6 file header.",
                "Set PdfOptions.FileVersion to Pdf16 for PDF/X-4.");
        }

        if (IsPdfA(profile) || IsElectronicInvoice(profile)) {
            AddPdfARequirements(requirements, profile, options, generatedFontSnapshot, generatedFontUsageSnapshot, generatedEvidence);
        }

        if (RequiresUnicodeMapping(profile) || IsElectronicInvoice(profile)) {
            AddUnicodeRequirements(requirements, options, generatedFontUsageSnapshot, generatedEvidence);
        }

        if (RequiresAccessibility(profile)) {
            AddAccessibilityRequirements(requirements, profile, options, documentTitle, hasDocumentMetadataEvidence, generatedImageSnapshot, generatedDrawingSnapshot, generatedFormSnapshot, generatedEvidence?.FormulasMissingAlternativeText);
        }

        if (IsElectronicInvoice(profile)) {
            AddElectronicInvoiceRequirements(requirements, options);
        }

        if (IsPdfX(profile)) {
            AddPdfXRequirements(requirements, profile, options, generatedFontSnapshot, generatedFontUsageSnapshot, generatedEvidence);
        }

        return new PdfComplianceReadinessReport(profile, GetDisplayName(profile), requirements.AsReadOnly());
    }

    private static void AddFileVersionRequirement(List<PdfComplianceRequirement> requirements, PdfFileVersion fileVersion) {
        Add(requirements, "pdf-file-version", "PDF 1.7 file header",
            fileVersion == PdfFileVersion.Pdf17,
            "Generated output is configured for a PDF 1.7 file header.",
            "Set PdfOptions.FileVersion or PdfDocument.FileVersion(...) to PdfFileVersion.Pdf17 for PDF/A-2, PDF/A-3, PDF/UA-1, and e-invoice profile groundwork.");
    }

    private static void AddUnicodeRequirements(List<PdfComplianceRequirement> requirements, PdfCreateOptions options, PdfGeneratedFontComplianceEvidence[]? generatedFontUsages, PdfGeneratedDocumentComplianceEvidence? generatedEvidence) {
        bool hasEmbeddedUnicodeCoverage = HasEmbeddedGeneratedFontUnicodeCoverage(generatedFontUsages);
        Add(requirements, "standard-font-to-unicode", "Standard-font ToUnicode maps",
            options.IncludeStandardFontToUnicodeMaps || hasEmbeddedUnicodeCoverage,
            "Generated standard-font resources will include WinAnsi ToUnicode CMaps.",
            hasEmbeddedUnicodeCoverage
                ? "Generated text uses embedded TrueType Type0 fonts with Identity-H ToUnicode CMaps."
                : "Enable PdfOptions.IncludeStandardFontToUnicodeMaps for non-embedded Type1 standard-font resources, or embed every generated font slot.");

        requirements.Add(BuildFullUnicodeMappingRequirement(generatedFontUsages, hasEmbeddedUnicodeCoverage));
        if (generatedEvidence != null) requirements.Add(BuildGlyphUnicodeMappingRequirement(generatedEvidence));
    }

    // PDF/UA-1 7.21.7, PDF/UA-2 8.4.5.8 and PDF/A-2u/3u/4 6.2.11.7.2: every painted glyph maps to Unicode.
    private static PdfComplianceRequirement BuildGlyphUnicodeMappingRequirement(PdfGeneratedDocumentComplianceEvidence evidence) {
        if (evidence.UnmappedGlyphs.Count == 0) {
            return new PdfComplianceRequirement(
                "glyph-unicode-mapping",
                "Unicode mapping for every painted glyph",
                PdfComplianceRequirementStatus.Satisfied,
                "Every glyph painted from an embedded font has a ToUnicode entry.");
        }

        string details = string.Join(", ", evidence.UnmappedGlyphs.Select(static font =>
            font.FontName + " (glyph " + string.Join(", ", font.GlyphIds.Take(10).Select(static id => id.ToString(System.Globalization.CultureInfo.InvariantCulture))) +
            (font.GlyphIds.Count > 10 ? ", ..." : string.Empty) + ")"));
        return new PdfComplianceRequirement(
            "glyph-unicode-mapping",
            "Unicode mapping for every painted glyph",
            PdfComplianceRequirementStatus.Missing,
            "Painted glyphs have no Unicode mapping in " + details + "; the text shaper reported no source text for their clusters.");
    }

    private static PdfComplianceRequirement BuildFullUnicodeMappingRequirement(PdfGeneratedFontComplianceEvidence[]? generatedFontUsages, bool hasEmbeddedUnicodeCoverage) {
        if (generatedFontUsages == null) {
            return new PdfComplianceRequirement(
                "full-unicode-mapping",
                "Full generated text Unicode mapping",
                PdfComplianceRequirementStatus.Unsupported,
                "Generated text usage evidence was not supplied for this options-only readiness assessment. Use PdfDocument.AssessCompliance(...) to verify whether every generated text font slot uses embedded Type0 Unicode mapping.");
        }

        if (hasEmbeddedUnicodeCoverage) {
            return new PdfComplianceRequirement(
                "full-unicode-mapping",
                "Full generated text Unicode mapping",
                PdfComplianceRequirementStatus.Satisfied,
                generatedFontUsages.Length == 0
                    ? "No generated text font usage was reported for this document."
                    : "Every generated text font slot reported by layout uses a parseable embedded TrueType or OpenType/CFF Type0 font with Identity-H ToUnicode mapping.");
        }

        return new PdfComplianceRequirement(
            "full-unicode-mapping",
            "Full generated text Unicode mapping",
            PdfComplianceRequirementStatus.Missing,
            "Embed parseable TrueType or OpenType/CFF mappings for every generated text font slot before claiming full generated text Unicode mapping.");
    }

    private static bool HasEmbeddedGeneratedFontUnicodeCoverage(PdfGeneratedFontComplianceEvidence[]? generatedFontUsages) {
        if (generatedFontUsages == null) {
            return false;
        }

        if (generatedFontUsages.Length == 0) {
            return true;
        }

        for (int i = 0; i < generatedFontUsages.Length; i++) {
            PdfGeneratedFontComplianceEvidence usage = generatedFontUsages[i];
            if (usage.NamedFont.HasValue) {
                if (!usage.Options.TryGetNamedFontData(usage.NamedFont.Value, out byte[]? namedData, out string? namedFontName) ||
                    namedData == null ||
                    !TryParseEmbeddedFont(namedData, namedFontName, out _)) {
                    return false;
                }

                continue;
            }

            if (!usage.StandardFont.HasValue) {
                return false;
            }

            if (!usage.Options.TryGetEmbeddedStandardFont(usage.StandardFont.Value, out PdfEmbeddedFont? embeddedFont) || embeddedFont == null) {
                return false;
            }

            if (!TryParseEmbeddedFont(embeddedFont, out _)) {
                return false;
            }
        }

        return true;
    }

    private static PdfStandardFont[]? SnapshotGeneratedStandardFonts(IEnumerable<PdfStandardFont>? generatedStandardFonts) {
        if (generatedStandardFonts == null) {
            return null;
        }

        var fonts = new HashSet<PdfStandardFont>();
        foreach (PdfStandardFont font in generatedStandardFonts) {
            Guard.StandardFont(font, nameof(generatedStandardFonts), "Generated standard-font usage contains an unsupported PDF font.");
            fonts.Add(font);
        }

        return fonts
            .OrderBy(font => (int)font)
            .ToArray();
    }

    private static PdfGeneratedFontComplianceEvidence[]? SnapshotGeneratedFontUsages(IEnumerable<PdfGeneratedFontComplianceEvidence>? generatedFontUsages) {
        if (generatedFontUsages == null) {
            return null;
        }

        return generatedFontUsages.ToArray();
    }

    private static PdfGeneratedImageAccessibilityEvidence[]? SnapshotGeneratedImages(IEnumerable<PdfGeneratedImageAccessibilityEvidence>? generatedImages) {
        if (generatedImages == null) {
            return null;
        }

        return generatedImages.ToArray();
    }

    private static PdfGeneratedDrawingAccessibilityEvidence[]? SnapshotGeneratedDrawings(IEnumerable<PdfGeneratedDrawingAccessibilityEvidence>? generatedDrawings) {
        if (generatedDrawings == null) {
            return null;
        }

        return generatedDrawings.ToArray();
    }

    private static PdfGeneratedFormAccessibilityEvidence[]? SnapshotGeneratedForms(IEnumerable<PdfGeneratedFormAccessibilityEvidence>? generatedForms) {
        if (generatedForms == null) {
            return null;
        }

        return generatedForms.ToArray();
    }

    private static void Add(List<PdfComplianceRequirement> requirements, string id, string displayName, bool satisfied, string satisfiedDiagnostic, string missingDiagnostic) {
        requirements.Add(new PdfComplianceRequirement(
            id,
            displayName,
            satisfied ? PdfComplianceRequirementStatus.Satisfied : PdfComplianceRequirementStatus.Missing,
            satisfied ? satisfiedDiagnostic : missingDiagnostic));
    }

    private static bool IsPdfA(PdfComplianceProfile profile) =>
        profile == PdfComplianceProfile.PdfA2B ||
        profile == PdfComplianceProfile.PdfA2U ||
        profile == PdfComplianceProfile.PdfA2A ||
        profile == PdfComplianceProfile.PdfA3B ||
        profile == PdfComplianceProfile.PdfA3U ||
        profile == PdfComplianceProfile.PdfA3A ||
        profile == PdfComplianceProfile.PdfA4 ||
        profile == PdfComplianceProfile.PdfA4E ||
        profile == PdfComplianceProfile.PdfA4F;

    private static bool RequiresPdf17FileVersion(PdfComplianceProfile profile) =>
        profile == PdfComplianceProfile.PdfA2B ||
        profile == PdfComplianceProfile.PdfA2U ||
        profile == PdfComplianceProfile.PdfA2A ||
        profile == PdfComplianceProfile.PdfA3B ||
        profile == PdfComplianceProfile.PdfA3U ||
        profile == PdfComplianceProfile.PdfA3A ||
        profile == PdfComplianceProfile.PdfUa1 ||
        IsElectronicInvoice(profile);

    private static bool RequiresPdf20FileVersion(PdfComplianceProfile profile) =>
        profile == PdfComplianceProfile.PdfA4 ||
        profile == PdfComplianceProfile.PdfA4E ||
        profile == PdfComplianceProfile.PdfA4F ||
        profile == PdfComplianceProfile.PdfUa2;

    private static void AddPdf20FileVersionRequirement(List<PdfComplianceRequirement> requirements, PdfFileVersion fileVersion) {
        Add(requirements, "pdf-file-version", "PDF 2.0 file header",
            fileVersion == PdfFileVersion.Pdf20,
            "Generated output is configured for a PDF 2.0 file header.",
            "Set PdfOptions.FileVersion or PdfDocument.FileVersion(...) to PdfFileVersion.Pdf20 for PDF/A-4 and PDF/UA-2 groundwork.");
    }

    private static bool RequiresUnicodeMapping(PdfComplianceProfile profile) =>
        profile == PdfComplianceProfile.PdfA2U ||
        profile == PdfComplianceProfile.PdfA2A ||
        profile == PdfComplianceProfile.PdfA3U ||
        profile == PdfComplianceProfile.PdfA3A ||
        profile == PdfComplianceProfile.PdfA4 ||
        profile == PdfComplianceProfile.PdfA4E ||
        profile == PdfComplianceProfile.PdfA4F ||
        profile == PdfComplianceProfile.PdfUa1 ||
        profile == PdfComplianceProfile.PdfUa2;

    private static bool RequiresAccessibility(PdfComplianceProfile profile) =>
        profile == PdfComplianceProfile.PdfA2A ||
        profile == PdfComplianceProfile.PdfA3A ||
        profile == PdfComplianceProfile.PdfUa1 ||
        profile == PdfComplianceProfile.PdfUa2;

    private static bool IsElectronicInvoice(PdfComplianceProfile profile) =>
        profile == PdfComplianceProfile.FacturX ||
        profile == PdfComplianceProfile.Zugferd;

    private static bool IsPdfX(PdfComplianceProfile profile) =>
        profile == PdfComplianceProfile.PdfX1A2003 ||
        profile == PdfComplianceProfile.PdfX4;

    private static string GetDisplayName(PdfComplianceProfile profile) {
        switch (profile) {
            case PdfComplianceProfile.PdfA2B:
                return "PDF/A-2b";
            case PdfComplianceProfile.PdfA2U:
                return "PDF/A-2u";
            case PdfComplianceProfile.PdfA2A:
                return "PDF/A-2a";
            case PdfComplianceProfile.PdfA3B:
                return "PDF/A-3b";
            case PdfComplianceProfile.PdfA3U:
                return "PDF/A-3u";
            case PdfComplianceProfile.PdfA3A:
                return "PDF/A-3a";
            case PdfComplianceProfile.PdfA4:
                return "PDF/A-4";
            case PdfComplianceProfile.PdfA4E:
                return "PDF/A-4e";
            case PdfComplianceProfile.PdfA4F:
                return "PDF/A-4f";
            case PdfComplianceProfile.PdfUa1:
                return "PDF/UA-1";
            case PdfComplianceProfile.PdfUa2:
                return "PDF/UA-2";
            case PdfComplianceProfile.FacturX:
                return "Factur-X";
            case PdfComplianceProfile.Zugferd:
                return "ZUGFeRD";
            case PdfComplianceProfile.PdfX1A2003:
                return "PDF/X-1a:2003";
            case PdfComplianceProfile.PdfX4:
                return "PDF/X-4";
            default:
                return "None";
        }
    }
}

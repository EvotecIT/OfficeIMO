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
            return new PdfComplianceReadinessReport(profile, profile.DisplayName(), requirements.AsReadOnly());
        }

        PdfFileVersion effectiveFileVersion = generatedEvidence?.EffectiveFileVersion ?? options.FileVersion;
        if (profile.FileVersion() is PdfFileVersion requiredFileVersion) {
            string version = DescribeFileVersion(requiredFileVersion);
            Add(requirements, "pdf-file-version", "PDF " + version + " file header",
                effectiveFileVersion == requiredFileVersion,
                "Generated output is configured for a PDF " + version + " file header.",
                "Set PdfOptions.FileVersion or PdfDocument.FileVersion(...) to PdfFileVersion." + requiredFileVersion + " for " + profile.DisplayName() + ".");
        }

        if (profile.IsPdfA() || profile.IsElectronicInvoice()) {
            AddPdfARequirements(requirements, profile, options, generatedFontSnapshot, generatedFontUsageSnapshot, generatedEvidence);
        }

        if (profile.RequiresUnicodeMapping() || profile.IsElectronicInvoice()) {
            AddUnicodeRequirements(requirements, options, generatedFontUsageSnapshot, generatedEvidence);
        }

        if (profile.RequiresAccessibility()) {
            AddAccessibilityRequirements(requirements, profile, options, documentTitle, hasDocumentMetadataEvidence, generatedImageSnapshot, generatedDrawingSnapshot, generatedFormSnapshot, generatedEvidence?.FormulasMissingAlternativeText);
        }

        if (profile.IsElectronicInvoice()) {
            AddElectronicInvoiceRequirements(requirements, options);
        }

        if (profile.IsPdfX()) {
            AddPdfXRequirements(requirements, profile, options, generatedFontSnapshot, generatedFontUsageSnapshot, generatedEvidence);
        }

        return new PdfComplianceReadinessReport(profile, profile.DisplayName(), requirements.AsReadOnly());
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

    private static string DescribeFileVersion(PdfFileVersion version) => version switch {
        PdfFileVersion.Pdf14 => "1.4",
        PdfFileVersion.Pdf16 => "1.6",
        PdfFileVersion.Pdf20 => "2.0",
        _ => "1.7"
    };
}

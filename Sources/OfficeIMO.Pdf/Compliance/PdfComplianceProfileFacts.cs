namespace OfficeIMO.Pdf;

/// <summary>What each compliance profile is and requires, in one place for generation, checks and conversion.</summary>
internal static class PdfComplianceProfileFacts {
    /// <summary>The PDF/A part and conformance level of an archival profile, or null for another profile.</summary>
    internal static (int Part, string Conformance)? PdfATarget(this PdfComplianceProfile profile) => profile switch {
        PdfComplianceProfile.PdfA1B => (1, "B"),
        PdfComplianceProfile.PdfA1A => (1, "A"),
        PdfComplianceProfile.PdfA2B => (2, "B"),
        PdfComplianceProfile.PdfA2U => (2, "U"),
        PdfComplianceProfile.PdfA2A => (2, "A"),
        PdfComplianceProfile.PdfA3B => (3, "B"),
        PdfComplianceProfile.PdfA3U => (3, "U"),
        PdfComplianceProfile.PdfA3A => (3, "A"),
        PdfComplianceProfile.PdfA4 => (4, string.Empty),
        PdfComplianceProfile.PdfA4E => (4, "E"),
        PdfComplianceProfile.PdfA4F => (4, "F"),
        _ => null
    };

    /// <summary>The archival profile with this part and conformance level, or null when there is none.</summary>
    internal static PdfComplianceProfile? FindPdfA(int part, string conformance) {
        for (PdfComplianceProfile profile = PdfComplianceProfile.PdfA2B; profile <= PdfComplianceProfile.PdfX6; profile++)
            if (profile.PdfATarget() is { } target && target.Part == part && target.Conformance == conformance) return profile;
        return null;
    }

    internal static bool IsPdfA(this PdfComplianceProfile profile) => profile.PdfATarget() != null;

    /// <summary>The archival identification a profile must declare. Invoices accept any PDF/A-3 conformance level.</summary>
    internal static (int Part, string? Conformance) PdfAIdentificationTarget(this PdfComplianceProfile profile) {
        if (profile.PdfATarget() is { } target) return (target.Part, target.Conformance);
        return (profile.IsElectronicInvoice() ? 3 : 0, null);
    }

    internal static bool IsPdfA1(this PdfComplianceProfile profile) =>
        profile is PdfComplianceProfile.PdfA1B or PdfComplianceProfile.PdfA1A;

    internal static bool IsPdfUa(this PdfComplianceProfile profile) =>
        profile is PdfComplianceProfile.PdfUa1 or PdfComplianceProfile.PdfUa2;

    internal static bool IsElectronicInvoice(this PdfComplianceProfile profile) =>
        profile is PdfComplianceProfile.FacturX or PdfComplianceProfile.Zugferd;

    internal static bool IsPdfX(this PdfComplianceProfile profile) => profile.PdfXVersion() != null;

    /// <summary>The GTS_PDFXVersion value of a print-production profile, or null for another profile.</summary>
    internal static string? PdfXVersion(this PdfComplianceProfile profile) => profile switch {
        PdfComplianceProfile.PdfX1A2003 => "PDF/X-1a:2003",
        PdfComplianceProfile.PdfX3 => "PDF/X-3:2003",
        PdfComplianceProfile.PdfX4 => "PDF/X-4",
        PdfComplianceProfile.PdfX6 => "PDF/X-6",
        _ => null
    };

    /// <summary>The GTS_PDFXConformance value, which only PDF/X-1a has.</summary>
    internal static string? PdfXConformance(this PdfComplianceProfile profile) =>
        profile == PdfComplianceProfile.PdfX1A2003 ? profile.PdfXVersion() : null;

    /// <summary>Whether the profile forbids soft masks, partial opacity, blend modes and transparency groups.</summary>
    internal static bool ForbidsTransparency(this PdfComplianceProfile profile) =>
        profile.IsPdfA1() || profile is PdfComplianceProfile.PdfX1A2003 or PdfComplianceProfile.PdfX3;

    /// <summary>The PDF version that files of the profile are written as, or null when none is requested.</summary>
    internal static PdfFileVersion? FileVersion(this PdfComplianceProfile profile) => profile switch {
        PdfComplianceProfile.None => null,
        PdfComplianceProfile.PdfA1B or PdfComplianceProfile.PdfA1A or
            PdfComplianceProfile.PdfX1A2003 or PdfComplianceProfile.PdfX3 => PdfFileVersion.Pdf14,
        PdfComplianceProfile.PdfX4 => PdfFileVersion.Pdf16,
        PdfComplianceProfile.PdfA4 or PdfComplianceProfile.PdfA4E or PdfComplianceProfile.PdfA4F or
            PdfComplianceProfile.PdfUa2 or PdfComplianceProfile.PdfX6 => PdfFileVersion.Pdf20,
        _ => PdfFileVersion.Pdf17
    };

    internal static bool RequiresUnicodeMapping(this PdfComplianceProfile profile) =>
        profile.IsPdfUa() || profile.PdfATarget() is { } target && (target.Part == 4 || target.Conformance is "A" or "U");

    internal static bool RequiresAccessibility(this PdfComplianceProfile profile) =>
        profile.IsPdfUa() || profile.PdfATarget() is { Conformance: "A" };

    internal static string DisplayName(this PdfComplianceProfile profile) => profile switch {
        PdfComplianceProfile.PdfUa1 => "PDF/UA-1",
        PdfComplianceProfile.PdfUa2 => "PDF/UA-2",
        PdfComplianceProfile.FacturX => "Factur-X",
        PdfComplianceProfile.Zugferd => "ZUGFeRD",
        _ => profile.PdfATarget() is { } target
            ? "PDF/A-" + target.Part.ToString(System.Globalization.CultureInfo.InvariantCulture) + target.Conformance.ToLowerInvariant()
            : profile.PdfXVersion() ?? "None"
    };
}

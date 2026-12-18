using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint.Legacy;

namespace OfficeIMO.PowerPoint;

/// <summary>Versioned capability contract for PowerPoint 97-2003 PPT/POT/PPS interoperability.</summary>
internal static class PowerPointCompatibilityCatalog {
    /// <summary>Gets the current machine-readable binary PowerPoint contract.</summary>
    public static OfficeCapabilityCatalog Current { get; } = new(
        "OfficeIMO.PowerPoint.LegacyPpt",
        schemaVersion: 1,
        PptCapabilityCatalog.Capabilities
            .Select(CreateSharedCapability)
            .Concat(new[] { CreateSourceCarrierCapability() }));

    private static OfficeCapability CreateSourceCarrierCapability() => new(
        "PowerPoint.Ppt.Preservation.SourceCarrier",
        "PowerPoint.Ppt",
        OfficeDocumentFamily.PowerPoint,
        "Preservation",
        "Hash-verified retention of the complete original source alongside a lossy conversion.",
        OfficeCapabilityRepresentability.Opaque,
        OfficeCapabilityCoverageState.PreservedOpaque,
        OfficeCapabilityCoverageState.NotApplicable,
        OfficeCapabilityCoverageState.PreservedOpaque,
        OfficeCapabilityCoverageState.EmbeddedSource,
        OfficeCapabilityCoverageState.EmbeddedSource,
        OfficeCompatibilityImpacts.Semantic
            | OfficeCompatibilityImpacts.Behavioral
            | OfficeCompatibilityImpacts.Editability
            | OfficeCompatibilityImpacts.Carrier
            | OfficeCompatibilityImpacts.Security,
        "Embedding is explicit because original presentations may contain macros, embedded objects, linked content, or hidden data. PreservationOnly enables it automatically; callers can recover the verified payload through TryGetCompatibilitySourcePayload.");

    private static OfficeCapability CreateSharedCapability(PptCapability capability) {
        OfficeCapabilityCoverageState import = MapState(capability.ImportToEditableModel);
        OfficeCapabilityCoverageState modernToLegacy = IsStaticVisualFallback(capability.Feature)
            && capability.PptxToBinary == PptCapabilityState.Converted
                ? OfficeCapabilityCoverageState.Rasterized
                : MapState(capability.PptxToBinary);
        OfficeCapabilityCoverageState legacyToModern = capability.Feature == PptFeature.Encryption
            ? OfficeCapabilityCoverageState.Dropped
            : capability.ImportToEditableModel switch {
                PptCapabilityState.Native => OfficeCapabilityCoverageState.Native,
                PptCapabilityState.Converted => OfficeCapabilityCoverageState.Approximated,
                PptCapabilityState.Preserved => OfficeCapabilityCoverageState.Dropped,
                PptCapabilityState.Blocked => OfficeCapabilityCoverageState.Blocked,
                PptCapabilityState.Planned => OfficeCapabilityCoverageState.NotImplemented,
                _ => throw new ArgumentOutOfRangeException(nameof(capability))
            };

        return new OfficeCapability(
            "PowerPoint.Ppt." + capability.Feature,
            "PowerPoint.Ppt",
            OfficeDocumentFamily.PowerPoint,
            capability.Category,
            capability.Description,
            MapRepresentability(capability.Representability),
            import,
            MapState(capability.NewBinaryWrite),
            MapState(capability.BinaryRoundTrip),
            modernToLegacy,
            legacyToModern,
            InferImpact(capability, modernToLegacy, legacyToModern),
            capability.Feature == PptFeature.Encryption
                ? capability.Note + " Cross-generation conversion reports that password protection is removed and blocks by default; callers must explicitly select a loss policy and re-encrypt the modern output when confidentiality must continue."
                : capability.Note);
    }

    private static OfficeCapabilityCoverageState MapState(PptCapabilityState state) => state switch {
        PptCapabilityState.Native => OfficeCapabilityCoverageState.Native,
        PptCapabilityState.Preserved => OfficeCapabilityCoverageState.PreservedOpaque,
        PptCapabilityState.Converted => OfficeCapabilityCoverageState.Approximated,
        PptCapabilityState.Blocked => OfficeCapabilityCoverageState.Blocked,
        PptCapabilityState.Planned => OfficeCapabilityCoverageState.NotImplemented,
        _ => throw new ArgumentOutOfRangeException(nameof(state))
    };

    private static OfficeCapabilityRepresentability MapRepresentability(PptRepresentability state) => state switch {
        PptRepresentability.Native => OfficeCapabilityRepresentability.Native,
        PptRepresentability.Approximation => OfficeCapabilityRepresentability.Approximation,
        PptRepresentability.Opaque => OfficeCapabilityRepresentability.Opaque,
        PptRepresentability.NotRepresentable => OfficeCapabilityRepresentability.NotRepresentable,
        _ => throw new ArgumentOutOfRangeException(nameof(state))
    };

    private static bool IsStaticVisualFallback(PptFeature feature) => feature == PptFeature.Charts
        || feature == PptFeature.SmartArt
        || feature == PptFeature.Tables;

    private static OfficeCompatibilityImpacts InferImpact(
        PptCapability capability,
        OfficeCapabilityCoverageState modernToLegacy,
        OfficeCapabilityCoverageState legacyToModern) {
        OfficeCompatibilityImpacts impact = OfficeCompatibilityImpacts.None;
        if (modernToLegacy == OfficeCapabilityCoverageState.Rasterized) {
            impact |= OfficeCompatibilityImpacts.Editability | OfficeCompatibilityImpacts.Behavioral;
        }
        if (legacyToModern == OfficeCapabilityCoverageState.Dropped) {
            impact |= OfficeCompatibilityImpacts.Carrier;
            if (capability.Category != "Security") impact |= OfficeCompatibilityImpacts.Semantic;
        }
        if (capability.Category == "Security") impact |= OfficeCompatibilityImpacts.Security;
        if (capability.Representability == PptRepresentability.Opaque) {
            impact |= OfficeCompatibilityImpacts.Carrier | OfficeCompatibilityImpacts.Editability;
        }
        return impact;
    }
}

namespace OfficeIMO.Legacy;

// Applies a caller's package security policy to the inert content a legacy import found, so a load that rejects macros,
// embedded objects or external links rejects them in pre-package formats too.
internal static class LegacyImportSecurity {
    internal static void Validate(LegacyImportReport? report, OfficePackageSecurityOptions? policy, string sourceDescription) {
        if (report == null || policy == null) return;
        LegacyInertContentKinds content = report.InertContent;
        if ((content & LegacyInertContentKinds.Macros) != 0 && policy.Macros == OfficePackageContentPolicy.Reject) {
            throw new OfficePackageSecurityException(OfficePackageSecurityRule.Macros, $"The {sourceDescription} contains macros.");
        }
        if ((content & LegacyInertContentKinds.EmbeddedObjects) != 0 && policy.EmbeddedPayloads == OfficePackageContentPolicy.Reject) {
            throw new OfficePackageSecurityException(OfficePackageSecurityRule.EmbeddedPayloads, $"The {sourceDescription} contains an embedded object.");
        }
        if ((content & LegacyInertContentKinds.ExternalLinks) != 0 && policy.ExternalRelationships == OfficePackageContentPolicy.Reject) {
            throw new OfficePackageSecurityException(OfficePackageSecurityRule.ExternalRelationships, $"The {sourceDescription} contains an external reference.");
        }
    }
}

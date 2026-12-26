namespace OfficeIMO.Provenance;

/// <summary>
/// Marks a verifier that reads nothing but the file itself. Files it refers to are not captured for it, so a reference that
/// may not be followed does not stop the assessment.
/// </summary>
internal interface IOfficeSelfContainedProvenanceVerifier : IOfficeProvenanceVerifier {
}

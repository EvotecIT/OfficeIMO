using System.Xml;

namespace OfficeIMO.Epub;

public sealed partial class EpubPublication {
    /// <summary>
    /// Checks the current publication using the selected save policy and inspects all retained XHTML/SVG
    /// identifiers, root and descendant language declarations, image alternatives and EPUB 3 metadata-link relationships.
    /// Schema conformance, comprehensive accessibility and reader presentation remain explicitly unchecked. No file is written and no external process is invoked.
    /// </summary>
    public EpubPreflightReport Preflight(EpubSaveOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var checks = new List<EpubPreflightCheck>();
        EpubPreflightReport? readerPreflight = null;
        var package = new List<EpubDiagnostic>();
        try {
            EpubSaveReport report = Write(options, cancellationToken).Report;
            readerPreflight = report.ReaderPreflight;
            foreach (var diagnostic in report.Diagnostics.Where(diagnostic =>
                !diagnostic.Code.StartsWith("send-to-kindle-", StringComparison.Ordinal) &&
                !diagnostic.Code.StartsWith("EPUB_KINDLE_", StringComparison.Ordinal))) Add(package, diagnostic.Code,
                OfficeDiagnosticSeverity.Warning, diagnostic.Message, PackagePath);
        } catch (Exception error) when (IsPreflightFailure(error)) {
            Add(package, "EPUB_PREFLIGHT_WRITE_FAILED", OfficeDiagnosticSeverity.Error, error.Message, PackagePath);
        }
        checks.Add(Result("native-save", package));
        if (options?.ReaderProfile == EpubReaderProfile.SendToKindle)
            checks.AddRange((readerPreflight ?? CheckSendToKindle(_entries, null, cancellationToken)).Checks);
        IReadOnlyDictionary<string, string> prefixes = EpubVocabulary.ReadPrefixes(
            (string?)Root.Attribute("prefix") ?? string.Empty, cancellationToken: cancellationToken);
        checks.Add(CheckAccessibilityDiscovery(prefixes, cancellationToken));
        if (PackageVersion == "3.0") checks.Add(CheckMetadataLinks(prefixes, cancellationToken));

        var contentFindings = new List<EpubDiagnostic>();
        var imageFindings = new List<EpubDiagnostic>();
        var languageFindings = new List<EpubDiagnostic>();
        foreach (var group in Manifest.Where(item => HasMediaType(item.MediaType, "application/xhtml+xml") || HasMediaType(item.MediaType, "image/svg+xml"))
            .GroupBy(item => item.Reference.ContainerPath ?? item.Href, StringComparer.Ordinal)) {
            cancellationToken.ThrowIfCancellationRequested();
            EpubManifestItem item = group.First();
            string path = group.Key;
            bool languageInspected = false;
            try {
                if (item.Reference.Kind != EpubReferenceKind.Container || _encryption.Any(entry => entry.Path == path && entry.RequiresDecryption))
                    throw new NotSupportedException("Content requires external access or decryption; this preflight cannot inspect it.");
                XDocument document = GetContentXml(item.Id);
                CheckDocumentLanguage(document.Root!, path, languageFindings);
                CheckDescendantLanguages(document.Root!, path, languageFindings, cancellationToken);
                languageInspected = true;
                HashSet<string> ids = EpubContentIdentifiers.Collect(document.Root!, path, true, cancellationToken);
                EpubContentIdentifiers.ValidateReferences(document.Root!, ids, path, cancellationToken);
                foreach (XElement img in document.Descendants(Html + "img")) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (img.Attribute("alt") == null) Add(imageFindings, "EPUB_PREFLIGHT_IMAGE_ALT_MISSING",
                        OfficeDiagnosticSeverity.Error, "Image " + ((string?)img.Attribute("id") ?? (string?)img.Attribute("src") ?? "(unnamed)") +
                        " needs an alt attribute. Supply a meaningful alternative, or an empty alternative for a decorative image.", path);
                }
            } catch (Exception error) when (IsPreflightFailure(error)) {
                if (!languageInspected) Add(languageFindings, "EPUB_PREFLIGHT_LANGUAGE_CHECK_INCOMPLETE",
                    OfficeDiagnosticSeverity.Error, "Document language could not be checked because content inspection failed.", path);
                Add(contentFindings, "EPUB_PREFLIGHT_CONTENT_INVALID", OfficeDiagnosticSeverity.Error, error.Message, path);
                Add(imageFindings, "EPUB_PREFLIGHT_IMAGE_CHECK_INCOMPLETE", OfficeDiagnosticSeverity.Error,
                    "Image alternatives could not be fully checked because content inspection failed.", path);
            }
        }
        checks.Add(Result("content-identifiers", contentFindings));
        checks.Add(Result("image-alternative-presence", imageFindings));
        checks.Add(Result("document-language", languageFindings));
        checks.Add(CheckMediaOverlays(cancellationToken));
        if (Manifest.Any(item => HasMediaType(item.MediaType, "application/smil+xml")))
            checks.Add(new EpubPreflightCheck("media-overlay-audio-decoding", EpubPreflightStatus.NotChecked, Array.Empty<EpubDiagnostic>()));
        foreach (string scope in new[] { "epub-schema-conformance", "accessibility-assessment", "reading-system-presentation" })
            checks.Add(new EpubPreflightCheck(scope, EpubPreflightStatus.NotChecked, Array.Empty<EpubDiagnostic>()));
        return new EpubPreflightReport(checks);
    }

    private static void CheckDocumentLanguage(XElement root, string path, List<EpubDiagnostic> findings) {
        string? language = (string?)root.Attribute("lang");
        string? xmlLanguage = (string?)root.Attribute(XNamespace.Xml + "lang");
        if (string.IsNullOrWhiteSpace(language) && string.IsNullOrWhiteSpace(xmlLanguage)) {
            Add(findings, "EPUB_PREFLIGHT_DOCUMENT_LANGUAGE_MISSING", OfficeDiagnosticSeverity.Error,
                "Declare the document's primary language on its root using lang or xml:lang. Package language metadata does not supply it.", path);
            return;
        }
        if ((language != null && !EpubLanguageTag.IsWellFormed(language)) ||
            (xmlLanguage != null && !EpubLanguageTag.IsWellFormed(xmlLanguage)))
            Add(findings, "EPUB_PREFLIGHT_DOCUMENT_LANGUAGE_INVALID", OfficeDiagnosticSeverity.Error,
                "Each root lang or xml:lang declaration must contain a well-formed BCP 47 tag.", path);
        if (language != null && xmlLanguage != null && !string.Equals(language, xmlLanguage, StringComparison.OrdinalIgnoreCase))
            Add(findings, "EPUB_PREFLIGHT_DOCUMENT_LANGUAGE_CONFLICT", OfficeDiagnosticSeverity.Error,
                "Root lang and xml:lang declarations must identify the same language.", path);
    }

    private static bool IsPreflightFailure(Exception error) => error is InvalidDataException or OfficeLimitExceededException || error is NotSupportedException ||
        error is InvalidOperationException || error is XmlException || error is ArgumentException;

    private static EpubPreflightCheck Result(string code, List<EpubDiagnostic> findings) => new EpubPreflightCheck(code,
        findings.Any(item => item.Severity == OfficeDiagnosticSeverity.Error) ? EpubPreflightStatus.Failed : EpubPreflightStatus.Passed, findings);

    private static void Add(List<EpubDiagnostic> findings, string code, OfficeDiagnosticSeverity severity, string message, string? path) {
        const int maximum = 10_000;
        if (findings.Count >= maximum) return;
        if (findings.Count == maximum - 1) findings.Add(new EpubDiagnostic { Code = "EPUB_PREFLIGHT_FINDING_LIMIT",
            Severity = OfficeDiagnosticSeverity.Error, Message = "Preflight reached its 10,000-finding bound. Repair findings and rerun to inspect the remainder." });
        else findings.Add(new EpubDiagnostic { Code = code, Severity = severity, Message = message, Path = path });
    }
}

using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Css;

namespace OfficeIMO.Epub;

public sealed partial class EpubPublication {
    private const string KindleTransferHelp = "https://digprjsurvey.amazon.com/csad/help/node/TCUBEdEkbIhK07ysFu";
    private const string KindlePersonalDocumentsHelp = "https://digprjsurvey.amazon.com/csad/help/node/TWXpUGw76dtEg2VD9P";
    private const string KindleQualityGuide = "https://kdp.amazon.com/en_US/help/topic/G200952510";
    private const string KindleTextGuide = "https://kdp.amazon.com/en_US/help/topic/GH4DRT75GWWAGBTU";
    private const string KindleEnhancedTypesettingGuide = "https://kdp.amazon.com/en_US/help/topic/GB5GDY7WAJDN9GFK";
    private const long KindleWebLimit = 200_000_000;

    private static readonly HashSet<string> KindleLanguages = new(StringComparer.OrdinalIgnoreCase) {
        "af", "ar", "eu", "nb", "br", "ca", "kw", "co", "da", "nl", "stq", "en", "fi", "fr", "fy", "gl",
        "de", "is", "ga", "it", "lb", "gv", "frr", "no", "nn", "pt", "rm", "ru", "sco", "gd", "es",
        "sw", "sv", "cy", "ml", "ta", "hi", "gu", "mr"
    };

    private EpubPreflightReport CheckSendToKindle(IReadOnlyDictionary<string, byte[]> entries, long? compressedBytes,
        CancellationToken token) {
        var languages = new List<EpubDiagnostic>();
        var size = new List<EpubDiagnostic>();
        var security = new List<EpubDiagnostic>();
        var links = new List<EpubDiagnostic>();
        var fonts = new List<EpubDiagnostic>();
        var styles = new List<EpubDiagnostic>();
        var images = new List<EpubDiagnostic>();

        string[] declared = RequireSection("metadata").Elements(Dc + "language").Select(item => item.Value.Trim()).ToArray();
        if (declared.Length == 0) KindleFinding(languages, "LANGUAGE_MISSING", "Declare the publication language in dc:language.", PackagePath);
        foreach (string language in declared)
            if (!IsKindleLanguage(language))
                KindleFinding(languages, "LANGUAGE_UNLISTED", $"Language '{language}' could not be matched to the published Send to Kindle language list.", PackagePath);
        if (compressedBytes > KindleWebLimit)
            KindleFinding(size, "SIZE", "The compressed EPUB exceeds the documented 200 MB web upload limit.", PackagePath);
        foreach (EpubEncryptionInfo protectedResource in _encryption.Where(resource => resource.RequiresDecryption))
            KindleFinding(security, "ENCRYPTED", "Amazon asks that document security be removed before personal-document transfer.", protectedResource.Path);

        EpubManifestItem[] manifest = Manifest.ToArray();
        var documents = new List<string>();
        var anchors = new Dictionary<string, HashSet<string>>(StringComparer.Ordinal);
        var protectedPaths = new HashSet<string>(_encryption.Select(resource => resource.Path), StringComparer.Ordinal);
        bool additionalRenditions = _rootfilePaths.Length != 1;
        bool fontsIncomplete = additionalRenditions, imagesIncomplete = additionalRenditions;
        bool cssIncomplete = additionalRenditions, linksIncomplete = additionalRenditions;
        foreach (var group in manifest.GroupBy(item => item.Reference.ContainerPath ?? item.Href, StringComparer.Ordinal)) {
            token.ThrowIfCancellationRequested();
            string path = group.Key;
            bool readable = group.First().Reference.Kind == EpubReferenceKind.Container &&
                !protectedPaths.Contains(path) && entries.ContainsKey(path);
            EpubManifestItem? document = group.FirstOrDefault(item =>
                HasMediaType(item.MediaType, "application/xhtml+xml") || HasMediaType(item.MediaType, "image/svg+xml") ||
                HasMediaType(item.MediaType, "application/x-dtbncx+xml"));
            if (document != null) {
                if (!readable) linksIncomplete = true;
                else {
                    try {
                        XDocument xml = ParseXml(entries[path], _maximumEntryBytes);
                        anchors.Add(path, EpubContentIdentifiers.Collect(xml.Root!, path, false, token));
                        documents.Add(path);
                        foreach (XElement style in xml.Descendants(Html + "style"))
                            InspectKindleCss(style.Value, inline: false, path, styles, token);
                        foreach (XAttribute style in xml.Descendants().Attributes("style"))
                            InspectKindleCss(style.Value, inline: true, path, styles, token);
                    } catch (Exception error) when (IsPreflightFailure(error)) {
                        KindleFinding(links, "LINKS_INCOMPLETE", error.Message, path);
                        cssIncomplete = true;
                    }
                }
                cssIncomplete |= !readable && HasMediaType(document.MediaType, "application/xhtml+xml");
            }
            if (group.Any(item => IsKindleFont(item.MediaType))) {
                if (!readable) fontsIncomplete = true;
                else if (!HasKindleFontHeader(entries[path]))
                    KindleFinding(fonts, "FONT_FORMAT", "Kindle publishing guidance recommends a nonempty OpenType or TrueType font.", path);
            }
            if (group.Any(item => HasMediaType(item.MediaType, "text/css"))) {
                if (!readable) cssIncomplete = true;
                else if (!HtmlResourcePipeline.TryDecodeStylesheet(entries[path], "text/css", out string css))
                    KindleFinding(styles, "CSS_UNREADABLE", "The package stylesheet could not be decoded.", path);
                else InspectKindleCss(css, inline: false, path, styles, token);
            }
            if (group.Any(item => IsImageMediaType(item.MediaType) && !HasMediaType(item.MediaType, "image/svg+xml"))) {
                if (!readable) imagesIncomplete = true;
                else if (!OfficeImageReader.TryIdentifyByContent(entries[path], path, out OfficeImageInfo info) ||
                    info.Width < 1 || info.Height < 1)
                    KindleFinding(images, "IMAGE_DIMENSIONS_UNKNOWN", "The raster image dimensions could not be read.", path);
                else if (info.Width == 1 || info.Height == 1)
                    KindleFinding(images, "IMAGE_ONE_PIXEL", "Kindle publishing guidance flags raster images that are one pixel wide or high.", path);
            }
        }

        foreach (string path in documents) {
            token.ThrowIfCancellationRequested();
            XDocument xml = ParseXml(entries[path], _maximumEntryBytes);
            foreach (EpubReference reference in ContentResourceReferences(xml, path, token)) {
                if (reference.Kind == EpubReferenceKind.External) continue;
                try { ValidateTarget(reference, path, entries, anchors); }
                catch (Exception error) when (error is InvalidDataException or OfficeLimitExceededException) { KindleFinding(links, "BROKEN_LINK", error.Message, path); }
                if (!string.IsNullOrEmpty(reference.Fragment) && reference.ContainerPath is { } target &&
                    entries.ContainsKey(target) && !anchors.ContainsKey(target)) linksIncomplete = true;
            }
        }

        return new EpubPreflightReport(new[] {
            KindleResult("language", languages, KindlePersonalDocumentsHelp),
            KindleResult("web-size", size, KindleTransferHelp, !compressedBytes.HasValue),
            KindleResult("document-security", security, KindlePersonalDocumentsHelp),
            KindleResult("local-links", links, KindleQualityGuide, linksIncomplete, advisory: true),
            KindleResult("font-container", fonts, KindleTextGuide, fontsIncomplete, advisory: true),
            KindleResult("css-patterns", styles, KindleEnhancedTypesettingGuide, cssIncomplete, advisory: true),
            KindleResult("image-dimensions", images, KindleEnhancedTypesettingGuide, imagesIncomplete, advisory: true),
            KindleResult("table-complexity", new List<EpubDiagnostic>(), KindlePersonalDocumentsHelp, incomplete: true),
            KindleResult("image-maximum", new List<EpubDiagnostic>(), null, incomplete: true),
            KindleResult("remote-links-and-resources", new List<EpubDiagnostic>(), null, incomplete: true),
            KindleResult("service-conversion-and-device-rendering", new List<EpubDiagnostic>(), null, incomplete: true)
        });
    }

    internal static IEnumerable<OfficeDiagnostic> ReaderPreflightDiagnostics(IEnumerable<EpubPreflightCheck> checks) {
        foreach (EpubPreflightCheck check in checks) {
            yield return new OfficeDiagnostic(check.Code, check.Status == EpubPreflightStatus.Failed
                ? OfficeDiagnosticSeverity.Warning : OfficeDiagnosticSeverity.Information, check.Status +
                (check.IsAdvisory ? " (publishing advisory)" : string.Empty) +
                (check.SourceUrl == null ? string.Empty : " " + check.SourceUrl), format: "OfficeIMO.Epub");
            foreach (EpubDiagnostic finding in check.Diagnostics)
                yield return new OfficeDiagnostic(finding.Code, OfficeDiagnosticSeverity.Warning,
                    finding.Message, finding.Path, "OfficeIMO.Epub");
        }
    }

    private static bool IsKindleLanguage(string language) {
        if (!EpubLanguageTag.IsWellFormed(language)) return false;
        string[] parts = language.ToLowerInvariant().Split('-');
        if (parts[0] == "zh") {
            string[] subtags = parts.Skip(1).TakeWhile(part => part.Length > 1).ToArray();
            if (subtags.Contains("hant")) return false;
            return subtags.Contains("hans") || subtags.Contains("cn") || subtags.Contains("sg");
        }
        if (parts[0] == "gsw") return parts.Skip(1).TakeWhile(part => part.Length > 1).Contains("fr");
        if (parts[0] == "oc") return parts.Skip(1).TakeWhile(part => part.Length > 1).Contains("provenc");
        return KindleLanguages.Contains(parts[0]);
    }

    private static bool IsKindleFont(string mediaType) => mediaType.StartsWith("font/", StringComparison.OrdinalIgnoreCase) ||
        mediaType.ToLowerInvariant() is "application/vnd.ms-opentype" or "application/font-sfnt" or "application/font-woff" or
            "application/x-font-ttf" or "application/x-font-opentype" or "application/x-font-type1";

    private static bool HasKindleFontHeader(byte[] font) => font.Length >= 12 &&
        (font[0] == 0 && font[1] == 1 && font[2] == 0 && font[3] == 0 ||
         font[0] == 'O' && font[1] == 'T' && font[2] == 'T' && font[3] == 'O' ||
         font[0] == 't' && font[1] == 'r' && font[2] == 'u' && font[3] == 'e');

    private static void InspectKindleCss(string css, bool inline, string path, List<EpubDiagnostic> findings, CancellationToken token) {
        try {
            HtmlCssSyntaxDocument syntax = inline ? HtmlCssSyntaxParser.ParseStyleBlock(css, cancellationToken: token)
                : HtmlCssSyntaxParser.ParseStyleSheet(css, cancellationToken: token);
            if (syntax.Diagnostics.Count != 0)
                KindleFinding(findings, "CSS_SYNTAX", "CSS syntax recovery was needed while checking Kindle conversion patterns.", path);
            CheckDeclarations(syntax.Contents);
        } catch (HtmlLimitExceededException error) when (error.Owner == OfficeLimitOwners.CssSyntax) { KindleFinding(findings, "CSS_LIMIT", error.Message, path); }

        void CheckDeclarations(IReadOnlyList<HtmlCssSyntaxNode> nodes) {
            foreach (HtmlCssSyntaxNode node in nodes) {
                token.ThrowIfCancellationRequested();
                if (node is HtmlCssRule rule) CheckDeclarations(rule.Contents);
                if (node is not HtmlCssDeclaration declaration) continue;
                string name = declaration.Name.ToLowerInvariant();
                if ((name is "width" or "height") && declaration.Values.OfType<HtmlCssTokenValue>().Any(value =>
                    value.Token.Kind == HtmlCssTokenKind.Identifier && string.Equals(value.Token.Value, "inherit", StringComparison.OrdinalIgnoreCase)))
                    KindleFinding(findings, "CSS_INHERITED_DIMENSION", "Kindle Enhanced Typesetting guidance flags width or height set to inherit.", path);
                if ((name is "background" or "background-image") && declaration.Values.OfType<HtmlCssFunctionValue>().Any(value =>
                    string.Equals(value.Name, "linear-gradient", StringComparison.OrdinalIgnoreCase)))
                    KindleFinding(findings, "CSS_LINEAR_GRADIENT", "Kindle Enhanced Typesetting guidance flags linear-gradient backgrounds.", path);
            }
        }
    }

    private static void KindleFinding(List<EpubDiagnostic> findings, string code, string message, string path) =>
        Add(findings, "EPUB_KINDLE_" + code, OfficeDiagnosticSeverity.Error, message, path);

    private static EpubPreflightCheck KindleResult(string code, List<EpubDiagnostic> findings, string? source,
        bool incomplete = false, bool advisory = false) => new("send-to-kindle-" + code,
        findings.Count > 0 ? EpubPreflightStatus.Failed : incomplete ? EpubPreflightStatus.NotChecked : EpubPreflightStatus.Passed,
        findings, source, advisory);
}

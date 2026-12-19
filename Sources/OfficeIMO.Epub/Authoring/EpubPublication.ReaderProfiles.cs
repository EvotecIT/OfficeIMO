using OfficeIMO.Drawing;

namespace OfficeIMO.Epub;

public sealed partial class EpubPublication {
    private const string EInkStylesheet =
        "body { line-height: 1.4; overflow-wrap: break-word; } " +
        "img, svg { max-width: 100%; max-height: 100vh; height: auto; } " +
        "pre { white-space: pre-wrap; }";

    private void ApplyReaderProfile(Dictionary<string, byte[]> entries, EpubReaderProfile profile,
        bool grayscale, long maximumExpandedBytes, List<OfficeDiagnostic> diagnostics, CancellationToken token) {
        if (profile is EpubReaderProfile.Standard or EpubReaderProfile.SendToKindle) return;
        if (_rootfilePaths.Length != 1)
            throw new NotSupportedException("Reader output profiles that rewrite content require a single EPUB rendition.");

        bool kobo = profile == EpubReaderProfile.Kobo;
        int maxWidth = profile == EpubReaderProfile.EInkCompact ? 1080 : 1440;
        int maxHeight = profile == EpubReaderProfile.EInkCompact ? 1440 : 1920;
        EpubManifestItem[] manifest = Manifest.ToArray();
        var fixedPaths = GetReaderProfileFixedPaths(manifest, entries, token);
        if (kobo && fixedPaths.Count != 0)
            throw new NotSupportedException("The Kobo reader profile requires a reflowable EPUB.");

        ReaderProfileInfo(diagnostics, "EPUB_READER_PROFILE_APPLIED", kobo ? "Kobo reading locations." :
            FormattableString.Invariant($"{profile}: {maxWidth} × {maxHeight} raster image box, grayscale {grayscale}, reflowable stylesheet."));
        long replacements = 0;
        long maximumReplacements = Math.Min(maximumExpandedBytes, _maximumRetainedBytes);
        foreach (var group in manifest.GroupBy(item => item.Reference.ContainerPath ?? item.Href, StringComparer.Ordinal)) {
            token.ThrowIfCancellationRequested();
            EpubManifestItem? item = group.FirstOrDefault(candidate => HasMediaType(candidate.MediaType, "application/xhtml+xml") &&
                    !HasToken(candidate.Properties, "nav")) ??
                (kobo ? null : group.FirstOrDefault(candidate => IsImageMediaType(candidate.MediaType)));
            if (item == null) continue;
            string path = group.Key;
            if (item.Reference.Kind != EpubReferenceKind.Container || !entries.TryGetValue(path, out byte[]? original)) {
                ReaderProfileInfo(diagnostics, "EPUB_READER_RESOURCE_SKIPPED", "Resource is unavailable in the package.", path, warning: true);
                continue;
            }
            byte[]? replacement;
            if (HasMediaType(item.MediaType, "application/xhtml+xml")) {
                if (fixedPaths.Contains(path)) {
                    ReaderProfileInfo(diagnostics, "EPUB_READER_STYLESHEET_SKIPPED", "Retained the fixed-layout canvas stylesheet.", path);
                    continue;
                }
                XDocument content = ParseXml(original, _maximumEntryBytes);
                bool changed = kobo ? ApplyKoboLocations(content, path, token) : AddEInkStylesheet(content);
                if (!changed) continue;
                replacement = SerializeXml(content, _maximumEntryBytes);
                ReaderProfileInfo(diagnostics, kobo ? "EPUB_READER_KOBO_MARKUP_ADDED" : "EPUB_READER_STYLESHEET_ADDED",
                    kobo ? "Added Kobo reading-location markup." : "Added the e-ink reflowable stylesheet.", path);
            } else {
                replacement = OptimizeReaderImage(original, item, path, maxWidth, maxHeight, grayscale, diagnostics, token);
                if (replacement == null) continue;
            }
            // The final expanded check includes untouched entries. Count only irrevocable
            // replacements here so a later image reduction can offset earlier markup growth.
            if (replacement.LongLength > maximumReplacements - replacements)
                throw new OfficeLimitExceededException(OfficeLimitOwners.Epub, "MaxExpandedBytes", maximumReplacements, message: "Reader output profile exceeds the expanded package limit.");
            replacements += replacement.LongLength;
            entries[path] = replacement;
        }
    }

    private HashSet<string> GetReaderProfileFixedPaths(EpubManifestItem[] manifest,
        IReadOnlyDictionary<string, byte[]> entries, CancellationToken token) {
        var prefixes = EpubVocabulary.ReadPrefixes((string?)Root.Attribute("prefix") ?? string.Empty, cancellationToken: token);
        bool packageFixed = RequireSection("metadata").Elements(Opf + "meta").Any(meta =>
            EpubVocabulary.Expand(prefixes, (string?)meta.Attribute("property") ?? string.Empty) == RenditionVocabulary + "layout" &&
            meta.Value.Trim() == "pre-paginated");
        bool legacyFixed = HasLegacyFixedLayout(entries);
        var byId = manifest.ToDictionary(item => item.Id, StringComparer.Ordinal);
        var paths = new HashSet<string>(StringComparer.Ordinal);
        foreach (XElement entry in RequireSection("spine").Elements(Opf + "itemref")) {
            token.ThrowIfCancellationRequested();
            var properties = Tokens((string?)entry.Attribute("properties"))
                .Select(property => EpubVocabulary.Expand(prefixes, property)).ToArray();
            if (!(legacyFixed || properties.Contains(RenditionVocabulary + "layout-pre-paginated") ||
                packageFixed && !properties.Contains(RenditionVocabulary + "layout-reflowable"))) continue;
            var seen = new HashSet<string>(StringComparer.Ordinal);
            string? id = (string?)entry.Attribute("idref");
            while (id != null && seen.Add(id) && byId.TryGetValue(id, out EpubManifestItem? item)) {
                if (item.Reference.ContainerPath is { } path) paths.Add(path);
                id = item.FallbackId;
            }
        }
        return paths;
    }

    private bool HasLegacyFixedLayout(IReadOnlyDictionary<string, byte[]> entries) {
        foreach (string path in new[] { "META-INF/com.kobobooks.display-options.xml", "META-INF/com.apple.ibooks.display-options.xml" }) {
            if (entries.TryGetValue(path, out byte[]? xml) && ParseXml(xml, Math.Min(_maximumEntryBytes, _maximumMetadataBytes), RetainedLimitName(long.MaxValue, metadata: true))
                .Descendants().Any(option => option.Name.LocalName == "option" &&
                    (string?)option.Attribute("name") == "fixed-layout" &&
                    string.Equals(option.Value.Trim(), "true", StringComparison.OrdinalIgnoreCase))) return true;
        }
        return false;
    }

    private static bool AddEInkStylesheet(XDocument content) {
        XElement head = content.Root?.Element(Html + "head") ?? throw new InvalidDataException("EPUB XHTML has no head.");
        if (head.Elements(Html + "style").Any(style => style.Value == EInkStylesheet)) return false;
        head.Add(new XElement(Html + "style", new XAttribute("type", "text/css"), EInkStylesheet));
        return true;
    }

    private byte[]? OptimizeReaderImage(byte[] original, EpubManifestItem item, string path, int maxWidth,
        int maxHeight, bool grayscale, List<OfficeDiagnostic> diagnostics, CancellationToken token) {
        if (!OfficeImageReader.TryIdentifyByContent(original, path, out OfficeImageInfo info) ||
            info.Format is not (OfficeImageFormat.Jpeg or OfficeImageFormat.Png or OfficeImageFormat.Webp) ||
            !HasMediaType(item.MediaType, info.ContentType) || info.Width < 1 || info.Height < 1) {
            ReaderProfileInfo(diagnostics, "EPUB_READER_IMAGE_SKIPPED", "Image cannot be optimized as a supported raster format.", path, warning: true);
            return null;
        }
        int displayWidth = info.Width, displayHeight = info.Height;
        if (info.Format == OfficeImageFormat.Jpeg &&
            OfficeImageOrientationNormalizer.TryRead(original, token, out OfficeImageOrientation orientation) &&
            orientation is OfficeImageOrientation.Transpose or OfficeImageOrientation.Transverse or
                OfficeImageOrientation.Rotate90Clockwise or OfficeImageOrientation.Rotate90CounterClockwise) {
            (displayWidth, displayHeight) = (displayHeight, displayWidth);
        }
        if (!grayscale && displayWidth <= maxWidth && displayHeight <= maxHeight) return null;
        var decode = new OfficeRasterDecodeOptions {
            FrameLossPolicy = OfficeRasterFrameLossPolicy.RejectMultipleFrames,
            CancellationToken = token
        };
        if (!OfficeRasterImageDecoder.TryDecode(original, decode, out OfficeRasterImage? image, out OfficeRasterDecodeInfo decoded) || image == null) {
            ReaderProfileInfo(diagnostics, "EPUB_READER_IMAGE_SKIPPED", decoded.Diagnostic ?? "Image could not be decoded.", path, warning: true);
            return null;
        }
        double scale = Math.Min(1, Math.Min((double)maxWidth / image.Width, (double)maxHeight / image.Height));
        int width = Math.Max(1, (int)Math.Floor(image.Width * scale));
        int height = Math.Max(1, (int)Math.Floor(image.Height * scale));
        bool resized = width != image.Width || height != image.Height;
        if (resized)
            image = OfficeRasterResampler.Resize(image, width, height, OfficeRasterResamplingMode.Area,
                OfficeRasterResamplingColorSpace.EncodedSrgb, token);
        bool convertedToGrayscale = false;
        if (grayscale) {
            for (int y = 0; y < image.Height; y++) {
                token.ThrowIfCancellationRequested();
                for (int x = 0; x < image.Width; x++) {
                    OfficeColor color = image.GetPixel(x, y);
                    if (color.R == color.G && color.G == color.B) continue;
                    convertedToGrayscale = true;
                    byte luminance = (byte)((2126 * color.R + 7152 * color.G + 722 * color.B + 5000) / 10000);
                    image.SetPixel(x, y, OfficeColor.FromRgba(luminance, luminance, luminance, color.A));
                }
            }
        }
        if (!resized && !convertedToGrayscale) return null;

        OfficeImageExportFormat format = info.Format switch {
            OfficeImageFormat.Jpeg => OfficeImageExportFormat.Jpeg,
            OfficeImageFormat.Webp => OfficeImageExportFormat.Webp,
            _ => OfficeImageExportFormat.Png
        };
        byte[] result = OfficeRasterImageEncoder.Encode(image, format, null, _maximumEntryBytes, token);
        ReaderProfileInfo(diagnostics, "EPUB_READER_IMAGE_OPTIMIZED",
            FormattableString.Invariant($"Raster image {displayWidth} × {displayHeight} → {width} × {height}, grayscale {grayscale}."), path);
        return result;
    }

    private static void ReaderProfileInfo(List<OfficeDiagnostic> diagnostics, string code, string message,
        string? path = null, bool warning = false) => diagnostics.Add(new OfficeDiagnostic(code,
        warning ? OfficeDiagnosticSeverity.Warning : OfficeDiagnosticSeverity.Information, message, path, "OfficeIMO.Epub"));
}

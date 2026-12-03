using System.Globalization;

namespace OfficeIMO.Epub;

public sealed partial class EpubPublication {
    private const string RenditionVocabulary = "http://www.idpf.org/vocab/rendition/#";
    private const string FixedLayoutStyleId = "officeimo-fixed-layout-canvas";

    /// <summary>
    /// Atomically configures one EPUB 3 XHTML or SVG spine document's page canvas and
    /// fixed-layout presentation overrides. DOM order, identifiers and semantic relationships remain
    /// unchanged. Existing content CSS may override the canvas rules; verify rendered output in target
    /// readers. SVG replaces width, height and viewBox with a zero-origin viewport without changing
    /// artwork coordinates; Regions must be empty. This does not paginate reflowable content or certify accessible reading order.
    /// </summary>
    public void SetFixedLayoutPage(string manifestId, EpubFixedLayoutPage page, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(page);
        cancellationToken.ThrowIfCancellationRequested();
        if (PackageVersion != "3.0") throw new NotSupportedException("Fixed-layout page authoring requires EPUB 3.");
        if (page.Width < 1 || page.Height < 1) throw new ArgumentOutOfRangeException(nameof(page), "Canvas dimensions must be positive CSS pixels.");
        string orientation = page.Orientation switch {
            EpubPageOrientation.Auto => "auto", EpubPageOrientation.Landscape => "landscape",
            EpubPageOrientation.Portrait => "portrait", _ => throw new ArgumentOutOfRangeException(nameof(page))
        };
        string spread = page.Spread switch {
            EpubPageSpread.Auto => "auto", EpubPageSpread.None => "none", EpubPageSpread.Landscape => "landscape",
            EpubPageSpread.Both => "both", _ => throw new ArgumentOutOfRangeException(nameof(page))
        };
        string? side = page.Side switch {
            EpubPageSide.Auto => null, EpubPageSide.Left => "page-spread-left", EpubPageSide.Right => "page-spread-right",
            EpubPageSide.Center => "rendition:page-spread-center", _ => throw new ArgumentOutOfRangeException(nameof(page))
        };
        Dictionary<string, string> prefixes = EpubVocabulary.ReadPrefixes((string?)Root.Attribute("prefix") ?? string.Empty,
            cancellationToken: cancellationToken);
        if (EpubVocabulary.Expand(prefixes, "rendition:layout") != RenditionVocabulary + "layout")
            throw new InvalidDataException("The rendition prefix is mapped to a different vocabulary.");
        if (SpinePositions(manifestId).Count != 1) throw new InvalidDataException("Fixed-layout page authoring requires exactly one spine position for the resource.");
        EpubManifestItem resource = RequireManifestItem(manifestId);
        XDocument document;
        if (HasMediaType(resource.MediaType, "image/svg+xml")) {
            if (page.Regions == null || page.Regions.Count != 0)
                throw new NotSupportedException("Positioned XHTML regions do not apply to SVG pages.");
            document = GetContentXml(manifestId);
            ValidateContent(document, resource.MediaType);
            // The requested canvas defines the SVG coordinate viewport. Artwork coordinates,
            // transforms, preserveAspectRatio and semantic relationships are not rewritten.
            document.Root!.SetAttributeValue("viewBox", "0 0 " + page.Width.ToString(CultureInfo.InvariantCulture) + " " + page.Height.ToString(CultureInfo.InvariantCulture));
            document.Root.SetAttributeValue("width", page.Width.ToString(CultureInfo.InvariantCulture));
            document.Root.SetAttributeValue("height", page.Height.ToString(CultureInfo.InvariantCulture));
        } else {
            document = EditableXhtml(manifestId);
            ConfigureXhtmlCanvas(document, page, cancellationToken);
        }
        // Caller-supplied regions are read above, so the position is looked up again before it's edited.
        IReadOnlyList<XElement> positions = SpinePositions(manifestId);
        if (positions.Count != 1) throw new InvalidDataException("Fixed-layout page authoring requires exactly one spine position for the resource.");
        var properties = new List<string>();
        XElement position = positions[0];
        foreach (string token in Tokens((string?)position.Attribute("properties"))) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!IsFixedLayoutOverride(token, prefixes)) properties.Add(token);
        }
        properties.Add("rendition:layout-pre-paginated");
        properties.Add("rendition:orientation-" + orientation);
        properties.Add("rendition:spread-" + spread);
        if (side != null) properties.Add(side);
        CommitContentEdits(new Dictionary<string, XDocument>(StringComparer.Ordinal) { [manifestId] = document }, cancellationToken,
            validatePublication: true, packageEdit: _ => position.SetAttributeValue("properties", string.Join(" ", properties)));
    }

    private void ConfigureXhtmlCanvas(XDocument document, EpubFixedLayoutPage page, CancellationToken cancellationToken) {
        XElement head = document.Root!.Element(Html + "head") ?? throw new InvalidDataException("Content has no XHTML head.");
        if (document.Root.Element(Html + "body") == null) throw new InvalidDataException("Content has no XHTML body.");
        SetXhtmlViewport(head, page.Width, page.Height);
        string width = page.Width.ToString(CultureInfo.InvariantCulture), height = page.Height.ToString(CultureInfo.InvariantCulture);
        XElement[] matchingIds = document.Root.DescendantsAndSelf().Where(element => (string?)element.Attribute("id") == FixedLayoutStyleId ||
            (string?)element.Attribute(XNamespace.Xml + "id") == FixedLayoutStyleId).ToArray();
        if (matchingIds.Length > 1 || matchingIds.Length == 1 && (matchingIds[0].Name != Html + "style" ||
            matchingIds[0].Parent != head || (string?)matchingIds[0].Attribute("data-officeimo-canvas") != "1"))
            throw new InvalidDataException("The fixed-layout canvas style identifier is already used by other content.");
        XElement style = matchingIds.SingleOrDefault() ?? new XElement(Html + "style", new XAttribute("id", FixedLayoutStyleId), new XAttribute("data-officeimo-canvas", "1"));
        style.Value = "html, body { width: " + width + "px; height: " + height + "px; margin: 0; padding: 0; } body { position: relative; }" +
            FixedLayoutRegionCss(document, page, cancellationToken);
        if (style.Parent != null) style.Remove();
        head.Add(style);
    }

    /// <summary>Sets the canonical pixel viewport on a fixed-layout XHTML head.</summary>
    internal static void SetXhtmlViewport(XElement head, int width, int height) {
        XElement[] viewports = head.Elements(Html + "meta").Where(meta => string.Equals((string?)meta.Attribute("name"), "viewport", StringComparison.OrdinalIgnoreCase)).ToArray();
        if (viewports.Length > 1) throw new InvalidDataException("Content has multiple viewport declarations.");
        XElement viewport = viewports.SingleOrDefault() ?? new XElement(Html + "meta", new XAttribute("name", "viewport"));
        viewport.SetAttributeValue("content", "width=" + width.ToString(CultureInfo.InvariantCulture) + ", height=" + height.ToString(CultureInfo.InvariantCulture));
        if (viewport.Parent == null) head.Add(viewport);
    }

    private static bool IsFixedLayoutOverride(string token, IReadOnlyDictionary<string, string> prefixes) {
        if (token == "page-spread-left" || token == "page-spread-right") return true;
        string expanded = EpubVocabulary.Expand(prefixes, token);
        if (!expanded.StartsWith(RenditionVocabulary, StringComparison.Ordinal)) return false;
        return expanded.Substring(RenditionVocabulary.Length) is
            "layout-pre-paginated" or "layout-reflowable" or "orientation-auto" or "orientation-landscape" or "orientation-portrait" or
            "spread-auto" or "spread-none" or "spread-landscape" or "spread-portrait" or "spread-both" or
            "page-spread-left" or "page-spread-right" or "page-spread-center";
    }
}

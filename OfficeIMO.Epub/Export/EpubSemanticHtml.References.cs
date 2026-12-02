using AngleSharp.Dom;
using OfficeIMO.Html;
using System.Net;

namespace OfficeIMO.Epub;

internal sealed partial class EpubSemanticHtml {
    internal static bool IsRaster(string? mediaType) =>
        mediaType?.ToLowerInvariant() is "image/png" or "image/jpeg" or "image/gif" or "image/webp";

    private void RewriteLink(Chapter chapter, IElement link) {
        string href = link.GetAttribute("href")!;
        EpubReference reference = EpubReference.Resolve(chapter.Source.Path, chapter.Source.BaseHref, href);
        string? value = reference.Kind switch {
            EpubReferenceKind.Container when reference.ContainerPath != null && reference.Query == null =>
                AnchorHref(reference.ContainerPath, reference.Fragment, chapter),
            EpubReferenceKind.External => ExternalHref(reference.ExternalUri),
            _ => null
        };
        if (value != null) {
            link.SetAttribute("href", value);
            return;
        }
        link.RemoveAttribute("href");
        Report("EPUB_EXPORT_LINK_OMITTED", "An unsafe link or a link outside the exported reading order was omitted.", chapter.Source.Path);
    }

    private string? AnchorHref(string path, string? fragment, Chapter? current = null) {
        Chapter? target = path == current?.Source.Path ? current
            : _firstChapter.TryGetValue(path, out Chapter? first) ? first : null;
        if (target == null) return null;
        if (string.IsNullOrEmpty(fragment)) return "#" + target.Start;
        return target.Anchors.TryGetValue(fragment!, out string? id) ? "#" + id : null;
    }

    private static string? ExternalHref(string? value) =>
        Uri.TryCreate(value, UriKind.Absolute, out Uri? uri) && uri.Scheme is "http" or "https" or "mailto"
            ? uri.AbsoluteUri : null;

    private void AppendNavigation(StringBuilder output, IReadOnlyList<EpubNavigationItem> items, string label,
        CancellationToken token) {
        if (items.Count == 0) return;
        output.Append("<nav");
        AppendAttribute(output, "aria-label", label);
        output.Append('>');
        AppendItems(items);
        output.Append("</nav>");

        void AppendItems(IReadOnlyList<EpubNavigationItem> entries) {
            output.Append("<ol>");
            foreach (EpubNavigationItem entry in entries) {
                token.ThrowIfCancellationRequested();
                string? link = entry.IsRemote ? ExternalHref(entry.Target)
                    : entry.Target != null ? AnchorHref(entry.Target, entry.Fragment) : null;
                output.Append("<li>");
                if (link != null) {
                    output.Append("<a");
                    AppendAttribute(output, "href", link);
                    output.Append('>');
                } else if (entry.Href != null) {
                    Report("EPUB_EXPORT_NAVIGATION_TARGET_OMITTED",
                        "A navigation target outside the exported reading order was omitted.", entry.Target);
                }
                output.Append(WebUtility.HtmlEncode(entry.Label));
                if (link != null) output.Append("</a>");
                if (entry.Children.Count > 0) AppendItems(entry.Children);
                output.Append("</li>");
            }
            output.Append("</ol>");
        }
    }

    private void RewriteImage(Chapter chapter, IElement image) {
        EpubReference reference = EpubReference.Resolve(chapter.Source.Path, chapter.Source.BaseHref, image.GetAttribute("src") ?? "");
        if (reference.Kind == EpubReferenceKind.Container && reference.ContainerPath is { } path &&
            _images.TryGetValue(path, out var resource)) {
            SpendAssetCharacters(((resource.Bytes.LongLength + 2) / 3 * 4) + 32);
            image.SetAttribute("src", "data:" + resource.MediaType + ";base64," + System.Convert.ToBase64String(resource.Bytes));
            return;
        }
        if (reference.Kind == EpubReferenceKind.Data && HtmlImageDataUri.TryParse(reference.ExternalUri, out HtmlImageDataUri inline) &&
            IsRaster(inline.MediaType) && inline.EstimateDecodedByteCount() is > 0 and <= 8L * 1024 * 1024 &&
            inline.TryDecodeBytes(out byte[] inlineBytes)) {
            SpendAssetCharacters(((inlineBytes.LongLength + 2) / 3 * 4) + 32);
            image.SetAttribute("src", "data:" + inline.MediaType + ";base64," + System.Convert.ToBase64String(inlineBytes));
            return;
        }

        string? alt = image.GetAttribute("alt");
        string? id = image.GetAttribute("id");
        if (id != null || !string.IsNullOrEmpty(alt)) {
            IElement fallback = image.Owner!.CreateElement("span");
            if (id != null) fallback.SetAttribute("id", id);
            fallback.TextContent = alt ?? string.Empty;
            image.Before(fallback);
        }
        image.Remove();
        Report("EPUB_EXPORT_IMAGE_OMITTED", "An unavailable, remote, oversized or unsupported image was omitted.", chapter.Source.Path);
    }

    private void SpendAssetCharacters(long characters) {
        if (characters > _remainingAssetCharacters)
            throw new InvalidDataException("Inline EPUB images exceed the semantic HTML projection limit.");
        _remainingAssetCharacters -= characters;
    }
}

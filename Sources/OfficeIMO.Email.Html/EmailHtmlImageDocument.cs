using AngleSharp;
using AngleSharp.Dom;
using AngleSharp.Html.Dom;

namespace OfficeIMO.Email;

/// <summary>One image source discovered in an email HTML body.</summary>
public sealed class EmailHtmlImageReference {
    internal EmailHtmlImageReference(int index, string source) {
        Index = index;
        Source = source;
    }

    /// <summary>Zero-based image index in document order.</summary>
    public int Index { get; }

    /// <summary>Decoded value of the image's <c>src</c> attribute.</summary>
    public string Source { get; }
}

/// <summary>
/// Bounded, network-free DOM view used to discover and rewrite image sources in email HTML.
/// </summary>
/// <remarks>
/// Parsing and HTML recovery are owned by OfficeIMO.Html. This type never resolves or downloads a
/// resource; callers remain responsible for authorizing local files and remote network access.
/// </remarks>
public sealed class EmailHtmlImageDocument {
    private readonly IHtmlDocument _document;
    private readonly IElement[] _images;
    private readonly bool _preserveDocumentEnvelope;
    private readonly string[] _leadingDocumentNodes;
    private readonly string[] _trailingDocumentNodes;

    private EmailHtmlImageDocument(
        IHtmlDocument document,
        bool preserveDocumentEnvelope,
        string[] leadingDocumentNodes,
        string[] trailingDocumentNodes) {
        _document = document;
        _images = document.QuerySelectorAll("img[src]").ToArray();
        _preserveDocumentEnvelope = preserveDocumentEnvelope;
        _leadingDocumentNodes = leadingDocumentNodes;
        _trailingDocumentNodes = trailingDocumentNodes;
        Images = _images
            .Select((image, index) => new EmailHtmlImageReference(index, image.GetAttribute("src") ?? string.Empty))
            .ToArray();
    }

    /// <summary>Images with explicit <c>src</c> attributes in document order.</summary>
    public IReadOnlyList<EmailHtmlImageReference> Images { get; }

    /// <summary>
    /// Parses an HTML fragment or document under the shared OfficeIMO limits without performing network access.
    /// </summary>
    /// <param name="text">HTML fragment or document to inspect.</param>
    /// <param name="options">
    /// Parser limits and trust settings, or null for <see cref="HtmlLoadOptions.UntrustedDefaults"/> with the OfficeIMO resource
    /// profile. The whole document is always kept, so image sources outside the body are found too.
    /// </param>
    /// <param name="cancellationToken">Cancels the parse.</param>
    public static EmailHtmlImageDocument Parse(string text, HtmlLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(text);

        HtmlLoadOptions effective;
        if (options == null) {
            effective = HtmlLoadOptions.UntrustedDefaults;
            effective.ResourceUrlPolicy = HtmlUrlPolicy.CreateOfficeIMOProfile();
        } else {
            effective = options.Clone();
        }
        effective.IncludeNormalizedHtml = false;
        effective.UseBodyContentsOnly = false;
        HtmlConversionDocument conversion = HtmlConversionDocument.Parse(text, effective, cancellationToken);
        IHtmlDocument document = conversion.CreateNativeDocumentForConversion();
        IHtmlDocument sourceDocument = conversion.CreateSourceDocumentForConversion();
        var leadingNodes = new List<string>();
        var trailingNodes = new List<string>();
        bool passedDocumentElement = false;
        foreach (INode node in sourceDocument.ChildNodes) {
            if (ReferenceEquals(node, sourceDocument.DocumentElement)) {
                passedDocumentElement = true;
            } else {
                (passedDocumentElement ? trailingNodes : leadingNodes).Add(node.ToHtml());
            }
        }
        bool preserveEnvelope = conversion.HasExplicitDocumentEnvelope;
        return new EmailHtmlImageDocument(
            document,
            preserveEnvelope,
            leadingNodes.ToArray(),
            trailingNodes.ToArray());
    }

    /// <summary>Rewrites one image source selected by its stable document-order index.</summary>
    /// <param name="imageIndex">Index from <see cref="EmailHtmlImageReference.Index"/>.</param>
    /// <param name="source">Replacement source, such as a <c>cid:</c> reference.</param>
    public void SetImageSource(int imageIndex, string source) {
        ArgumentOutOfRangeException.ThrowIfNegative(imageIndex);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(imageIndex, _images.Length);
        ArgumentException.ThrowIfNullOrWhiteSpace(source);
        _images[imageIndex].SetAttribute("src", source);
    }

    /// <summary>Serializes the current DOM while retaining fragment versus document shape.</summary>
    public string ToHtml() {
        if (_preserveDocumentEnvelope) {
            return string.Concat(_leadingDocumentNodes) +
                (_document.DocumentElement?.OuterHtml ?? string.Empty) +
                string.Concat(_trailingDocumentNodes);
        }

        var output = new StringBuilder();
        foreach (string node in _leadingDocumentNodes) output.Append(node);
        foreach (INode node in _document.ChildNodes) {
            if (!ReferenceEquals(node, _document.DocumentElement)) {
                continue;
            }
            if (_document.Head != null) {
                foreach (INode headNode in _document.Head.ChildNodes) output.Append(headNode.ToHtml());
            }
            if (_document.Body != null) {
                foreach (INode bodyNode in _document.Body.ChildNodes) output.Append(bodyNode.ToHtml());
            }
        }
        foreach (string node in _trailingDocumentNodes) output.Append(node);
        return output.ToString();
    }

}

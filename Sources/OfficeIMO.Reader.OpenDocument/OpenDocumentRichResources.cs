using OfficeIMO.OpenDocument;

namespace OfficeIMO.Reader.OpenDocument;

/// <summary>Shared bounded projection of native ODF image references and hyperlinks.</summary>
internal sealed class OpenDocumentRichResources {
    private readonly OdfDocument _document;
    private readonly ReaderOpenDocumentOptions _options;
    private readonly OfficeDocumentReadResult _result;
    private readonly Dictionary<string, (byte[] Bytes, string Hash, int? Width, int? Height)> _payloads = new(StringComparer.Ordinal);
    private readonly List<OfficeDocumentLink> _links = new();
    private readonly List<OfficeDocumentAsset> _assets = new();
    private readonly List<OfficeDocumentDiagnostic> _diagnostics = new();
    private readonly CancellationToken _token;
    private long _retainedBytes;
    private long _linkCharacters;
    private readonly HashSet<string> _entries;

    internal OpenDocumentRichResources(OdfDocument document, ReaderOpenDocumentOptions options, OfficeDocumentReadResult result, CancellationToken token) {
        if (options.MaxImageAssets < 0 || options.MaxImageBytes < 0 || options.MaxTotalImageBytes < 0 || options.MaxLinks < 0 || options.MaxLinkCharacters < 0)
            throw new ArgumentOutOfRangeException(nameof(options), "Image limits cannot be negative.");
        _document = document; _options = options; _result = result; _token = token;
        _entries = new HashSet<string>(document.PackageEntries, StringComparer.Ordinal);
    }

    internal void AddLink(string target, string text, ReaderLocation location) {
        _token.ThrowIfCancellationRequested();
        if (_links.Count >= _options.MaxLinks) throw ReaderLimit.Exceeded("OpenDocument.MaxLinks", _options.MaxLinks);
        long characters = (long)target.Length + text.Length;
        if (characters > _options.MaxLinkCharacters - _linkCharacters) throw ReaderLimit.Exceeded("OpenDocument.MaxLinkCharacters", _options.MaxLinkCharacters);
        _linkCharacters += characters;
        bool local = target.StartsWith("#", StringComparison.Ordinal);
        _links.Add(new OfficeDocumentLink {
            Id = "odf-link-" + _links.Count.ToString("D6", CultureInfo.InvariantCulture), Text = text,
            Kind = local ? "internal" : "uri", Uri = local ? null : target,
            DestinationName = local ? target.Substring(1) : null, Location = location
        });
    }

    /// <summary>Adds the link unless it is over a limit.</summary>
    internal bool TryAddLink(string target, string text, ReaderLocation location) {
        if (_links.Count >= _options.MaxLinks || (long)target.Length + text.Length > _options.MaxLinkCharacters - _linkCharacters) return false;
        AddLink(target, text, location);
        return true;
    }

    internal void AddImage(string reference, string? clip, ReaderLocation location, OfficeDocumentRegion? region = null) {
        _token.ThrowIfCancellationRequested();
        if (_assets.Count >= _options.MaxImageAssets) throw ReaderLimit.Exceeded("OpenDocument.MaxImageAssets", _options.MaxImageAssets);
        (byte[] Bytes, string Hash, int? Width, int? Height)? payload = null; string? mediaType = null;
        string path = reference;
        if (!Uri.TryCreate(reference, UriKind.Absolute, out _)) {
            path = OdfDocument.NormalizePackageEntryPath(reference);
            if (!_entries.Contains(path)) {
                AddDiagnostic("ODF_IMAGE_RESOURCE_UNAVAILABLE", "An image reference has no loaded package resource; its descriptor was retained without a payload.", location);
            } else if (_payloads.TryGetValue(path, out var known)) {
                payload = known;
            } else {
                long length = _document.GetPackageEntryLength(path);
                if (length > _options.MaxImageBytes) throw ReaderLimit.Exceeded("OpenDocument.MaxImageBytes", _options.MaxImageBytes);
                if (length > _options.MaxTotalImageBytes - _retainedBytes) throw ReaderLimit.Exceeded("OpenDocument.MaxTotalImageBytes", _options.MaxTotalImageBytes);
                byte[] bytes = _document.GetPackageEntryBytes(path, _options.MaxImageBytes);
                _retainedBytes = checked(_retainedBytes + bytes.LongLength);
                bool measured = OfficeDocumentImageDimensions.TryReadPixelDimensions(bytes, _document.GetPackageEntryContentType(path), out int width, out int height);
                payload = (bytes, OfficeDocumentAssetHash.ComputeSha256Hex(bytes), measured ? width : null, measured ? height : null);
                _payloads.Add(path, payload.Value);
            }
            if (_entries.Contains(path)) mediaType = _document.GetPackageEntryContentType(path);
        } else {
            AddDiagnostic("ODF_EXTERNAL_IMAGE_NOT_FETCHED", "External image resource was retained as metadata without accessing its target.", location);
        }
        _assets.Add(new OfficeDocumentAsset {
            Id = "odf-image-" + _assets.Count.ToString("D6", CultureInfo.InvariantCulture), Kind = "image",
            FileName = Path.GetFileName(path), Extension = Path.GetExtension(path), MediaType = mediaType,
            SourceObjectId = reference, Location = location, Region = region, PayloadBytes = payload?.Bytes,
            Length = payload?.Bytes.LongLength, PayloadHash = payload?.Hash, Width = payload?.Width, Height = payload?.Height,
            Crop = payload == null ? OfficeImageSourceCrop.None : OdfImageCropCodec.ReadVisibleSource(clip, payload.Value.Bytes)
        });
    }

    internal void AddDiagnostic(string code, string message, ReaderLocation location) {
        _token.ThrowIfCancellationRequested();
        const int maximumRichDiagnostics = 4096;
        if (_diagnostics.Count >= maximumRichDiagnostics)
            throw ReaderLimit.Exceeded("OpenDocument.MaxRichDiagnostics", maximumRichDiagnostics);
        _diagnostics.Add(new OfficeDocumentDiagnostic {
            Code = code, Message = message, Category = OfficeDocumentDiagnosticCategory.Content,
            Source = "officeimo.reader.opendocument", Location = location
        });
    }

    internal void Complete() {
        if (_diagnostics.Count > 0) _result.Diagnostics = _result.Diagnostics.Concat(_diagnostics).ToArray();
        _result.Links = _links; _result.Assets = _assets;
        var links = new OpenDocumentPlaces<OfficeDocumentLink>(_links, static link => link.Location);
        var assets = new OpenDocumentPlaces<OfficeDocumentAsset>(_assets, static asset => asset.Location);
        foreach (OfficeDocumentPage page in _result.Pages) {
            if (!page.Location.Slide.HasValue && !page.Location.PageNumber.HasValue && string.IsNullOrWhiteSpace(page.Location.Sheet)) continue;
            page.Links = links.On(page.Location);
            page.Assets = assets.On(page.Location);
        }
    }

    internal static OfficeDocumentRegion Region(OfficeRect bounds) => new() {
        X = bounds.Left.ToPoints(), Y = bounds.Top.ToPoints(), Width = bounds.Width.ToPoints(), Height = bounds.Height.ToPoints()
    };
}

/// <summary>Finds what lies on one slide, page or sheet without searching the whole document for each of them.</summary>
internal sealed class OpenDocumentPlaces<T> {
    private readonly ILookup<int?, T> _slides;
    private readonly ILookup<int?, T> _pages;
    private readonly ILookup<string?, T> _sheets;

    internal OpenDocumentPlaces(IReadOnlyList<T> items, Func<T, ReaderLocation> location) {
        _slides = items.ToLookup(item => location(item).Slide);
        _pages = items.ToLookup(item => location(item).PageNumber);
        _sheets = items.ToLookup(item => location(item).Sheet, StringComparer.Ordinal);
    }

    internal T[] On(ReaderLocation place) => (place.Slide.HasValue ? _slides[place.Slide]
        : place.PageNumber.HasValue ? _pages[place.PageNumber] : _sheets[place.Sheet]).ToArray();
}

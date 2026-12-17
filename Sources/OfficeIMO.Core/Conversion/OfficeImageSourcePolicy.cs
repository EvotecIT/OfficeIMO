using OfficeIMO.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO;

/// <summary>Which images a conversion may read from outside the source text, and how large each one may be.</summary>
/// <remarks>
/// A new policy embeds images carried by the source itself (data URIs) and reads nothing else. Every conversion that resolves
/// image references uses this type, so a policy written once means the same for each target format.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class OfficeImageSourcePolicy {
    /// <summary>Default for <see cref="MaxDataUriBytes"/>: 32 MiB.</summary>
    public static long DefaultMaxDataUriBytes => 32L * 1024L * 1024L;

    private OfficeRemoteLoadOptions _remoteLoadOptions = new();

    /// <summary>Reads images from local files. Off by default.</summary>
    public bool IncludeLocalFiles { get; set; }

    /// <summary>
    /// Folders local images may come from; subfolders are included and links are followed before the check. When empty, the
    /// conversion documents its own default.
    /// </summary>
    public ISet<string> AllowedDirectories { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

    /// <summary>Retrieves images from URLs, with <see cref="Resolver"/> when it is set and with a bounded download otherwise. Off by default.</summary>
    public bool IncludeRemoteImages { get; set; }

    /// <summary>URL schemes accepted for remote images: <c>http</c> and <c>https</c> by default. Other schemes need a <see cref="Resolver"/>.</summary>
    public ISet<string> AllowedSchemes { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "http", "https" };

    /// <summary>Accepts or refuses each remote image URL before it is retrieved. Null accepts every URL with an allowed scheme.</summary>
    public Func<Uri, bool>? UrlFilter { get; set; }

    /// <summary>
    /// Supplies remote image bytes instead of a download, for example from a cache. It runs only while
    /// <see cref="IncludeRemoteImages"/> is on, and its result counts against the <see cref="RemoteLoadOptions"/> byte limit.
    /// </summary>
    public Func<Uri, byte[]?>? Resolver { get; set; }

    /// <summary>Network, redirect and byte limits for remote images. Private network addresses are refused by default.</summary>
    public OfficeRemoteLoadOptions RemoteLoadOptions {
        get => _remoteLoadOptions;
        set => _remoteLoadOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Embeds base64 <c>data:image/*</c> images. On by default.</summary>
    public bool IncludeDataUris { get; set; } = true;

    /// <summary>Maximum decoded size of one data URI image. Defaults to <see cref="DefaultMaxDataUriBytes"/>.</summary>
    public long MaxDataUriBytes { get; set; } = DefaultMaxDataUriBytes;

    /// <summary>Creates an independent copy. Callbacks are shared.</summary>
    public OfficeImageSourcePolicy Clone() {
        var copy = new OfficeImageSourcePolicy {
            IncludeLocalFiles = IncludeLocalFiles,
            IncludeRemoteImages = IncludeRemoteImages,
            UrlFilter = UrlFilter,
            Resolver = Resolver,
            RemoteLoadOptions = _remoteLoadOptions.Copy(),
            IncludeDataUris = IncludeDataUris,
            MaxDataUriBytes = MaxDataUriBytes
        };
        foreach (string directory in AllowedDirectories) copy.AllowedDirectories.Add(directory);
        copy.AllowedSchemes.Clear();
        foreach (string scheme in AllowedSchemes) copy.AllowedSchemes.Add(scheme);
        return copy;
    }

    internal void Validate() {
        if (MaxDataUriBytes < 1L) throw new ArgumentOutOfRangeException(nameof(MaxDataUriBytes), "The data URI image limit must be positive.");
        _remoteLoadOptions.CreateSnapshot();
    }

    /// <summary>Whether the scheme and the caller's filter accept a remote image URL.</summary>
    internal bool AcceptsUrl(Uri uri) => AllowedSchemes.Contains(uri.Scheme) && UrlFilter?.Invoke(uri) != false;

    /// <summary>
    /// Whether a local image lies inside the allowed folders. With no folder listed, <paramref name="defaultDirectory"/> is the
    /// only one, and a null default accepts every folder.
    /// </summary>
    internal bool AcceptsLocalFile(string path, string? defaultDirectory = null) {
        if (!IncludeLocalFiles) return false;
        if (AllowedDirectories.Count == 0) return defaultDirectory == null || OfficePathIdentity.IsSameOrDescendant(path, defaultDirectory);
        try {
            return AllowedDirectories.Any(root => OfficePathIdentity.IsSameOrDescendant(path, root));
        } catch (Exception error) when (error is ArgumentException or NotSupportedException or IOException or UnauthorizedAccessException) {
            return false;
        }
    }
}

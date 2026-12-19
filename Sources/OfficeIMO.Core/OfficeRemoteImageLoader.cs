using System.Net;
using System.Net.Http;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Drawing;

/// <summary>
/// Retrieves bounded image content for OfficeIMO packages that explicitly opt into remote I/O.
/// </summary>
internal static class OfficeRemoteImageLoader {
    private const int BufferSize = 81920;

    /// <summary>
    /// Asynchronously retrieves an image from an HTTP or HTTPS URL.
    /// </summary>
    public static Task<OfficeRemoteImage> LoadAsync(
        string url,
        OfficeRemoteLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(url);

        if (!Uri.TryCreate(url, UriKind.Absolute, out Uri? uri)) {
            throw new ArgumentException("Image URL must be an absolute HTTP or HTTPS URL.", nameof(url));
        }

        return LoadAsync(uri, options, cancellationToken);
    }

    /// <summary>
    /// Asynchronously retrieves an image from an HTTP or HTTPS URI.
    /// </summary>
    public static async Task<OfficeRemoteImage> LoadAsync(
        Uri uri,
        OfficeRemoteLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(uri);
        ValidateHttpUri(uri, nameof(uri));

        OfficeRemoteLoadOptions.Snapshot snapshot =
            (options ?? new OfficeRemoteLoadOptions()).CreateSnapshot();
        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        if (snapshot.Timeout != System.Threading.Timeout.InfiniteTimeSpan) {
            timeout.CancelAfter(snapshot.Timeout);
        }

        var cookies = new OfficeHttpCookieScope();
        Uri current = uri;
        for (int redirectCount = 0; ; redirectCount++) {
            timeout.Token.ThrowIfCancellationRequested();
            ValidateAllowedHost(current, snapshot);
            HttpClient client = OfficeNetworkAddressPolicy.GetClient(snapshot.AllowPrivateNetworkAddresses);
            using HttpResponseMessage response = await SendAsync(client, current, snapshot, cookies, timeout.Token).ConfigureAwait(false);

            if (IsRedirect(response.StatusCode)) {
                if (redirectCount >= snapshot.MaxRedirects) {
                    throw new OfficeLimitExceededException("remote-image", "MaxRedirects", snapshot.MaxRedirects, message: $"The remote image exceeded the {snapshot.MaxRedirects}-redirect limit.");
                }

                Uri next = ResolveRedirect(current, response.Headers.Location);
                current = next;
                continue;
            }

            response.EnsureSuccessStatusCode();
            string? declaredContentType = response.Content.Headers.ContentType?.MediaType;
            if (snapshot.AllowedContentTypes.Count > 0
                && (declaredContentType == null || !snapshot.AllowedContentTypes.Contains(declaredContentType))) {
                throw new InvalidDataException("The remote image content type is outside the configured allowlist.");
            }
            string contentType = NormalizeImageContentType(declaredContentType);
            long? contentLength = response.Content.Headers.ContentLength;
            if (contentLength.HasValue && contentLength.Value > snapshot.MaxResponseBytes) {
                throw new OfficeLimitExceededException("remote-image", "MaxResponseBytes", snapshot.MaxResponseBytes, message: $"The remote image exceeds the {snapshot.MaxResponseBytes}-byte limit.");
            }

            using Stream input = await response.Content.ReadAsStreamAsync().ConfigureAwait(false);
            byte[] bytes = await ReadBoundedAsync(input, snapshot.MaxResponseBytes, timeout.Token).ConfigureAwait(false);
            string fileName = Path.GetFileName(current.LocalPath);
            if (string.IsNullOrWhiteSpace(fileName)) {
                fileName = "image" + OfficeImageInfo.GetDefaultExtension(OfficeImageInfo.FromContentType(contentType));
            }

            return new OfficeRemoteImage(current, bytes, fileName, contentType);
        }
    }

    private static async Task<HttpResponseMessage> SendAsync(
        HttpClient client,
        Uri uri,
        OfficeRemoteLoadOptions.Snapshot options,
        OfficeHttpCookieScope cookies,
        CancellationToken cancellationToken) {
        try {
            using HttpRequestMessage request = await OfficeNetworkAddressPolicy.CreateRequestAsync(
                HttpMethod.Get, uri, options.AllowPrivateNetworkAddresses, cancellationToken).ConfigureAwait(false);
            ApplyHeaders(request, options);
            return await cookies.SendAsync(client, request, uri, cancellationToken).ConfigureAwait(false);
        } catch (Exception exception) when (OfficeNetworkAddressPolicy.TryGetRejection(exception, out OfficeNetworkAddressException rejection)) {
            throw new InvalidDataException("Remote images cannot target localhost or non-public network addresses.", rejection);
        }
    }

    private static void ApplyHeaders(HttpRequestMessage request, OfficeRemoteLoadOptions.Snapshot options) {
        bool hasUserAgent = false;
        foreach (KeyValuePair<string, string> header in options.Headers) {
            if (!request.Headers.TryAddWithoutValidation(header.Key, header.Value)) {
                throw new ArgumentException("Header '" + header.Key + "' is not valid for an HTTP request.");
            }
            hasUserAgent |= string.Equals(header.Key, "User-Agent", StringComparison.OrdinalIgnoreCase);
        }
        if (!hasUserAgent && options.UserAgent != null && !request.Headers.TryAddWithoutValidation("User-Agent", options.UserAgent)) {
            throw new ArgumentException("UserAgent is not valid for an HTTP request.");
        }
    }

    private static async Task<byte[]> ReadBoundedAsync(Stream input, long maximumBytes, CancellationToken cancellationToken) {
        using var output = new MemoryStream();
        var buffer = new byte[BufferSize];
        long total = 0;
        while (true) {
            int read = await input.ReadAsync(buffer, 0, buffer.Length, cancellationToken).ConfigureAwait(false);
            if (read == 0) break;

            total += read;
            if (total > maximumBytes) {
                throw new OfficeLimitExceededException("remote-image", "MaxResponseBytes", maximumBytes, message: $"The remote image exceeds the {maximumBytes}-byte limit.");
            }

            await output.WriteAsync(buffer, 0, read, cancellationToken).ConfigureAwait(false);
        }

        return output.ToArray();
    }

    private static string NormalizeImageContentType(string? contentType) {
        if (!OfficeImageInfo.TryNormalizeImageContentType(contentType, out string normalized)) {
            throw new InvalidDataException("The remote resource did not return an image content type.");
        }

        return normalized;
    }

    private static Uri ResolveRedirect(Uri current, Uri? location) {
        if (location == null) {
            throw new InvalidDataException("The remote image response contained a redirect without a location.");
        }

        Uri resolved = location.IsAbsoluteUri ? location : new Uri(current, location);
        ValidateHttpUri(resolved, nameof(location));
        if (!IsSameOrigin(current, resolved)) {
            throw new InvalidDataException("Remote image redirects must remain on the same origin.");
        }

        return resolved;
    }

    private static void ValidateHttpUri(Uri uri, string parameterName) {
        if (!uri.IsAbsoluteUri
            || (uri.Scheme != Uri.UriSchemeHttp && uri.Scheme != Uri.UriSchemeHttps)) {
            throw new ArgumentException("Image URI must use HTTP or HTTPS.", parameterName);
        }
        if (!string.IsNullOrEmpty(uri.UserInfo)) {
            throw new ArgumentException("Image URI cannot contain embedded credentials.", parameterName);
        }
    }

    private static void ValidateAllowedHost(
        Uri uri,
        OfficeRemoteLoadOptions.Snapshot options) {
        string host = uri.IdnHost.TrimEnd('.');
        if (options.AllowedHosts.Count > 0 && !options.AllowedHosts.Contains(host)) {
            throw new InvalidDataException("The remote image host is outside the configured allowlist.");
        }
    }

    private static bool IsSameOrigin(Uri left, Uri right) =>
        string.Equals(left.Scheme, right.Scheme, StringComparison.OrdinalIgnoreCase)
        && string.Equals(left.IdnHost, right.IdnHost, StringComparison.OrdinalIgnoreCase)
        && left.Port == right.Port;

    private static bool IsRedirect(HttpStatusCode statusCode) =>
        statusCode == HttpStatusCode.Moved
        || statusCode == HttpStatusCode.Redirect
        || statusCode == HttpStatusCode.SeeOther
        || statusCode == HttpStatusCode.TemporaryRedirect
        || (int)statusCode == 308;
}

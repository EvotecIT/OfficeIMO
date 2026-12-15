using System.Net;
using System.Net.Http;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Excel {
    internal static class ExcelHttpWorkbookLoader {
        private const int BufferSize = 81920;
        
        internal static async Task<byte[]> DownloadAsync(
            Uri uri,
            ExcelLoadOptions? options,
            CancellationToken cancellationToken = default,
            long? maximumBytes = null,
            bool sourceLimitIsPackageSize = false) {
            ArgumentNullException.ThrowIfNull(uri);

            var snapshot = ExcelLoadOptionsSnapshot.Create(options, maximumBytes, sourceLimitIsPackageSize);
            int legacyLimit = options?.MaxLegacyInputBytes ?? Legacy.EarlyBiffWorkbook.DefaultInputLimit;
            ValidateScheme(uri, snapshot.SchemePolicy);
            ValidateHost(uri, snapshot);
            ValidateLimits(snapshot);

            using var timeoutCts = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
            timeoutCts.CancelAfter(snapshot.Timeout);

            // A test handler stands in for the network; production loads share the address-checked transport.
            using HttpClient? ownedClient = snapshot.HttpMessageHandler == null
                ? null
                : new HttpClient(snapshot.HttpMessageHandler, disposeHandler: false) { Timeout = System.Threading.Timeout.InfiniteTimeSpan };
            HttpClient client = ownedClient ?? OfficeNetworkAddressPolicy.GetClient(snapshot.AllowPrivateNetworkAddresses);
            using var response = await SendWithRedirectsAsync(client, uri, snapshot, timeoutCts.Token).ConfigureAwait(false);

            response.EnsureSuccessStatusCode();
            ValidateContentType(response, snapshot);

            long? contentLength = response.Content.Headers.ContentLength;
            if (contentLength.HasValue && contentLength.Value > snapshot.MaxBytes) {
                throw ByteLimitExceeded(snapshot, contentLength.Value,
                    $"Remote workbook is too large. Content-Length is {contentLength.Value} bytes and the configured limit is {snapshot.MaxBytes} bytes.");
            }

            byte[] bytes = await ReadResponseBytesAsync(
                response,
                snapshot,
                contentLength,
                legacyLimit,
                timeoutCts.Token).ConfigureAwait(false);

            if (snapshot.ValidateZipHeader && !LooksLikeSupportedWorkbook(bytes)) {
                throw new InvalidDataException("Downloaded workbook does not look like a supported ZIP, compound-file or early BIFF workbook.");
            }

            return bytes;
        }

        private static Task<HttpRequestMessage> CreateRequestAsync(Uri uri, ExcelLoadOptionsSnapshot options, CancellationToken cancellationToken) {
            if (options.HttpMessageHandler == null) {
                return OfficeNetworkAddressPolicy.CreateRequestAsync(HttpMethod.Get, uri, options.AllowPrivateNetworkAddresses, cancellationToken);
            }

            // A substituted handler does its own name resolution; only the URI itself can be screened.
            if (!options.AllowPrivateNetworkAddresses) {
                OfficeNetworkAddressPolicy.ThrowIfNonPublicHostName(uri);
            }
            return Task.FromResult(new HttpRequestMessage(HttpMethod.Get, uri));
        }

        private static async Task<HttpResponseMessage> SendWithRedirectsAsync(
            HttpClient client,
            Uri initialUri,
            ExcelLoadOptionsSnapshot options,
            CancellationToken cancellationToken) {
            Uri currentUri = initialUri;
            bool includeCustomHeaders = true;
            var cookies = new OfficeHttpCookieScope();

            for (int redirectCount = 0; redirectCount <= options.MaxRedirects; redirectCount++) {
                HttpResponseMessage response;
                try {
                    using HttpRequestMessage request = await CreateRequestAsync(currentUri, options, cancellationToken).ConfigureAwait(false);
                    ApplyHeaders(request, options, includeCustomHeaders);
                    response = await cookies.SendAsync(client, request, currentUri, cancellationToken).ConfigureAwait(false);
                } catch (Exception exception) when (OfficeNetworkAddressPolicy.TryGetRejection(exception, out OfficeNetworkAddressException rejection)) {
                    throw new NotSupportedException(
                        $"Remote Excel load host '{currentUri.Host}' is a loopback, private, link-local or other non-public network address. Set ExcelLoadOptions.Remote.AllowPrivateNetworkAddresses only for trusted internal sources.",
                        rejection);
                }

                if (!IsRedirect(response.StatusCode)) {
                    return response;
                }

                Uri nextUri;
                try {
                    nextUri = ResolveRedirectUri(currentUri, response.Headers.Location);
                } finally {
                    response.Dispose();
                }

                if (redirectCount == options.MaxRedirects) {
                    throw new HttpRequestException($"Remote workbook request exceeded the maximum of {options.MaxRedirects} redirects.");
                }

                ValidateScheme(nextUri, options.SchemePolicy);
                ValidateHost(nextUri, options);
                if (!IsSameOrigin(currentUri, nextUri)) {
                    includeCustomHeaders = false;
                }

                currentUri = nextUri;
            }

            throw new HttpRequestException($"Remote workbook request exceeded the maximum of {options.MaxRedirects} redirects.");
        }

        private static async Task<byte[]> ReadResponseBytesAsync(
            HttpResponseMessage response,
            ExcelLoadOptionsSnapshot options,
            long? contentLength,
            int legacyLimit,
            CancellationToken cancellationToken) {
            using var stream = await response.Content.ReadAsStreamAsync().ConfigureAwait(false);
            byte[] chunk = new byte[BufferSize];
            int probeSize = (int)Math.Min(Legacy.EarlyBiffWorkbook.ProbeLength, options.MaxBytes);
            int prefixLength = 0;
            while (prefixLength < probeSize) {
                int read = await stream.ReadAsync(chunk, prefixLength, probeSize - prefixLength, cancellationToken).ConfigureAwait(false);
                if (read == 0) break;
                prefixLength += read;
            }

            long? earlyLimit = Legacy.EarlyBiffWorkbook.ProbeInputLimitFor(legacyLimit)(chunk, prefixLength);
            long limit = Math.Min(earlyLimit ?? options.MaxBytes, options.MaxBytes);
            if (contentLength > limit || prefixLength > limit) {
                throw ByteLimitExceeded(options, limit, Math.Max(contentLength ?? 0, prefixLength));
            }

            using var buffer = contentLength.HasValue && contentLength.Value <= int.MaxValue
                ? new MemoryStream((int)contentLength.Value)
                : new MemoryStream();
            long total = prefixLength;
            // Count the format probe as part of the first download chunk.
            int buffered = prefixLength;
            while (true) {
                long remaining = limit - total;
                int capacity = chunk.Length - buffered;
                int request = remaining >= capacity ? capacity : (int)remaining + 1;
                int read = await stream.ReadAsync(chunk, buffered, request, cancellationToken).ConfigureAwait(false);
                total += read;
                if (total > limit) throw ByteLimitExceeded(options, limit, total);

                buffered += read;
                if (buffered != 0) {
                    buffer.Write(chunk, 0, buffered);
                    options.Progress?.Report(new ExcelHttpLoadProgress(total, contentLength));
                }
                if (read == 0) break;
                buffered = 0;
            }

            return buffer.ToArray();
        }

        private static IOException ByteLimitExceeded(ExcelLoadOptionsSnapshot options, long limit, long observedBytes) {
            string message = $"Remote workbook exceeded the configured limit of {limit} bytes.";
            return limit == options.MaxBytes ? ByteLimitExceeded(options, observedBytes, message)
                : OfficeInspectionLimit.Exceeded("excel", nameof(ExcelLoadOptions.MaxLegacyInputBytes), limit, new IOException(message));
        }

        private static IOException ByteLimitExceeded(ExcelLoadOptionsSnapshot options, long observedBytes, string message) =>
            options.IsPackageSizeLimit
                ? new OfficePackageSecurityException(OfficePackageSecurityRule.PackageSize, message, observedBytes, options.MaxBytes)
                : OfficeInspectionLimit.Exceeded("excel", options.ByteLimitName, options.MaxBytes, new IOException(message));

        private static void ValidateScheme(Uri uri, ExcelUriSchemePolicy schemePolicy) {
            if (string.Equals(uri.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase)) {
                return;
            }

            if (schemePolicy == ExcelUriSchemePolicy.HttpAndHttps
                && string.Equals(uri.Scheme, Uri.UriSchemeHttp, StringComparison.OrdinalIgnoreCase)) {
                return;
            }

            throw new NotSupportedException("Remote Excel loads require HTTPS unless ExcelLoadOptions.SchemePolicy allows HTTP.");
        }

        private static void ValidateHost(Uri uri, ExcelLoadOptionsSnapshot options) {
            if (!string.IsNullOrEmpty(uri.UserInfo)) {
                throw new NotSupportedException("Remote Excel load URIs cannot contain embedded credentials.");
            }

            if (options.AllowedHosts.Count == 0) {
                return;
            }

            string host = NormalizeUriHost(uri);
            if (options.AllowedHosts.Contains(host)) {
                return;
            }

            throw new NotSupportedException($"Remote Excel load host '{uri.Host}' is not allowed by ExcelLoadOptions.Remote.AllowedHosts.");
        }

        private static void ValidateLimits(ExcelLoadOptionsSnapshot options) {
            if (options.MaxBytes <= 0) {
                throw new ArgumentOutOfRangeException(nameof(OfficeRemoteLoadOptions.MaxResponseBytes), "MaxResponseBytes must be greater than zero.");
            }

            if (options.Timeout <= TimeSpan.Zero) {
                throw new ArgumentOutOfRangeException(nameof(OfficeRemoteLoadOptions.Timeout), "Timeout must be greater than zero.");
            }
        }

        private static void ApplyHeaders(HttpRequestMessage request, ExcelLoadOptionsSnapshot options, bool includeCustomHeaders) {
            if (includeCustomHeaders) {
                foreach (var header in options.Headers) {
                    if (!request.Headers.TryAddWithoutValidation(header.Key, header.Value)) {
                        throw new ArgumentException($"Header '{header.Key}' is not valid for an HTTP workbook request.");
                    }
                }
            }

            if (!string.IsNullOrWhiteSpace(options.UserAgent)
                && !options.Headers.ContainsKey("User-Agent")
                && !request.Headers.TryAddWithoutValidation("User-Agent", options.UserAgent)) {
                throw new ArgumentException("UserAgent is not valid for an HTTP workbook request.");
            }
        }

        private static bool IsRedirect(HttpStatusCode statusCode) {
            return statusCode == HttpStatusCode.Moved
                || statusCode == HttpStatusCode.Redirect
                || statusCode == HttpStatusCode.SeeOther
                || statusCode == HttpStatusCode.TemporaryRedirect
                || (int)statusCode == 308;
        }

        private static Uri ResolveRedirectUri(Uri currentUri, Uri? location) {
            if (location == null) {
                throw new HttpRequestException("Remote workbook redirect response did not include a Location header.");
            }

            return location.IsAbsoluteUri ? location : new Uri(currentUri, location);
        }

        private static bool IsSameOrigin(Uri left, Uri right) {
            return string.Equals(left.Scheme, right.Scheme, StringComparison.OrdinalIgnoreCase)
                && string.Equals(left.IdnHost, right.IdnHost, StringComparison.OrdinalIgnoreCase)
                && left.Port == right.Port;
        }

        private static void ValidateContentType(HttpResponseMessage response, ExcelLoadOptionsSnapshot options) {
            if (options.AllowedContentTypes.Count == 0) {
                return;
            }

            string? mediaType = response.Content.Headers.ContentType?.MediaType;
            if (string.IsNullOrWhiteSpace(mediaType)) {
                return;
            }

            if (!options.AllowedContentTypes.Contains(mediaType!)) {
                throw new InvalidDataException($"Remote workbook response Content-Type '{mediaType}' is not allowed.");
            }
        }

        private static bool LooksLikeSupportedWorkbook(byte[] bytes) {
            if (bytes.Length >= 2 && bytes[0] == (byte)'P' && bytes[1] == (byte)'K') {
                return true;
            }

            return Legacy.EarlyBiffWorkbook.Identify(bytes) != null || bytes.Length >= 8
                && bytes[0] == 0xD0
                && bytes[1] == 0xCF
                && bytes[2] == 0x11
                && bytes[3] == 0xE0
                && bytes[4] == 0xA1
                && bytes[5] == 0xB1
                && bytes[6] == 0x1A
                && bytes[7] == 0xE1;
        }

        private static HashSet<string> NormalizeAllowedHosts(ISet<string> hosts) {
            var normalizedHosts = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string host in hosts) {
                normalizedHosts.Add(NormalizeConfiguredHost(host));
            }

            return normalizedHosts;
        }

        private static string NormalizeConfiguredHost(string host) {
            if (string.IsNullOrWhiteSpace(host)) {
                throw new ArgumentException("AllowedHosts entries must be non-empty host names.", nameof(OfficeRemoteLoadOptions.AllowedHosts));
            }

            string candidate = host.Trim();
            if (candidate.Length > 1 && candidate[0] == '[' && candidate[candidate.Length - 1] == ']') {
                candidate = candidate.Substring(1, candidate.Length - 2);
            }

            UriHostNameType hostNameType = Uri.CheckHostName(candidate);
            if (hostNameType == UriHostNameType.Unknown) {
                throw new ArgumentException("AllowedHosts entries must be host names only; schemes, paths, and ports are not accepted.", nameof(OfficeRemoteLoadOptions.AllowedHosts));
            }

            if (hostNameType == UriHostNameType.IPv6) {
                return candidate.ToLowerInvariant();
            }

            return new Uri("https://" + candidate).IdnHost.TrimEnd('.').ToLowerInvariant();
        }

        private static string NormalizeUriHost(Uri uri) {
            string host = uri.IdnHost;
            if (Uri.CheckHostName(host) == UriHostNameType.IPv6) {
                return host.Trim('[', ']').ToLowerInvariant();
            }

            return host.TrimEnd('.').ToLowerInvariant();
        }

        private sealed class ExcelLoadOptionsSnapshot {
            private ExcelLoadOptionsSnapshot(
                ExcelUriSchemePolicy schemePolicy,
                long maxBytes,
                string byteLimitName,
                bool isPackageSizeLimit,
                TimeSpan timeout,
                string? userAgent,
                Dictionary<string, string> headers,
                HashSet<string> allowedHosts,
                bool allowPrivateNetworkAddresses,
                int maxRedirects,
                bool validateZipHeader,
                HashSet<string> allowedContentTypes,
                IProgress<ExcelHttpLoadProgress>? progress,
                HttpMessageHandler? httpMessageHandler) {
                SchemePolicy = schemePolicy;
                MaxBytes = maxBytes;
                ByteLimitName = byteLimitName;
                IsPackageSizeLimit = isPackageSizeLimit;
                Timeout = timeout;
                UserAgent = userAgent;
                Headers = headers;
                AllowedHosts = allowedHosts;
                AllowPrivateNetworkAddresses = allowPrivateNetworkAddresses;
                MaxRedirects = maxRedirects;
                ValidateZipHeader = validateZipHeader;
                AllowedContentTypes = allowedContentTypes;
                Progress = progress;
                HttpMessageHandler = httpMessageHandler;
            }

            internal ExcelUriSchemePolicy SchemePolicy { get; }
            internal long MaxBytes { get; }
            internal string ByteLimitName { get; }
            internal bool IsPackageSizeLimit { get; }
            internal TimeSpan Timeout { get; }
            internal string? UserAgent { get; }
            internal Dictionary<string, string> Headers { get; }
            internal HashSet<string> AllowedHosts { get; }
            internal bool AllowPrivateNetworkAddresses { get; }
            internal int MaxRedirects { get; }
            internal bool ValidateZipHeader { get; }
            internal HashSet<string> AllowedContentTypes { get; }
            internal IProgress<ExcelHttpLoadProgress>? Progress { get; }
            internal HttpMessageHandler? HttpMessageHandler { get; }

            internal static ExcelLoadOptionsSnapshot Create(ExcelLoadOptions? options, long? maximumBytes, bool sourceLimitIsPackageSize) {
                options ??= new ExcelLoadOptions();
                OfficeRemoteLoadOptions remote = options.Remote;
                long maxBytes = maximumBytes.HasValue
                    ? Math.Min(remote.MaxResponseBytes, maximumBytes.Value)
                    : remote.MaxResponseBytes;
                bool sourceLimitBinds = maximumBytes.HasValue && maximumBytes.Value <= remote.MaxResponseBytes;
                bool isPackageSizeLimit = sourceLimitBinds && sourceLimitIsPackageSize;
                string byteLimitName = sourceLimitBinds
                    ? isPackageSizeLimit ? nameof(OfficePackageSecurityOptions.MaxPackageBytes) : nameof(ExcelReaderOptions.MaxInputBytes)
                    : nameof(OfficeRemoteLoadOptions.MaxResponseBytes);

                return new ExcelLoadOptionsSnapshot(
                    options.SchemePolicy,
                    maxBytes,
                    byteLimitName,
                    isPackageSizeLimit,
                    remote.Timeout,
                    remote.UserAgent,
                    new Dictionary<string, string>(remote.Headers, StringComparer.OrdinalIgnoreCase),
                    NormalizeAllowedHosts(remote.AllowedHosts),
                    remote.AllowPrivateNetworkAddresses,
                    remote.MaxRedirects,
                    options.ValidateZipHeader,
                    new HashSet<string>(remote.AllowedContentTypes, StringComparer.OrdinalIgnoreCase),
                    options.Progress,
                    options.HttpMessageHandler);
            }
        }
    }
}

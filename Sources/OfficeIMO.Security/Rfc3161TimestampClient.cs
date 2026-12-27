using System.Net;
using System.Net.Http;
using System.Net.Sockets;
using System.Security.Cryptography;
using Org.BouncyCastle.Math;
using Org.BouncyCastle.Tsp;

namespace OfficeIMO.Security;

/// <summary>RFC 3161 client with caller-owned HTTP transport, endpoint, credentials and trust policy.</summary>
public sealed class Rfc3161TimestampClient {
    private readonly Func<byte[], CancellationToken, Task<byte[]>> _transport;
    private readonly CertificateValidationOptions _validation;
    private readonly int _maximumResponseBytes;

    /// <summary>
    /// Creates a client. The transport must POST the request as application/timestamp-query and return
    /// the application/timestamp-reply body, enforcing an HTTP response-size limit before buffering it.
    /// The client checks the response again and verifies nonce, imprint, signature, TSA profile and trust.
    /// </summary>
    /// <remarks>
    /// On .NET Framework, Windows may download missing issuer certificates for the trust check, because the platform cannot
    /// turn that off. Set <see cref="CertificateValidationOptions.DisableCertificateDownloads"/> to true explicitly to refuse
    /// the timestamp there instead.
    /// </remarks>
    public Rfc3161TimestampClient(Func<byte[], CancellationToken, Task<byte[]>> transport,
        CertificateValidationOptions? certificateValidation = null, int maxResponseBytes = 1024 * 1024) {
        _transport = transport ?? throw new ArgumentNullException(nameof(transport));
        _validation = certificateValidation ?? new CertificateValidationOptions();
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxResponseBytes);
        _maximumResponseBytes = maxResponseBytes;
    }

    /// <summary>Creates a client that tries ordered caller-owned transports when a TSA cannot be reached.</summary>
    /// <remarks>
    /// Connectivity, transient HTTP responses, I/O and timeout failures advance to the next transport. A returned response follows the normal
    /// RFC 3161 validation path. Each endpoint must enforce the response-size limit before buffering the reply.
    /// </remarks>
    public static Rfc3161TimestampClient CreateWithFailover(
        IEnumerable<Func<byte[], CancellationToken, Task<byte[]>>> transports,
        CertificateValidationOptions? certificateValidation = null,
        int maxResponseBytes = 1024 * 1024) {
        ArgumentNullException.ThrowIfNull(transports);
        var ordered = transports.ToArray();
        if (ordered.Length == 0 || ordered.Any(static transport => transport is null))
            throw new ArgumentException("Supply at least one transport, with no null entries.", nameof(transports));
        return new Rfc3161TimestampClient((request, token) => SendWithFailoverAsync(ordered, request, token),
            certificateValidation, maxResponseBytes);
    }

    private static async Task<byte[]> SendWithFailoverAsync(
        IReadOnlyList<Func<byte[], CancellationToken, Task<byte[]>>> transports,
        byte[] request,
        CancellationToken cancellationToken) {
        var failures = new List<Exception>();
        foreach (var transport in transports) {
            cancellationToken.ThrowIfCancellationRequested();
            try {
                return await transport((byte[])request.Clone(), cancellationToken).ConfigureAwait(false);
            } catch (Exception error) when (CanTryAnotherTransport(error)) {
                cancellationToken.ThrowIfCancellationRequested();
                failures.Add(error);
            }
        }
        throw new AggregateException("All timestamp transports failed.", failures);
    }

    private static bool CanTryAnotherTransport(Exception error) {
        if (error is HttpRequestException httpError) {
#if NET8_0_OR_GREATER
            if (httpError.StatusCode.HasValue)
                return (int)httpError.StatusCode.Value is 408 or 429 or 500 or 502 or 503 or 504;
            if (httpError.HttpRequestError is HttpRequestError.ConnectionError or HttpRequestError.NameResolutionError)
                return true;
#endif
            return httpError.InnerException is SocketException or IOException
                || httpError.InnerException is WebException web && IsTransientWebFailure(web.Status);
        }
        // Any cancellation counts as a transport timeout here: the caller's own cancellation is checked after the
        // catch and stops the sequence, and older runtimes report HttpClient timeouts as plain cancellation.
        return error is IOException or SocketException or TimeoutException or OperationCanceledException
            || error is WebException webError && IsTransientWebFailure(webError.Status);
    }

    // .NET Framework's HttpClientHandler wraps connection failures in a WebException. Trust, certificate and protocol
    // failures are not transient and stop the sequence.
    private static bool IsTransientWebFailure(WebExceptionStatus status) => status is WebExceptionStatus.ConnectFailure
        or WebExceptionStatus.NameResolutionFailure or WebExceptionStatus.ProxyNameResolutionFailure
        or WebExceptionStatus.Timeout or WebExceptionStatus.ConnectionClosed or WebExceptionStatus.ReceiveFailure
        or WebExceptionStatus.SendFailure or WebExceptionStatus.KeepAliveFailure or WebExceptionStatus.PipelineFailure;

    /// <summary>Requests a SHA-256 timestamp over the supplied bytes, returning a verified DER token.</summary>
    public async Task<byte[]> GetTimestampAsync(byte[] timestampedData, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(timestampedData);
        cancellationToken.ThrowIfCancellationRequested();
#if NET8_0_OR_GREATER
        byte[] digest = SHA256.HashData(timestampedData);
#else
        byte[] digest;
        using (SHA256 sha256 = SHA256.Create()) digest = sha256.ComputeHash(timestampedData);
#endif
        byte[] nonce = new byte[20];
        using (RandomNumberGenerator random = RandomNumberGenerator.Create()) random.GetBytes(nonce);
        var generator = new TimeStampRequestGenerator();
        generator.SetCertReq(true);
        TimeStampRequest request = generator.Generate("2.16.840.1.101.3.4.2.1", digest, new BigInteger(1, nonce));
        byte[] responseBytes = await _transport(request.GetEncoded(), cancellationToken).ConfigureAwait(false);
        cancellationToken.ThrowIfCancellationRequested();
        if (responseBytes is null) throw new CryptographicException("The timestamp transport returned no response.");
        SecurityLimits.EnsureBufferWithinLimit(responseBytes, _maximumResponseBytes, "maxResponseBytes");
        TimeStampToken token;
        try {
            var response = new TimeStampResponse(responseBytes);
            response.Validate(request);
            token = response.TimeStampToken ?? throw new CryptographicException("The TSA did not grant a timestamp.");
        } catch (TspException exception) {
            // A malformed or rejected response is a timestamp failure, reported as signing reports other CMS failures.
            throw new CryptographicException("The TSA response is not valid: " + exception.Message, exception);
        }
        byte[] encoded = token.GetEncoded();
        // Building the chain can download the issuers that the token's certificates name, so the token has to be sound first.
        var withoutChain = new CertificateValidationOptions { ValidateChain = false, VerificationTime = _validation.VerificationTime };
        withoutChain.ExtraCertificates.AddRange(_validation.ExtraCertificates);
        Rfc3161TimestampVerificationResult result = Rfc3161TimestampVerifier.Verify(encoded, timestampedData, withoutChain, _maximumResponseBytes);
        if (result.Status == SecurityValidationStatus.Invalid) throw InvalidToken(result);
        result = Rfc3161TimestampVerifier.Verify(encoded, timestampedData, _validation.ForSigning(), _maximumResponseBytes);
        return result.Status == SecurityValidationStatus.Valid ? encoded : throw InvalidToken(result);
    }

    private static CryptographicException InvalidToken(Rfc3161TimestampVerificationResult result) =>
        new("TSA token validation failed: " + string.Join("; ", result.Findings.Select(finding => finding.Message)));

    /// <summary>Synchronous adapter for CMS signing's timestamp callback.</summary>
    public byte[] GetTimestamp(byte[] timestampedData) =>
        // The transport may capture its invocation context before its first await.
        // Start it on the thread pool so a synchronous UI signer cannot block that context.
        Task.Run(() => GetTimestampAsync(timestampedData)).GetAwaiter().GetResult();
}

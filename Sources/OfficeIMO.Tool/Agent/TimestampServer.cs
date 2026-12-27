using System.Net;
using System.Net.Http.Headers;
using System.Net.Security;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using OfficeIMO.Security;

namespace OfficeIMO.Tool.Agent;

/// <summary>Requests signature timestamps from the one RFC 3161 server the caller named.</summary>
internal sealed class TimestampServer {
    private const int MaximumResponseBytes = 1024 * 1024;
    private static readonly TimeSpan Timeout = TimeSpan.FromSeconds(30);
    // A redirect would lead to a server nobody named, so it counts as a failed request.
    private static readonly HttpClient Http = new(new SocketsHttpHandler {
        AllowAutoRedirect = false, UseCookies = false, PooledConnectionLifetime = TimeSpan.FromMinutes(5),
        // Certificates can name addresses to download missing issuers from, which nobody named either.
        SslOptions = new SslClientAuthenticationOptions {
            CertificateChainPolicy = new X509ChainPolicy { DisableCertificateDownloads = true, RevocationMode = X509RevocationMode.NoCheck }
        }
    }) { Timeout = System.Threading.Timeout.InfiniteTimeSpan };

    private readonly Uri _address;
    private readonly CancellationToken _cancellationToken;
    private readonly Rfc3161TimestampClient _client;

    internal TimestampServer(Uri address, CertificateValidationOptions? trust, CancellationToken cancellationToken) {
        _address = address;
        _cancellationToken = cancellationToken;
        _client = new Rfc3161TimestampClient(SendAsync, trust, MaximumResponseBytes);
    }

    /// <summary>For signers that send the request themselves. They report the message of a failed request.</summary>
    internal Rfc3161TimestampClient Client => _client;

    /// <summary>Why the last request failed, in words that hold no text from the server.</summary>
    internal string? Failure { get; private set; }

    /// <summary>Reads a server address. User names and passwords in it are refused, because command lines are visible.</summary>
    internal static Uri ParseAddress(string value) =>
        Uri.TryCreate(value, UriKind.Absolute, out Uri? address) && address.Scheme is "http" or "https" && address.UserInfo.Length == 0
            ? address
            : throw new AgentUsageException("The timestamp server must be an http or https address without a user name or password.");

    internal byte[] GetTimestamp(byte[] signature) {
        Failure = null;
        try {
            return _client.GetTimestamp(signature);
        } catch (Exception exception) when (!_cancellationToken.IsCancellationRequested) {
            Failure = "The timestamp server " + _address.Host + " " + exception switch {
                HttpRequestException { StatusCode: { } status } => "answered with HTTP status " + (int)status,
                HttpRequestException or IOException => "can't be reached",
                OperationCanceledException => "didn't answer within 30 seconds",
                _ => "sent an answer that isn't a valid timestamp from an authority this computer trusts"
            } + ". Nothing was written.";
            throw;
        }
    }

    private async Task<byte[]> SendAsync(byte[] query, CancellationToken cancellationToken) {
        using var limit = CancellationTokenSource.CreateLinkedTokenSource(_cancellationToken, cancellationToken);
        limit.CancelAfter(Timeout);
        using var request = new HttpRequestMessage(HttpMethod.Post, _address) { Content = new ByteArrayContent(query) };
        request.Content.Headers.ContentType = new MediaTypeHeaderValue("application/timestamp-query");
        request.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/timestamp-reply"));
        using HttpResponseMessage response = await Http.SendAsync(request, HttpCompletionOption.ResponseHeadersRead, limit.Token).ConfigureAwait(false);
        if (response.StatusCode != HttpStatusCode.OK) {
            throw new HttpRequestException("The timestamp server " + _address.Host + " answered with HTTP status " + (int)response.StatusCode + ".", null, response.StatusCode);
        }
        await using Stream body = await response.Content.ReadAsStreamAsync(limit.Token).ConfigureAwait(false);
        using var answer = new MemoryStream();
        byte[] buffer = new byte[16 * 1024];
        for (int read; (read = await body.ReadAsync(buffer, limit.Token).ConfigureAwait(false)) > 0;) {
            if (answer.Length + read > MaximumResponseBytes) throw new CryptographicException("The timestamp answer is too large.");
            answer.Write(buffer, 0, read);
        }
        return answer.ToArray();
    }
}

using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Net.Security;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;

namespace OfficeIMO.Printing.Tests;

public sealed class IppAuthenticationTests {
    private static readonly NetworkCredential Mufasa = new("Mufasa", "Circle of Life");

    [Theory]
    [InlineData("MD5", "8ca523f5e9506fed4657c9700eebdbec")]
    [InlineData("SHA-256", "753927fa0e85d155564e2e272a28d1802ca10daf4496794697cf8db5856cb6c1")]
    public void DigestResponsesMatchTheRfc7616Examples(string algorithm, string expected) {
        IppChallenge challenge = IppChallenge.Parse(new[] {
            $"Digest realm=\"http-auth@example.org\", qop=\"auth, auth-int\", algorithm={algorithm}, " +
            "nonce=\"7ypf/xlj9XXwfDPEoM4URrv/xwf94BcCAzFZH4GiTo0v\", opaque=\"FQhe/qaU925kfnzjCev0ciny7QMkPqMAFRtzCUYo5tdS\""
        }).Single();

        string header = IppAuthenticator.Digest(challenge, Mufasa, "GET", "/dir/index.html", 1, "f2/wE4q74E6zIJEtWaHKaf5wv/H5QzzpXusqGemxURZJ");

        Assert.Contains($"response=\"{expected}\"", header);
        Assert.Contains("qop=auth, nc=00000001", header);
        Assert.Contains("opaque=\"FQhe/qaU925kfnzjCev0ciny7QMkPqMAFRtzCUYo5tdS\"", header);
    }

    [Fact]
    public void ParsesSeveralChallengesInOneHeader() {
        IReadOnlyList<IppChallenge> challenges = IppChallenge.Parse(new[] { "Basic realm=\"CUPS\", Digest realm=\"x, y\", nonce=\"n\\\"1\", qop=auth", "PeerCred" });

        Assert.Equal(new[] { "Basic", "Digest", "PeerCred" }, challenges.Select(challenge => challenge.Scheme));
        Assert.Equal("CUPS", challenges[0]["realm"]);
        Assert.Equal(("x, y", "n\"1", "auth"), (challenges[1]["realm"], challenges[1]["nonce"], challenges[1]["qop"]));
    }

    [Fact]
    public async Task AnswersADigestChallengeAndSendsTheAnswerUpFrontAfterwards() {
        var authorizations = new List<string?>();
        var handler = new ChallengingHandler(authorizations, request => request.Headers.Authorization is { Scheme: "Digest" },
            "Digest realm=\"printer\", nonce=\"abc\", qop=\"auth\", algorithm=SHA-256", "Basic realm=\"printer\"");
        using var client = new IppPrintClient(new Uri("ipp://printer.test/ipp/print"), handler,
            new IppPrintClientOptions { Authenticator = new IppAuthenticator(Mufasa, localScheduler: false, allowUnencrypted: true) });

        await client.ValidateJobAsync("application/pdf", new IppJobOptions());
        await client.ValidateJobAsync("application/pdf", new IppJobOptions());

        Assert.Equal(3, authorizations.Count);
        Assert.Null(authorizations[0]);
        // Over plain HTTP the stronger Digest challenge is answered and Basic is never used.
        Assert.StartsWith("Digest username=\"Mufasa\", realm=\"printer\", nonce=\"abc\", uri=\"/ipp/print\", algorithm=SHA-256", authorizations[1]);
        Assert.Contains("nc=00000002", authorizations[2]);
    }

    [Fact]
    public async Task KeepsCredentialsOffUnencryptedConnections() {
        var authorizations = new List<string?>();
        using var secure = new IppPrintClient(new Uri("ipps://printer.test/ipp/print"),
            new ChallengingHandler(authorizations, request => request.Headers.Authorization is { Scheme: "Basic" }, "Basic realm=\"printer\""),
            new IppPrintClientOptions { Authenticator = new IppAuthenticator(Mufasa, localScheduler: false) });
        await secure.ValidateJobAsync("application/pdf", new IppJobOptions());
        Assert.Equal("Basic " + Convert.ToBase64String(System.Text.Encoding.UTF8.GetBytes("Mufasa:Circle of Life")), authorizations[1]);

        using var plain = new IppPrintClient(new Uri("ipp://printer.test/ipp/print"),
            new ChallengingHandler(new List<string?>(), _ => false, "Basic realm=\"printer\""),
            new IppPrintClientOptions { Authenticator = new IppAuthenticator(Mufasa, localScheduler: false) });
        IppException error = await Assert.ThrowsAsync<IppException>(() => plain.ValidateJobAsync("application/pdf", new IppJobOptions()));
        Assert.Equal(PrinterFailureReason.EncryptionRequired, error.Reason);

        // Digest is refused over plain HTTP too, until the caller allows it.
        var sent = new List<string?>();
        using var digest = new IppPrintClient(new Uri("ipp://printer.test/ipp/print"),
            new ChallengingHandler(sent, _ => false, "Digest realm=\"printer\", nonce=\"abc\""),
            new IppPrintClientOptions { Authenticator = new IppAuthenticator(Mufasa, localScheduler: false) });
        error = await Assert.ThrowsAsync<IppException>(() => digest.ValidateJobAsync("application/pdf", new IppJobOptions()));
        Assert.Equal(PrinterFailureReason.EncryptionRequired, error.Reason);
        Assert.Equal([null], sent);
    }

    [Fact]
    public async Task ReportsRefusedCredentialsWithoutRetryingThem() {
        var authorizations = new List<string?>();
        using var client = new IppPrintClient(new Uri("ipp://printer.test/ipp/print"),
            new ChallengingHandler(authorizations, _ => false, "Digest realm=\"printer\", nonce=\"abc\""),
            new IppPrintClientOptions { Authenticator = new IppAuthenticator(Mufasa, localScheduler: false, allowUnencrypted: true) });

        IppException error = await Assert.ThrowsAsync<IppException>(() => client.ValidateJobAsync("application/pdf", new IppJobOptions()));

        Assert.Contains("did not accept the supplied credentials", error.Message);
        Assert.Equal(2, authorizations.Count);
    }

    [Fact]
    public void JudgesEachRefusalByTheAnswerItsRequestSent() {
        var authenticator = new IppAuthenticator(Mufasa, localScheduler: false, allowUnencrypted: true);
        var uri = new Uri("http://printer.test/ipp/print");
        string[] challenge = ["Digest realm=\"printer\", nonce=\"abc\", qop=\"auth\""];
        // Two requests leave before any challenge was answered and both receive a 401.
        Assert.Null(authenticator.Authorization(uri, out IppChallenge? first));
        Assert.Null(authenticator.Authorization(uri, out IppChallenge? second));
        Assert.True(authenticator.Accept(challenge, uri, first, out _));
        Assert.Contains("nc=00000001", authenticator.Authorization(uri, out _));
        // The late 401 carries the same nonce, so its answer continues the count instead of replaying nc=00000001.
        Assert.True(authenticator.Accept(challenge, uri, second, out _));
        Assert.Contains("nc=00000002", authenticator.Authorization(uri, out _));

        // A request that sent the Digest answer and is challenged again was refused.
        Assert.NotNull(authenticator.Authorization(uri, out IppChallenge? answered));
        Assert.False(authenticator.Accept(challenge, uri, answered, out IppRefusal refusal));
        Assert.Equal(PrinterFailureReason.AuthenticationRequired, refusal.Reason);
    }

    [Fact]
    public async Task AsksForCredentialsWhenNoneWereSupplied() {
        using var client = new IppPrintClient(new Uri("ipp://printer.test/ipp/print"),
            new ChallengingHandler(new List<string?>(), _ => false, "Digest realm=\"printer\", nonce=\"abc\""),
            new IppPrintClientOptions { Authenticator = new IppAuthenticator(null, localScheduler: false) });

        IppException error = await Assert.ThrowsAsync<IppException>(() => client.ValidateJobAsync("application/pdf", new IppJobOptions()));

        Assert.Contains("PrintServiceOptions.Credentials", error.Message);
    }

    [Fact]
    public async Task AnswersTheLocalSchedulerWithItsCertificateOrThePeerUserName() {
        string certificate = Path.Combine(Path.GetTempPath(), "officeimo-cups-cert-" + Guid.NewGuid().ToString("N"));
        File.WriteAllText(certificate, "0123ABCDEF\n");
        try {
            var authorizations = new List<string?>();
            using var local = new IppPrintClient(new Uri("ipp://localhost/printers/queue"),
                new ChallengingHandler(authorizations, request => request.Headers.Authorization is not null, "Basic realm=\"CUPS\"", "Local trc=\"y\"", "PeerCred"),
                new IppPrintClientOptions { Authenticator = new IppAuthenticator(null, localScheduler: true) { CertificatePaths = new[] { certificate } } });
            await local.ValidateJobAsync("application/pdf", new IppJobOptions());
            Assert.Equal("Local 0123ABCDEF", authorizations[1]);

            authorizations.Clear();
            using var peer = new IppPrintClient(new Uri("ipp://localhost/printers/queue"),
                new ChallengingHandler(authorizations, request => request.Headers.Authorization is not null, "Local trc=\"y\"", "PeerCred"),
                new IppPrintClientOptions { Authenticator = new IppAuthenticator(null, localScheduler: true) { CertificatePaths = new[] { certificate + ".missing" } } });
            await peer.ValidateJobAsync("application/pdf", new IppJobOptions());
            Assert.Equal("PeerCred " + Environment.UserName, authorizations[1]);
        } finally {
            File.Delete(certificate);
        }
    }

    [Fact]
    public void TrustsAnUntrustedCertificateOnlyWhenItsFingerprintIsPinned() {
        using var key = RSA.Create(2048);
        var request = new CertificateRequest("CN=printer.test", key, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1);
        using X509Certificate2 certificate = request.CreateSelfSigned(DateTimeOffset.UtcNow.AddDays(-1), DateTimeOffset.UtcNow.AddDays(1));
        string fingerprint = IppCertificateCheck.Fingerprint(certificate);

        var unpinned = new IppCertificateCheck(Array.Empty<string>());
        Assert.False(unpinned.Validate(certificate, SslPolicyErrors.RemoteCertificateChainErrors));
        Assert.Equal(fingerprint, unpinned.RefusedFingerprint);

        // Pins are accepted with or without separators and in either case.
        var pinned = new IppCertificateCheck(new[] { IppCertificateCheck.Normalize(fingerprint.Replace(":", string.Empty).ToLowerInvariant()) });
        Assert.True(pinned.Validate(certificate, SslPolicyErrors.RemoteCertificateChainErrors | SslPolicyErrors.RemoteCertificateNameMismatch));
        Assert.True(new IppCertificateCheck(Array.Empty<string>()).Validate(certificate, SslPolicyErrors.None));
        Assert.Throws<ArgumentException>(() => IppCertificateCheck.Normalize("AB:CD"));
    }

    /// <summary>Answers 401 with the given challenges until <paramref name="accepted"/> passes, recording each Authorization header.</summary>
    private sealed class ChallengingHandler : HttpMessageHandler {
        private readonly List<string?> _authorizations;
        private readonly Func<HttpRequestMessage, bool> _accepted;
        private readonly string[] _challenges;

        public ChallengingHandler(List<string?> authorizations, Func<HttpRequestMessage, bool> accepted, params string[] challenges) {
            _authorizations = authorizations;
            _accepted = accepted;
            _challenges = challenges;
        }

        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken) {
            _authorizations.Add(request.Headers.Authorization?.ToString());
            byte[] body = await request.Content!.ReadAsByteArrayAsync(cancellationToken);
            if (!_accepted(request)) {
                var refused = new HttpResponseMessage(HttpStatusCode.Unauthorized);
                foreach (string challenge in _challenges) refused.Headers.TryAddWithoutValidation("WWW-Authenticate", challenge);
                return refused;
            }
            IppMessage received = IppCodec.Decode(body, body.Length, null, out _);
            var reply = new IppMessage(received.VersionMajor, received.VersionMinor, 0, received.RequestId);
            reply.AddGroup(IppGroupTag.Operation)
                .Add("attributes-charset", IppValue.OfString(IppValueTag.Charset, "utf-8"))
                .Add("attributes-natural-language", IppValue.OfString(IppValueTag.NaturalLanguage, "en"));
            var content = new ByteArrayContent(IppCodec.Encode(reply));
            content.Headers.ContentType = new MediaTypeHeaderValue("application/ipp");
            return new HttpResponseMessage(HttpStatusCode.OK) { Content = content };
        }
    }
}

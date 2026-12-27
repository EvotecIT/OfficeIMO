using System.Net;
using System.Net.Sockets;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;
using OfficeIMO.Pdf;
using OfficeIMO.Security;
using OfficeIMO.Tool.Agent;
using OfficeIMO.Tool.Commands.Pdf;
using Org.BouncyCastle.Asn1;
using Org.BouncyCastle.Cms;
using Org.BouncyCastle.Crypto.Operators;
using Org.BouncyCastle.Security;
using Org.BouncyCastle.Tsp;
using Org.BouncyCastle.Utilities.Collections;
using Xunit;

namespace OfficeIMO.Tool.Tests;

/// <summary>Visible and timestamped signatures. Certificates and the timestamp authority exist only for a test.</summary>
public sealed class PdfSigningCommandTests : IDisposable {
    private const string Secret = "certificate-secret";
    private readonly string _root = Directory.CreateTempSubdirectory("officeimo-pdf-sign-").FullName;
    private readonly string _password = "OFFICEIMO_PDF_SIGN_" + Guid.NewGuid().ToString("N");
    private readonly string _certificate, _source;

    public PdfSigningCommandTests() {
        Environment.SetEnvironmentVariable(_password, Secret);
        _certificate = File("signer.pfx");
        _source = File("source.pdf");
        PdfEditCommandTests.WriteCertificate(_certificate, Secret);
        PdfDocument document = PdfDocument.Create(d => {
            for (int page = 1; page <= 2; page++) d.Page(p => p.Size(OfficeLength.Points(400), OfficeLength.Points(500)));
        });
        document = PdfDocument.Load(document.ToBytes());
        document.Pages.RotateBy(90);
        document.Save(_source);
    }

    public void Dispose() {
        Environment.SetEnvironmentVariable(_password, null);
        Directory.Delete(_root, recursive: true);
    }

    [Fact]
    public async Task SigningChecksTheCertificateSizeBeforeOpeningItsKeys() {
        var service = new OfficeImoAgentService(new AgentPathPolicy([_root]), pdfPasswordEnvironmentVariables: [_password]);
        string output = File("oversize.pdf");
        var settings = new PdfWorkflowSettings { MaxInputBytes = new FileInfo(_certificate).Length - 1 };
        var signing = new PdfSigningSettings { Certificate = _certificate, CertificatePasswordEnvironmentVariable = _password };
        AgentUsageException error = await Assert.ThrowsAsync<AgentUsageException>(() => service.SignPdfAsync(_source, output, signing, settings));
        Assert.Contains("certificate", error.Message);
        Assert.Contains("maxInputBytes", error.Message);
        Assert.False(System.IO.File.Exists(output));
    }

    [Fact]
    public async Task EverySignerCanShowASignatureAndEarlierOnesStayValid() {
        using var authority = new TimestampAuthority();
        string first = File("first.pdf"), second = File("second.pdf"), third = File("third.pdf"), picture = File("picture.png");
        await System.IO.File.WriteAllBytesAsync(picture, Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="));
        Assert.Equal(0, (await Sign(_source, first, "--position", "top-left", "--reason", "Approved\nafter review", "--image", picture)).Exit);
        Assert.Equal(0, (await Sign(first, second, "--page", "last", "--position", "72,120.5")).Exit);
        AgentPdfWorkflowResult stamped = await Service(authority).SignPdfAsync(second, third, new PdfSigningSettings {
            Certificate = _certificate, CertificatePasswordEnvironmentVariable = _password, Page = "1", TimestampServer = authority.Address
        }, new PdfWorkflowSettings(), timestampTrust: Trust);
        Assert.True(stamped.Succeeded, stamped.Summary);
        Assert.Equal(1, authority.Requests);

        PdfDocument signed = PdfDocument.Load(third);
        var report = signed.Security.ValidateSignatures(Validator);
        Assert.Equal(3, report.SignatureCount);
        Assert.True(report.IsStructurallyValid && report.MathematicalSignaturesVerified && report.DigestVerified);
        Assert.Equal(PdfPadesLevel.BaselineT, Assert.Single(report.Signatures, item => item.CryptographicResult!.TimestampStatus == PdfCryptographicValidationStatus.Valid).PadesLevel);

        // Each signature is where it was asked for on the page as displayed, which is turned by 90 degrees here.
        (int, double, double)[] places = signed.Inspect().FormFields.SelectMany(field => field.Widgets).Select(widget => {
            PdfPageLayoutInfo page = signed.GetPageLayouts()[widget.PageNumber!.Value - 1];
            PdfSelectionQuad shown = page.MapUserSpaceRectangleToVisual(widget.X1, widget.Y1, widget.X2, widget.Y2);
            return (page.PageNumber, Math.Round(shown.TopLeft.X, 1), Math.Round(shown.TopLeft.Y, 1));
        }).Order().ToArray();
        Assert.Equal([(1, 36, 36), (1, 264, 300), (2, 72, 120.5)], places);
    }

    [Theory]
    [InlineData("--position", "bottom-right", "Another signature")]
    [InlineData("--position", "380,10", "doesn't fit")]
    [InlineData("--page", "3", "2 page(s)")]
    [InlineData("--image", "signer.pfx", "image can't be used")]
    [InlineData("--image", "empty.jpg", "size can't be read")]
    public async Task AVisibleSignatureThatWouldNotShowProperlyIsRefused(string option, string value, string reason) {
        string signed = File("signed.pdf"), refused = File("refused.pdf");
        await System.IO.File.WriteAllBytesAsync(File("empty.jpg"), [0xFF, 0xD8, 0xFF, 0xD9]);
        Assert.Equal(0, (await Sign(_source, signed, "--page", "1")).Exit);

        var result = option == "--image" ? await Sign(_source, refused, option, File(value)) : await Sign(signed, refused, option, value);

        Assert.Equal((int)OfficeImoToolExitCode.Usage, result.Exit);
        Assert.Contains(reason, result.Error);
        Assert.False(System.IO.File.Exists(refused));
    }

    [Fact]
    public async Task WithoutATrustedTimestampNothingIsWritten() {
        using var authority = new TimestampAuthority();
        string output = File("refused.pdf");
        async Task Refused(string address, string reason) {
            var result = await Sign(_source, output, "--timestamp-server", address);
            Assert.NotEqual(0, result.Exit);
            Assert.Contains(reason, result.Error);
            Assert.False(System.IO.File.Exists(output));
        }

        // The authority of this test isn't one that the computer trusts.
        await Refused(authority.Address, "trusts");
        Assert.Equal(1, authority.Requests);
        // The redirect leads to the working address, which isn't the one that was named.
        await Refused(authority.Address + "moved", "HTTP status 302");
        Assert.Equal(1, authority.Requests);
        await Refused(authority.Address.Replace("http://", "http://user:secret@", StringComparison.Ordinal), "without a user name");
        authority.Dispose();
        await Refused(authority.Address, "can't be reached");
    }

    [Fact]
    public async Task McpSignsVisiblyAndContactsOnlyAnAdmittedTimestampServer() {
        using var admitted = new TimestampAuthority();
        using var other = new TimestampAuthority();
        using var timeout = new CancellationTokenSource(TimeSpan.FromMinutes(2));
        await using McpTestServer server = await McpTestServer.StartAsync(new StdioClientTransportOptions {
            Name = "officeimo-pdf-sign-test", Command = "dotnet", WorkingDirectory = _root,
            Arguments = [typeof(OfficeImoToolApp).Assembly.Location, "mcp", "serve", "--stdio", "--pdf-password-env", _password, "--pdf-timestamp-server", admitted.Address],
            EnvironmentVariables = new Dictionary<string, string?> { [AgentPathPolicy.AllowedRootsEnvironmentVariable] = _root, [_password] = Secret }
        }, timeout.Token);
        async Task<CallToolResult> Call(string output, string name, string value) => await server.Client.CallToolAsync("officeimo_sign_pdf",
            new Dictionary<string, object?> {
                ["path"] = _source, ["outputPath"] = File(output), ["certificatePath"] = _certificate,
                ["certificatePasswordEnvironmentVariable"] = _password, [name] = value
            }, cancellationToken: timeout.Token);

        Assert.NotEqual(true, (await Call("visible.pdf", "position", "top-right")).IsError);
        Assert.Single(PdfDocument.Load(File("visible.pdf")).Inspect().FormFields.SelectMany(field => field.Widgets));
        Assert.True((await Call("refused.pdf", "timestampServer", other.Address)).IsError);
        await Call("untrusted.pdf", "timestampServer", admitted.Address);
        Assert.Equal((1, 0), (admitted.Requests, other.Requests));
        Assert.False(System.IO.File.Exists(File("refused.pdf")) || System.IO.File.Exists(File("untrusted.pdf")));
    }

    private static CertificateValidationOptions Trust => new() { ChainEvaluator = static (_, _) => true };
    private static PdfCmsSignatureCryptographyProvider Validator => new(OfficeSecurityProvider.Default, new CmsVerificationOptions { CertificateValidation = Trust });
    private string File(string name) => Path.Combine(_root, name);
    private OfficeImoAgentService Service(TimestampAuthority authority) => new(new AgentPathPolicy([_root]),
        pdfPasswordEnvironmentVariables: [_password], pdfTimestampServers: [authority.Address]);

    private async Task<(int Exit, string Error)> Sign(string source, string output, params string[] options) {
        using var result = new StringWriter();
        using var error = new StringWriter();
        int exit = await PdfCommand.RunAsync(["sign", source, "--output", output, "--certificate", _certificate, "--certificate-password-env", _password, .. options], result, error);
        return (exit, error.ToString());
    }

    /// <summary>An RFC 3161 authority on this computer. Its certificate is made for the test and trusted by nobody.</summary>
    internal sealed class TimestampAuthority : IDisposable {
        private readonly HttpListener _listener = new();
        private readonly X509Certificate2 _certificate;
        private int _requests;

        internal TimestampAuthority() {
            using (var probe = new TcpListener(IPAddress.Loopback, 0)) {
                probe.Start();
                Address = "http://localhost:" + ((IPEndPoint)probe.LocalEndpoint).Port + "/";
            }
            using RSA rsa = RSA.Create(2048);
            var request = new CertificateRequest("CN=OfficeIMO Test Timestamp Authority", rsa, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1);
            request.CertificateExtensions.Add(new X509KeyUsageExtension(X509KeyUsageFlags.DigitalSignature, true));
            request.CertificateExtensions.Add(new X509EnhancedKeyUsageExtension(new OidCollection { new Oid("1.3.6.1.5.5.7.3.8") }, true));
            _certificate = request.CreateSelfSigned(DateTimeOffset.UtcNow.AddMinutes(-5), DateTimeOffset.UtcNow.AddDays(1));
            _listener.Prefixes.Add(Address);
            _listener.Start();
            _ = ServeAsync();
        }

        internal string Address { get; }
        internal int Requests => Volatile.Read(ref _requests);

        public void Dispose() { _listener.Close(); _certificate.Dispose(); }

        private async Task ServeAsync() {
            while (true) {
                HttpListenerContext context;
                try { context = await _listener.GetContextAsync(); }
                catch (Exception exception) when (exception is HttpListenerException or ObjectDisposedException or InvalidOperationException) { return; }
                if (context.Request.Url!.AbsolutePath == "/moved") {
                    context.Response.Redirect(Address);
                } else {
                    Interlocked.Increment(ref _requests);
                    using var query = new MemoryStream();
                    await context.Request.InputStream.CopyToAsync(query);
                    byte[] answer = Answer(query.ToArray());
                    context.Response.ContentType = "application/timestamp-reply";
                    await context.Response.OutputStream.WriteAsync(answer);
                }
                context.Response.Close();
            }
        }

        private byte[] Answer(byte[] query) {
            using RSA rsa = _certificate.GetRSAPrivateKey()!;
            var certificate = DotNetUtilities.FromX509Certificate(_certificate);
            var signer = new SignerInfoGeneratorBuilder().Build(
                new Asn1SignatureFactory("SHA256WITHRSA", DotNetUtilities.GetRsaKeyPair(rsa).Private), certificate);
            var tokens = new TimeStampTokenGenerator(signer, Asn1DigestFactory.Get("SHA256"), new DerObjectIdentifier("1.3.6.1.4.1.59069.1.1"), true);
            tokens.SetCertificates(CollectionUtilities.CreateStore(new[] { certificate }));
            return new TimeStampResponseGenerator(tokens, TspAlgorithms.Allowed)
                .Generate(new TimeStampRequest(query), Org.BouncyCastle.Math.BigInteger.One, DateTime.UtcNow).GetEncoded();
        }
    }
}

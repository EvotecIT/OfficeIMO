using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text.Json;
using OfficeIMO.Provenance;
using OfficeIMO.Security;
using OfficeIMO.Tool.Commands.Provenance;
using Xunit;

namespace OfficeIMO.Tool.Tests;

public sealed partial class ProvenanceCommandTests {
    private static string WritePicture(TestDirectory scope) {
        string path = Path.Combine(scope.Path, "new.png");
        File.WriteAllBytes(path, Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="));
        return path;
    }

    [Fact]
    public async Task SignKeepsTheCredentialOfTheParentAndStatesOnlyNamedActions() {
        using var scope = new TestDirectory();
        string variable = "OFFICEIMO_SIGN_" + Guid.NewGuid().ToString("N"), certificate = Path.Combine(scope.Path, "signer.pfx");
        Environment.SetEnvironmentVariable(variable, "secret");
        try {
            WriteSigner(certificate, "secret", "1.3.6.1.5.5.7.3.36");
            string input = WritePicture(scope), first = Path.Combine(scope.Path, "first.png"), second = Path.Combine(scope.Path, "second.png");
            Task<ToolResult> Sign(string source, string output, params string[] options) =>
                RunAsync(["provenance", "sign", source, "--output", output, "--certificate", certificate, "--certificate-password-env", variable, .. options]);

            ToolResult created = await Sign(input, first, "--source-type", "digital-capture");
            Assert.True(created.ExitCode == 0, created.Error + created.Output);
            using (JsonDocument json = JsonDocument.Parse(created.Output)) {
                Assert.Equal("officeimo.provenance.signing.v1", json.RootElement.GetProperty("schema").GetString());
                Assert.Equal("Signed", json.RootElement.GetProperty("status").GetString());
            }
            ToolResult derived = await Sign(first, second, "--parent", first, "--action", "resized", "--action", "edited-metadata");
            Assert.True(derived.ExitCode == 0, derived.Error + derived.Output);
            OfficeC2paManifestSummary manifest = Assert.Single(OfficeProvenanceInspector.Inspect(File.ReadAllBytes(second), second).Evidence).Manifest!;
            Assert.Equal(2, manifest.ManifestCount);
            Assert.Equal(["c2pa.opened", "c2pa.resized", "c2pa.edited.metadata"], manifest.Actions.Select(static action => action.Action));
            // Nobody named an authority to trust, and everything else about the credential is right.
            Assert.Equal(OfficeProvenanceVerificationStatus.Untrusted, new OfficeC2paVerifier().Verify(second).Status);

            // Nothing is written when the credential would be lost, the file exists or the claim is incomplete.
            string refused = Path.Combine(scope.Path, "refused.png");
            Assert.Equal((int)OfficeImoToolExitCode.UnsupportedInput, (await Sign(first, refused, "--source-type", "digital-capture")).ExitCode);
            Assert.Equal((int)OfficeImoToolExitCode.Usage, (await Sign(input, refused)).ExitCode);
            Assert.Equal((int)OfficeImoToolExitCode.Usage, (await Sign(input, refused, "--source-type", "guessed")).ExitCode);
            Assert.Equal((int)OfficeImoToolExitCode.OutputFailed, (await Sign(input, first, "--source-type", "digital-capture")).ExitCode);
            Assert.Equal((int)OfficeImoToolExitCode.InputNotFound, (await Sign(input, refused, "--parent", refused)).ExitCode);
            // Neither the input nor the parent can be the output, also not under another name.
            byte[] source = File.ReadAllBytes(input), parent = File.ReadAllBytes(first);
            Assert.Equal((int)OfficeImoToolExitCode.Usage, (await Sign(input, input, "--source-type", "digital-capture", "--force")).ExitCode);
            Assert.Equal((int)OfficeImoToolExitCode.Usage, (await Sign(input, first, "--parent", first, "--force")).ExitCode);
            if (!OperatingSystem.IsWindows()) {
                string link = Directory.CreateSymbolicLink(scope.Path + "-link", scope.Path).FullName;
                try {
                    Assert.Equal((int)OfficeImoToolExitCode.Usage, (await Sign(input, Path.Combine(link, "new.png"), "--source-type", "digital-capture", "--force")).ExitCode);
                } finally { Directory.Delete(link); }
            }
            Assert.Equal(source, File.ReadAllBytes(input));
            Assert.Equal(parent, File.ReadAllBytes(first));
            Environment.SetEnvironmentVariable(variable, "wrong");
            ToolResult locked = await Sign(input, refused, "--source-type", "digital-capture");
            Assert.Equal((int)OfficeImoToolExitCode.Usage, locked.ExitCode);
            Assert.DoesNotContain("wrong", locked.Error);
            Assert.False(File.Exists(refused));
        } finally { Environment.SetEnvironmentVariable(variable, null); }
    }

    [Fact]
    public async Task SignContactsOnlyTheNamedTimestampServer() {
        using var scope = new TestDirectory();
        using var authority = new PdfSigningCommandTests.TimestampAuthority();
        string certificate = Path.Combine(scope.Path, "signer.pfx"), input = WritePicture(scope);
        WriteSigner(certificate, null, "1.3.6.1.5.5.7.3.36");
        async Task<(int Exit, string Output)> Sign(string name, params string[] options) {
            using var output = new StringWriter();
            using var error = new StringWriter();
            int exit = await ProvenanceSigning.RunAsync(ProvenanceArguments.Parse(["sign", input, "--output", Path.Combine(scope.Path, name), "--certificate", certificate,
                "--source-type", "digital-capture", .. options]), output, error, new CertificateValidationOptions { ChainEvaluator = static (_, _) => true });
            return (exit, output.ToString() + error);
        }

        Assert.Equal(0, (await Sign("plain.png")).Exit);
        Assert.Equal(0, authority.Requests);
        (int exit, string message) = await Sign("stamped.png", "--timestamp-server", authority.Address);
        Assert.True(exit == 0, message);
        Assert.Equal(1, authority.Requests);
        // A redirect leads to a server that nobody named.
        (exit, message) = await Sign("moved.png", "--timestamp-server", authority.Address + "moved");
        Assert.Equal((int)OfficeImoToolExitCode.OperationFailed, exit);
        Assert.Contains("HTTP status 302", message);
        Assert.Equal(1, authority.Requests);
        Assert.False(File.Exists(Path.Combine(scope.Path, "moved.png")));
        Assert.Equal((int)OfficeImoToolExitCode.Usage, (await RunAsync(["provenance", "sign", input, "--output", Path.Combine(scope.Path, "address.png"), "--certificate", certificate,
            "--source-type", "digital-capture", "--timestamp-server", authority.Address.Replace("http://", "http://user:secret@", StringComparison.Ordinal)])).ExitCode);

        // A failure leaves the file that --force would replace, and nothing else.
        string[] files = Directory.GetFiles(scope.Path).Order().ToArray();
        byte[] before = File.ReadAllBytes(Path.Combine(scope.Path, "plain.png"));
        (exit, _) = await Sign("plain.png", "--timestamp-server", authority.Address + "moved", "--force");
        Assert.Equal((int)OfficeImoToolExitCode.OperationFailed, exit);
        Assert.Equal(before, File.ReadAllBytes(Path.Combine(scope.Path, "plain.png")));
        Assert.Equal(files, Directory.GetFiles(scope.Path).Order());
    }

    /// <summary>Writes a certificate made for this test. No certificate store is involved.</summary>
    private static void WriteSigner(string path, string? password, string usage) {
        using ECDsa key = ECDsa.Create(ECCurve.NamedCurves.nistP256);
        var request = new CertificateRequest("CN=OfficeIMO Provenance Command Test", key, HashAlgorithmName.SHA256);
        request.CertificateExtensions.Add(new X509KeyUsageExtension(X509KeyUsageFlags.DigitalSignature, true));
        request.CertificateExtensions.Add(new X509EnhancedKeyUsageExtension(new OidCollection { new Oid(usage) }, false));
        using X509Certificate2 certificate = request.CreateSelfSigned(DateTimeOffset.UtcNow.AddDays(-1), DateTimeOffset.UtcNow.AddDays(1));
        File.WriteAllBytes(path, certificate.Export(X509ContentType.Pfx, password));
    }
}

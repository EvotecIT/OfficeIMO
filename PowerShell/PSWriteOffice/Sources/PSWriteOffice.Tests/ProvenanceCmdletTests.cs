using System.Collections;
using System.Management.Automation;
using System.Management.Automation.Runspaces;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using OfficeIMO.Provenance;
using PSWriteOffice.Cmdlets.Security;

namespace PSWriteOffice.Tests;

[Collection(PowerShellRunspaceCollection.Name)]
public sealed class ProvenanceCmdletTests {
    [Fact]
    public void PathsExpandWildcardsAndPreserveLiteralFileInfoNames() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-provenance-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string first = Path.Combine(directory, "press[1].txt");
            string second = Path.Combine(directory, "press[2].txt");
            File.WriteAllText(first, "First source");
            File.WriteAllText(second, "Second source");
            using var runspace = CreateRunspace();
            using var shell = PowerShell.Create();
            shell.Runspace = runspace;
            shell.AddCommand("Get-OfficeDocumentProvenance").AddParameter("Path", Path.Combine(directory, "*.txt"));
            Assert.Equal(2, shell.Invoke().Count);
            Assert.False(shell.HadErrors, string.Join(Environment.NewLine, shell.Streams.Error));
            shell.Commands.Clear();
            shell.AddCommand("Get-OfficeDocumentProvenance").AddParameter("LiteralPath", new[] { first, second });
            Assert.Equal(2, shell.Invoke().Count);
            Assert.False(shell.HadErrors, string.Join(Environment.NewLine, shell.Streams.Error));
            shell.Commands.Clear();
            shell.AddCommand("Get-OfficeDocumentProvenance");
            Assert.Equal(2, shell.Invoke(new[] { new FileInfo(first), new FileInfo(second) }).Count);
            Assert.False(shell.HadErrors, string.Join(Environment.NewLine, shell.Streams.Error));
            Assert.Equal("First source", File.ReadAllText(first));
            Assert.Equal("Second source", File.ReadAllText(second));
        } finally { Directory.Delete(directory, true); }
    }

    [Fact]
    public void TypedAndNestedHashtablePoliciesControlActualTextInspection() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-provenance-" + Guid.NewGuid().ToString("N") + ".txt");
        File.WriteAllText(path, "Hidden\u200b text");
        try {
            using var runspace = CreateRunspace();
            using var shell = PowerShell.Create();
            shell.Runspace = runspace;
            shell.AddCommand("New-OfficeDocumentProvenanceOptions").AddParameter("NoTextIntegrity")
                .AddParameter("MaxAssetBytes", 1024L).AddParameter("MaxManifestBytes", 1024L)
                .AddParameter("VerificationTimeoutSeconds", 60);
            var policy = Assert.IsType<OfficeProvenanceAssessmentOptions>(Assert.Single(shell.Invoke()).BaseObject);
            Assert.False(shell.HadErrors, string.Join(Environment.NewLine, shell.Streams.Error));
            Assert.Equal(1024L, policy.Structural.MaxAssetBytes);
            Assert.Equal(TimeSpan.FromSeconds(60), policy.Verification.Timeout);
            Assert.False(policy.Verification.AllowNetworkAccess);
            shell.Commands.Clear();
            shell.AddCommand("Get-OfficeDocumentProvenance").AddParameter("LiteralPath", path).AddParameter("Options", policy);
            var disabledResults = shell.Invoke();
            Assert.False(shell.HadErrors, string.Join(Environment.NewLine, shell.Streams.Error));
            var disabled = Assert.IsType<OfficeProvenanceAssessmentReport>(Assert.Single(disabledResults).BaseObject);
            Assert.Equal(OfficeProvenanceCheckStatus.Disabled, disabled.TextIntegrityStatus);
            Assert.Equal(OfficeProvenanceVerificationStatus.NotPresent, disabled.Verification?.Status);
            shell.Commands.Clear();
            shell.AddCommand("Get-OfficeDocumentProvenance").AddParameter("LiteralPath", path).AddParameter("Options", new Hashtable {
                ["Structural"] = new Hashtable { ["MaxAssetBytes"] = 1024L, ["MaxManifestBytes"] = 1024L },
                ["TextIntegrity"] = new Hashtable { ["MaxFindings"] = 1 }
            });
            var inspectedResults = shell.Invoke();
            Assert.False(shell.HadErrors, string.Join(Environment.NewLine, shell.Streams.Error));
            var inspected = Assert.IsType<OfficeProvenanceAssessmentReport>(Assert.Single(inspectedResults).BaseObject);
            Assert.False(shell.HadErrors, string.Join(Environment.NewLine, shell.Streams.Error));
            Assert.Equal(OfficeProvenanceCheckStatus.Completed, inspected.TextIntegrityStatus);
            Assert.NotNull(inspected.TextIntegrity);
            Assert.NotEmpty(inspected.TextIntegrity!.Findings);
            shell.Commands.Clear();
            shell.AddCommand("Get-OfficeDocumentProvenance").AddParameter("LiteralPath", path)
                .AddParameter("Options", new Hashtable { ["Structural"] = new Hashtable { ["UnknownLimit"] = 1 } });
            Assert.ThrowsAny<ParameterBindingException>(() => shell.Invoke());
            Assert.Equal("Hidden\u200b text", File.ReadAllText(path));
        } finally { File.Delete(path); }
    }

    [Fact]
    public void PolicyTrustPathsUsePowerShellLocationWithoutChangingRemotePolicy() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-provenance-policy-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            using var runspace = CreateRunspace();
            runspace.SessionStateProxy.Path.SetLocation(directory);
            using var shell = PowerShell.Create();
            shell.Runspace = runspace;
            shell.AddCommand("New-OfficeDocumentProvenanceOptions")
                .AddParameter("TrustAnchorsPath", "anchors[1].pem")
                .AddParameter("AllowedListPath", "allowed.pem")
                .AddParameter("TrustConfigurationPath", "trust.json");
            var policy = Assert.IsType<OfficeProvenanceAssessmentOptions>(Assert.Single(shell.Invoke()).BaseObject);
            Assert.False(shell.HadErrors, string.Join(Environment.NewLine, shell.Streams.Error));
            Assert.Equal(Path.Combine(directory, "anchors[1].pem"), policy.Verification.TrustAnchorsPath);
            Assert.Equal(Path.Combine(directory, "allowed.pem"), policy.Verification.AllowedListPath);
            Assert.Equal(Path.Combine(directory, "trust.json"), policy.Verification.TrustConfigurationPath);
            shell.Commands.Clear();
            const string remote = "https://example.invalid/trust.pem";
            shell.AddCommand("New-OfficeDocumentProvenanceOptions").AddParameter("TrustAnchorsPath", remote);
            var remotePolicy = Assert.IsType<OfficeProvenanceAssessmentOptions>(Assert.Single(shell.Invoke()).BaseObject);
            Assert.False(shell.HadErrors, string.Join(Environment.NewLine, shell.Streams.Error));
            Assert.Equal(remote, remotePolicy.Verification.TrustAnchorsPath);
            Assert.False(remotePolicy.Verification.AllowNetworkAccess);
        } finally { Directory.Delete(directory); }
    }

    [Fact]
    public void SigningKeepsTheParentCredentialAndLeavesOtherFilesAlone() {
        string directory = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "officeimo-provenance-sign-" + Guid.NewGuid().ToString("N"))).FullName;
        try {
            File.WriteAllBytes(Path.Combine(directory, "new.png"), Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="));
            // The certificate and its key exist only in memory.
            using ECDsa key = ECDsa.Create(ECCurve.NamedCurves.nistP256);
            var request = new CertificateRequest("CN=PSWriteOffice Test", key, HashAlgorithmName.SHA256);
            request.CertificateExtensions.Add(new X509KeyUsageExtension(X509KeyUsageFlags.DigitalSignature, true));
            request.CertificateExtensions.Add(new X509EnhancedKeyUsageExtension(new OidCollection { new Oid("1.3.6.1.5.5.7.3.36") }, false));
            using X509Certificate2 certificate = request.CreateSelfSigned(DateTimeOffset.UtcNow.AddDays(-1), DateTimeOffset.UtcNow.AddDays(1));
            using var runspace = CreateRunspace();
            runspace.SessionStateProxy.Path.SetLocation(directory);
            using var shell = PowerShell.Create();
            shell.Runspace = runspace;
            System.Collections.ObjectModel.Collection<PSObject> Sign(string input, string output, string name, object value, params string[] switches) {
                shell.Commands.Clear();
                shell.Streams.Error.Clear();
                shell.AddCommand("Add-OfficeDocumentProvenance").AddParameter("Path", input).AddParameter("OutputPath", output)
                    .AddParameter("Certificate", certificate).AddParameter("Action", OfficeProvenanceActionKind.Published).AddParameter(name, value);
                foreach (string item in switches) shell.AddParameter(item);
                return shell.Invoke();
            }

            Assert.Empty(Sign("new.png", "first.png", "DigitalSourceKind", "DigitalCapture", "WhatIf"));
            Assert.False(File.Exists(Path.Combine(directory, "first.png")));
            Sign("new.png", "first.png", "DigitalSourceKind", "DigitalCapture");
            Assert.False(shell.HadErrors, string.Join(Environment.NewLine, shell.Streams.Error));
            var signed = Assert.IsType<OfficeProvenanceSigningResult>(Assert.Single(Sign("first.png", "second.png", "ParentPath", "first.png")).BaseObject);
            Assert.Equal(Path.Combine(directory, "second.png"), signed.OutputPath);
            Assert.Equal(2, Assert.Single(signed.StructuralReport!.Evidence).Manifest!.ManifestCount);

            byte[] before = File.ReadAllBytes(signed.OutputPath!);
            Assert.Empty(Sign("new.png", "second.png", "DigitalSourceKind", "DigitalCapture", "NoClobber"));
            Assert.Single(shell.Streams.Error);
            // Without the parent, signing would drop the credential the file has.
            Assert.Empty(Sign("first.png", "second.png", "DigitalSourceKind", "DigitalCapture"));
            Assert.Single(shell.Streams.Error);
            Assert.Equal(before, File.ReadAllBytes(signed.OutputPath!));
        } finally { Directory.Delete(directory, true); }
    }

    private static Runspace CreateRunspace() {
        var state = InitialSessionState.CreateDefault();
        state.Commands.Add(new SessionStateCmdletEntry("Add-OfficeDocumentProvenance", typeof(AddOfficeDocumentProvenanceCommand), null));
        state.Commands.Add(new SessionStateCmdletEntry("Get-OfficeDocumentProvenance", typeof(GetOfficeDocumentProvenanceCommand), null));
        state.Commands.Add(new SessionStateCmdletEntry("New-OfficeDocumentProvenanceOptions", typeof(NewOfficeDocumentProvenanceOptionsCommand), null));
        var runspace = RunspaceFactory.CreateRunspace(state);
        runspace.Open();
        return runspace;
    }
}

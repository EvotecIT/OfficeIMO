using System.Security.Cryptography.X509Certificates;
using System.Text.Json;
using OfficeIMO.Provenance;
using OfficeIMO.Security;
using OfficeIMO.Tool.Agent;

namespace OfficeIMO.Tool.Commands.Provenance;

/// <summary>Signs one file with the certificate the caller names.</summary>
internal static class ProvenanceSigning {
    internal static async Task<int> RunAsync(ProvenanceArguments parsed, TextWriter output, TextWriter error,
        CertificateValidationOptions? timestampTrust = null, CancellationToken cancellationToken = default) {
        string? missing = new[] { parsed.Inputs[0], parsed.ParentPath, parsed.CertificatePath }.FirstOrDefault(static path => path != null && !File.Exists(path));
        if (missing != null) {
            await error.WriteLineAsync("File not found: " + missing).ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.InputNotFound;
        }
        if (!parsed.Force && File.Exists(parsed.OutputPath)) {
            await error.WriteLineAsync("The output already exists. Use --force to replace it.").ConfigureAwait(false);
            return (int)OfficeImoToolExitCode.OutputFailed;
        }
        OfficeProvenanceSigningResult result;
        X509Certificate2Collection? certificates = null;
        try {
            TimestampServer? timestamps = parsed.TimestampServer == null ? null
                : new TimestampServer(TimestampServer.ParseAddress(parsed.TimestampServer), timestampTrust, cancellationToken);
            string? password = EnvironmentVariablePassword.Read(parsed.CertificatePasswordEnvironmentVariable, "--certificate-password-env");
            certificates = OfficeImoAgentService.LoadCertificates(File.OpenRead(parsed.CertificatePath!), password);
            X509Certificate2 certificate = OfficeImoAgentService.SigningCertificate(certificates);
            var signer = new OfficeC2paSigner(certificate, certificates.Where(item => !ReferenceEquals(item, certificate)), timestamps?.Client);
            result = signer.Sign(CreateRequest(parsed), new OfficeProvenanceSigningOptions {
                FileConflict = parsed.Force ? OfficeFileConflictPolicy.Replace : OfficeFileConflictPolicy.Fail
            }, cancellationToken);
        } catch (AgentUsageException exception) {
            throw new ProvenanceUsageException(exception.Message);
        } finally {
            foreach (X509Certificate2 item in certificates ?? []) item.Dispose();
        }

        if (parsed.Format == ProvenanceOutputFormat.Json) {
            await output.WriteLineAsync(JsonSerializer.Serialize(
                new ProvenanceSigningDto("officeimo.provenance.signing.v1", result.Status.ToString(), result.OutputPath, result.Findings),
                ProvenanceJsonContext.Default.ProvenanceSigningDto)).ConfigureAwait(false);
        } else {
            await output.WriteLineAsync(result.Status + (result.OutputPath == null ? "" : ": " + result.OutputPath)).ConfigureAwait(false);
            foreach (string finding in result.Findings) await output.WriteLineAsync("  " + finding).ConfigureAwait(false);
        }
        return result.Status switch {
            OfficeProvenanceSigningStatus.Signed => (int)OfficeImoToolExitCode.Success,
            OfficeProvenanceSigningStatus.Rejected => (int)OfficeImoToolExitCode.UnsupportedInput,
            _ => (int)OfficeImoToolExitCode.OperationFailed
        };
    }

    private static OfficeProvenanceSigningRequest CreateRequest(ProvenanceArguments parsed) {
        // Later actions are only what the caller states. A signed claim must not hold a guess.
        OfficeProvenanceAction first = parsed.ParentPath == null
            ? new OfficeProvenanceAction(OfficeProvenanceActionKind.Created, parsed.SourceType)
            : new OfficeProvenanceAction(OfficeProvenanceActionKind.Opened);
        var claim = new OfficeProvenanceClaim("OfficeIMO.Tool/" + OfficeImoToolApp.GetVersion(),
            [first, .. parsed.Actions.Select(static action => new OfficeProvenanceAction(action))]);
        return new OfficeProvenanceSigningRequest(parsed.Inputs[0], parsed.OutputPath!, claim, parsed.ParentPath);
    }
}

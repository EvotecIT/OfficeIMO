using System.Globalization;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using OfficeIMO.Pdf;
using OfficeIMO.Security;
using OfficeIMO.Workflows;

namespace OfficeIMO.Tool.Agent;

internal sealed partial class OfficeImoAgentService {
    internal Task<AgentPdfWorkflowResult> AddPdfPageNumbersAsync(string path, string outputPath, PdfPageNumberSettings numbers,
        PdfWorkflowSettings settings, int maxOutputCharacters = 4000, CancellationToken cancellationToken = default) =>
        EditPdfAsync("page-numbers", OfficeWorkflowOperation.AddPageNumbers, path, outputPath, settings, maxOutputCharacters,
            request => request.PageNumbers = numbers.ToOptions(settings.Selector()), cancellationToken);

    internal Task<AgentPdfWorkflowResult> AddPdfWatermarkAsync(string path, string outputPath, PdfWatermarkSettings watermark,
        PdfWorkflowSettings settings, int maxOutputCharacters = 4000, CancellationToken cancellationToken = default) =>
        EditPdfAsync("watermark", OfficeWorkflowOperation.AddWatermark, path, outputPath, settings, maxOutputCharacters,
            request => request.Watermark = watermark.ToOptions(settings.Selector()), cancellationToken);

    internal Task<AgentPdfWorkflowResult> CropPdfAsync(string path, string outputPath, PdfCropSettings crop,
        PdfWorkflowSettings settings, int maxOutputCharacters = 4000, CancellationToken cancellationToken = default) =>
        EditPdfAsync("crop", OfficeWorkflowOperation.CropPages, path, outputPath, settings, maxOutputCharacters,
            request => request.PageCrop = crop.ToEdit(settings.Selector()), cancellationToken);

    internal Task<AgentPdfWorkflowResult> ProtectPdfAsync(string path, string outputPath, PdfProtectionSettings protection,
        PdfWorkflowSettings settings, int maxOutputCharacters = 4000, CancellationToken cancellationToken = default) =>
        EditPdfAsync("protect", OfficeWorkflowOperation.ProtectPdf, path, outputPath, settings, maxOutputCharacters, request => {
            request.OutputEncryption = protection.ToOptions(PdfPassword);
            request.PdfOwnerPassword = request.PdfPassword;
        }, cancellationToken);

    internal Task<AgentPdfWorkflowResult> RepairPdfAsync(string path, string outputPath,
        PdfWorkflowSettings settings, int maxOutputCharacters = 4000, CancellationToken cancellationToken = default) =>
        EditPdfAsync("repair", OfficeWorkflowOperation.Repair, path, outputPath, settings, maxOutputCharacters, static _ => { }, cancellationToken);

    /// <summary>Reports whether a repair would help and can be written. Nothing is written.</summary>
    internal Task<AgentPdfWorkflowResult> PlanPdfRepairAsync(string path, PdfWorkflowSettings settings, int maxOutputCharacters = 4000,
        CancellationToken cancellationToken = default) =>
        EditPdfAsync("repair-plan", OfficeWorkflowOperation.RepairPlan, path, null, settings, maxOutputCharacters, static _ => { }, cancellationToken);

    internal async Task<AgentPdfWorkflowResult> SignPdfAsync(string path, string outputPath, PdfSigningSettings signing,
        PdfWorkflowSettings settings, int maxOutputCharacters = 4000, CertificateValidationOptions? timestampTrust = null,
        CancellationToken cancellationToken = default) {
        settings.Validate();
        signing.Validate();
        TimestampServer? timestamps = null;
        if (signing.TimestampServer is not null) {
            Uri address = TimestampServer.ParseAddress(signing.TimestampServer);
            if (!_pdfTimestampServers.Contains(address)) throw new AgentUsageException("The timestamp server is not admitted by this host.");
            timestamps = new TimestampServer(address, timestampTrust, cancellationToken);
        }
        string certificatePath = _pathPolicy.ResolveInput(signing.Certificate);
        if (!File.Exists(certificatePath)) throw new AgentUsageException("Select one local certificate file (.pfx or .p12).");
        string? imagePath = signing.Image is null ? null : _pathPolicy.ResolveInput(signing.Image);
        string? certificatePassword = PdfPassword(signing.CertificatePasswordEnvironmentVariable, "certificatePasswordEnvironmentVariable");
        X509Certificate2Collection certificates = LoadCertificates(_pathPolicy.OpenFile(certificatePath), certificatePassword, settings.MaxInputBytes);
        try {
            X509Certificate2 certificate = SigningCertificate(certificates);
            string name = certificate.GetNameInfo(X509NameType.SimpleName, forIssuer: false);
            DateTimeOffset time = DateTimeOffset.Now;
            using var signer = new PdfCmsExternalSigner(OfficeSecurityProvider.Default, certificate,
                signingOptions: new CmsSigningOptions { SignatureTimestampProvider = timestamps is null ? null : timestamps.GetTimestamp },
                certificateChain: certificates.Where(item => !ReferenceEquals(item, certificate)));
            return await EditPdfAsync("sign", OfficeWorkflowOperation.SignPdf, path, outputPath, settings, maxOutputCharacters, request => {
                PdfVisibleSignatureAppearanceOptions? appearance = null;
                if (signing.Visible) {
                    // The signature is placed on the same bytes that get signed, even when the file changes meanwhile.
                    byte[] source = ReadPdf(request.InputPath!, settings.MaxInputBytes);
                    request.InputStream = new(Path.GetFileName(request.InputPath)!, _ => Task.FromResult<Stream>(new MemoryStream(source, writable: false)));
                    appearance = signing.CreateAppearance(PdfDocument.Load(source, new PdfLoadOptions {
                        Password = request.PdfPassword, MaxInputBytes = settings.MaxInputBytes
                    }, cancellationToken), name, time, imagePath, _pathPolicy.OpenFile, cancellationToken);
                }
                request.OutputSigner = signer;
                request.OutputSignatureValidator = new PdfCmsSignatureCryptographyProvider(OfficeSecurityProvider.Default);
                request.OutputSignatureOptions = new PdfExternalSignatureOptions {
                    // A PDF can be signed more than once, and every signature needs a field of its own.
                    FieldName = "Signature_" + time.UtcDateTime.ToString("yyyyMMddHHmmssfff", CultureInfo.InvariantCulture),
                    Name = name,
                    SigningTime = time,
                    Reason = string.IsNullOrWhiteSpace(signing.Reason) ? null : signing.Reason.Trim(),
                    Location = string.IsNullOrWhiteSpace(signing.Location) ? null : signing.Location.Trim(),
                    VisibleAppearance = appearance
                };
                if (timestamps is null) return;
                // A signature with a trusted timestamp is a PAdES B-T signature. The timestamp brings its authority's certificates.
                request.OutputSignatureOptions.SubFilter = PdfExternalSignatureSubFilter.CadesDetached;
                request.OutputSignatureOptions.ReservedSignatureContentsBytes = 64 * 1024;
            }, cancellationToken, () => timestamps?.Failure, imagePath is null ? [certificatePath] : [certificatePath, imagePath]).ConfigureAwait(false);
        } finally {
            foreach (X509Certificate2 item in certificates) item.Dispose();
        }
    }

    private byte[] ReadPdf(string path, long maximumBytes) {
        using FileStream file = _pathPolicy.OpenInput(path);
        if (file.Length > maximumBytes) throw new AgentUsageException("The PDF is larger than the input limit.");
        var bytes = new byte[file.Length];
        file.ReadExactly(bytes);
        return bytes;
    }

    private async Task<AgentPdfWorkflowResult> EditPdfAsync(string operation, OfficeWorkflowOperation kind, string path, string? outputPath,
        PdfWorkflowSettings settings, int maxOutputCharacters, Action<OfficeWorkflowRequest> configure,
        CancellationToken cancellationToken, Func<string?>? failure = null, params string[] otherSources) {
        settings.Validate();
        maxOutputCharacters = ValidateOutputBudget(maxOutputCharacters);
        string input = ResolvePdfInput(path);
        string[] sources = [input, .. otherSources];
        var request = new OfficeWorkflowRequest {
            Operation = kind, InputPath = input, InputStream = PdfInput(input), PdfPassword = PdfPassword(settings),
            OutputPath = outputPath is null ? null : PreparePdfOutput(outputPath, sources, isDirectory: false, settings.Overwrite, operation, maxOutputCharacters),
            FileConflict = settings.FileConflict, Limits = settings.Limits(), PublicationGuard = new PdfRootPublicationGuard(_pathPolicy, sources)
        };
        configure(request);
        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(request, cancellationToken: cancellationToken).ConfigureAwait(false);
        return PdfResult(operation, result.Status, result.FailureKind, result.OutputPath, result.OutputBytes,
            result.OutputPath is null ? [] : [new AgentPdfArtifact { Path = result.OutputPath, SizeBytes = result.OutputBytes }],
            result.Diagnostics, maxOutputCharacters, summary: (result.Succeeded ? null : failure?.Invoke()) ?? Explain(result));
    }

    /// <summary>The outcome in words. Unexpected failures can quote the document, so only refusals carry their reason.</summary>
    private static string? Explain(OfficeWorkflowResult result) {
        if (result.Succeeded) return result.Summary;
        OfficeDiagnostic? failure = result.Diagnostics.LastOrDefault(item => item.Code == "WorkflowFailed");
        string? type = null;
        failure?.Details.TryGetValue("exceptionType", out type);
        if (result.Operation == OfficeWorkflowOperation.ProtectPdf && type == nameof(PdfMutationBlockedException) &&
            failure!.Message.Contains("OwnerAuthorizationRequired", StringComparison.Ordinal))
            return "Changing the protection of this PDF needs its owner password. Nothing was written.";
        return type is nameof(NotSupportedException) or nameof(ArgumentException) ? failure!.Message : Reason(result.Failure)
            ?? (result.Operation == OfficeWorkflowOperation.Repair && type == nameof(InvalidOperationException)
                ? "This PDF has damage that can't be repaired safely. Nothing was written." : null);
    }

    internal static X509Certificate2Collection LoadCertificates(FileStream certificateFile, string? password, long maxBytes = 256L * 1024 * 1024) {
        // The key stays out of the key stores. macOS has no ephemeral keys and uses a temporary keychain instead.
        X509KeyStorageFlags storage = OperatingSystem.IsMacOS() ? X509KeyStorageFlags.Exportable : X509KeyStorageFlags.EphemeralKeySet;
        byte[] content = ReadBoundedInput(certificateFile, maxBytes, "The certificate exceeds maxInputBytes.");
        try { return X509CertificateLoader.LoadPkcs12Collection(content, password, storage); }
        catch (CryptographicException exception) {
            throw new AgentUsageException("The certificate can't be opened. Check that it is a .pfx or .p12 file and that the environment variable holds its password.", exception);
        }
        finally { CryptographicOperations.ZeroMemory(content); }
    }

    internal static X509Certificate2 SigningCertificate(X509Certificate2Collection certificates) {
        X509Certificate2[] withKey = certificates.Where(static item => item.HasPrivateKey).ToArray();
        if (withKey.Length != 1) throw new AgentUsageException("The certificate file must hold exactly one certificate with a private key.");
        DateTime now = DateTime.Now;
        if (withKey[0].NotBefore > now || withKey[0].NotAfter < now) throw new AgentUsageException("The certificate isn't valid today.");
        return withKey[0];
    }
}

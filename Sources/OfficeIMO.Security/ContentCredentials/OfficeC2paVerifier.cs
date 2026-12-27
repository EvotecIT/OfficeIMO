using System.Text;
using OfficeIMO.Provenance;

namespace OfficeIMO.Security;

/// <summary>Verifies C2PA Content Credentials in process and offline, without another program.</summary>
/// <remarks>
/// <para>Checks the claim signature and signing certificate, the RFC 3161 timestamp and included OCSP responses, every
/// assertion, the binding to the file's content, and the credentials of earlier versions kept in the same store.</para>
/// <para><see cref="OfficeProvenanceVerificationOptions.TrustAnchorsPath"/> names a PEM file whose certificates are trusted
/// for signers and timestamp authorities, and <see cref="OfficeProvenanceVerificationOptions.AllowedListPath"/> one with
/// signer certificates that are trusted directly. Without either, an intact credential is reported as
/// <see cref="OfficeProvenanceVerificationStatus.Untrusted"/>.
/// <see cref="OfficeProvenanceVerificationOptions.TrustConfigurationPath"/> replaces the accepted key purposes with the OIDs it
/// lists, one per line.</para>
/// <para>Anything the verifier does not support or that exceeds its limits is
/// <see cref="OfficeProvenanceVerificationStatus.Indeterminate"/>, never valid. It never uses the network.</para>
/// </remarks>
public sealed class OfficeC2paVerifier : IOfficeProvenanceVerifier, IOfficeSelfContainedProvenanceVerifier {
    /// <inheritdoc />
    public string Name => "OfficeIMO";

    /// <inheritdoc />
    public OfficeProvenanceVerificationResult Verify(
        string path,
        OfficeProvenanceVerificationOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        options ??= new OfficeProvenanceVerificationOptions();
        if (options.Timeout <= TimeSpan.Zero || options.Timeout > TimeSpan.FromMinutes(10)) {
            throw new ArgumentOutOfRangeException(nameof(options), "Timeout must be between zero and ten minutes.");
        }
        string fullPath = Path.GetFullPath(path);
        if (!File.Exists(fullPath)) throw new FileNotFoundException("The asset to verify was not found.", fullPath);

        using CancellationTokenSource timeout = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        timeout.CancelAfter(options.Timeout);
        try {
            C2paTrust trust = C2paTrust.Load(options);
            using FileStream stream = File.OpenRead(fullPath);
            return Conclude(Examine(stream, fullPath, trust, new C2paWorkBudget(stream.Length, timeout.Token)));
        } catch (OperationCanceledException) when (!cancellationToken.IsCancellationRequested) {
            return Result(OfficeProvenanceVerificationStatus.Error, "The check did not finish within the time limit.");
        } catch (Exception exception) when (exception is C2paLimitException or OfficeLimitExceededException || OfficeProvenanceLimitException.Is(exception)) {
            return Result(OfficeProvenanceVerificationStatus.Indeterminate, exception.Message);
        } catch (Exception exception) when (exception is IOException or InvalidDataException or UnauthorizedAccessException) {
            return Result(OfficeProvenanceVerificationStatus.Error, exception.Message);
        }
    }

    /// <summary>Checks a file and also returns its credential, for signers that keep it.</summary>
    internal static C2paExamination Examine(string path, C2paTrust trust, CancellationToken cancellationToken) {
        using FileStream stream = File.OpenRead(path);
        return Examine(stream, path, trust, new C2paWorkBudget(stream.Length, cancellationToken));
    }

    /// <summary>Checks an open file. A stream that can seek has to be at its start, and can be left at another position.</summary>
    internal static C2paExamination Examine(Stream stream, string fileName, C2paTrust trust, C2paWorkBudget budget) {
        var limits = new OfficeProvenanceOptions { CaptureC2paStores = true, CancellationToken = budget.CancellationToken };
        if (stream.CanSeek && OfficeProvenanceIsoMedia.DetectFormat(stream) == OfficeProvenanceAssetFormat.Mp4) {
            // Audio and video is hashed as it is read, so its size is only limited by the time allowed.
            return Examine(Array.Empty<byte>(), stream, fileName, limits, trust, budget);
        }
        byte[] data = OfficeProvenanceBinary.ReadBounded(stream, limits.MaxAssetBytes, budget.CancellationToken);
        using MemoryStream? media = OfficeProvenanceIsoMedia.DetectFormat(data) == OfficeProvenanceAssetFormat.Unknown ? null : new MemoryStream(data, writable: false);
        return Examine(data, media, fileName, limits, trust, budget);
    }

    private static C2paExamination Examine(
        byte[] data, Stream? media, string fileName, OfficeProvenanceOptions limits, C2paTrust trust, C2paWorkBudget budget) {
        var result = new C2paExamination();
        C2paFindings findings = result.Findings;
        C2paCarrier? carrier;
        try {
            OfficeProvenanceReport report = data.Length == 0 && media != null
                ? OfficeProvenanceInspector.InspectMedia(media, limits)
                : OfficeProvenanceInspector.Inspect(data, fileName, limits);
            result.Format = report.Format;
            carrier = C2paCarrier.Find(data, report, findings);
        } catch (Exception exception) when (!OfficeProvenanceLimitException.Is(exception) &&
            exception is InvalidDataException or System.Xml.XmlException or DecoderFallbackException) {
            result.Problem = "The file is damaged, so its Content Credentials cannot be checked: " + exception.Message;
            return result;
        }
        if (carrier == null) return result;
        try {
            Validate(data, media, carrier, trust, result, budget);
        } catch (C2paLimitException exception) {
            // What was found up to here, such as a revoked signer, stays in the report.
            result.Problem = exception.Message;
        }
        return result;
    }

    private static void Validate(byte[] data, Stream? media, C2paCarrier carrier, C2paTrust trust, C2paExamination result, C2paWorkBudget budget) {
        C2paFindings findings = result.Findings;
        C2paStore? store = result.Store = C2paStore.TryRead(carrier.Store, budget);
        if (store == null) {
            findings.Unverified("manifest.malformed", "The Content Credentials in this file cannot be read.");
            return;
        }
        for (int index = store.Root.End; index < carrier.Store.Length; index++) {
            if (carrier.Store[index] == 0) continue;
            findings.Failure("manifest.malformed", "Other data is hidden behind the Content Credentials.");
            break;
        }
        var binding = new C2paContentBinding(data, result.Format, carrier.Offset, carrier.Length, budget, media);
        new C2paManifestValidator(store, trust, binding, budget, DateTime.UtcNow).Validate(findings);
    }

    /// <summary>The worst finding decides. A valid verdict also needs a verified signature, trusted signer and matching content.</summary>
    private OfficeProvenanceVerificationResult Conclude(C2paExamination result) {
        C2paFindings findings = result.Findings;
        if (result.Problem != null) {
            return new OfficeProvenanceVerificationResult(OfficeProvenanceVerificationStatus.Indeterminate, Name, new[] { result.Problem }.Concat(Explain(findings)).ToList());
        }
        if (result.Store == null && findings.Items.Count == 0) {
            return new OfficeProvenanceVerificationResult(OfficeProvenanceVerificationStatus.NotPresent, Name, Array.Empty<string>());
        }
        OfficeProvenanceVerificationStatus status =
            findings.Has(C2paFindingKind.Failure) ? OfficeProvenanceVerificationStatus.Invalid :
            findings.Has(C2paFindingKind.Unverified) || !result.IsComplete ? OfficeProvenanceVerificationStatus.Indeterminate :
            findings.Has(C2paFindingKind.Trust) || !findings.Has("signingCredential.trusted") ? OfficeProvenanceVerificationStatus.Untrusted :
            OfficeProvenanceVerificationStatus.Valid;
        return new OfficeProvenanceVerificationResult(status, Name, Explain(findings).ToList());
    }

    /// <summary>What decided the verdict comes first.</summary>
    private static IEnumerable<string> Explain(C2paFindings findings) =>
        findings.Items.OrderByDescending(item => item.Kind).Select(item => item.ToString());

    private OfficeProvenanceVerificationResult Result(OfficeProvenanceVerificationStatus status, string finding) =>
        new(status, Name, new[] { finding });
}

/// <summary>What the check of one file found.</summary>
internal sealed class C2paExamination {
    internal C2paFindings Findings { get; } = new();
    internal OfficeProvenanceAssetFormat Format { get; set; }
    /// <summary>The credential of the file, when it could be read.</summary>
    internal C2paStore? Store { get; set; }
    /// <summary>Why the check stopped early. The verdict is then indeterminate.</summary>
    internal string? Problem { get; set; }
    /// <summary>Whether the signature was verified and the content compared.</summary>
    internal bool IsComplete => Problem == null && Findings.Has("claimSignature.validated") && Findings.Items.Any(item =>
        item.Kind == C2paFindingKind.Success && item.Code is "assertion.dataHash.match" or "assertion.bmffHash.match" or "assertion.boxesHash.match" or "assertion.collectionHash.match");
}

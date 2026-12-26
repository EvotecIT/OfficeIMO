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
            var limits = new OfficeProvenanceOptions { CaptureC2paStores = true, CancellationToken = timeout.Token };
            using FileStream stream = File.OpenRead(fullPath);
            OfficeProvenanceAssetFormat media = OfficeProvenanceIsoMedia.DetectFormat(stream);
            if (media == OfficeProvenanceAssetFormat.Mp4) {
                // Audio and video is hashed as it is read, so its size is only limited by the time allowed.
                return Verify(Array.Empty<byte>(), stream, fullPath, limits, trust, timeout.Token);
            }
            byte[] data = OfficeProvenanceBinary.ReadBounded(stream, limits.MaxAssetBytes, timeout.Token);
            using MemoryStream? picture = media == OfficeProvenanceAssetFormat.Unknown ? null : new MemoryStream(data, writable: false);
            return Verify(data, picture, fullPath, limits, trust, timeout.Token);
        } catch (OperationCanceledException) when (!cancellationToken.IsCancellationRequested) {
            return Result(OfficeProvenanceVerificationStatus.Error, "The check did not finish within the time limit.");
        } catch (Exception exception) when (exception is C2paLimitException or OfficeLimitExceededException || OfficeProvenanceLimitException.Is(exception)) {
            return Result(OfficeProvenanceVerificationStatus.Indeterminate, exception.Message);
        } catch (Exception exception) when (exception is IOException or InvalidDataException or UnauthorizedAccessException) {
            return Result(OfficeProvenanceVerificationStatus.Error, exception.Message);
        }
    }

    private OfficeProvenanceVerificationResult Verify(
        byte[] data, Stream? media, string fileName, OfficeProvenanceOptions limits, C2paTrust trust, CancellationToken cancellationToken) {
        var findings = new C2paFindings();
        OfficeProvenanceReport report;
        C2paCarrier? carrier;
        try {
            report = data.Length == 0 && media != null
                ? OfficeProvenanceInspector.InspectMedia(media, limits)
                : OfficeProvenanceInspector.Inspect(data, fileName, limits);
            carrier = C2paCarrier.Find(data, report, findings);
        } catch (Exception exception) when (!OfficeProvenanceLimitException.Is(exception) &&
            exception is InvalidDataException or System.Xml.XmlException or DecoderFallbackException) {
            return Result(OfficeProvenanceVerificationStatus.Indeterminate, "The file is damaged, so its Content Credentials cannot be checked: " + exception.Message);
        }
        if (carrier == null) {
            return findings.Items.Count == 0
                ? new OfficeProvenanceVerificationResult(OfficeProvenanceVerificationStatus.NotPresent, Name, Array.Empty<string>())
                : Conclude(findings);
        }

        try {
            Validate(data, media, report.Format, carrier, trust, findings, new C2paWorkBudget(media?.Length ?? data.Length, cancellationToken));
        } catch (C2paLimitException exception) {
            // What was found up to here, such as a revoked signer, stays in the report.
            return new OfficeProvenanceVerificationResult(OfficeProvenanceVerificationStatus.Indeterminate, Name,
                new[] { exception.Message }.Concat(Explain(findings)).ToList());
        }
        return Conclude(findings);
    }

    private static void Validate(
        byte[] data, Stream? media, OfficeProvenanceAssetFormat format, C2paCarrier carrier, C2paTrust trust, C2paFindings findings, C2paWorkBudget budget) {
        C2paStore? store = C2paStore.TryRead(carrier.Store, budget);
        if (store == null) {
            findings.Unverified("manifest.malformed", "The Content Credentials in this file cannot be read.");
            return;
        }
        for (int index = store.Root.End; index < carrier.Store.Length; index++) {
            if (carrier.Store[index] == 0) continue;
            findings.Failure("manifest.malformed", "Other data is hidden behind the Content Credentials.");
            break;
        }
        var binding = new C2paContentBinding(data, format, carrier.Offset, carrier.Length, budget, media);
        new C2paManifestValidator(store, trust, binding, budget, DateTime.UtcNow).Validate(findings);
    }

    /// <summary>The worst finding decides. A valid verdict also needs a verified signature, trusted signer and matching content.</summary>
    private OfficeProvenanceVerificationResult Conclude(C2paFindings findings) {
        bool complete = findings.Has("claimSignature.validated") && findings.Items.Any(item =>
            item.Kind == C2paFindingKind.Success && item.Code is "assertion.dataHash.match" or "assertion.bmffHash.match" or "assertion.boxesHash.match" or "assertion.collectionHash.match");
        OfficeProvenanceVerificationStatus status =
            findings.Has(C2paFindingKind.Failure) ? OfficeProvenanceVerificationStatus.Invalid :
            findings.Has(C2paFindingKind.Unverified) || !complete ? OfficeProvenanceVerificationStatus.Indeterminate :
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

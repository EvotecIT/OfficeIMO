using System.Net.Http;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using OfficeIMO.Core.Internal;
using OfficeIMO.Provenance;

namespace OfficeIMO.Security;

/// <summary>Signs files with C2PA Content Credentials in process, without another program.</summary>
/// <remarks>
/// <para>Signs JPEG, PNG, GIF, WebP, TIFF, SVG, HEIC, AVIF, MP4 and MOV files, and packages such as DOCX, XLSX, PPTX, ODT and EPUB.
/// A signature the package already carries can be affected by later changes, so sign the document itself first.</para>
/// <para>The credential of the asset named by <see cref="OfficeProvenanceSigningRequest.ParentPath"/> is checked and kept in the new one.
/// To add to the credential of a file itself, name that file as input and as parent.</para>
/// <para>The key is only asked to sign a hash, so it can stay in a certificate store, a smart card or a hardware module.
/// The network is used only through the timestamp client that the caller supplies.</para>
/// </remarks>
public sealed class OfficeC2paSigner : IOfficeProvenanceSigner {
    private readonly X509Certificate2 _certificate;
    private readonly List<byte[]> _chain;
    private readonly Rfc3161TimestampClient? _timestampClient;
    private readonly AsymmetricAlgorithm? _privateKey;

    /// <summary>Creates a signer. The caller keeps ownership of everything it supplies.</summary>
    /// <param name="certificate">Signing certificate. It must allow digital signatures and have a key purpose that C2PA accepts.</param>
    /// <param name="additionalCertificates">Certificates between the signing certificate and its root, which are added to the credential.</param>
    /// <param name="timestampClient">Requests a timestamp, which keeps the credential valid after the certificate expires. No timestamp without it.</param>
    /// <param name="privateKey">RSA or ECDSA key that belongs to the certificate. Not needed when the certificate itself gives access to its key.</param>
    public OfficeC2paSigner(
        X509Certificate2 certificate,
        IEnumerable<X509Certificate2>? additionalCertificates = null,
        Rfc3161TimestampClient? timestampClient = null,
        AsymmetricAlgorithm? privateKey = null) {
        ArgumentNullException.ThrowIfNull(certificate);
        if (privateKey is not (null or RSA or ECDsa)) throw new ArgumentException("Content Credentials need an RSA or ECDSA key.", nameof(privateKey));
        if (privateKey == null && !certificate.HasPrivateKey) throw new ArgumentException("The certificate has no private key. Supply the key separately.", nameof(certificate));
        _certificate = certificate;
        _chain = C2paClaimSigner.CreateChain(certificate, additionalCertificates ?? Array.Empty<X509Certificate2>());
        _timestampClient = timestampClient;
        _privateKey = privateKey;
    }

    /// <inheritdoc />
    public string Name => "OfficeIMO";

    /// <inheritdoc />
    public OfficeProvenanceSigningResult Sign(
        OfficeProvenanceSigningRequest request,
        OfficeProvenanceSigningOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(request);
        options ??= new OfficeProvenanceSigningOptions();
        OfficeProvenanceSigningRules.Validate(options);
        (string input, string output, string? parentPath) = OfficeProvenanceSigningRules.ReadPaths(request);
        OfficeProvenanceSigningRules.ValidateIntent(request.Claim, parentPath != null);
        cancellationToken.ThrowIfCancellationRequested();
        if (options.FileConflict == OfficeFileConflictPolicy.Fail && File.Exists(output)) {
            return Result(OfficeProvenanceSigningStatus.Rejected, "The destination already exists.");
        }

        using CancellationTokenSource timeout = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        timeout.CancelAfter(options.Timeout);
        string staging = string.Empty;
        try {
            C2paTrust trust = C2paTrust.Load(new OfficeProvenanceVerificationOptions());
            if (trust.CheckSigner(C2paTrust.Parse(_certificate.RawData)) is string problem) {
                return Result(OfficeProvenanceSigningStatus.Rejected, "The certificate cannot sign Content Credentials: " + problem + ".");
            }
            var notes = new List<string>();
            C2paParent? parent = parentPath == null ? null : ReadParent(parentPath, trust, notes, timeout.Token);

            OfficeFileCommit.EnsureTargetDirectory(output);
            staging = OfficeFileCommit.CreateStagingPath(output);
            AsymmetricAlgorithm key = _privateKey ?? (AsymmetricAlgorithm?)_certificate.GetRSAPrivateKey() ?? _certificate.GetECDsaPrivateKey() ??
                throw new NotSupportedException("Content Credentials need an RSA or ECDSA key.");
            try {
                var writer = new C2paManifestWriter(request.Claim, parent, new C2paClaimSigner(key, _chain, _timestampClient, timeout.Token));
                WriteSigned(input, staging, writer, parent, trust, timeout.Token);
            } finally {
                if (_privateKey == null) key.Dispose();
            }

            // Nothing is handed out that the verifier would not accept, for example after a wrong key or in a damaged file.
            C2paExamination check = OfficeC2paVerifier.Examine(staging, trust, timeout.Token);
            C2paFinding? failure = check.Findings.Items.Where(item => item.Kind is C2paFindingKind.Failure or C2paFindingKind.Unverified)
                .OrderByDescending(item => item.Kind).Select(item => (C2paFinding?)item).FirstOrDefault();
            if (failure != null || !check.IsComplete) {
                return Result(OfficeProvenanceSigningStatus.Error, "The signed file did not pass the check: " + (failure?.Explanation ?? "it has no complete credential."));
            }
            OfficeProvenanceReport report = Describe(staging, check.Format, timeout.Token);
            notes.AddRange(report.Diagnostics);
            timeout.Token.ThrowIfCancellationRequested();
            OfficeFileCommit.CommitTemporaryFileAtomically(staging, output,
                options.FileConflict == OfficeFileConflictPolicy.Replace ? OfficeFileCommit.ConflictPolicy.Replace : OfficeFileCommit.ConflictPolicy.FailIfExists);
            staging = string.Empty;
            return new OfficeProvenanceSigningResult(OfficeProvenanceSigningStatus.Signed, Name, notes, output, report);
        } catch (OperationCanceledException) when (!cancellationToken.IsCancellationRequested) {
            return Result(OfficeProvenanceSigningStatus.Error, "Signing did not finish within the time limit.");
        } catch (Exception exception) when (exception is NotSupportedException or InvalidDataException or C2paLimitException or OfficeLimitExceededException or
            System.Xml.XmlException or System.Text.DecoderFallbackException || OfficeProvenanceLimitException.Is(exception)) {
            return Result(OfficeProvenanceSigningStatus.Rejected, exception.Message);
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or CryptographicException or HttpRequestException or
            AggregateException or TimeoutException) {
            return Result(OfficeProvenanceSigningStatus.Error, exception.Message);
        } finally {
            if (staging.Length > 0) OfficeFileCommit.DeleteIfExists(staging);
        }
    }

    /// <summary>Checks the parent's credential so that it can be kept. A credential that cannot be kept stops the signing.</summary>
    private static C2paParent ReadParent(string path, C2paTrust trust, List<string> notes, CancellationToken cancellationToken) {
        C2paExamination parent = OfficeC2paVerifier.Examine(path, trust, cancellationToken);
        if (parent.Problem != null) throw new NotSupportedException("The credential of the parent file cannot be kept: " + parent.Problem);
        string? mediaType = GetMediaType(parent.Format, path);
        if (parent.Store == null) {
            foreach (C2paFinding finding in parent.Findings.Items) {
                if (parent.Format != OfficeProvenanceAssetFormat.Unknown && finding.Code is not ("manifest.embeddedAsset" or "manifest.inaccessible")) {
                    throw new NotSupportedException("The credential of the parent file cannot be kept: " + finding.Explanation);
                }
                notes.Add("Parent file: " + finding.Explanation);
            }
            return new C2paParent(mediaType, null, parent.Findings);
        }
        if (parent.Store.Root.Children.Count == 0 || !C2paManifest.IsManifest(parent.Store.Root.Children[parent.Store.Root.Children.Count - 1])) {
            throw new NotSupportedException("The credential of the parent file cannot be kept, because it is stored in a form the signer does not support.");
        }
        // The new credential records these problems. Whether the parent's signer is trusted is up to whoever checks the file later.
        notes.AddRange(parent.Findings.Items.Where(item => item.Kind is C2paFindingKind.Failure or C2paFindingKind.Unverified).Select(item => "Parent file: " + item.Explanation).Distinct());
        return new C2paParent(mediaType, parent.Store, parent.Findings);
    }

    private static void WriteSigned(string input, string staging, C2paManifestWriter writer, C2paParent? parent, C2paTrust trust, CancellationToken cancellationToken) {
        var limits = new OfficeProvenanceOptions { CaptureC2paStores = true, CancellationToken = cancellationToken };
        using FileStream source = File.OpenRead(input);
        var budget = new C2paWorkBudget(source.Length, cancellationToken);
        OfficeProvenanceAssetFormat media = OfficeProvenanceIsoMedia.DetectFormat(source);
        if (media != OfficeProvenanceAssetFormat.Unknown) {
            // The open file is checked and then copied, so another file put in its place meanwhile is not signed unchecked.
            C2paExamination existingMedia = OfficeC2paVerifier.Examine(source, input, trust, new C2paWorkBudget(source.Length, cancellationToken));
            if (existingMedia.Store != null || existingMedia.Findings.Items.Count > 0) CheckExisting(existingMedia.Store, parent);
            WriteMedia(source, staging, writer, budget, limits.MaxAssetBytes);
            return;
        }
        byte[] data = OfficeProvenanceBinary.ReadBounded(source, limits.MaxAssetBytes, cancellationToken);
        OfficeProvenanceReport report = OfficeProvenanceInspector.Inspect(data, input, limits);
        bool isPackage = report.Format == OfficeProvenanceAssetFormat.ZipPackage;
        if (!isPackage && !C2paCarrierWriter.Supports(report.Format)) throw new NotSupportedException("Files of this format cannot be signed.");
        // Pictures inside a package, and those behind the first one in a JPEG file, keep credentials of their own.
        bool isJpeg = report.Format == OfficeProvenanceAssetFormat.Jpeg;
        List<OfficeProvenanceEvidence> existing = report.Evidence.Where(item => item.Carrier == OfficeProvenanceCarrierKind.C2paManifest &&
            (!isPackage || item.Store != null) && (!isJpeg || C2paCarrier.IsInFirstPicture(item))).ToList();
        if (existing.Count > 0) {
            C2paCarrier? carrier = C2paCarrier.Find(data, report, new C2paFindings());
            CheckExisting(carrier == null ? null : C2paStore.TryRead(carrier.Store, budget), parent);
            // Removal only takes a credential out of the TIFF directory. One at the end of the file can go completely.
            bool cut = report.Format == OfficeProvenanceAssetFormat.Tiff && carrier!.Offset + carrier.Length == data.Length;
            if (isJpeg) data = C2paCarrierWriter.RemoveJpegSegments(data, carrier!.Offset, carrier.Length);
            else if (!isPackage) data = RemoveExisting(data, input);
            if (cut) Array.Resize(ref data, carrier!.Offset);
        }
        byte[] signed = isPackage ? SignPackage(data, writer, budget) : SignPicture(data, report.Format, writer, budget);
        using FileStream output = CreateStaging(staging);
        output.Write(signed, 0, signed.Length);
    }

    /// <summary>Lists the labels of the signed file. Media files can be larger than the default limit, and are read as a stream.</summary>
    private static OfficeProvenanceReport Describe(string path, OfficeProvenanceAssetFormat format, CancellationToken cancellationToken) {
        var limits = new OfficeProvenanceOptions { CancellationToken = cancellationToken };
        using FileStream stream = File.OpenRead(path);
        return format == OfficeProvenanceAssetFormat.Mp4 ? OfficeProvenanceInspector.InspectMedia(stream, limits) : OfficeProvenanceInspector.Inspect(stream, path, limits);
    }

    /// <summary>A credential in the input is replaced only when it is the one that the parent keeps.</summary>
    private static void CheckExisting(C2paStore? store, C2paParent? parent) {
        if (parent == null) throw new NotSupportedException("The file already has Content Credentials. Name it as the parent as well, so that they are kept.");
        if (store == null || parent.Store == null ||
            !store.Data.Take(store.Root.End).SequenceEqual(parent.Store.Data.Take(parent.Store.Root.End))) {
            throw new NotSupportedException("The file has other Content Credentials than its parent, and signing would remove them.");
        }
    }

    private static byte[] RemoveExisting(byte[] data, string name) {
        var removal = new OfficeProvenanceRemovalOptions { RemoveExternalC2paReferences = false, RemoveAiSourceMetadata = false, ProcessEmbeddedAssets = false,
            RequireStructurallyValidCarrier = false }; // The parent keeps the same credential, so nothing is lost.
        OfficeProvenanceRemovalResult result = OfficeProvenanceRemover.Remove(data, name, removal);
        if (result.After.HasC2paManifest) throw new NotSupportedException("The Content Credentials in the file are damaged and cannot be replaced.");
        return result.ToBytes();
    }

    /// <summary>Until it is finished, only the current user can read the file.</summary>
    private static FileStream CreateStaging(string path) => OfficeTemporaryFile.CreateAtPath(path, 81920, FileOptions.None);

    private static byte[] SignPicture(byte[] data, OfficeProvenanceAssetFormat format, C2paManifestWriter writer, C2paWorkBudget budget) {
        const string label = "c2pa.hash.data";
        static object Bind(int start, int length, byte[] hash) => C2paCborWriter.Map(
            ("exclusions", new object[] { C2paCborWriter.Map(("start", (long)start), ("length", (long)length)) }),
            ("alg", C2paManifestWriter.HashAlgorithm), ("hash", hash), ("pad", Array.Empty<byte>()));

        // The credential names its own length. That only grows with the number it writes, so a few rounds settle it.
        int offset = 0, length = 0;
        byte[] output;
        while (true) {
            output = C2paCarrierWriter.Embed(data, format, writer.Create(label, Bind(offset, length, new byte[32]), sign: false), out int start, out int size);
            if (start == offset && size == length) break;
            (offset, length) = (start, size);
        }
        byte[] signedContent = C2paCarrierWriter.Replace(output, offset, offset + length, Array.Empty<byte>());
        byte[] hash = C2paStore.Hash(signedContent, 0, signedContent.Length, C2paManifestWriter.HashAlgorithm, budget)!;
        return C2paCarrierWriter.Embed(data, format, writer.Create(label, Bind(offset, length, hash), sign: true), out _, out _);
    }

    private static byte[] SignPackage(byte[] data, C2paManifestWriter writer, C2paWorkBudget budget) {
        const string label = "c2pa.hash.collection.data";
        const string unsupported = "This ZIP package has a layout that cannot be signed, for example ZIP64 or data between its files.";
        byte[] draft = C2paPackageWriter.Reserve(data, 0) ?? throw new NotSupportedException(unsupported);
        int length = writer.Create(label, C2paPackageWriter.CreateBinding(draft, budget), sign: false).Length;
        byte[] output = C2paPackageWriter.Reserve(data, length) ?? throw new NotSupportedException(unsupported);
        C2paPackageWriter.Fill(output, writer.Create(label, C2paPackageWriter.CreateBinding(output, budget), sign: true));
        return output;
    }

    private static void WriteMedia(Stream source, string staging, C2paManifestWriter writer, C2paWorkBudget budget, long maximumTableBytes) {
        const string label = "c2pa.hash.bmff.v3";
        int length = writer.Create(label, C2paMediaWriter.CreateBinding(new byte[32]), sign: false).Length;
        using FileStream output = CreateStaging(staging);
        long start = new C2paMediaWriter(source, maximumTableBytes, budget.CancellationToken).Write(output, length);
        output.Flush();
        byte[] hash = new C2paMediaBinding(output, budget).Hash(C2paMediaWriter.CreateBinding(new byte[32]), C2paManifestWriter.HashAlgorithm);
        byte[] store = writer.Create(label, C2paMediaWriter.CreateBinding(hash), sign: true);
        output.Position = start;
        output.Write(store, 0, store.Length);
    }

    private static string? GetMediaType(OfficeProvenanceAssetFormat format, string path) => format switch {
        OfficeProvenanceAssetFormat.Jpeg => "image/jpeg",
        OfficeProvenanceAssetFormat.Png => "image/png",
        OfficeProvenanceAssetFormat.Gif => "image/gif",
        OfficeProvenanceAssetFormat.Webp => "image/webp",
        OfficeProvenanceAssetFormat.Tiff => "image/tiff",
        OfficeProvenanceAssetFormat.Svg => "image/svg+xml",
        OfficeProvenanceAssetFormat.Avif => "image/avif",
        OfficeProvenanceAssetFormat.Heic => "image/heic",
        OfficeProvenanceAssetFormat.Mp4 => Path.GetExtension(path).Equals(".mov", StringComparison.OrdinalIgnoreCase) ? "video/quicktime" : "video/mp4",
        OfficeProvenanceAssetFormat.Pdf => "application/pdf",
        _ => null
    };

    private OfficeProvenanceSigningResult Result(OfficeProvenanceSigningStatus status, string finding) => new(status, Name, new[] { finding });
}

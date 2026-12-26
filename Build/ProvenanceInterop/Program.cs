using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text.Json;
using OfficeIMO.Drawing;
using OfficeIMO.Provenance;
using OfficeIMO.Provenance.C2pa;
using OfficeIMO.Security;

if (args.Length != 3) {
    Console.Error.WriteLine("Usage: <corpus-directory> <trusted-c2patool-path> <new-evidence.json>");
    return 2;
}
string corpusRoot = Path.GetFullPath(args[0]);
string toolPath = Path.GetFullPath(args[1]);
string outputPath = Path.GetFullPath(args[2]);
if (File.Exists(outputPath)) throw new IOException("Use a new evidence path; existing evidence is not overwritten.");
using JsonDocument corpus = JsonDocument.Parse(File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "corpus.json")));
var verifier = new C2paToolProvenanceVerifier(toolPath);
C2paToolAvailability availability = verifier.CheckAvailability();
if (!availability.Available) throw new InvalidOperationException(availability.Diagnostic);
var builtIn = new OfficeC2paVerifier();
var results = new List<object>();
int failures = 0;
string scratch = Path.Combine(Path.GetTempPath(), "officeimo-provenance-interop-" + Guid.NewGuid().ToString("N"));
Directory.CreateDirectory(scratch);
try {
    foreach (JsonElement entry in corpus.RootElement.GetProperty("cases").EnumerateArray()) {
        string name = entry.GetProperty("file").GetString()!;
        if (Path.GetFileName(name) != name || name.Contains('/') || name.Contains('\\')) throw new InvalidDataException("Invalid corpus filename.");
        string path = Path.Combine(corpusRoot, name);
        if (new FileInfo(path).Length > 16 * 1024 * 1024) throw new InvalidDataException("Oversized fixture.");
        byte[] input = File.ReadAllBytes(path);
        string inputHash = Convert.ToHexString(SHA256.HashData(input)).ToLowerInvariant();
        if (inputHash != entry.GetProperty("sha256").GetString()) throw new InvalidDataException("Fixture hash mismatch: " + name);
        try {
            var before = OfficeProvenanceInspector.Inspect(input, name);
            var verified = verifier.Verify(path);
            var own = builtIn.Verify(path);
            string expected = entry.GetProperty("verification").GetString()!;
            string? difference = entry.TryGetProperty("difference", out JsonElement reason) ? reason.GetString() : null;
            bool verdicts = verified.Status.ToString() == expected &&
                own.Status.ToString() == (difference == null ? expected : entry.GetProperty("builtInVerification").GetString());
            if (entry.TryGetProperty("verifyOnly", out JsonElement only) && only.GetBoolean()) {
                if (!verdicts) failures++;
                results.Add(new { file = name, inputHash, verification = verified.Status.ToString(), verificationFindings = verified.Findings,
                    builtInVerification = own.Status.ToString(), builtInFindings = own.Findings, difference, passed = verdicts });
                Console.WriteLine($"{name}: c2patool={verified.Status}; built-in={own.Status}; pass={verdicts}");
                continue;
            }
            var removed = OfficeProvenanceRemover.Remove(input, name);
            byte[] cleaned = removed.ToBytes();
            string cleanedPath = Path.Combine(scratch, name);
            File.WriteAllBytes(cleanedPath, cleaned);
            var after = OfficeProvenanceInspector.Inspect(cleaned, name);
            var afterVerified = verifier.Verify(cleanedPath);
            bool decoded = OfficeRasterImage.TryLoad(input, out var originalImage) &&
                OfficeRasterImage.TryLoad(cleaned, out var cleanedImage) &&
                originalImage!.Width == cleanedImage!.Width && originalImage.Height == cleanedImage.Height &&
                originalImage.GetPixels().AsSpan().SequenceEqual(cleanedImage.GetPixels());
            bool passed = before.HasC2paManifest == entry.GetProperty("hasManifest").GetBoolean() &&
                verdicts && !after.HasC2paManifest && afterVerified.Status == OfficeProvenanceVerificationStatus.NotPresent &&
                builtIn.Verify(cleanedPath).Status == OfficeProvenanceVerificationStatus.NotPresent && decoded &&
                (!before.HasC2paManifest ? input.AsSpan().SequenceEqual(cleaned) : removed.WasChanged);
            if (!passed) failures++;
            results.Add(new { file = name, inputHash, outputHash = Convert.ToHexString(SHA256.HashData(cleaned)).ToLowerInvariant(),
                manifest = before.HasC2paManifest, structural = before.Evidence.Select(e => e.IsStructurallyValid),
                verification = verified.Status.ToString(), verificationFindings = verified.Findings,
                builtInVerification = own.Status.ToString(), builtInFindings = own.Findings, difference,
                afterVerification = afterVerified.Status.ToString(), sameDecodedPixels = decoded, passed });
            Console.WriteLine($"{name}: c2patool={verified.Status}; built-in={own.Status}; after={afterVerified.Status}; pixels={decoded}; pass={passed}");
        } catch (Exception exception) {
            failures++;
            results.Add(new { file = name, inputHash, passed = false, error = exception.ToString() });
            Console.Error.WriteLine(name + ": " + exception.Message);
        }
    }
    CompareSignedFormats();
    CompareOwnSignatures();
    string json = JsonSerializer.Serialize(new {
        schema = "officeimo.provenance.interop.evidence.v1", utc = DateTimeOffset.UtcNow,
        corpusRevision = corpus.RootElement.GetProperty("revision").GetString(),
        corpusLicense = corpus.RootElement.GetProperty("license").GetString(),
        toolVersion = availability.Version, toolSha256 = Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(toolPath))).ToLowerInvariant(),
        platform = System.Runtime.InteropServices.RuntimeInformation.RuntimeIdentifier,
        results, failures
    }, new JsonSerializerOptions { WriteIndented = true });
    Directory.CreateDirectory(Path.GetDirectoryName(outputPath)!);
    using var output = new FileStream(outputPath, FileMode.CreateNew, FileAccess.Write);
    using var writer = new StreamWriter(output);
    writer.Write(json);
} finally { Directory.Delete(scratch, recursive: true); }
return failures == 0 ? 0 : 1;

// Signs one generated file per format with c2patool's public test credentials and compares both verdicts before and after a change.
void CompareSignedFormats() {
    string manifest = Path.Combine(scratch, "manifest.json");
    File.WriteAllText(manifest, """
        {"claim_generator_info":[{"name":"OfficeIMO interop"}],"assertions":[{"label":"c2pa.actions.v2","data":{"actions":[
        {"action":"c2pa.created","digitalSourceType":"http://cv.iptc.org/newscodes/digitalsourcetype/digitalCapture"}]}}]}
        """);
    // Makes the tool hash media data in blocks, with a tree over their hashes.
    string blockSettings = Path.Combine(scratch, "blocks.toml");
    File.WriteAllText(blockSettings, "[core]\nmerkle_tree_chunk_size_in_kb = 64\nmerkle_tree_max_proofs = 2\n");
    foreach (string extension in new[] { "jpg", "png", "webp", "tif", "gif", "svg", "avif", "mp4", "blocks.mp4" }) {
        string source = Path.Combine(scratch, "source." + extension), signed = Path.Combine(scratch, "signed." + extension);
        try {
            byte[] content = CreateContent(extension);
            File.WriteAllBytes(source, content);
            var arguments = new List<string> { source, "--manifest", manifest, "--output", signed };
            if (extension == "blocks.mp4") arguments.AddRange(["--settings", blockSettings]);
            using (var signing = System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(toolPath,
                arguments) { RedirectStandardOutput = true })!) {
                signing.StandardOutput.ReadToEnd();
                signing.WaitForExit();
                if (signing.ExitCode != 0) throw new InvalidOperationException("c2patool could not sign the file.");
            }
            CompareWithChanged(extension, content, signed);
        } catch (Exception exception) {
            failures++;
            results.Add(new { file = "signed." + extension, passed = false, error = exception.ToString() });
            Console.Error.WriteLine(extension + ": " + exception.Message);
        }
    }
}

// Signs one file per format without c2patool, once as a new file and once with the credential c2patool wrote as its parent.
void CompareOwnSignatures() {
    using var root = ECDsa.Create(ECCurve.NamedCurves.nistP256);
    using var key = ECDsa.Create(ECCurve.NamedCurves.nistP256);
    using X509Certificate2 authority = CreateAuthority(root);
    using X509Certificate2 certificate = CreateCertificate(authority, key);
    var signer = new OfficeC2paSigner(certificate, privateKey: key);
    var created = new OfficeProvenanceClaim("OfficeIMO interop",
        [new OfficeProvenanceAction(OfficeProvenanceActionKind.Created, OfficeProvenanceDigitalSourceKind.DigitalCapture)]);
    var derived = new OfficeProvenanceClaim("OfficeIMO interop",
        [new OfficeProvenanceAction(OfficeProvenanceActionKind.Opened), new OfficeProvenanceAction(OfficeProvenanceActionKind.Edited)]);
    foreach (string extension in new[] { "jpg", "png", "webp", "tif", "gif", "svg", "avif", "mp4" }) {
        string source = Path.Combine(scratch, "source." + extension), parent = Path.Combine(scratch, "signed." + extension);
        Sign("own." + extension, new OfficeProvenanceSigningRequest(source, Path.Combine(scratch, "own." + extension), created));
        Sign("own-derived." + extension, new OfficeProvenanceSigningRequest(parent, Path.Combine(scratch, "own-derived." + extension), derived, parent));

        void Sign(string name, OfficeProvenanceSigningRequest request) {
            try {
                OfficeProvenanceSigningResult result = signer.Sign(request);
                if (!result.Succeeded) throw new InvalidOperationException(string.Join("; ", result.Findings));
                CompareWithChanged(name, File.ReadAllBytes(source), request.OutputPath);
            } catch (Exception exception) {
                failures++;
                results.Add(new { file = name, passed = false, error = exception.ToString() });
                Console.Error.WriteLine(name + ": " + exception.Message);
            }
        }
    }
}

// Compares both verdicts for a signed file and for a copy with changed content.
void CompareWithChanged(string name, byte[] content, string signed) {
    Compare("signed." + name, signed, OfficeProvenanceVerificationStatus.Untrusted);
    byte[] changed = File.ReadAllBytes(signed);
    int position = changed.AsSpan().IndexOf(content.AsSpan(content.Length / 2, 16));
    if (position < 0) throw new InvalidDataException("The signed file does not contain the source content.");
    changed[position] ^= 1;
    string changedPath = Path.Combine(scratch, "changed." + name);
    File.WriteAllBytes(changedPath, changed);
    Compare("changed." + name, changedPath, OfficeProvenanceVerificationStatus.Invalid);
}

void Compare(string name, string path, OfficeProvenanceVerificationStatus expected) {
    var tool = verifier.Verify(path);
    var own = builtIn.Verify(path);
    bool passed = tool.Status == expected && own.Status == expected;
    if (!passed) failures++;
    results.Add(new { file = name, verification = tool.Status.ToString(), verificationFindings = tool.Findings,
        builtInVerification = own.Status.ToString(), builtInFindings = own.Findings, passed });
    Console.WriteLine($"{name}: c2patool={tool.Status}; built-in={own.Status}; pass={passed}");
}

// The certificates only exist while the check runs.
static X509Certificate2 CreateAuthority(ECDsa key) {
    var request = new CertificateRequest("CN=OfficeIMO interop root", key, HashAlgorithmName.SHA256);
    request.CertificateExtensions.Add(new X509BasicConstraintsExtension(true, false, 0, true));
    request.CertificateExtensions.Add(new X509KeyUsageExtension(X509KeyUsageFlags.KeyCertSign, true));
    request.CertificateExtensions.Add(new X509SubjectKeyIdentifierExtension(request.PublicKey, false));
    return request.CreateSelfSigned(DateTimeOffset.UtcNow.AddDays(-2), DateTimeOffset.UtcNow.AddDays(2));
}

static X509Certificate2 CreateCertificate(X509Certificate2 authority, ECDsa key) {
    var request = new CertificateRequest("CN=OfficeIMO interop signer, O=OfficeIMO", key, HashAlgorithmName.SHA256);
    request.CertificateExtensions.Add(new X509BasicConstraintsExtension(false, false, 0, true));
    request.CertificateExtensions.Add(new X509KeyUsageExtension(X509KeyUsageFlags.DigitalSignature, true));
    request.CertificateExtensions.Add(new X509EnhancedKeyUsageExtension([new Oid("1.3.6.1.5.5.7.3.4")], false));
    request.CertificateExtensions.Add(X509AuthorityKeyIdentifierExtension.CreateFromCertificate(authority, true, false));
    return request.Create(authority, DateTimeOffset.UtcNow.AddDays(-1), DateTimeOffset.UtcNow.AddDays(1), [1, 2, 3, 4]);
}

static byte[] CreateContent(string extension) {
    if (extension == "svg") {
        return System.Text.Encoding.UTF8.GetBytes("<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"400\" height=\"40\"><text x=\"4\" y=\"20\">" +
            string.Concat(Enumerable.Repeat("generated sample text ", 20)) + "</text></svg>");
    }
    var image = new OfficeRasterImage(64, 64);
    var random = new Random(1);
    if (extension.EndsWith("mp4", StringComparison.Ordinal)) {
        // Not playable: neither verifier decodes the media.
        var media = new byte[200_000];
        random.NextBytes(media);
        return [.. Box("ftyp", "isom\0\0\u0002\0isommp42"u8.ToArray()), .. Box("moov", Box("mvhd", new byte[100])), .. Box("mdat", media)];
    }
    for (int y = 0; y < image.Height; y++) {
        for (int x = 0; x < image.Width; x++) {
            image.SetPixel(x, y, OfficeIMO.OfficeColor.FromRgb((byte)random.Next(256), (byte)random.Next(256), (byte)random.Next(256)));
        }
    }
    return image.ToBytes(extension switch {
        "jpg" => OfficeIMO.OfficeImageExportFormat.Jpeg,
        "png" => OfficeIMO.OfficeImageExportFormat.Png,
        "webp" => OfficeIMO.OfficeImageExportFormat.Webp,
        "gif" => OfficeIMO.OfficeImageExportFormat.Gif,
        "avif" => OfficeIMO.OfficeImageExportFormat.Avif,
        _ => OfficeIMO.OfficeImageExportFormat.Tiff
    });
}

static byte[] Box(string type, byte[] content) {
    var box = new byte[content.Length + 8];
    System.Buffers.Binary.BinaryPrimitives.WriteInt32BigEndian(box, box.Length);
    System.Text.Encoding.ASCII.GetBytes(type).CopyTo(box, 4);
    content.CopyTo(box, 8);
    return box;
}

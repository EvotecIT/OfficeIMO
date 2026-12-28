using OfficeIMO.Provenance;
using OfficeIMO.Security;
using static OfficeIMO.Tests.C2paTestCredential;

namespace OfficeIMO.Tests;

public sealed partial class OfficeC2paVerifierTests : IDisposable {
    private static readonly C2paTestAuthority Authority = new("Test Root");
    private static readonly C2paTestAuthority Stranger = new("Unknown Root");
    private readonly string _directory = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "officeimo-c2pa-" + Guid.NewGuid().ToString("N"))).FullName;

    public void Dispose() => Directory.Delete(_directory, true);

    private OfficeProvenanceVerificationResult Verify(byte[] data, C2paTestAuthority? anchor = null, string extension = ".png") {
        string path = Path.Combine(_directory, "file" + extension);
        File.WriteAllBytes(path, data);
        return new OfficeC2paVerifier().Verify(path, new OfficeProvenanceVerificationOptions { TrustAnchorsPath = anchor?.WritePem(_directory) });
    }

    private static void AssertResult(OfficeProvenanceVerificationStatus status, string code, OfficeProvenanceVerificationResult result) {
        Assert.True(status == result.Status, result.Status + ": " + string.Join(Environment.NewLine, result.Findings));
        Assert.Contains(result.Findings, finding => finding.StartsWith(code + ":", StringComparison.Ordinal));
    }

    /// <summary>Changes one byte at a marker, in the credential by default or in the content behind it.</summary>
    private static byte[] Change(byte[] data, string marker, int distance = 0, bool inContent = false) {
        byte[] pattern = Encoding.ASCII.GetBytes(marker), changed = (byte[])data.Clone();
        IEnumerable<int> matches = Enumerable.Range(0, data.Length - pattern.Length).Where(offset => pattern.Select((value, index) => data[offset + index] == value).All(same => same));
        int found = inContent ? matches.Last() : matches.First();
        changed[found + distance] ^= 1;
        return changed;
    }

    [Theory]
    [InlineData("ES256")]
    [InlineData("ES384")]
    [InlineData("ES512")]
    [InlineData("PS256")]
    [InlineData("PS384")]
    [InlineData("PS512")]
    [InlineData("EdDSA")]
    public void Verify_IntactCredential_DependsOnlyOnTrust(string algorithm) {
        byte[] file = new C2paTestCredential(Authority.CreateSigner(algorithm)).SignPng();

        AssertResult(OfficeProvenanceVerificationStatus.Valid, "assertion.dataHash.match", Verify(file, Authority));
        AssertResult(OfficeProvenanceVerificationStatus.Untrusted, "signingCredential.untrusted", Verify(file, Stranger));
        AssertResult(OfficeProvenanceVerificationStatus.Untrusted, "signingCredential.untrusted", Verify(file));
        AssertResult(OfficeProvenanceVerificationStatus.Invalid, "claimSignature.mismatch", Verify(Change(file, "xmp:iid:test"), Authority));
    }

    [Fact]
    public void Verify_FileWithoutCredential_IsNotPresent() =>
        Assert.Equal(OfficeProvenanceVerificationStatus.NotPresent, Verify(Png, Authority).Status);

    [Fact]
    public void Verify_ChangedFile_IsInvalid() {
        C2paTestSigner signer = Authority.CreateSigner();
        byte[] file = new C2paTestCredential(signer).SignPng();

        AssertResult(OfficeProvenanceVerificationStatus.Invalid, "assertion.dataHash.mismatch", Verify(Change(file, "IDAT", 6, inContent: true), Authority));
        AssertResult(OfficeProvenanceVerificationStatus.Invalid, "assertion.hashedURI.mismatch", Verify(Change(file, "digitalCapture"), Authority));
        // A type that no hash covers, changed so that other readers no longer find the assertions.
        AssertResult(OfficeProvenanceVerificationStatus.Invalid, "claim.malformed", Verify(Change(file, "c2as"), Authority));
        // The carrier is not covered by the binding, so damage to it must not go unnoticed.
        AssertResult(OfficeProvenanceVerificationStatus.Indeterminate, "manifest.structure", Verify(Change(file, "IDAT", -5), Authority));
        // A second reference to an assertion, with another hash.
        AssertResult(OfficeProvenanceVerificationStatus.Invalid, "assertion.hashedURI.mismatch", Verify(
            new C2paTestCredential(signer) { ExtraReferences = new object[] { Reference("c2pa.assertions/c2pa.hash.data", new byte[9]) } }.SignPng(), Authority));
        // Data in the unsigned padding, and an assertion the claim does not list.
        AssertResult(OfficeProvenanceVerificationStatus.Invalid, "claimSignature.mismatch", Verify(new C2paTestCredential(signer) { FillPadding = true }.SignPng(), Authority));
        AssertResult(OfficeProvenanceVerificationStatus.Invalid, "assertion.undeclared", Verify(new C2paTestCredential(signer).SignPng(
            manifests: (_, manifest) => AddAssertion(manifest, Box("cbor", "c2pa.metadata"))), Authority));
    }

    /// <summary>Adds a box to a manifest's assertion store, which the claim does not mention.</summary>
    private static byte[] AddAssertion(byte[] manifest, byte[] box) {
        int store = Encoding.ASCII.GetString(manifest).IndexOf("c2as", StringComparison.Ordinal) - 16, end = store + ReadLength(store);
        byte[] changed = Join(manifest.Take(end).ToArray(), box, manifest.Skip(end).ToArray());
        foreach (int offset in new[] { 0, store }) {
            int length = ReadLength(offset) + box.Length;
            for (int index = 0; index < 4; index++) changed[offset + index] = (byte)(length >> (24 - index * 8));
        }
        return changed;

        int ReadLength(int offset) => manifest[offset] << 24 | manifest[offset + 1] << 16 | manifest[offset + 2] << 8 | manifest[offset + 3];
    }

    [Fact]
    public void Verify_AllowedCertificate_NeedsNoAnchor() {
        C2paTestSigner signer = Stranger.CreateSigner();
        string path = Path.Combine(_directory, "file.png");
        File.WriteAllBytes(path, new C2paTestCredential(signer).SignPng());

        AssertResult(OfficeProvenanceVerificationStatus.Valid, "signingCredential.trusted", new OfficeC2paVerifier().Verify(path,
            new OfficeProvenanceVerificationOptions { AllowedListPath = C2paTestAuthority.WritePem(_directory, signer.Certificate) }));
    }

    [Fact]
    public void Verify_AllowedCertificate_StillRequiresSigningUsage() {
        C2paTestSigner server = Stranger.CreateSigner(usage: "1.3.6.1.5.5.7.3.1");
        string path = Path.Combine(_directory, "server.png");
        File.WriteAllBytes(path, new C2paTestCredential(server).SignPng());

        AssertResult(OfficeProvenanceVerificationStatus.Invalid, "signingCredential.invalid", new OfficeC2paVerifier().Verify(path,
            new OfficeProvenanceVerificationOptions { AllowedListPath = C2paTestAuthority.WritePem(_directory, server.Certificate) }));
    }

    [Fact]
    public void Verify_ExpiredCertificate_NeedsTrustedTimestamp() {
        DateTime signedAt = DateTime.UtcNow.AddYears(-2);
        C2paTestSigner signer = Authority.CreateSigner(notBefore: signedAt.AddDays(-10), notAfter: signedAt.AddDays(10));

        AssertResult(OfficeProvenanceVerificationStatus.Valid, "timeStamp.trusted", Verify(
            new C2paTestCredential(signer) { Stamp = data => Authority.Stamp(data, signedAt) }.SignPng(), Authority));
        AssertResult(OfficeProvenanceVerificationStatus.Untrusted, "timeStamp.untrusted", Verify(
            new C2paTestCredential(signer) { Stamp = data => Stranger.Stamp(data, signedAt) }.SignPng(), Authority));
        AssertResult(OfficeProvenanceVerificationStatus.Invalid, "claimSignature.outsideValidity", Verify(new C2paTestCredential(signer).SignPng(), Authority));
        // A timestamp of something else, and one made after the certificate had expired.
        AssertResult(OfficeProvenanceVerificationStatus.Invalid, "timeStamp.mismatch", Verify(
            new C2paTestCredential(signer) { Stamp = _ => Authority.Stamp(new byte[1], signedAt) }.SignPng(), Authority));
        AssertResult(OfficeProvenanceVerificationStatus.Invalid, "claimSignature.outsideValidity", Verify(
            new C2paTestCredential(signer) { Stamp = data => Authority.Stamp(data, signedAt.AddDays(20)) }.SignPng(), Authority));
    }

    [Fact]
    public void Verify_UnsuitableOrRevokedCertificate_IsInvalid() {
        C2paTestSigner server = Authority.CreateSigner(usage: "1.3.6.1.5.5.7.3.1"), signer = Authority.CreateSigner();

        AssertResult(OfficeProvenanceVerificationStatus.Invalid, "signingCredential.invalid", Verify(new C2paTestCredential(server).SignPng(), Authority));
        AssertResult(OfficeProvenanceVerificationStatus.Valid, "signingCredential.ocsp.notRevoked", Verify(new C2paTestCredential(signer) {
            Stamp = data => Authority.Stamp(data, DateTime.UtcNow.AddMinutes(-1)), OcspResponse = Authority.CreateOcspResponse(signer.Certificate, revoked: false)
        }.SignPng(), Authority));
        AssertResult(OfficeProvenanceVerificationStatus.Invalid, "signingCredential.ocsp.revoked", Verify(
            new C2paTestCredential(signer) { OcspResponse = Authority.CreateOcspResponse(signer.Certificate, revoked: true) }.SignPng(), Authority));
    }

    [Fact]
    public void Verify_BoxBinding_CoversEveryPartOfTheFile() {
        object Entry(string name, int start, int length) => Map(("names", new object[] { name }),
            ("hash", name == "C2PA" ? new byte[1] : Sha256(Png.Skip(start).Take(length).ToArray())));
        byte[] file = new C2paTestCredential(Authority.CreateSigner()).SignPng(_ => ("c2pa.hash.boxes", Map(("alg", "sha256"),
            ("boxes", new[] { Entry("PNGh", 0, 8), Entry("IHDR", 8, 25), Entry("C2PA", 0, 0), Entry("IDAT", 33, 25), Entry("IEND", 58, 12) }))));

        AssertResult(OfficeProvenanceVerificationStatus.Valid, "assertion.boxesHash.match", Verify(file, Authority));
        AssertResult(OfficeProvenanceVerificationStatus.Invalid, "assertion.boxesHash.mismatch", Verify(Change(file, "IDAT", 6, inContent: true), Authority));
        AssertResult(OfficeProvenanceVerificationStatus.Invalid, "assertion.boxesHash.unknownBox", Verify(Join(file, new byte[] { 1 }), Authority));
    }

    [Fact]
    public void Verify_BoxBinding_CanCoverDataBehindAJpegAsOnePart() {
        byte[] image = OfficeIMO.Drawing.OfficeJpegWriter.WriteRgba(8, 8, new byte[256], 32, 80);
        byte[] start = image.Take(2).ToArray(), picture = image.Skip(2).Take(image.Length - 4).ToArray(), end = { 0xFF, 0xD9 }, second = image;
        var parts = new List<object>();
        for (int offset = 0; !parts.Contains("SOS"); offset += 2 + (picture[offset + 2] << 8 | picture[offset + 3])) {
            byte marker = picture[offset + 1];
            parts.Add(marker switch { 0xC4 => "DHT", 0xDA => "SOS", 0xDB => "DQT", 0xDD => "DRI", >= 0xE0 => "APP" + (marker - 0xE0), _ => "SOF" + (marker - 0xC0) });
        }
        object Entry(byte[] data, params object[] names) => Map(("names", names), ("hash", Sha256(data)));
        byte[] store = Box("c2pa", "c2pa", new C2paTestCredential(Authority.CreateSigner()).CreateManifest("urn:c2pa:jpeg", ("c2pa.hash.boxes", Map(("alg", "sha256"),
            ("boxes", new[] { Entry(start, "SOI"), Entry(new byte[1], "C2PA"), Entry(picture, parts.ToArray()), Entry(end, "EOI"), Entry(second, "c2pa.after") })))));
        int length = store.Length + 10;
        byte[] carrier = Join(new byte[] { 0xFF, 0xEB, (byte)(length >> 8), (byte)length, (byte)'J', (byte)'P', 0, 1, 0, 0, 0, 1 }, store);
        byte[] file = Join(start, carrier, picture, end, second), changed = (byte[])file.Clone();
        changed[changed.Length - 3] ^= 1;

        AssertResult(OfficeProvenanceVerificationStatus.Valid, "assertion.boxesHash.match", Verify(file, Authority, ".jpg"));
        AssertResult(OfficeProvenanceVerificationStatus.Invalid, "assertion.boxesHash.mismatch", Verify(changed, Authority, ".jpg"));
    }

    [Fact]
    public void Verify_TooManyOcspResponses_IsIndeterminate() {
        object responses = Map(("ocspVals", Enumerable.Repeat((object)new byte[1], 100).ToArray()));

        Assert.Equal(OfficeProvenanceVerificationStatus.Indeterminate, Verify(
            new C2paTestCredential(Authority.CreateSigner()).SignPng(more: ("c2pa.certificate-status", responses)), Authority).Status);
    }

    [Fact]
    public void Verify_LimitInEarlierCredential_KeepsWhatWasFoundBefore() {
        C2paTestSigner signer = Authority.CreateSigner();
        object nested = Enumerable.Range(0, 40).Aggregate((object)1L, (inner, _) => new[] { inner });

        AssertResult(OfficeProvenanceVerificationStatus.Indeterminate, "signingCredential.ocsp.revoked", Verify(SignWithHistory(
            new C2paTestCredential(signer) { OcspResponse = Authority.CreateOcspResponse(signer.Certificate, revoked: true) }, 1, ("c2pa.soft-binding", nested)), Authority));
    }

    [Fact]
    public void Verify_TiffWithCredentialInItsLastDirectory_NeedsAnIntactImage() {
        AssertResult(OfficeProvenanceVerificationStatus.Valid, "assertion.dataHash.match", Verify(SignTiff(width: 1), Authority, ".tif"));
        AssertResult(OfficeProvenanceVerificationStatus.Indeterminate, "manifest.structure", Verify(SignTiff(width: 0), Authority, ".tif"));
    }

    /// <summary>Signs a TIFF with one pixel and a second directory that holds only the credential.</summary>
    private static byte[] SignTiff(int width) {
        const int image = 122, second = 124, start = 142;
        byte[] Entry(int tag, int type, int count, int value) => Join(BitConverter.GetBytes((ushort)tag), BitConverter.GetBytes((ushort)type), BitConverter.GetBytes(count), BitConverter.GetBytes(value));
        (int Tag, int Value)[] tags = { (256, width), (257, 1), (258, 8), (259, 1), (262, 1), (273, image), (277, 1), (278, 1), (279, 1) };
        byte[] head = Join(new byte[] { (byte)'I', (byte)'I', 42, 0, 8, 0, 0, 0, (byte)tags.Length, 0 },
            Join(tags.Select(tag => Entry(tag.Tag, 3, 1, tag.Value)).ToArray()), BitConverter.GetBytes(second), new byte[2], new byte[] { 1, 0 }); // The last two bytes count the entries of the second directory.
        var credential = new C2paTestCredential(Authority.CreateSigner());
        byte[] store = Array.Empty<byte>();
        for (int pass = 0; pass < 2; pass++) {
            store = Box("c2pa", "c2pa", credential.CreateManifest("urn:c2pa:tiff", ("c2pa.hash.data", Map(("alg", "sha256"),
                ("exclusions", new object[] { Map(("start", second + 6L), ("length", 4L)), Map(("start", (long)start), ("length", pass == 0 ? 10_000L : store.Length)) }),
                ("hash", Sha256(Join(head, Entry(0xCD41, 7, 0, start).Take(4).ToArray(), BitConverter.GetBytes(start), new byte[4])))))));
        }
        return Join(head, Entry(0xCD41, 7, store.Length, start), new byte[4], store);
    }

    [Fact]
    public void Verify_BindingForAnotherFormat_IsInvalid() =>
        AssertResult(OfficeProvenanceVerificationStatus.Invalid, "assertion.bmffHash.mismatch", Verify(
            new C2paTestCredential(Authority.CreateSigner()).SignPng(_ => ("c2pa.hash.bmff.v3", Map(("alg", "sha256"), ("hash", new byte[32])))), Authority));

    [Fact]
    public void Verify_MalformedStore_IsNeverValid() {
        byte[] file = new C2paTestCredential(Authority.CreateSigner()).SignPng();
        int store = PngCarrierOffset + 8;
        // Lengths and types of the store and of the manifest in it.
        foreach (int offset in Enumerable.Range(store, 8).Concat(Enumerable.Range(store + 38, 8))) {
            byte[] changed = (byte[])file.Clone();
            changed[offset] ^= 0x55;
            Assert.NotEqual(OfficeProvenanceVerificationStatus.Valid, Verify(changed, Authority).Status);
        }
    }

    [Fact]
    public void Verify_EarlierManifests_AreCheckedWithinLimits() {
        var credential = new C2paTestCredential(Authority.CreateSigner());
        byte[] intact = SignWithHistory(credential, 1), changed = Change(intact, "digitalCapture");

        AssertResult(OfficeProvenanceVerificationStatus.Valid, "assertion.dataHash.match", Verify(intact, Authority));
        AssertResult(OfficeProvenanceVerificationStatus.Invalid, "ingredient.manifest.mismatch", Verify(changed, Authority));
        // What cannot be checked in an earlier credential, and was not recorded, still counts.
        AssertResult(OfficeProvenanceVerificationStatus.Indeterminate, "assertion.unsupported",
            Verify(SignWithHistory(credential, 1, ("c2pa.session-keys", Map(("keys", Array.Empty<object>())))), Authority));
        OfficeProvenanceVerificationResult deep = Verify(SignWithHistory(credential, 40), Authority);
        Assert.True(deep.Status == OfficeProvenanceVerificationStatus.Indeterminate, string.Join(Environment.NewLine, deep.Findings));
    }

    /// <summary>Signs a PNG whose credential builds on a chain of earlier ones, oldest first in the store.</summary>
    internal static byte[] SignWithHistory(C2paTestCredential credential, int count, params (string, object)[] first) {
        int carrier = 20_000 + count * 7_000;
        byte[] store = Array.Empty<byte>();
        for (int pass = 0; pass < 2; pass++) {
            var manifests = new List<byte[]>();
            (string, object)[] ingredient = first;
            for (int index = 0; index <= count; index++) {
                string label = "urn:c2pa:history-" + index;
                byte[] manifest = credential.CreateManifest(label, ("c2pa.hash.data", Map(("alg", "sha256"), ("pad", new byte[8]),
                    ("exclusions", new object[] { Map(("start", (long)PngCarrierOffset), ("length", (long)carrier)) }), ("hash", Sha256(Png)))), ingredient);
                manifests.Add(manifest);
                ingredient = new (string, object)[] { ("c2pa.ingredient.v3", Map(("relationship", "componentOf"), ("dc:title", "Earlier"),
                    ("validationResults", Map(("activeManifest", Map(("success", Array.Empty<object>()))))), ("activeManifest", Reference("/c2pa/" + label, manifest)))) };
            }
            store = Box("c2pa", "c2pa", manifests.ToArray());
            carrier = store.Length + 12;
        }
        return InsertPng(store);
    }

    [Fact]
    public void Verify_SvgManifestThatDeclaresItsNamespace_IsOneCredential() {
        string Svg(string manifest) => "<svg xmlns=\"http://www.w3.org/2000/svg\"><metadata><c2pa:manifest xmlns:c2pa=\"http://c2pa.org/manifest\">" + manifest + "</c2pa:manifest></metadata></svg>";
        int start = Svg("|").IndexOf('|');
        byte[] hash = Sha256(Encoding.ASCII.GetBytes(Svg(string.Empty)));
        var credential = new C2paTestCredential(Authority.CreateSigner());
        string text = string.Empty;
        for (int pass = 0; pass < 2; pass++) {
            text = Convert.ToBase64String(Box("c2pa", "c2pa", credential.CreateManifest("urn:c2pa:svg", ("c2pa.hash.data", Map(("alg", "sha256"),
                ("exclusions", new object[] { Map(("start", (long)start), ("length", pass == 0 ? 10_000L : text.Length)) }), ("hash", hash))))));
        }

        AssertResult(OfficeProvenanceVerificationStatus.Valid, "assertion.dataHash.match", Verify(Encoding.ASCII.GetBytes(Svg(text)), Authority, ".svg"));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Verify_PdfWithUnreadableCredential_IsNotReportedAsAbsent(bool compressedObjects) {
        byte[] Pdf(string specification, bool cut = false) {
            byte[] content = Encoding.ASCII.GetBytes("1 0 << /Type /Filespec " + specification + " >>");
            if (!compressedObjects) return Join(Encoding.ASCII.GetBytes("%PDF-1.7\n1 0 obj\n"), content, Encoding.ASCII.GetBytes("\nendobj\n2 0 obj\n<< /Length 8 >>\nstream\ndamaged!\nendstream\nendobj\n%%EOF"));
            byte[] packed = OfficeIMO.Core.Internal.OfficeZlibCodec.Compress(content);
            return Join(Encoding.ASCII.GetBytes("%PDF-1.7\n1 0 obj\n<< /Type /ObjStm /Filter /FlateDecode >>\nstream\n"), cut ? packed.Take(packed.Length / 2).ToArray() : packed, Encoding.ASCII.GetBytes("\nendstream\nendobj\n%%EOF"));
        }

        AssertResult(OfficeProvenanceVerificationStatus.Indeterminate, "manifest.unsupported", Verify(Pdf("/AFRelationship /C2PA_Manifest"), Authority, ".pdf"));
        Assert.Equal(OfficeProvenanceVerificationStatus.NotPresent, Verify(Pdf("/AFRelationship /Data /Desc (/C2PA_Manifest)"), Authority, ".pdf").Status);
        if (compressedObjects) Assert.Equal(OfficeProvenanceVerificationStatus.Indeterminate, Verify(Pdf("/AFRelationship /Data", cut: true), Authority, ".pdf").Status);
    }

    [Fact]
    public void Verify_PdfWithStreamKeywordInsideCompressedData_ReadsTheWholeStream() {
        // Uncompressed zlib data: 1 0 << /Desc (endstream) >>
        byte[] packed = Convert.FromBase64String("eAEBGwDk/zEgMCA8PCAvRGVzYyAoZW5kc3RyZWFtKSA+PmK2B7g=");

        Assert.Equal(OfficeProvenanceVerificationStatus.NotPresent, Verify(Join(Encoding.ASCII.GetBytes("%PDF-1.7\n1 0 obj\n<< /Type /ObjStm /Filter /FlateDecode /Length " + packed.Length + " >>\nstream\n"),
            packed, Encoding.ASCII.GetBytes("\nendstream\nendobj\n%%EOF")), Authority, ".pdf").Status);
    }

    [Fact]
    public void Assess_LinkToCredentialOutsideTheFolder_KeepsTheRestOfTheReport() {
        string path = Path.Combine(_directory, "page.html");
        File.WriteAllText(path, "<html><head><link rel=\"c2pa-manifest\" href=\"../claim.c2pa\"></head><body>Text</body></html>");

        OfficeProvenanceAssessmentReport report = OfficeProvenanceAssessment.InspectFile(path, verifier: new OfficeC2paVerifier());

        AssertResult(OfficeProvenanceVerificationStatus.Indeterminate, "manifest.inaccessible", report.Verification!);
        Assert.NotNull(report.TextIntegrity);
    }

    [Fact]
    public void Verify_ZipCollection_CoversFilesAndDirectory() {
        byte[] file = SignZip(new C2paTestCredential(Authority.CreateSigner()));

        AssertResult(OfficeProvenanceVerificationStatus.Valid, "assertion.collectionHash.match", Verify(file, Authority, ".zip"));
        AssertResult(OfficeProvenanceVerificationStatus.Invalid, "assertion.collectionHash.mismatch", Verify(Change(file, "hello"), Authority, ".zip"));
        // The credential's own local header is not signed: a changed size field there must not go unnoticed.
        Assert.Equal(OfficeProvenanceVerificationStatus.Indeterminate, Verify(Change(file, "META-INF/content_credential.c2pa", -12), Authority, ".zip").Status);
    }

    private static byte[] SignZip(C2paTestCredential credential) {
        const string name = "a.txt";
        byte[] content = Encoding.ASCII.GetBytes("hello"), store = Array.Empty<byte>(), zip = Array.Empty<byte>();
        byte[] fileHash = new byte[32], directoryHash = new byte[32];
        for (int pass = 0; pass < 2; pass++) {
            store = Box("c2pa", "c2pa", credential.CreateManifest("urn:c2pa:zip", ("c2pa.hash.collection.data", Map(("alg", "sha256"),
                ("uris", new object[] { Map(("uri", name), ("hash", fileHash)) }), ("zip_central_directory_hash", directoryHash)))));
            zip = StoredZip((name, content), ("META-INF/content_credential.c2pa", store));
            int second = Find(zip, 0x04034B50, 1), directory = Find(zip, 0x02014B50, 0), storeHeader = Find(zip, 0x02014B50, directory + 1);
            fileHash = Sha256(zip.Take(second).ToArray());
            directoryHash = Sha256(Join(zip.Skip(directory).Take(storeHeader + 16 - directory).ToArray(), zip.Skip(storeHeader + 20).ToArray()));
        }
        return zip;

        static int Find(byte[] data, uint signature, int start) => Enumerable.Range(start, data.Length - 4 - start).First(offset => BitConverter.ToUInt32(data, offset) == signature);
    }

    // A credential has to be stored. ZipArchive on .NET Framework writes a deflate stream even without compression.
    private static byte[] StoredZip(params (string Name, byte[] Data)[] entries) {
        using var output = new MemoryStream();
        using var directory = new MemoryStream();
        using var writer = new BinaryWriter(output);
        using var directoryWriter = new BinaryWriter(directory);
        foreach ((string name, byte[] data) in entries) {
            int local = (int)output.Position;
            writer.Write(0x04034B50u);
            WriteFields(writer);
            writer.Write((ushort)0); // Extra field length.
            writer.Write(Encoding.ASCII.GetBytes(name));
            writer.Write(data);

            directoryWriter.Write(0x02014B50u);
            directoryWriter.Write((ushort)20);
            WriteFields(directoryWriter);
            directoryWriter.Write(new byte[12]); // Extra field, comment, disk and attributes.
            directoryWriter.Write(local);
            directoryWriter.Write(Encoding.ASCII.GetBytes(name));

            void WriteFields(BinaryWriter target) {
                target.Write((ushort)20);
                target.Write((ushort)0); // Flags.
                target.Write((ushort)0); // Stored.
                target.Write((ushort)0); // Midnight, 1 January 2026.
                target.Write((ushort)((2026 - 1980) << 9 | 1 << 5 | 1));
                target.Write(OfficeIMO.Drawing.OfficeCrc32.Compute(data, 0, data.Length));
                target.Write(data.Length);
                target.Write(data.Length);
                target.Write((ushort)name.Length);
            }
        }
        int start = (int)output.Position;
        writer.Write(directory.ToArray());
        writer.Write(0x06054B50u);
        writer.Write(0); // Disk numbers.
        writer.Write((ushort)entries.Length);
        writer.Write((ushort)entries.Length);
        writer.Write((int)directory.Length);
        writer.Write(start);
        writer.Write((ushort)0);
        return output.ToArray();
    }
}

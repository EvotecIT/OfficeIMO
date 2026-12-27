using System.IO.Compression;
using OfficeIMO.Drawing;
using OfficeIMO.Provenance;
using OfficeIMO.Security;
using Org.BouncyCastle.Crypto.Parameters;
using static OfficeIMO.Tests.C2paTestCredential;

namespace OfficeIMO.Tests;

public sealed class OfficeC2paSignerTests : IDisposable {
    private static readonly C2paTestAuthority Authority = new("Test Root");
    private readonly string _directory = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "officeimo-c2pa-" + Guid.NewGuid().ToString("N"))).FullName;

    public void Dispose() => Directory.Delete(_directory, true);

    /// <summary>A key that only signs, like one in a smart card or a hardware module.</summary>
    private sealed class DeviceKey : ECDsa {
        private readonly C2paTestSigner _signer;
        internal DeviceKey(C2paTestSigner signer) {
            _signer = signer;
            KeySizeValue = ((ECPrivateKeyParameters)signer.PrivateKey).Parameters.N.BitLength;
        }
        public override byte[] SignHash(byte[] hash) {
            var signer = new Org.BouncyCastle.Crypto.Signers.ECDsaSigner();
            signer.Init(true, _signer.PrivateKey);
            return signer.GenerateSignature(hash).SelectMany(part => Org.BouncyCastle.Utilities.BigIntegers.AsUnsignedByteArray((KeySize + 7) / 8, part)).ToArray();
        }
        public override bool VerifyHash(byte[] hash, byte[] signature) => throw new NotSupportedException();
        public override ECParameters ExportParameters(bool includePrivateParameters) => throw new CryptographicException("The key cannot be exported.");
        public override ECParameters ExportExplicitParameters(bool includePrivateParameters) => throw new CryptographicException("The key cannot be exported.");
    }

    private static OfficeC2paSigner CreateSigner(C2paTestSigner? signer = null, Rfc3161TimestampClient? timestamps = null, C2paTestSigner? certificateOf = null) {
        signer ??= Authority.CreateSigner();
#pragma warning disable SYSLIB0057
        var certificate = new X509Certificate2((certificateOf ?? signer).Certificate.GetEncoded());
#pragma warning restore SYSLIB0057
        return new OfficeC2paSigner(certificate, timestampClient: timestamps, privateKey: signer.Algorithm == "PS256"
            ? RSA.Create(Org.BouncyCastle.Security.DotNetUtilities.ToRSAParameters((RsaPrivateCrtKeyParameters)signer.PrivateKey))
            : new DeviceKey(signer));
    }

    private static readonly OfficeProvenanceClaim NewClaim = new("OfficeIMO tests",
        new[] { new OfficeProvenanceAction(OfficeProvenanceActionKind.Created, OfficeProvenanceDigitalSourceKind.DigitalCapture) }, "Title");
    private static readonly OfficeProvenanceClaim DerivedClaim = new("OfficeIMO tests",
        new[] { new OfficeProvenanceAction(OfficeProvenanceActionKind.Opened), new OfficeProvenanceAction(OfficeProvenanceActionKind.Edited) });

    private string Save(string name, byte[] content) {
        string path = Path.Combine(_directory, name);
        File.WriteAllBytes(path, content);
        return path;
    }

    private string Output(string extension) => Path.Combine(_directory, Guid.NewGuid().ToString("N") + extension);

    private string Sign(string input, string? parent = null, OfficeC2paSigner? signer = null) {
        string output = Output(Path.GetExtension(input));
        OfficeProvenanceSigningResult result = (signer ?? CreateSigner()).Sign(new OfficeProvenanceSigningRequest(input, output, parent == null ? NewClaim : DerivedClaim, parent));
        Assert.True(result.Succeeded, string.Join(Environment.NewLine, result.Findings));
        Assert.Equal(output, result.OutputPath);
        return output;
    }

    private OfficeProvenanceVerificationResult Verify(string path) =>
        new OfficeC2paVerifier().Verify(path, new OfficeProvenanceVerificationOptions { TrustAnchorsPath = Authority.WritePem(_directory) });

    private void AssertStatus(OfficeProvenanceVerificationStatus expected, string path) {
        OfficeProvenanceVerificationResult result = Verify(path);
        Assert.True(expected == result.Status, result.Status + ": " + string.Join(Environment.NewLine, result.Findings));
    }

    private static byte[] BigEndian(int value) => new[] { (byte)(value >> 24), (byte)(value >> 16), (byte)(value >> 8), (byte)value };

    /// <summary>A file whose content ends with recognizable bytes.</summary>
    private static byte[] CreateContent(string extension) {
        switch (extension) {
            case ".svg": return Encoding.UTF8.GetBytes("<?xml version=\"1.0\"?><!-- a > b --><é:svg xmlns:é=\"http://www.w3.org/2000/svg\" width=\"4\" height=\"4\"><é:text>content-end</é:text></é:svg>");
            case ".mp4": return CreateMovie();
            case ".docx": {
                using var document = new MemoryStream();
                using (var archive = new ZipArchive(document, ZipArchiveMode.Create, leaveOpen: true)) {
                    foreach ((string name, string text) in new[] {
                        ("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"xml\" ContentType=\"application/xml\"/></Types>"),
                        ("word/document.xml", "<document>text</document>") }) {
                        using Stream stream = archive.CreateEntry(name, CompressionLevel.NoCompression).Open();
                        byte[] bytes = Encoding.UTF8.GetBytes(text);
                        stream.Write(bytes, 0, bytes.Length);
                    }
                }
                return document.ToArray();
            }
        }
        var image = new OfficeRasterImage(24, 24);
        for (int index = 0; index < 576; index++) image.SetPixel(index % 24, index / 24, OfficeColor.FromRgb((byte)(index * 7), (byte)(index * 13), (byte)(index * 29)));
        return image.ToBytes(extension switch {
            ".jpg" => OfficeImageExportFormat.Jpeg,
            ".png" => OfficeImageExportFormat.Png,
            ".webp" => OfficeImageExportFormat.Webp,
            ".gif" => OfficeImageExportFormat.Gif,
            ".avif" => OfficeImageExportFormat.Avif,
            _ => OfficeImageExportFormat.Tiff
        });
    }

    /// <summary>A video with one chunk, whose position is written in the header.</summary>
    private static byte[] CreateMovie() {
        byte[] type = PlainBox("ftyp", Encoding.ASCII.GetBytes("isom\0\0\0\0isom")), data = PlainBox("mdat", Encoding.ASCII.GetBytes("chunk-data"));
        byte[] Header(int chunk) => PlainBox("moov", PlainBox("trak", PlainBox("mdia", PlainBox("minf", PlainBox("stbl",
            PlainBox("stco", Join(new byte[4], BigEndian(1), BigEndian(chunk))))))));
        return Join(type, Header(type.Length + Header(0).Length + 8), data);
    }

    [Theory]
    [InlineData(".jpg")]
    [InlineData(".png")]
    [InlineData(".gif")]
    [InlineData(".webp")]
    [InlineData(".tif")]
    [InlineData(".svg")]
    [InlineData(".avif")]
    [InlineData(".mp4")]
    [InlineData(".docx")]
    public void Sign_File_IsValidUntilChanged(string extension) {
        byte[] content = CreateContent(extension);
        string input = Save("input" + extension, content), signed = Sign(input);

        AssertStatus(OfficeProvenanceVerificationStatus.Valid, signed);
        byte[] changed = File.ReadAllBytes(signed);
        byte[] marker = extension switch {
            ".svg" => Encoding.ASCII.GetBytes("content-end"),
            ".docx" => Encoding.ASCII.GetBytes("text</document>"),
            _ => content.Skip(content.Length / 2).Take(8).ToArray() // Inside the picture or video data.
        };
        int position = Enumerable.Range(0, changed.Length - marker.Length + 1).Last(offset => marker.Select((value, index) => changed[offset + index] == value).All(same => same));
        changed[position] ^= 2;
        AssertStatus(OfficeProvenanceVerificationStatus.Invalid, Save("changed" + extension, changed));

        if (extension is ".svg" or ".mp4" or ".docx") return;
        Assert.True(OfficeRasterImage.TryLoad(content, out OfficeRasterImage? before));
        Assert.True(OfficeRasterImage.TryLoad(File.ReadAllBytes(signed), out OfficeRasterImage? after));
        Assert.Equal(before!.GetPixels(), after!.GetPixels());
    }

    [Fact]
    public void Sign_TiffWithSeveralPages_KeepsThemAndTheCredential() {
        byte[] page = CreateContent(".tif");
        bool little = page[0] == 'I';
        int Read(int offset, int size) => Enumerable.Range(0, size).Sum(index => page[offset + index] << 8 * (little ? index : size - 1 - index));
        int directory = Read(4, 4), end = directory + 2 + Read(directory, 2) * 12;
        // A copy of the directory is a second page with the same picture.
        byte[] second = page.Skip(directory).Take(end + 4 - directory).ToArray(), pages = Join(page, new byte[page.Length % 2], second);
        for (int index = 0; index < 4; index++) pages[end + index] = (byte)(pages.Length - second.Length >> 8 * (little ? index : 3 - index));

        string first = Sign(Save("input.tif", pages)), again = Sign(first, parent: first);
        foreach (string path in new[] { first, again }) {
            AssertStatus(OfficeProvenanceVerificationStatus.Valid, path);
            byte[] signed = File.ReadAllBytes(path);
            Assert.Equal(pages.Take(end), signed.Take(end));
            Assert.Equal(second.Take(second.Length - 4), signed.Skip(pages.Length - second.Length).Take(second.Length - 4));
            // The directory with the credential is no page.
            Assert.True(OfficeRasterContainerInspector.TryInspect(signed, out OfficeRasterContainerInfo? container));
            Assert.Equal(2, container!.Frames.Count);
            Assert.True(OfficeRasterImage.TryLoad(signed, out _));
            // Other tools also write such a directory behind a single page. Removing the metadata has to remove it.
            byte[] single = (byte[])signed.Clone();
            Buffer.BlockCopy(signed, pages.Length - 4, single, end, 4);
            Assert.True(OfficeRasterContainerInspector.TryInspect(single, out container));
            Assert.Single(container!.Frames);
            byte[] stripped = OfficeImageOptimizer.Optimize(single, new OfficeImageOptimizationRequest(24, 24) { MetadataPolicy = OfficeImageMetadataPolicy.Strip }).Bytes;
            Assert.DoesNotContain("c2pa.claim", Encoding.ASCII.GetString(stripped));
        }
    }

    [Fact]
    public void Sign_BigTiffWithStrips_IsValid() {
        byte[] Little(long value, int size) => Enumerable.Range(0, size).Select(index => (byte)(value >> 8 * index)).ToArray();
        // Width, height, bits, compression, color, strip position, samples, rows, strip length; the pixels follow the directory.
        (int Tag, int Value)[] tags = { (256, 4), (257, 4), (258, 8), (259, 1), (262, 1), (273, 16 + 8 + 9 * 20 + 8), (277, 1), (278, 4), (279, 16) };
        byte[] tiff = Join(Encoding.ASCII.GetBytes("II"), Little(43, 2), Little(8, 4), Little(16, 8), Little(tags.Length, 8),
            Join(tags.Select(tag => Join(Little(tag.Tag, 2), Little(3, 2), Little(1, 8), Little(tag.Value, 8))).ToArray()), Little(0, 8), Little(0x0102030405060708, 16));

        string first = Sign(Save("input.tif", tiff)), again = Sign(first, parent: first);
        foreach (string path in new[] { first, again }) AssertStatus(OfficeProvenanceVerificationStatus.Valid, path);
    }

    /// <summary>HDR photos carry a second picture, and an index in the first one says where each begins and ends.</summary>
    [Fact]
    public void Sign_JpegWithSeveralPictures_KeepsTheirIndexRight() {
        byte[] first = CreateContent(".jpg"), second = CreateContent(".jpg");
        const int indexLength = 90; // Marker and length, "MPF", a TIFF header, a directory with three entries, and two pictures.
        int end = first.Length + indexLength;
        byte[] Entry(int tag, int type, int count, byte[] value) => Join(BigEndian(tag << 16 | type), BigEndian(count), value);
        byte[] Index(int firstEnd, int secondLength) => Join(new byte[] { 0xFF, 0xE2, 0, indexLength - 2 }, Encoding.ASCII.GetBytes("MPF\0MM\0*"), BigEndian(8), new byte[] { 0, 3 },
            Entry(0xB000, 7, 4, Encoding.ASCII.GetBytes("0100")), Entry(0xB001, 4, 1, BigEndian(2)), Entry(0xB002, 7, 32, BigEndian(50)), BigEndian(0),
            BigEndian(0x20030000), BigEndian(firstEnd), BigEndian(0), BigEndian(0), BigEndian(0), BigEndian(secondLength), BigEndian(firstEnd - 10), BigEndian(0));
        byte[] pictures = Join(first.Take(2).ToArray(), Index(end, second.Length), first.Skip(2).ToArray(), second);
        Assert.True(OfficeImageReader.TryValidateContent(pictures, "input.jpg", out _));

        string signed = Sign(Save("input.jpg", pictures)), again = Sign(signed, parent: signed), removed = Save("removed.jpg", OfficeProvenanceRemover.Remove(File.ReadAllBytes(again), "again.jpg").ToBytes());
        foreach (string path in new[] { signed, again }) AssertStatus(OfficeProvenanceVerificationStatus.Valid, path);
        foreach (string path in new[] { signed, again, removed }) Assert.True(OfficeImageReader.TryValidateContent(File.ReadAllBytes(path), path, out _));
        Assert.Equal(pictures, File.ReadAllBytes(removed));

        // The second picture can have a credential too. Signing the file again must not touch it.
        byte[] signedSecond = File.ReadAllBytes(Sign(Save("second.jpg", second)));
        string both = Sign(Save("both.jpg", Join(first.Take(2).ToArray(), Index(end, signedSecond.Length), first.Skip(2).ToArray(), signedSecond))), bothAgain = Sign(both, parent: both);
        foreach (string path in new[] { both, bothAgain }) {
            AssertStatus(OfficeProvenanceVerificationStatus.Valid, path);
            byte[] file = File.ReadAllBytes(path);
            Assert.True(OfficeImageReader.TryValidateContent(file, path, out _));
            Assert.Equal(signedSecond, file.Skip(file.Length - signedSecond.Length));
        }

        // Other producers also write the credential behind the index, and the second picture can have a label of its own.
        byte[] signedFile = File.ReadAllBytes(signed), credential = signedFile.Skip(2).Take(signedFile.Length - pictures.Length).ToArray();
        byte[] labelled = Join(second.Take(2).ToArray(), new byte[] { 0xFF, 0xFE, 0, 21 }, Encoding.ASCII.GetBytes("Made with Google AI"), second.Skip(2).ToArray());
        byte[] behind = Join(first.Take(2).ToArray(), Index(end + credential.Length, labelled.Length), credential, first.Skip(2).ToArray(), labelled);
        Assert.True(OfficeImageReader.TryValidateContent(behind, "input.jpg", out _));
        Assert.Equal(pictures, OfficeProvenanceRemover.Remove(behind, "input.jpg").ToBytes());

        // A damaged index can point at other data of the first picture, which has to stay as it is.
        const int notesLength = 36;
        byte[] notes = Join(new byte[] { 0xFF, 0xEF, 0, notesLength - 2 }, new byte[4], BigEndian(end + notesLength + labelled.Length), new byte[24]), damaged = Index(end + notesLength, labelled.Length);
        BigEndian(indexLength - 8 + 4).CopyTo(damaged, 8 + 8 + 2 + 2 * 12 + 8);
        byte[] damagedFile = Join(first.Take(2).ToArray(), damaged, notes, first.Skip(2).ToArray(), labelled);
        byte[] cleaned = OfficeProvenanceRemover.Remove(damagedFile, "input.jpg").ToBytes();
        Assert.True(cleaned.Length < damagedFile.Length);
        Assert.Equal(damagedFile.Take(end + notesLength), cleaned.Take(end + notesLength));

        // Nothing repairs such an index, so inspection says that it is damaged. One that can be read but names wrong places does not stop signing.
        const string warning = "index of the pictures";
        Assert.DoesNotContain(OfficeProvenanceInspector.Inspect(pictures, "input.jpg").Diagnostics, item => item.Contains(warning));
        Assert.DoesNotContain(OfficeProvenanceInspector.Inspect(File.ReadAllBytes(signed), "input.jpg").Diagnostics, item => item.Contains(warning));
        Assert.Contains(OfficeProvenanceInspector.Inspect(damagedFile, "input.jpg").Diagnostics, item => item.Contains(warning));
        byte[] misplaced = Join(first.Take(2).ToArray(), Index(end + 1, second.Length - 1), first.Skip(2).ToArray(), second);
        OfficeProvenanceSigningResult warned = CreateSigner().Sign(new OfficeProvenanceSigningRequest(Save("misplaced.jpg", misplaced), Output(".jpg"), NewClaim));
        Assert.True(warned.Succeeded, string.Join(Environment.NewLine, warned.Findings));
        Assert.Contains(warned.Findings, item => item.Contains(warning));
    }

    [Fact]
    public void Sign_Video_KeepsItsTablesPointingAtTheMedia() {
        string first = Sign(Save("input.mp4", CreateMovie())), second = Sign(first, parent: first);
        foreach (string path in new[] { first, second }) {
            byte[] signed = File.ReadAllBytes(path);
            int table = Encoding.ASCII.GetString(signed).IndexOf("stco", StringComparison.Ordinal);
            int chunk = signed[table + 12] << 24 | signed[table + 13] << 16 | signed[table + 14] << 8 | signed[table + 15];
            Assert.Equal("chunk-data", Encoding.ASCII.GetString(signed, chunk, 10));
        }
    }

    [Fact]
    public void Sign_FileThatCannotKeepItsContentOrCredential_IsRefused() {
        const int depth = 100_000;
        byte[] nested = Join(Enumerable.Range(0, depth).Select(level => Join(BigEndian(8 * (depth - level)), Encoding.ASCII.GetBytes("moov"))).ToArray());
        byte[] type = PlainBox("ftyp", Encoding.ASCII.GetBytes("isom\0\0\0\0"));
        string emptyCredential = Save("empty.png", InsertPng(Box("c2pa", "c2pa")));

        foreach ((string input, string? parent) in new[] {
            (Save("nested.mp4", Join(type, nested)), null),
            (Save("compressed.mov", Join(type, PlainBox("moov", PlainBox("cmov", new byte[16])), PlainBox("mdat", new byte[16]))), null),
            (emptyCredential, emptyCredential)
        }) {
            string output = Output(Path.GetExtension(input));
            Assert.Equal(OfficeProvenanceSigningStatus.Rejected, CreateSigner().Sign(new OfficeProvenanceSigningRequest(input, output, parent == null ? NewClaim : DerivedClaim, parent)).Status);
            Assert.False(File.Exists(output));
        }
    }

    [Fact]
    public void Sign_OfficeFile_StaysAReadableDocument() {
        using var stream = new MemoryStream();
        using (var document = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Create(stream, DocumentFormat.OpenXml.WordprocessingDocumentType.Document)) {
            document.AddMainDocumentPart().Document = new DocumentFormat.OpenXml.Wordprocessing.Document(new DocumentFormat.OpenXml.Wordprocessing.Body());
        }
        string first = Sign(Save("input.docx", stream.ToArray())), second = Sign(first, parent: first);

        foreach (string path in new[] { first, second }) {
            AssertStatus(OfficeProvenanceVerificationStatus.Valid, path);
            using var document = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(path, false);
            Assert.NotNull(document.MainDocumentPart!.Document!.Body);
            using ZipArchive archive = ZipFile.OpenRead(path);
            using var types = new StreamReader(archive.GetEntry("[Content_Types].xml")!.Open());
            Assert.Single(System.Text.RegularExpressions.Regex.Matches(types.ReadToEnd(), "Extension=\"c2pa\" ContentType=\"application/c2pa\"").Cast<object>());
        }
    }

    [Theory]
    [InlineData(".jpg")]
    [InlineData(".png")]
    [InlineData(".tif")]
    [InlineData(".avif")]
    [InlineData(".mp4")]
    public void Sign_WithParent_KeepsEarlierCredentials(string extension) {
        string first = Sign(Save("input" + extension, CreateContent(extension))), second = Sign(first, parent: first);
        // The parent can also be another file, whose credential moves into the new one.
        string third = Sign(Save("export.png", Png), parent: second);

        foreach ((string path, int count) in new[] { (first, 1), (second, 2), (third, 3) }) {
            AssertStatus(OfficeProvenanceVerificationStatus.Valid, path);
            Assert.Equal(count, System.Text.RegularExpressions.Regex.Matches(Encoding.ASCII.GetString(File.ReadAllBytes(path)), "c2pa\\.claim\\.v2").Count);
        }
    }

    [Fact]
    public void FinalizeFile_SignAsDerived_SignsTheChangedFile() {
        string source = Sign(Save("input.png", Png)), output = Output(".png");
        OfficeProvenanceTransformationResult result = OfficeProvenanceLifecycle.FinalizeFile(source, Save("edited.png", CreateContent(".png")), output,
            new OfficeProvenanceTransformationOptions { Policy = OfficeProvenanceTransformationPolicy.SignAsDerived, Claim = DerivedClaim }, CreateSigner());

        Assert.True(result.Signing!.Succeeded);
        AssertStatus(OfficeProvenanceVerificationStatus.Valid, output);
    }

    [Fact]
    public void Sign_ChangedParent_RecordsTheProblem() {
        byte[] parent = File.ReadAllBytes(Sign(Save("input.png", Png)));
        parent[parent.Length - 20] ^= 1; // In the picture data.
        string output = Output(".png");
        OfficeProvenanceSigningResult result = CreateSigner().Sign(new OfficeProvenanceSigningRequest(Path.Combine(_directory, "input.png"), output, DerivedClaim, Save("parent.png", parent)));

        Assert.True(result.Succeeded);
        Assert.Contains(result.Findings, finding => finding.Contains("changed after signing"));
        Assert.Contains("assertion.dataHash.mismatch", Encoding.ASCII.GetString(File.ReadAllBytes(output)));
        AssertStatus(OfficeProvenanceVerificationStatus.Valid, output);
    }

    /// <summary>A certificate can expire long after a later credential kept the earlier one.</summary>
    [Fact]
    public void Sign_ParentWithExpiredHistory_RecordsEveryExpiry() {
        C2paTestSigner expired = Authority.CreateSigner(notBefore: DateTime.UtcNow.AddYears(-2), notAfter: DateTime.UtcNow.AddYears(-1));
        string parent = Save("history.png", OfficeC2paVerifierTests.SignWithHistory(new C2paTestCredential(expired), 2)), signed = Sign(parent, parent: parent);

        AssertStatus(OfficeProvenanceVerificationStatus.Valid, signed);
        Assert.Equal(3, System.Text.RegularExpressions.Regex.Matches(Encoding.ASCII.GetString(File.ReadAllBytes(signed)), "claimSignature\\.outsideValidity").Count);
    }

    [Fact]
    public void Sign_NeverDropsACredential() {
        string signed = Sign(Save("input.png", Png)), other = Sign(Path.Combine(_directory, "input.png")), output = Output(".png");
        foreach (OfficeProvenanceSigningRequest request in new[] {
            new OfficeProvenanceSigningRequest(signed, output, NewClaim),
            new OfficeProvenanceSigningRequest(signed, output, DerivedClaim, other)
        }) {
            Assert.Equal(OfficeProvenanceSigningStatus.Rejected, CreateSigner().Sign(request).Status);
            Assert.False(File.Exists(output));
        }
    }

    [Theory]
    [InlineData("ES384")]
    [InlineData("ES512")]
    [InlineData("PS256")]
    public void Sign_OtherKeys_AreSupported(string algorithm) =>
        AssertStatus(OfficeProvenanceVerificationStatus.Valid, Sign(Save("input.png", Png), signer: CreateSigner(Authority.CreateSigner(algorithm))));

    [Fact]
    public void Sign_KeyOrCertificateThatDoesNotFit_LeavesNoFile() {
        string input = Save("input.png", Png), output = Output(".png");
        var request = new OfficeProvenanceSigningRequest(input, output, NewClaim);

        Assert.Equal(OfficeProvenanceSigningStatus.Error, CreateSigner(certificateOf: Authority.CreateSigner()).Sign(request).Status);
        Assert.Equal(OfficeProvenanceSigningStatus.Rejected, CreateSigner(Authority.CreateSigner(usage: "1.3.6.1.5.5.7.3.1")).Sign(request).Status);
        Assert.Equal(OfficeProvenanceSigningStatus.Error, CreateSigner(Authority.CreateSigner(notAfter: DateTime.UtcNow.AddHours(-1))).Sign(request).Status);
        Assert.Equal(new[] { input }, Directory.GetFiles(_directory));
    }

    [Fact]
    public void Sign_WithTimestampClient_AddsItsTimestamp() {
        var client = new Rfc3161TimestampClient((request, _) => Task.FromResult(Authority.Respond(request)), new CertificateValidationOptions { ChainEvaluator = (_, _) => true });
        string signed = Sign(Save("input.png", Png), signer: CreateSigner(timestamps: client));

        OfficeProvenanceVerificationResult result = Verify(signed);
        Assert.Equal(OfficeProvenanceVerificationStatus.Valid, result.Status);
        Assert.Contains(result.Findings, finding => finding.StartsWith("timeStamp.trusted:", StringComparison.Ordinal));

        var broken = new Rfc3161TimestampClient((_, _) => throw new IOException("The authority cannot be reached."));
        string output = Output(".png");
        OfficeProvenanceSigningResult failed = CreateSigner(timestamps: broken).Sign(new OfficeProvenanceSigningRequest(Path.Combine(_directory, "input.png"), output, NewClaim));
        Assert.Equal(OfficeProvenanceSigningStatus.Error, failed.Status);
        Assert.False(File.Exists(output));
    }
}

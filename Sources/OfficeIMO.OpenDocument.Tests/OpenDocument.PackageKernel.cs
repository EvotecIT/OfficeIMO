using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.OpenDocument.Testing;
using Xunit;

namespace OfficeIMO.OpenDocument.Tests;

public class OpenDocumentPackageKernelTests {
    [Theory]
    [InlineData(OdfDocumentKind.Text, OdfMediaTypes.Text)]
    [InlineData(OdfDocumentKind.Spreadsheet, OdfMediaTypes.Spreadsheet)]
    [InlineData(OdfDocumentKind.Presentation, OdfMediaTypes.Presentation)]
    public void CreatesValidMinimalPackageWithRequiredMimetypeShape(OdfDocumentKind kind, string mediaType) {
        OdfDocument document = Create(kind);

        byte[] bytes = document.ToBytes();

        Assert.True(document.Validate().IsValid);
        AssertMimetypeLocalHeader(bytes);
        using var stream = new MemoryStream(bytes);
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read);
        Assert.Equal("mimetype", archive.Entries[0].FullName);
        Assert.Equal(mediaType, ReadText(archive.GetEntry("mimetype")!));

        XDocument manifest = ReadXml(archive.GetEntry("META-INF/manifest.xml")!);
        XNamespace ns = "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0";
        XElement rootEntry = manifest.Root!.Elements(ns + "file-entry")
            .Single(element => (string?)element.Attribute(ns + "full-path") == "/");
        Assert.Equal(mediaType, (string?)rootEntry.Attribute(ns + "media-type"));
        Assert.Equal("1.4", (string?)manifest.Root!.Attribute(ns + "version"));

        OdfDocument reopened = Load(kind, bytes);
        Assert.Equal(kind, reopened.Kind);
        Assert.True(reopened.Validate().IsValid);
    }

    [Fact]
    public void NativePackageWriterRoundTripsUnicodeEntryNames() {
        OdtDocument document = OdtDocument.Create();
        byte[] expected = Encoding.UTF8.GetBytes("Zażółć gęślą jaźń");
        document.Package.AddOrReplaceEntry("Media/zażółć.txt", expected, "text/plain");

        byte[] bytes = document.ToBytes();

        using (var stream = new MemoryStream(bytes))
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Read)) {
            ZipArchiveEntry entry = archive.GetEntry("Media/zażółć.txt")!;
            using var output = new MemoryStream();
            using Stream input = entry.Open();
            input.CopyTo(output);
            Assert.Equal(expected, output.ToArray());
        }

        OdtDocument reopened = OdtDocument.Load(new MemoryStream(bytes));
        Assert.Equal(expected, reopened.Package.GetRequiredEntry("Media/zażółć.txt").GetOriginalBytes());
    }

    [Fact]
    public void NativePackageWriterProducesStableDeterministicBytes() {
        OdtDocument document = OdtDocument.Create();
        document.Properties.Title = "Deterministic package";

        byte[] first = document.ToBytes();
        byte[] second = document.ToBytes();

        Assert.Equal(first, second);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativePackageWriterRoundTripsEmptyResources(bool encrypted) {
        OdtDocument document = OdtDocument.Create();
        document.Package.AddOrReplaceEntry("Vendor/empty.bin", Array.Empty<byte>(), "application/octet-stream");
        const string password = "empty-resource-test";
        byte[] bytes = document.ToBytes(new OdfSaveOptions {
            Encryption = encrypted ? new OdfEncryptionOptions { Password = password } : null
        });

        OdtDocument reopened = OdtDocument.Load(new MemoryStream(bytes), new OdfLoadOptions {
            Password = encrypted ? password : null
        });

        Assert.Empty(reopened.Package.GetRequiredEntry("Vendor/empty.bin").GetOriginalBytes());
        Assert.Equal(encrypted, reopened.Security.SourceIsEncrypted);
    }

    [Fact]
    public void PreservesUnknownEntriesAndForeignXmlDuringTargetedMetadataEdit() {
        OdtDocument created = OdtDocument.Create();
        created.Package.AddOrReplaceEntry("Vendor/custom.bin", new byte[] { 1, 3, 5, 7 }, "application/octet-stream");
        XDocument content = created.GetXml("content.xml");
        XNamespace vendor = "urn:example:vendor";
        content.Root!.Add(new XElement(vendor + "extension", new XAttribute(vendor + "flag", "keep")));
        created.MarkPartDirty("content.xml");
        byte[] source = created.ToBytes();

        OdtDocument edited = OdtDocument.Load(new MemoryStream(source));
        edited.Properties.Title = "Updated";
        OdfSaveResult save = edited.Serialize();
        byte[] output = save.Value;

        Assert.Contains("content.xml", save.Report.CopiedEntries);
        Assert.Contains("meta.xml", save.Report.RewrittenEntries);
        OdtDocument reopened = OdtDocument.Load(new MemoryStream(output));
        Assert.Equal("Updated", reopened.Properties.Title);
        Assert.Equal(new byte[] { 1, 3, 5, 7 }, reopened.Package.GetRequiredEntry("Vendor/custom.bin").GetOriginalBytes());
        Assert.NotNull(reopened.GetXml("content.xml").Root!.Element(vendor + "extension"));
    }

    [Fact]
    public void RejectsUnsafeArchiveEntryNames() {
        OdtDocument document = OdtDocument.Create();
        byte[] valid = document.ToBytes();
        byte[] unsafePackage = OdfTestPackageRewriter.Rewrite(valid, additions: new[] {
            new OdfTestPackageEntry("../escape.xml", Encoding.UTF8.GetBytes("<escape/>"))
        });

        Assert.Equal(OfficeLimitOwners.OpenDocument, Assert.Throws<OfficeInvalidFileException>(() => OdtDocument.Load(new MemoryStream(unsafePackage))).Owner);
    }

    [Fact]
    public void ReadsTheFirstNamespacesAndWindowsFolderSeparators() {
        OdtDocument document = OdtDocument.Create();
        document.AddParagraph("Early file").Element.SetAttributeValue(OdfNamespaces.Text + "style-name", "P");
        document.GetXml("content.xml").Root!.Element(OdfNamespaces.Office + "automatic-styles")!.Add(new XElement(OdfNamespaces.Style + "style",
            new XAttribute(OdfNamespaces.Style + "name", "P"), new XAttribute(OdfNamespaces.Style + "family", "paragraph"),
            new XElement(OdfNamespaces.Style + "text-properties", new XAttribute(OdfNamespaces.Fo + "font-weight", "bold"))));
        document.Package.MarkXmlDirty("content.xml");
        byte[] early = Rename(document.ToBytes(), name => name.Replace('/', '\\'), xml => xml
            .Replace(OdfNamespaces.Manifest.NamespaceName, "http://openoffice.org/2001/manifest")
            .Replace(OdfNamespaces.Fo.NamespaceName, "http://www.w3.org/1999/XSL/Format"));

        OdtDocument loaded = OdtDocument.Load(new MemoryStream(early));

        Assert.Equal("Early file", loaded.Paragraphs.Single().Text);
        Assert.Equal("bold", (string?)loaded.GetXml("content.xml").Descendants(OdfNamespaces.Style + "text-properties")
            .Attributes(OdfNamespaces.Fo + "font-weight").Single());
        Assert.Equal(loaded.ToBytes(), OdtDocument.Load(new MemoryStream(loaded.ToBytes())).ToBytes());
        loaded.AddParagraph("Added");
        Assert.True(OdtDocument.Load(new MemoryStream(loaded.ToBytes())).Validate().IsValid);
        loaded.Save(new MemoryStream());
        loaded.AddParagraph("Added after saving");
        using (var saved = new ZipArchive(new MemoryStream(loaded.ToBytes()), ZipArchiveMode.Read))
            foreach (ZipArchiveEntry entry in saved.Entries) {
                using var reader = new StreamReader(entry.Open());
                string xml = reader.ReadToEnd();
                Assert.DoesNotContain("openoffice.org/2001", xml);
                if (entry.FullName is "content.xml" or "styles.xml") Assert.DoesNotContain("1999/XSL/Format", xml);
            }
        byte[] escaping = Rename(document.ToBytes(), name => name == "meta.xml" ? "..\\meta.xml" : name, xml => xml);
        Assert.Throws<OfficeInvalidFileException>(() => OdtDocument.Load(new MemoryStream(escaping)));

        static byte[] Rename(byte[] package, Func<string, string> name, Func<string, string> xml) {
            var output = new MemoryStream();
            using (var source = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read))
            using (var target = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true)) {
                foreach (ZipArchiveEntry entry in source.Entries) {
                    using var reader = new StreamReader(entry.Open());
                    using var writer = new StreamWriter(target.CreateEntry(name(entry.FullName), CompressionLevel.NoCompression).Open());
                    writer.Write(xml(reader.ReadToEnd()));
                }
            }
            return output.ToArray();
        }
    }

    [Fact]
    public void RejectsPackageBeyondConfiguredBudget() {
        OdtDocument document = OdtDocument.Create();
        byte[] bytes = document.ToBytes();
        var options = new OdfLoadOptions { MaxInputBytes = bytes.Length - 1 };

        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() => OdtDocument.Load(new MemoryStream(bytes), options));
        Assert.Equal("opendocument", error.Owner); Assert.Equal("MaxInputBytes", error.LimitName); Assert.Equal(bytes.Length - 1, error.Limit);
    }

    [Fact]
    public void LoadSeekableStreamReadsCompletePackageAndRestoresPosition() {
        OdtDocument document = OdtDocument.Create();
        document.Properties.Title = "Position contract";
        using var stream = new MemoryStream(document.ToBytes());
        long originalPosition = stream.Length;
        stream.Position = originalPosition;

        OdtDocument loaded = OdtDocument.Load(stream);

        Assert.Equal("Position contract", loaded.Properties.Title);
        Assert.Equal(originalPosition, stream.Position);
    }

    [Fact]
    public void WritesOdf13CompatibilityProfileConsistently() {
        OdsDocument document = OdsDocument.Create();
        byte[] bytes = document.ToBytes(new OdfSaveOptions { CompatibilityProfile = OdfCompatibilityProfile.Odf13 });

        using var stream = new MemoryStream(bytes);
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read);
        XNamespace office = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
        XNamespace manifest = "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0";
        Assert.Equal("1.3", (string?)ReadXml(archive.GetEntry("content.xml")!).Root!.Attribute(office + "version"));
        Assert.Equal("1.3", (string?)ReadXml(archive.GetEntry("META-INF/manifest.xml")!).Root!.Attribute(manifest + "version"));
    }

    [Fact]
    public void VersionRewriteRetainsBackedManifestDirectoriesAndRemovesStaleOnes() {
        OdtDocument document = OdtDocument.Create();
        document.Package.AddOrReplaceEntry("Assets/deep/file.bin", new byte[] { 1 }, "application/octet-stream");
        XDocument manifest = document.Package.GetXml("META-INF/manifest.xml");
        XElement root = manifest.Root!;
        root.Add(OdfPackageTemplates.FileEntry("Assets/", string.Empty, null),
            OdfPackageTemplates.FileEntry("Assets/deep/", string.Empty, null),
            OdfPackageTemplates.FileEntry("Stale/", string.Empty, null));
        document.Package.MarkXmlDirty("META-INF/manifest.xml");

        byte[] output = document.ToBytes(new OdfSaveOptions {
            CompatibilityProfile = OdfCompatibilityProfile.Odf13
        });
        OdtDocument reopened = OdtDocument.Load(new MemoryStream(output));
        XDocument rewritten = reopened.Package.GetXml("META-INF/manifest.xml");
        string[] paths = rewritten.Root!.Elements(OdfNamespaces.Manifest + "file-entry")
            .Select(element => (string?)element.Attribute(OdfNamespaces.Manifest + "full-path") ?? string.Empty)
            .ToArray();
        Assert.Contains("Assets/", paths);
        Assert.Contains("Assets/deep/", paths);
        Assert.Contains("Assets/deep/file.bin", paths);
        Assert.DoesNotContain("Stale/", paths);
        Assert.Equal("1.3", (string?)rewritten.Root.Attribute(OdfNamespaces.Manifest + "version"));
    }

    [Fact]
    public void SerializationReportsDirtyStateUntilARealSaveSucceeds() {
        OdtDocument document = OdtDocument.Create();
        using var destination = new MemoryStream();
        document.Save(destination);
        document.Properties.Title = "Changed";

        OdfSaveResult firstSerialization = document.Serialize();
        Assert.Contains("meta.xml", firstSerialization.Report.RewrittenEntries);

        OdfSaveResult repeatedSerialization = document.Serialize();
        Assert.Contains("meta.xml", repeatedSerialization.Report.RewrittenEntries);

        document.Save(destination);
        OdfSaveResult acceptedSerialization = document.Serialize();
        Assert.Empty(acceptedSerialization.Report.RewrittenEntries);
        Assert.Empty(acceptedSerialization.Report.RemovedEntries);
        Assert.Contains("meta.xml", acceptedSerialization.Report.CopiedEntries);
    }

    [Fact]
    public void FailedDestinationWriteDoesNotAcceptDirtyState() {
        OdtDocument document = OdtDocument.Create();
        document.Save(new MemoryStream());
        document.Properties.Title = "Pending";

        Assert.Throws<IOException>(() => document.Save(new ThrowingWriteStream()));
        OdfSaveResult serialization = document.Serialize();

        Assert.Contains("meta.xml", serialization.Report.RewrittenEntries);
    }

    [Fact]
    public void SaveToStreamTruncatesAndRewindsDestination() {
        OdtDocument document = OdtDocument.Create();
        using var destination = new MemoryStream(new byte[32_768], writable: true);

        document.Save(destination);

        Assert.Equal(0, destination.Position);
        Assert.True(destination.Length < 32_768);
        OdtDocument reopened = OdtDocument.Load(destination);
        Assert.Equal(OdfDocumentKind.Text, reopened.Kind);
    }

    [Fact]
    public async Task SaveAsyncWritesTheDocumentAndReportsItsEntries() {
        OdtDocument document = OdtDocument.Create();
        document.Properties.Title = "Async save result";
        using var destination = new MemoryStream();

        OdfSaveReport result = await document.SaveAsync(destination);

        Assert.Equal("Async save result", OdtDocument.Load(destination).Properties.Title);
        result.ThrowIfLoss();
        Assert.Contains("meta.xml", result.RewrittenEntries);
    }

    [Fact]
    public async Task LoadAsyncRestoresPositionAndSaveCopyPreservesAssociatedPath() {
        string sourcePath = Path.Combine(Path.GetTempPath(), "OfficeIMO.OpenDocument.Source." + Guid.NewGuid().ToString("N") + ".odt");
        string copyPath = Path.Combine(Path.GetTempPath(), "OfficeIMO.OpenDocument.Copy." + Guid.NewGuid().ToString("N") + ".odt");
        try {
            OdtDocument source = OdtDocument.Create();
            source.Properties.Title = "Original";
            source.Save(sourcePath);

            OdtDocument loaded = await OdtDocument.LoadAsync(sourcePath);
            loaded.Properties.Title = "Copy";
            await loaded.SaveCopyAsync(copyPath);

            Assert.Equal(Path.GetFullPath(sourcePath), loaded.FilePath);
            Assert.Equal("Original", OdtDocument.Load(sourcePath).Properties.Title);
            Assert.Equal("Copy", OdtDocument.Load(copyPath).Properties.Title);

            using var stream = new System.IO.MemoryStream(loaded.ToBytes());
            stream.Position = stream.Length;
            long originalPosition = stream.Position;
            OdtDocument streamLoaded = await OdtDocument.LoadAsync(stream);
            Assert.Equal(originalPosition, stream.Position);
            Assert.Equal("Copy", streamLoaded.Properties.Title);
            stream.ReadByte();
        } finally {
            if (File.Exists(sourcePath)) File.Delete(sourcePath);
            if (File.Exists(copyPath)) File.Delete(copyPath);
        }
    }

    [Fact]
    public async Task LoadAsyncHonorsPreCanceledTokenAndRestoresPosition() {
        using var stream = new MemoryStream(OdtDocument.Create().ToBytes());
        stream.Position = 3;
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            OdtDocument.LoadAsync(stream, cancellationToken: cancellation.Token));

        Assert.Equal(3, stream.Position);
    }

    private static OdfDocument Create(OdfDocumentKind kind) {
        switch (kind) {
            case OdfDocumentKind.Text: return OdtDocument.Create();
            case OdfDocumentKind.Spreadsheet: return OdsDocument.Create();
            default: return OdpDocument.Create();
        }
    }

    private static OdfDocument Load(OdfDocumentKind kind, byte[] bytes) {
        var stream = new MemoryStream(bytes);
        switch (kind) {
            case OdfDocumentKind.Text: return OdtDocument.Load(stream);
            case OdfDocumentKind.Spreadsheet: return OdsDocument.Load(stream);
            default: return OdpDocument.Load(stream);
        }
    }

    private static void AssertMimetypeLocalHeader(byte[] bytes) {
        Assert.True(bytes.Length > 38);
        Assert.Equal(0x04034b50u, ReadUInt32(bytes, 0));
        Assert.Equal((ushort)0, ReadUInt16(bytes, 8));
        ushort nameLength = ReadUInt16(bytes, 26);
        ushort extraLength = ReadUInt16(bytes, 28);
        Assert.Equal("mimetype", Encoding.UTF8.GetString(bytes, 30, nameLength));
        Assert.Equal((ushort)0, extraLength);
    }

    private static string ReadText(ZipArchiveEntry entry) {
        using var reader = new StreamReader(entry.Open(), Encoding.UTF8);
        return reader.ReadToEnd();
    }

    private static XDocument ReadXml(ZipArchiveEntry entry) {
        using Stream stream = entry.Open();
        return XDocument.Load(stream);
    }

    private static ushort ReadUInt16(byte[] bytes, int offset) => (ushort)(bytes[offset] | (bytes[offset + 1] << 8));

    private static uint ReadUInt32(byte[] bytes, int offset) =>
        (uint)(bytes[offset] | (bytes[offset + 1] << 8) | (bytes[offset + 2] << 16) | (bytes[offset + 3] << 24));

    private sealed class ThrowingWriteStream : MemoryStream {
        public override void Write(byte[] buffer, int offset, int count) => throw new IOException("Simulated destination failure.");
    }
}

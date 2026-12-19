using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.Epub;
using OfficeIMO.Provenance;
using Xunit;

namespace OfficeIMO.Shared.Tests;

public sealed class EpubWriterPackagePreservationContracts {
    private static readonly XNamespace Opf = "http://www.idpf.org/2007/opf";
    private static readonly XNamespace Container = "urn:oasis:names:tc:opendocument:xmlns:container";

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task FileAssociationChangesOnlyAfterSuccessfulFileSaveAndDoesNotChangeThePackage(bool asynchronous) {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-epub-path-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            string sourcePath = Path.Combine(root, "Source.epub"), destination = Path.Combine(root, "Saved.epub");
            byte[] original = EpubWritingContracts.CreateBook().Write().Bytes;
            File.WriteAllBytes(sourcePath, original);
            using EpubPublication book = asynchronous ? await EpubPublication.LoadAsync(sourcePath) : EpubPublication.Load(sourcePath);
            Assert.Equal(sourcePath, book.FilePath);
            var limits = new EpubSaveOptions { MaxOutputBytes = 1 };
            if (asynchronous) Assert.Equal("MaxOutputBytes", (await Assert.ThrowsAsync<OfficeLimitExceededException>(() => book.SaveAsync(destination, limits))).LimitName);
            else Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => book.Save(destination, limits)).LimitName);
            Assert.Equal(sourcePath, book.FilePath);
            Assert.Equal(original, File.ReadAllBytes(sourcePath));
            Assert.False(File.Exists(destination));
            EpubSaveReport report = asynchronous ? await book.SaveAsync(destination) : book.Save(destination);
            Assert.True(report.UsedOriginalPackage);
            Assert.Equal(destination, book.FilePath);
            Assert.Equal(original, File.ReadAllBytes(destination));
            using var stream = new MemoryStream();
            if (asynchronous) await book.SaveAsync(stream);
            else book.Save(stream);
            Assert.Equal(destination, book.FilePath);
            Assert.Equal(original, stream.ToArray());
            Assert.Equal(2, Directory.GetFiles(root).Length);
        } finally {
            Directory.Delete(root, true);
        }
    }

    [Fact]
    public async Task OriginalArchive_EnforcesPhysicalDirectoryCountBeforeSaving() {
        byte[] source = Rewrite(EpubWritingContracts.CreateBook().Write().Bytes,
            new Dictionary<string, byte[]> { ["EPUB/"] = Array.Empty<byte>(), ["META-INF/"] = Array.Empty<byte>() });
        using var archive = new ZipArchive(new MemoryStream(source));
        EpubPublication book = EpubPublication.Load(new MemoryStream(source));
        Assert.Equal(source, book.Write(new EpubSaveOptions { MaxEntries = archive.Entries.Count }).Bytes);
        var limits = new EpubSaveOptions { MaxEntries = archive.Entries.Count - 1 };
        using var destination = new MemoryStream(new byte[] { 1, 2, 3 }, true);
        Assert.Equal("MaxEntries", Assert.Throws<OfficeLimitExceededException>(() => book.Save(destination, limits)).LimitName);
        Assert.Equal("MaxEntries", (await Assert.ThrowsAsync<OfficeLimitExceededException>(() => book.SaveAsync(destination, limits))).LimitName);
        Assert.Equal(new byte[] { 1, 2, 3 }, destination.ToArray());
        Assert.True(book.Write(new EpubSaveOptions { MaxEntries = archive.Entries.Count - 2, CompressEntries = false }).Bytes.Length > 0);
    }

    [Theory]
    [InlineData("manifest")]
    [InlineData("metadata")]
    [InlineData("content")]
    [InlineData("rootfile")]
    [InlineData("unreadable")]
    public void Removal_ProtectsAlternateRootfilesBeforeMutation(string reference) {
        EpubPublication book = AlternatePublication(reference);
        string id = reference == "rootfile" ? "alternate" : "shared";
        byte[] before = book.Write().Bytes;
        Assert.ThrowsAny<InvalidOperationException>(() => book.RemoveResource(id));
        Assert.Contains(book.Manifest, item => item.Id == id);
        Assert.Equal(before, book.Write().Bytes);
    }

    [Fact]
    public void Removal_AllowsUnreferencedPayloadAndPreservesAlternatePackageBytes() {
        EpubPublication book = AlternatePublication("none");
        byte[] alternate = book.GetResourceBytes("alternate");
        book.RemoveResource("shared");
        EpubPublication output = EpubPublication.Load(new MemoryStream(book.Write().Bytes));
        Assert.DoesNotContain("EPUB/shared.dat", output.EntryPaths);
        Assert.Equal(alternate, output.GetResourceBytes("alternate"));
    }

    [Theory]
    [InlineData("xhtml")]
    [InlineData("svg")]
    [InlineData("ncx")]
    public void RaisedEntryBound_AppliesToRetainedXmlInspectionAndWrite(string kind) {
        EpubPublication book = EpubWritingContracts.CreateBook(kind == "ncx" ? EpubVersion.Epub2 : EpubVersion.Epub3);
        string id = kind == "ncx" ? "navigation" : "first";
        if (kind == "svg") {
            id = "illustration";
            book.AddResource(id, "EPUB/illustration.svg", "image/svg+xml", Encoding.UTF8.GetBytes("<svg xmlns='http://www.w3.org/2000/svg'><title>Image</title></svg>"));
        }
        XDocument content = book.GetContentXml(id);
        content.Root!.Add(new XComment(new string('a', 73 * 1024 * 1024)));
        byte[] payload = Encoding.UTF8.GetBytes(content.ToString(SaveOptions.DisableFormatting));
        string path = book.Manifest.Single(item => item.Id == id).Reference.ContainerPath!;
        byte[] source = Rewrite(book.Write().Bytes, new Dictionary<string, byte[]> { [path] = payload });
        book = EpubPublication.Load(new MemoryStream(source), new EpubPublicationLoadOptions { MaxEntryBytes = payload.LongLength + 4096 });
        Assert.Equal(source, book.Write().Bytes);
        Assert.Equal(content.Root.Name, book.GetContentXml(id).Root!.Name);
        if (kind == "ncx") {
            book.Identifier = "urn:example:changed";
            book.Navigation(new[] { new EpubNavigationEntry("First", "EPUB/first.xhtml") });
            book.AddChapter("third", "EPUB/third.xhtml", "Third", "<p>Third</p>");
            Assert.True(book.Write().Bytes.Length > 0);
        } else {
            content.Root.SetAttributeValue("data-edited", "yes");
            book.SetContentXml(id, content);
            Assert.True(book.Write().Bytes.Length > 0);
        }
    }

    [Theory]
    [InlineData("xhtml")]
    [InlineData("svg")]
    public void RawXmlReplacement_AllowsCanonicalEscapingWithinTheRetainedByteBound(string kind) {
        EpubPublication book = EpubPublication.Create(new EpubPublicationCreateOptions { Title = "Bounded raw XML" });
        book.AddChapter("first", "EPUB/first.xhtml", "First", "<p>First</p>");
        if (kind == "svg") book.AddResource("image", "EPUB/image.svg", "image/svg+xml",
            Encoding.UTF8.GetBytes("<svg xmlns='http://www.w3.org/2000/svg'><text>Original</text></svg>"));
        book = EpubPublication.Load(new MemoryStream(book.Write().Bytes), new EpubPublicationLoadOptions { MaxEntryBytes = 2048 });
        string content = kind == "xhtml" ? "<html xmlns='http://www.w3.org/1999/xhtml'><head><title>First</title></head><body><p>" + new string('>', 1000) + "</p></body></html>" :
            "<svg xmlns='http://www.w3.org/2000/svg'><text>" + new string('>', 1000) + "</text></svg>";
        byte[] payload = Encoding.UTF8.GetBytes(content);
        string id = kind == "xhtml" ? "first" : "image";
        book.UpdateResource(id, payload);
        EpubPublication output = EpubPublication.Load(new MemoryStream(book.Write().Bytes), new EpubPublicationLoadOptions { MaxEntryBytes = 2048 });
        Assert.Equal(payload, output.GetResourceBytes(id));
        Assert.Equal(new string('>', 1000), output.GetContentXml(id).Descendants().Last().Value);
    }

    [Theory]
    [InlineData("mimetype")]
    [InlineData("META-INF/container.xml")]
    [InlineData("META-INF/encryption.xml")]
    [InlineData("EPUB/package.opf")]
    [InlineData("EPUB/alternate.opf")]
    public void ControlResourceMutations_RejectRawReplacementAndRemovalBeforeMutation(string path) {
        EpubPublication book = path == "EPUB/alternate.opf" ? AlternatePublication("none") : ControlPublication(path);
        string id = path == "EPUB/alternate.opf" ? "alternate" : "control";
        byte[] before = book.Write().Bytes;
        Assert.Throws<InvalidOperationException>(() => book.UpdateResource(id, Array.Empty<byte>()));
        Assert.Throws<InvalidOperationException>(() => book.RemoveResource(id));
        Assert.Equal(before, book.Write().Bytes);
    }

    [Fact]
    public async Task ManifestedSignatureRemoval_RequiresExplicitPolicyAtSyncAndAsyncSave() {
        EpubPublication book = ControlPublication("META-INF/signatures.xml");
        Assert.Throws<InvalidOperationException>(() => book.UpdateResource("control", Array.Empty<byte>()));
        book.RemoveResource("control");
        using var destination = new MemoryStream(new byte[] { 1, 2, 3 }, true);
        Assert.Throws<InvalidOperationException>(() => book.Save(destination));
        await Assert.ThrowsAsync<InvalidOperationException>(() => book.SaveAsync(destination));
        Assert.Equal(new byte[] { 1, 2, 3 }, destination.ToArray());
        EpubWriteResult result = book.Write(new EpubSaveOptions { RemoveInvalidatedSignatures = true });
        using var archive = new ZipArchive(new MemoryStream(result.Bytes));
        Assert.Null(archive.GetEntry("META-INF/signatures.xml"));
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "EPUB_WRITE_SIGNATURE_REMOVED");
        Assert.False(result.HasLoss);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RemovalBudget_CreditsOnlyPayloadsThatWillActuallyBeReleased(bool retainedAlias) {
        EpubPublication book = EpubPublication.Create(new EpubPublicationCreateOptions { Title = new string('>', 600) });
        book.AddChapter("first", "EPUB/first.xhtml", "First", "<p>First</p>");
        book.AddResource("extra", "EPUB/extra.dat", "application/octet-stream", new byte[4096]);
        byte[] source = book.Write().Bytes;
        XDocument package = XDocument.Parse(Encoding.UTF8.GetString(ReadEntry(source, book.PackagePath)));
        if (retainedAlias) package.Root!.Element(Opf + "manifest")!.Add(new XElement(Opf + "item", new XAttribute("id", "alias"),
            new XAttribute("href", "extra.dat"), new XAttribute("media-type", "application/octet-stream")));
        source = Rewrite(source, new Dictionary<string, byte[]> { [book.PackagePath] = Encoding.UTF8.GetBytes(package.ToString().Replace("&gt;", ">")) });
        using var archive = new ZipArchive(new MemoryStream(source));
        long maximum = archive.Entries.Sum(entry => entry.Length);
        book = EpubPublication.Load(new MemoryStream(source), new EpubPublicationLoadOptions { MaxExpandedBytes = maximum });
        if (retainedAlias) {
            Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => book.RemoveResource("extra"));
            Assert.Equal(source, book.Write().Bytes);
        } else {
            book.RemoveResource("extra");
            using var output = new ZipArchive(new MemoryStream(book.Write().Bytes));
            Assert.Null(output.GetEntry("EPUB/extra.dat"));
            Assert.True(output.Entries.Sum(entry => entry.Length) <= maximum);
            Assert.Equal(new string('>', 600), book.Title);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void EditedContentWithRetainedManifestAliases_ValidatesFragments(bool missingFragment) {
        EpubPublication sourceBook = EpubWritingContracts.CreateBook();
        byte[] source = sourceBook.Write().Bytes;
        XDocument package = XDocument.Parse(Encoding.UTF8.GetString(ReadEntry(source, sourceBook.PackagePath)));
        XElement manifest = package.Root!.Element(Opf + "manifest")!;
        for (int alias = 0; alias < 32; alias++) {
            manifest.Add(new XElement(Opf + "item", new XAttribute("id", "alias-" + alias),
                new XAttribute("href", "first.xhtml"), new XAttribute("media-type", "application/xhtml+xml")));
        }
        source = Rewrite(source, new Dictionary<string, byte[]> {
            [sourceBook.PackagePath] = Encoding.UTF8.GetBytes(package.ToString())
        });
        EpubPublication book = EpubPublication.Load(new MemoryStream(source));
        XDocument content = book.GetContentXml("first");
        XNamespace html = "http://www.w3.org/1999/xhtml";
        XElement body = content.Root!.Element(html + "body")!;
        body.Add(new XElement(html + "p", new XAttribute("id", "target"), "Target"));
        body.Add(new XElement(html + "a", new XAttribute("href", missingFragment ? "#absent" : "#target"), "Link"));
        book.SetContentXml("first", content);

        if (missingFragment) {
            Assert.Throws<InvalidDataException>(() => book.Write());
        } else {
            EpubPublication output = EpubPublication.Load(new MemoryStream(book.Write().Bytes));
            Assert.Contains(output.Manifest, item => item.Id == "alias-31");
            Assert.Contains(output.GetContentXml("first").Descendants(html + "p"), item => (string?)item.Attribute("id") == "target");
        }
    }

    [Fact]
    public void RetainedManifestAliases_AcceptSameLengthContentEdit() {
        EpubPublication original = EpubWritingContracts.CreateBook();
        byte[] source = original.Write().Bytes;
        XDocument package = XDocument.Parse(Encoding.UTF8.GetString(ReadEntry(source, original.PackagePath)));
        XElement manifest = package.Root!.Element(Opf + "manifest")!;
        for (int alias = 0; alias < 64; alias++) {
            manifest.Add(new XElement(Opf + "item", new XAttribute("id", "same-length-alias-" + alias),
                new XAttribute("href", "first.xhtml"), new XAttribute("media-type", "application/xhtml+xml")));
        }
        XDocument content = XDocument.Parse(Encoding.UTF8.GetString(ReadEntry(source, "EPUB/first.xhtml")));
        content.Root!.Add(new XComment(new string('a', 8192)));
        byte[] retained = Encoding.UTF8.GetBytes(content.ToString(SaveOptions.DisableFormatting));
        source = Rewrite(source, new Dictionary<string, byte[]> {
            [original.PackagePath] = Encoding.UTF8.GetBytes(package.ToString()),
            ["EPUB/first.xhtml"] = retained
        });
        EpubPublication book = EpubPublication.Load(new MemoryStream(source));
        string edited = Encoding.UTF8.GetString(retained).Replace(new string('a', 8192), new string('a', 8191) + "b");
        byte[] replacement = Encoding.UTF8.GetBytes(edited);
        Assert.Equal(retained.Length, replacement.Length);
        book.UpdateResource("first", replacement);

        EpubPublication output = EpubPublication.Load(new MemoryStream(book.Write().Bytes));

        Assert.Equal(replacement, output.GetResourceBytes("first"));
        Assert.Contains(output.Manifest, item => item.Id == "same-length-alias-63");
    }

    private static EpubPublication ControlPublication(string path) {
        EpubPublication book = EpubWritingContracts.CreateBook();
        if (path == "META-INF/encryption.xml") book.AddResource("protected", "EPUB/protected.dat", "application/octet-stream", new byte[] { 42 });
        byte[] source = book.Write().Bytes;
        XDocument package = XDocument.Parse(Encoding.UTF8.GetString(ReadEntry(source, book.PackagePath)));
        package.Root!.Element(Opf + "manifest")!.Add(new XElement(Opf + "item", new XAttribute("id", "control"),
            new XAttribute("href", path.StartsWith("EPUB/", StringComparison.Ordinal) ? path.Substring(5) : "../" + path), new XAttribute("media-type", "application/xml")));
        var replacements = new Dictionary<string, byte[]> { [book.PackagePath] = Encoding.UTF8.GetBytes(package.ToString()) };
        if (path == "META-INF/signatures.xml") replacements[path] = Encoding.UTF8.GetBytes("<signatures xmlns='urn:oasis:names:tc:opendocument:xmlns:container'/>");
        if (path == "META-INF/encryption.xml") replacements[path] = Encoding.UTF8.GetBytes(
            "<encryption xmlns='urn:oasis:names:tc:opendocument:xmlns:container' xmlns:e='http://www.w3.org/2001/04/xmlenc#'><e:EncryptedData>" +
            "<e:EncryptionMethod Algorithm='http://www.idpf.org/2008/embedding'/><e:CipherData><e:CipherReference URI='EPUB/protected.dat'/></e:CipherData></e:EncryptedData></encryption>");
        return EpubPublication.Load(new MemoryStream(Rewrite(source, replacements)));
    }

    private static EpubPublication AlternatePublication(string reference) {
        EpubPublication book = EpubWritingContracts.CreateBook();
        book.AddResource("shared", "EPUB/shared.dat", "application/octet-stream", new byte[] { 42 });
        XDocument alternate = book.GetPackageXml();
        alternate.Descendants(Opf + "item").Single(item => (string?)item.Attribute("id") == "shared").Remove();
        alternate.Root!.Element(Opf + "manifest")!.Add(new XElement(Opf + "item", new XAttribute("id", "alternate-content"),
            new XAttribute("href", "alternate.xhtml"), new XAttribute("media-type", "application/xhtml+xml")));
        if (reference == "manifest") alternate.Root.Element(Opf + "manifest")!.Add(new XElement(Opf + "item",
            new XAttribute("id", "shared"), new XAttribute("href", "shared.dat"), new XAttribute("media-type", "application/octet-stream")));
        if (reference == "metadata") alternate.Root.Element(Opf + "metadata")!.Add(new XElement(Opf + "link",
            new XAttribute("rel", "record"), new XAttribute("href", "shared.dat")));
        book.AddResource("alternate", "EPUB/alternate.opf", "application/oebps-package+xml", reference == "unreadable"
            ? Encoding.UTF8.GetBytes("unreadable") : Encoding.UTF8.GetBytes(alternate.ToString()));
        byte[] source = book.Write().Bytes;
        XDocument container = XDocument.Parse(Encoding.UTF8.GetString(ReadEntry(source, "META-INF/container.xml")));
        container.Root!.Element(Container + "rootfiles")!.Add(new XElement(Container + "rootfile",
            new XAttribute("full-path", "EPUB/alternate.opf"), new XAttribute("media-type", "application/oebps-package+xml")));
        source = Rewrite(source, new Dictionary<string, byte[]> {
            ["META-INF/container.xml"] = Encoding.UTF8.GetBytes(container.ToString()),
            ["EPUB/alternate.xhtml"] = Encoding.UTF8.GetBytes("<html xmlns='http://www.w3.org/1999/xhtml'><head><title>Alternate</title>" +
                (reference == "content" ? "<base href='sub/'/>" : "") + "</head><body>" +
                (reference == "content" ? "<a href='../shared.dat'>Shared</a>" : "<p>Alternate</p>") + "</body></html>")
        });
        return EpubPublication.Load(new MemoryStream(source));
    }

    private static byte[] ReadEntry(byte[] source, string path) {
        using var archive = new ZipArchive(new MemoryStream(source));
        using Stream input = archive.GetEntry(path)!.Open();
        using var output = new MemoryStream(); input.CopyTo(output); return output.ToArray();
    }

    private static byte[] Rewrite(byte[] source, Dictionary<string, byte[]> replacements) {
        using var input = new ZipArchive(new MemoryStream(source));
        var entries = input.Entries.ToDictionary(entry => entry.FullName, entry => ReadEntry(source, entry.FullName), StringComparer.Ordinal);
        foreach (var pair in replacements) entries[pair.Key] = pair.Value;
        return OfficeProvenanceZipWriter.Write(entries.OrderBy(pair => pair.Key == "mimetype" ? 0 : 1)
            .Select(pair => new OfficeProvenanceZipWriteEntry(pair.Key, pair.Value.LongLength, pair.Key != "mimetype",
                new DateTimeOffset(1980, 1, 1, 0, 0, 0, TimeSpan.Zero), 0, 0, Array.Empty<byte>(), Array.Empty<byte>(), Array.Empty<byte>(),
                () => new MemoryStream(pair.Value, false))).ToArray(), 256L * 1024 * 1024);
    }
}

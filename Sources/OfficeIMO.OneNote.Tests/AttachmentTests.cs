using System.Security.Cryptography;
using OfficeIMO.OneNote.Html;
using OfficeIMO.OneNote.Markdown;

namespace OfficeIMO.OneNote.Tests;

public sealed class AttachmentTests {
    [Fact]
    public void LargeAttachmentsAreStoredInTheOnefilesFolderAndReadBackFromIt() {
        string folder = Path.Combine(Path.GetTempPath(), "officeimo-onenote-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try {
            byte[] large = Enumerable.Range(0, 4096).Select(index => (byte)index).ToArray();
            byte[] small = { 7, 8, 9 };
            string path = Path.Combine(folder, "Files.one");
            Section(large, small).Save(path, new OneNoteSaveOptions { ExternalFileMinimumBytes = 1024 });

            string external = Assert.Single(Directory.GetFiles(Path.Combine(folder, "Files_onefiles")));
            Assert.Matches(@"^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}\.onebin$", Path.GetFileName(external));
            Assert.Equal(large, File.ReadAllBytes(external));

            OneNoteEmbeddedFile[] fromPath = Attachments(OneNoteSection.Load(path));
            Assert.Equal(large, fromPath[0].Payload!.ToArray(long.MaxValue));
            Assert.Equal(small, fromPath[1].Payload!.ToArray(long.MaxValue));

            using var stream = new MemoryStream(File.ReadAllBytes(path));
            OneNoteSection detached = OneNoteSection.Load(stream);
            Assert.Null(Attachments(detached)[0].Payload);
            Assert.Contains(detached.Diagnostics, diagnostic => diagnostic.Code == "ONENOTE_EXTERNAL_FILE_UNAVAILABLE");
            stream.Position = 0;
            OneNoteSection pointed = OneNoteSection.Load(stream, new OneNoteLoadOptions { ExternalFileFolder = Path.Combine(folder, "Files_onefiles") });
            Assert.Equal(large, Attachments(pointed)[0].Payload!.ToArray(long.MaxValue));
        } finally {
            Directory.Delete(folder, true);
        }
    }

#if NET // .NET Framework has no API to create symbolic links.
    [Fact]
    public void AnAttachmentFileLinkedOutsideTheOnefilesFolderIsRefused() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-onenote-" + Guid.NewGuid().ToString("N"));
        string folder = Directory.CreateDirectory(Path.Combine(root, "notes")).FullName;
        try {
            byte[] large = Enumerable.Range(0, 4096).Select(index => (byte)index).ToArray();
            string path = Path.Combine(folder, "Files.one");
            Section(large, new byte[] { 1 }).Save(path, new OneNoteSaveOptions { ExternalFileMinimumBytes = 1024 });
            string external = Assert.Single(Directory.GetFiles(Path.Combine(folder, "Files_onefiles")));
            string outside = Path.Combine(root, "outside.bin");
            File.WriteAllBytes(outside, new byte[] { 9, 9, 9 });
            File.Delete(external);
            try {
                File.CreateSymbolicLink(external, outside);
            } catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException || exception is PlatformNotSupportedException) {
                return; // Creating symbolic links needs a privilege this machine does not grant.
            }

            OneNoteSection loaded = OneNoteSection.Load(path);

            OneNoteEmbeddedFile attachment = Attachments(loaded)[0];
            Assert.Equal("large.bin", attachment.FileName);
            Assert.Null(attachment.Payload);
            Assert.Contains(loaded.Diagnostics, diagnostic => diagnostic.Code == "ONENOTE_EXTERNAL_FILE_REFUSED");
        } finally {
            Directory.Delete(root, true);
        }
    }

    [Fact]
    public void AFileSwappedForALinkAfterLoadingIsCheckedAgainWhenRead() {
        string folder = Path.Combine(Path.GetTempPath(), "officeimo-onenote-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try {
            byte[] large = Enumerable.Range(0, 4096).Select(index => (byte)index).ToArray();
            string path = Path.Combine(folder, "Files.one");
            Section(large, new byte[] { 1 }).Save(path, new OneNoteSaveOptions { ExternalFileMinimumBytes = 1024 });
            string external = Assert.Single(Directory.GetFiles(Path.Combine(folder, "Files_onefiles")));
            OneNoteSection loaded = OneNoteSection.Load(path, new OneNoteLoadOptions {
                ExternalFilePathFilter = candidate => !candidate.EndsWith("private.bin", StringComparison.Ordinal)
            });
            OneNoteBinaryPayload payload = Attachments(loaded)[0].Payload!;
            Assert.Equal(large, payload.ToArray(long.MaxValue));

            string target = Path.Combine(Path.GetDirectoryName(external)!, "private.bin");
            File.Move(external, target);
            try {
                File.CreateSymbolicLink(external, target);
            } catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException || exception is PlatformNotSupportedException) {
                return; // Creating symbolic links needs a privilege this machine does not grant.
            }

            Assert.Throws<UnauthorizedAccessException>(() => payload.ToArray(long.MaxValue));
        } finally {
            Directory.Delete(folder, true);
        }
    }

#endif

    [Fact]
    public void SavingAChangedAttachmentLeavesTheFileTheSavedSectionUses() {
        string folder = Path.Combine(Path.GetTempPath(), "officeimo-onenote-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try {
            byte[] original = Enumerable.Range(0, 4096).Select(index => (byte)index).ToArray();
            byte[] changed = original.Select(value => (byte)~value).ToArray();
            var options = new OneNoteSaveOptions { ExternalFileMinimumBytes = 1024 };
            string path = Path.Combine(folder, "Files.one");
            Section(original, new byte[] { 1 }).Save(path, options);
            string external = Assert.Single(Directory.GetFiles(Path.Combine(folder, "Files_onefiles")));
            OneNoteSection loaded = OneNoteSection.Load(path);
            Attachments(loaded)[0].Payload = OneNoteBinaryPayload.FromBytes(changed);

            loaded.Save(path, options);

            Assert.Equal(original, File.ReadAllBytes(external));
            Assert.Equal(changed, Attachments(OneNoteSection.Load(path))[0].Payload!.ToArray(long.MaxValue));
        } finally {
            Directory.Delete(folder, true);
        }
    }

    [Fact]
    public void PackagedAttachmentsFollowTheAssetLimits() {
        byte[] first = Enumerable.Range(0, 1500).Select(index => (byte)index).ToArray();
        byte[] second = first.Select(value => (byte)~value).ToArray();
        var notebook = new OneNoteNotebook { Name = "Files" };
        notebook.Sections.Add(Section(first, second));
        byte[] package = OneNotePackageWriter.Write(notebook, new OneNoteSaveOptions { ExternalFileMinimumBytes = 1024 });

        OneNoteSection perFile = Read(package, new OneNoteLoadOptions { MaxAssetBytes = 1024 });
        OneNoteSection total = Read(package, new OneNoteLoadOptions { MaxAssetBytes = 2000, MaxTotalAssetBytes = 2000 });

        Assert.All(Attachments(perFile), attachment => Assert.Null(attachment.Payload));
        Assert.Contains(perFile.Diagnostics, diagnostic => diagnostic.Code == "ONENOTE_EXTERNAL_FILE_UNAVAILABLE");
        Assert.Single(Attachments(total), attachment => attachment.Payload == null);

        static OneNoteSection Read(byte[] bytes, OneNoteLoadOptions options) => Assert.Single(OneNotePackageReader.Read(new MemoryStream(bytes), "Files.onepkg",
            new OneNoteNotebookReaderOptions { OneNoteOptions = options }).Sections);
    }

    [Fact]
    public void ExtractionStopsWhenCancelled() {
        OneNoteSection section = OneNoteSection.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", "testOneNoteEmbeddedWordDoc.one"));
        string folder = Path.Combine(Path.GetTempPath(), "officeimo-onenote-" + Guid.NewGuid().ToString("N"));
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        Assert.ThrowsAny<OperationCanceledException>(() => OneNoteFileExtractor.Extract(section, folder, null, cancellation.Token));

        Assert.False(Directory.Exists(folder));
    }

    [Fact]
    public void NotebookFoldersAndPackagesCarryTheOnefilesFolder() {
        byte[] large = Enumerable.Range(0, 4096).Select(index => (byte)(index * 7)).ToArray();
        var notebook = new OneNoteNotebook { Name = "Files" };
        notebook.Sections.Add(Section(large, new byte[] { 1 }));
        var options = new OneNoteSaveOptions { ExternalFileMinimumBytes = 1024 };

        OneNoteNotebook package = OneNotePackageReader.Read(new MemoryStream(OneNotePackageWriter.Write(notebook, options)), "Files.onepkg");
        Assert.Equal(large, Attachments(Assert.Single(package.Sections))[0].Payload!.ToArray(long.MaxValue));

        string folder = Path.Combine(Path.GetTempPath(), "officeimo-onenote-" + Guid.NewGuid().ToString("N"));
        try {
            OneNoteNotebookWriter.Write(notebook, folder, options);
            Assert.Single(Directory.GetFiles(Path.Combine(folder, "Files_onefiles"), "*.onebin"));
            OneNoteNotebook reread = OneNoteNotebookReader.Read(Path.Combine(folder, "Open Notebook.onetoc2"));
            Assert.Equal(large, Attachments(Assert.Single(reread.Sections))[0].Payload!.ToArray(long.MaxValue));
        } finally {
            if (Directory.Exists(folder)) Directory.Delete(folder, true);
        }
    }

    [Fact]
    public void ExtractorWritesAttachmentsByHashAndConvertersLinkToThem() {
        OneNoteSection section = OneNoteSection.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", "testOneNoteEmbeddedWordDoc.one"));
        string folder = Path.Combine(Path.GetTempPath(), "officeimo-onenote-" + Guid.NewGuid().ToString("N"));
        try {
            OneNoteExtractedFile file = Assert.Single(OneNoteFileExtractor.Extract(section, folder));
            byte[] written = File.ReadAllBytes(Path.Combine(folder, file.OutputName!));

            Assert.Equal("attachment", file.Kind);
            Assert.Null(file.SkipReason);
            Assert.Equal(file.Element.Payload!.ToArray(long.MaxValue), written);
            using (SHA256 sha = SHA256.Create()) Assert.Equal(file.Sha256, BitConverter.ToString(sha.ComputeHash(written)).Replace("-", "").ToLowerInvariant());
            Assert.Equal(file.Sha256 + Path.GetExtension(file.FileName)!.ToLowerInvariant(), file.OutputName);
            Assert.Single(OneNoteFileExtractor.Extract(section, folder));
            Assert.Single(Directory.GetFiles(folder));

            Func<OneNoteBinaryElement, string?> resolver = OneNoteFileExtractor.CreateAssetResolver(folder, "files/");
            string html = section.ToHtml(new OneNoteHtmlExportOptions { HtmlOptions = { DocumentOutput = { Shell = OfficeHtmlShell.Fragment } }, ProjectionOptions = { AssetUriResolver = resolver } });
            string markdown = section.ToMarkdown(new OneNoteMarkdownExportOptions { AssetUriResolver = resolver }).ToMarkdown();
            Assert.Contains("<a class=\"officeimo-onenote-attachment\" href=\"files/" + file.OutputName + "\" download=\"" + file.FileName + "\">", html);
            Assert.Contains("](files/" + file.OutputName + ")", markdown);
        } finally {
            if (Directory.Exists(folder)) Directory.Delete(folder, true);
        }
    }

    private static OneNoteSection Section(byte[] large, byte[] small) {
        var section = new OneNoteSection { Name = "Files" };
        var page = new OneNotePage { Title = "Attachments" };
        page.DirectContent.Add(new OneNoteEmbeddedFile { FileName = "large.bin", Payload = OneNoteBinaryPayload.FromBytes(large) });
        page.DirectContent.Add(new OneNoteEmbeddedFile { FileName = "small.bin", Payload = OneNoteBinaryPayload.FromBytes(small) });
        section.Pages.Add(page);
        return section;
    }

    private static OneNoteEmbeddedFile[] Attachments(OneNoteSection section) =>
        Assert.Single(Assert.Single(section.Pages).Outlines).Children.OfType<OneNoteEmbeddedFile>().ToArray();
}

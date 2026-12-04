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
            string html = section.ToHtml(new OneNoteHtmlExportOptions { Fragment = true, ProjectionOptions = new OneNoteMarkdownExportOptions { AssetUriResolver = resolver } });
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

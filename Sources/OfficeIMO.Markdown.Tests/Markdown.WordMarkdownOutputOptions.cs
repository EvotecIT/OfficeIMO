using OfficeIMO.Word;
using OfficeIMO.Word.Markdown;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordMarkdownOutputOptionsTests : IDisposable {
    private static readonly byte[] Png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");
    private readonly string _directory = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "officeimo-word-markdown-" + Guid.NewGuid().ToString("N"))).FullName;

    public void Dispose() => Directory.Delete(_directory, recursive: true);

    [Fact]
    public void FileConflictFail_KeepsExistingMarkdownAndImages() {
        using WordDocument word = DocumentWithImage();
        string output = Path.Combine(_directory, "report.md");
        word.SaveAsMarkdown(output);
        string image = Assert.Single(Directory.GetFiles(_directory, "*.png"));
        File.WriteAllText(image, "existing image");
        File.Delete(output);

        // Only the image is in the way, and the Markdown that would link it must not appear either.
        Assert.ThrowsAny<Exception>(() => word.SaveAsMarkdown(output, new WordMarkdownExportOptions { FileConflict = OfficeFileConflictPolicy.Fail }));

        Assert.False(File.Exists(output));
        Assert.Equal("existing image", File.ReadAllText(image));
    }

    [Fact]
    public void MaxOutputBytes_CountsTheImagesWithTheMarkdownBeforeEitherIsWritten() {
        using WordDocument word = DocumentWithImage();
        string output = Path.Combine(_directory, "report.md");
        word.SaveAsMarkdown(output);
        long total = Directory.GetFiles(_directory).Sum(file => new FileInfo(file).Length);
        foreach (string file in Directory.GetFiles(_directory)) File.Delete(file);

        Assert.ThrowsAny<Exception>(() => word.SaveAsMarkdown(output, new WordMarkdownExportOptions { MaxOutputBytes = total - 1 }));
        Assert.Empty(Directory.GetFiles(_directory));

        word.SaveAsMarkdown(output, new WordMarkdownExportOptions { MaxOutputBytes = total });
        Assert.Equal(2, Directory.GetFiles(_directory).Length);
    }

    [Fact]
    public void FileConflictRename_LeavesTheEarlierDocumentAndItsImagesAlone() {
        using WordDocument word = DocumentWithImage();
        string output = Path.Combine(_directory, "report.md");
        word.SaveAsMarkdown(output);
        string image = Assert.Single(Directory.GetFiles(_directory, "*.png"));
        File.WriteAllText(image, "existing image");

        OfficeConversionReport renamed = word.SaveAsMarkdown(output, new WordMarkdownExportOptions { FileConflict = OfficeFileConflictPolicy.Rename });

        Assert.Equal(Path.Combine(_directory, "report-2.md"), renamed.OutputPath);
        Assert.Contains("](data:image/png;base64,", File.ReadAllText(renamed.OutputPath!), StringComparison.Ordinal);
        Assert.ThrowsAny<Exception>(() => word.SaveAsMarkdown(output, new WordMarkdownExportOptions {
            FileConflict = OfficeFileConflictPolicy.Rename, ImageExportMode = OfficeImageExportMode.Files
        }));
        Assert.Equal("existing image", File.ReadAllText(image));
        Assert.Equal(2, Directory.GetFiles(_directory, "*.md").Length);
    }

    [Fact]
    public void ImagesInAnotherFolder_AreLinkedRelativeToTheMarkdownAndLoadBack() {
        using WordDocument word = DocumentWithImage();
        string output = Path.Combine(_directory, "report.md");
        word.SaveAsMarkdown(output, new WordMarkdownExportOptions { ImageDirectory = Path.Combine(_directory, "media") });

        string markdown = File.ReadAllText(output);
        Assert.Contains("](media/", markdown, StringComparison.Ordinal);
        string link = markdown.Substring(markdown.IndexOf("](media/", StringComparison.Ordinal) + 2);
        link = link.Substring(0, link.IndexOfAny([')', ' ']));
        Assert.True(File.Exists(Path.Combine(_directory, link)), link);
    }

    [Fact]
    public void AddMarkdown_WritesIntoTheOpenDocumentAndReturnsTheReport() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Existing");
        using var markdown = OfficeIMO.Markdown.MarkdownDocument.Parse("# Added\n\n![Remote](https://images.example.test/logo.png)");

        OfficeConversionReport report = document.AddMarkdown(markdown);

        Assert.True(report.HasLoss);
        Assert.Contains(document.Paragraphs, paragraph => paragraph.Text == "Existing");
        Assert.Contains(document.Paragraphs, paragraph => paragraph.Text == "Added");
        Assert.Throws<OfficeConversionException>(() => document.AddMarkdown(markdown, new MarkdownWordExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Theory]
    [InlineData(false, 0)]
    [InlineData(true, 1)]
    public void ImageResolver_RunsOnlyWhileRemoteImagesAreIncluded(bool include, int expected) {
        int calls = 0;
        using var markdown = OfficeIMO.Markdown.MarkdownDocument.Parse("![Remote](https://images.example.test/logo.png)");
        using WordDocument document = markdown.ToWord(new MarkdownWordExportOptions {
            ImageSources = { IncludeRemoteImages = include, Resolver = _ => { calls++; return Png; } }
        });

        Assert.Equal(expected, calls);
        Assert.Equal(expected, document.Images.Count);
    }

    private static WordDocument DocumentWithImage() {
        WordDocument word = WordDocument.Create();
        using var source = new MemoryStream(Png);
        word.AddParagraph().AddImage(source, "chart.png", width: OfficeLength.Pixels(32), height: OfficeLength.Pixels(32));
        return word;
    }
}

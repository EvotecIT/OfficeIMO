using System.Globalization;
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

    [Fact]
    public void DocumentsSavedToOneFolderKeepTheirOwnImages() {
        using WordDocument first = DocumentWithImage(), second = DocumentWithImage(OfficeIMO.Drawing.OfficePngWriter.Encode(new OfficeIMO.Drawing.OfficeRasterImage(2, 2, OfficeColor.CornflowerBlue)));
        string images = Path.Combine(_directory, "images");
        foreach (string? directory in new[] { null, images }) {
            var options = new WordMarkdownExportOptions { ImageDirectory = directory };
            first.SaveAsMarkdown(Path.Combine(_directory, "first.md"), options);
            second.SaveAsMarkdown(Path.Combine(_directory, "second.md"), options);

            string folder = directory ?? _directory;
            Assert.Equal(Png, File.ReadAllBytes(Path.Combine(folder, "first-chart.png")));
            Assert.NotEqual(Png, File.ReadAllBytes(Path.Combine(folder, "second-chart.png")));
            Assert.Contains("](" + (directory == null ? "" : "images/") + "second-chart.png)", File.ReadAllText(Path.Combine(_directory, "second.md")), StringComparison.Ordinal);
        }
    }

    [Fact]
    public void ImageLinksWorkWhenNamesHaveSpacesAndParentheses() {
        using WordDocument word = DocumentWithImage();
        string output = Path.Combine(_directory, "Q1 report (final) 100%.md");
        word.SaveAsMarkdown(output, new WordMarkdownExportOptions { ImageDirectory = Path.Combine(_directory, "my images") });

        using var markdown = OfficeIMO.Markdown.MarkdownDocument.Parse(File.ReadAllText(output));
        using WordDocument loaded = markdown.ToWord(new MarkdownWordExportOptions { BaseUri = _directory, ImageSources = { IncludeLocalFiles = true } });
        Assert.Single(loaded.Images);
    }

    [Fact]
    public void LimitsReachTheCallerWithTheNameOfTheirOption() {
        using WordDocument word = DocumentWithImage();
        string output = Path.Combine(_directory, "report.md");

        Assert.Equal("MaxOutputBytes", Assert.IsType<OfficeLimitExceededException>(Assert.Throws<OfficeConversionException>(() => word.SaveAsMarkdown(output, new WordMarkdownExportOptions { MaxOutputBytes = 1 })).InnerException).LimitName);
        Assert.Equal("MaxEmbeddedImageBytes", Assert.Throws<OfficeLimitExceededException>(() => word.ToMarkdown(new WordMarkdownExportOptions { MaxEmbeddedImageBytes = 10 })).LimitName);
    }

    [Theory]
    [InlineData(false, "A L1  \nL2  \nL3")]
    [InlineData(true, "A **L1**  \n**L2**  \n**L3**")]
    public void LineBreaksInsideARunStayWhereTheyAre(bool bold, string expected) {
        using WordDocument word = WordDocument.Create();
        word.AddParagraph("A ").AddText("LINES").Bold = bold;
        word.AddParagraph("LINES").Style = WordParagraphStyles.Heading1;
        word.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].AddText("LINES").Bold = bold;
        using WordDocument saved = LoadWithText(word, "LINES", "<w:t>L1</w:t><w:br/><w:t>L2</w:t><w:br/><w:t>L3</w:t>");

        string markdown = saved.ToMarkdown().ToMarkdown().Replace("\r\n", "\n");

        Assert.Contains(expected + "\n", markdown, StringComparison.Ordinal);
        Assert.Contains("# L1<br/>L2<br/>L3", markdown, StringComparison.Ordinal);
        Assert.Contains(bold ? "| **L1**  <br>**L2**  <br>**L3** |" : "| L1  <br>L2  <br>L3 |", markdown, StringComparison.Ordinal);
    }

    [Fact]
    public void RunsKeepTheirTextBesidePicturesNotesAndPageBreaks() {
        using WordDocument word = WordDocument.Create();
        AddPicture(word.AddParagraph());
        AddPicture(word.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0]);
        word.AddParagraph("Noted").AddFootNote("Note text");
        using WordDocument withPictures = LoadWithContent(word, "<w:drawing>.*?</w:drawing>",
            "<w:t>before</w:t>$0<w:t>between</w:t>$0<w:t>after</w:t>");
        using WordDocument saved = LoadWithContent(withPictures, "<w:footnoteReference[^>]*/>",
            "<w:t>left</w:t>$0<w:t>right</w:t><w:br w:type=\"page\"/><w:t>next page</w:t>");

        string markdown = saved.ToMarkdown(new WordMarkdownExportOptions { ImageExportMode = OfficeImageExportMode.Embedded })
            .ToMarkdown().Replace("\r\n", "\n");

        const string picture = @"!\[[^\]]*\]\(data:image/png;base64,[^)]+\)";
        Assert.Matches("(?m)^before" + picture + "between" + picture + "after$", markdown);
        Assert.Matches(@"(?m)^\| before" + picture + "between" + picture + @"after \|$", markdown);
        Assert.Matches(@"Notedleft\[\^\d+\]right\n", markdown);
        Assert.Contains("\nnext page\n", markdown, StringComparison.Ordinal);

        static void AddPicture(WordParagraph paragraph) {
            using var source = new MemoryStream(Png);
            paragraph.AddImage(source, width: OfficeLength.Pixels(32), height: OfficeLength.Pixels(32), new OfficeIMO.Word.WordImageOptions { FileName = "chart.png" });
        }
    }

    /// <summary>A custom mark is how the reference looks, not text of the paragraph.</summary>
    [Fact]
    public void ACustomFootnoteMarkIsNotRepeatedAsText() {
        using WordDocument word = WordDocument.Create();
        word.AddParagraph("Noted").AddFootNote("Note text");
        using WordDocument saved = LoadWithContent(word, "<w:footnoteReference w:id=\"(\\d+)\"[^>]*/>",
            "<w:footnoteReference w:customMarkFollows=\"1\" w:id=\"$1\"/><w:t>MARK</w:t>");

        string markdown = saved.ToMarkdown().ToMarkdown();

        Assert.Matches(@"Noted\[\^\d+\]\s", markdown);
        Assert.DoesNotContain("MARK", markdown, StringComparison.Ordinal);
    }

    /// <summary>Footnotes and endnotes number themselves separately, so the same id must still give two notes.</summary>
    [Fact]
    public void EndnotesAreWrittenBesideFootnotesWithoutSharingLabels() {
        using WordDocument word = WordDocument.Create();
        word.AddParagraph("First").AddFootNote("First footnote");
        WordFootNote footnote = word.AddParagraph("Foot").AddFootNote("Footnote text");
        WordEndNote endnote = word.AddParagraph("End").AddEndNote("Endnote text");
        word.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].AddText("Cell").AddEndNote("Cell endnote");
        Assert.Equal(footnote.ReferenceId, endnote.ReferenceId);

        string markdown = word.ToMarkdown().ToMarkdown().Replace("\r\n", "\n");
        string foot = footnote.ReferenceId!.Value.ToString(CultureInfo.InvariantCulture);
        string end = "endnote-" + endnote.ReferenceId!.Value.ToString(CultureInfo.InvariantCulture);

        Assert.Contains("Foot[^" + foot + "]", markdown, StringComparison.Ordinal);
        Assert.Contains("End[^" + end + "]", markdown, StringComparison.Ordinal);
        Assert.Matches(@"\| Cell\[\^endnote-\d+\] \|", markdown);
        Assert.Contains("[^" + foot + "]: Footnote text", markdown, StringComparison.Ordinal);
        Assert.Contains("[^" + end + "]: Endnote text", markdown, StringComparison.Ordinal);
        Assert.Contains("Cell endnote", markdown, StringComparison.Ordinal);
    }

    /// <summary>Loads the document with other content in its runs, which the writer would have split into several runs.</summary>
    private static WordDocument LoadWithText(WordDocument document, string text, string runContent) =>
        LoadWithContent(document, "<w:t[^>]*>" + text + "</w:t>", runContent);

    private static WordDocument LoadWithContent(WordDocument document, string pattern, string replacement) {
        var package = new MemoryStream();
        document.Save(package);
        using (var zip = new System.IO.Compression.ZipArchive(package, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true)) {
            var part = zip.GetEntry("word/document.xml")!;
            string xml;
            using (var reader = new StreamReader(part.Open())) xml = reader.ReadToEnd();
            string changed = System.Text.RegularExpressions.Regex.Replace(xml, pattern, replacement);
            Assert.NotEqual(xml, changed);
            part.Delete();
            using var writer = new StreamWriter(zip.CreateEntry("word/document.xml").Open());
            writer.Write(changed);
        }
        package.Position = 0;
        return WordDocument.Load(package);
    }

    private static WordDocument DocumentWithImage(byte[]? image = null) {
        WordDocument word = WordDocument.Create();
        using var source = new MemoryStream(image ?? Png);
        word.AddParagraph().AddImage(source, width: OfficeLength.Pixels(32), height: OfficeLength.Pixels(32), new OfficeIMO.Word.WordImageOptions { FileName = "chart.png" });
        return word;
    }
}

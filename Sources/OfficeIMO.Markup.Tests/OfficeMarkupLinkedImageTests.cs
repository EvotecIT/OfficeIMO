#if NET
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Markup;
using OfficeIMO.Markup.PowerPoint;
using OfficeIMO.Markup.Word;
using Xunit;

namespace OfficeIMO.Tests.Markup;

public sealed class OfficeMarkupLinkedImageTests : IDisposable {
    private readonly string _root = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"));
    private readonly string _folder;

    public OfficeMarkupLinkedImageTests() {
        _folder = Directory.CreateDirectory(Path.Combine(_root, "document")).FullName;
        string outside = Directory.CreateDirectory(Path.Combine(_root, "outside")).FullName;
        string inside = Directory.CreateDirectory(Path.Combine(_folder, "images")).FullName;
        foreach (string folder in new[] { outside, inside }) File.Copy(Path.Combine(AppContext.BaseDirectory, "Images", "EvotecLogo.png"), Path.Combine(folder, "logo.png"));
        LinkFolder(Path.Combine(_folder, "linked"), outside);
    }

    public void Dispose() {
        Directory.Delete(Path.Combine(_folder, "linked"));
        Directory.Delete(_root, recursive: true);
    }

    [Theory]
    [InlineData("images", 1)]
    [InlineData("linked", 0)]
    public void ImagesBehindALinkThatLeavesTheBaseFolderAreSkipped(string folder, int images) {
        string word = Path.Combine(_root, "result.docx"), slides = Path.Combine(_root, "result.pptx");

        OfficeMarkupParser.Parse($"---\nprofile: document\n---\n\n![Logo]({folder}/logo.png)\n").Document
            .SaveAsWord(word, new MarkupWordExportOptions { BaseDirectory = _folder });
        OfficeMarkupParser.Parse("---\nprofile: presentation\n---\n\n# Visual\n\n@slide {\n  layout: blank\n}\n\n![Logo](" + folder + "/logo.png)\n").Document
            .SaveAsPowerPoint(slides, new MarkupPowerPointExportOptions { BaseDirectory = _folder, MermaidDiagramsAsImages = false });

        using WordprocessingDocument document = WordprocessingDocument.Open(word, false);
        Assert.Equal(images, document.MainDocumentPart!.ImageParts.Count());
        using PresentationDocument presentation = PresentationDocument.Open(slides, false);
        Assert.Equal(images, Assert.Single(presentation.PresentationPart!.SlideParts).ImageParts.Count());
    }

    private static void LinkFolder(string link, string target) {
        try {
            Directory.CreateSymbolicLink(link, target);
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
            // Windows allows links only in developer mode or as an administrator. A junction needs neither.
            using var process = System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo("cmd.exe", $"/c mklink /J \"{link}\" \"{target}\"") { CreateNoWindow = true, RedirectStandardOutput = true })!;
            process.WaitForExit();
            Assert.Equal(0, process.ExitCode);
        }
    }
}
#endif

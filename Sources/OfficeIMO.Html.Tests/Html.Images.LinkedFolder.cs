#if NET
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class HtmlLinkedImageFolderTests {
    [Theory]
    [InlineData("images", 1)]
    [InlineData("linked", 0)]
    public void HtmlToWordSkipsImagesBehindALinkThatLeavesBasePath(string folder, int images) {
        string root = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"));
        string basePath = Directory.CreateDirectory(Path.Combine(root, "document")).FullName;
        string outside = Directory.CreateDirectory(Path.Combine(root, "outside")).FullName;
        string inside = Directory.CreateDirectory(Path.Combine(basePath, "images")).FullName;
        string link = Path.Combine(basePath, "linked");
        try {
            foreach (string target in new[] { outside, inside }) File.Copy(Path.Combine(AppContext.BaseDirectory, "Images", "EvotecLogo.png"), Path.Combine(target, "logo.png"));
            LinkFolder(link, outside);
            var options = HtmlWordExportOptions.CreateTrustedDocumentProfile();
            options.BasePath = basePath;

            using WordDocument document = OfficeIMO.Html.HtmlConversionDocument.Parse($"<img src='{folder}/logo.png' alt='logo'>").ToWord(options);

            Assert.Equal(images, document.Images.Count);
        } finally {
            if (Directory.Exists(link)) Directory.Delete(link);
            Directory.Delete(root, recursive: true);
        }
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

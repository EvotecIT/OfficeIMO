using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public sealed class WordPdfExportOptionsContractTests {
    [Fact]
    public void ConversionAppliesAThemeOnlyWhenOneIsSet() {
        Assert.Null(WordPdfExportOptions.CreateEffective(new WordPdfExportOptions()).PdfOptions.ThemeDefaults);
        var themed = new WordPdfExportOptions { PdfOptions = { Theme = OfficeTheme.Dark } };

        Assert.NotNull(WordPdfExportOptions.CreateEffective(themed).PdfOptions.ThemeDefaults);
    }

    [Fact]
    public void ConversionRejectsSettingsTheWordConverterDoesNotUse() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Body");

        Assert.Throws<ArgumentException>(() => document.ToPdf(new WordPdfExportOptions { PdfOptions = { MaxGeneratedOutputBytes = 1024 } }));
        Assert.Throws<ArgumentException>(() => document.ToPdf(new WordPdfExportOptions { Culture = System.Globalization.CultureInfo.InvariantCulture }));
    }

    [Fact]
    public void PathSaveKeepsAnExistingFileWhenFileConflictIsFail() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Body");
        string path = Path.Combine(Path.GetTempPath(), "officeimo-conflict-" + Guid.NewGuid().ToString("N") + ".pdf");
        File.WriteAllText(path, "existing");
        try {
            OfficeConversionException error = Assert.Throws<OfficeConversionException>(
                () => document.SaveAsPdf(path, new WordPdfExportOptions { FileConflict = OfficeFileConflictPolicy.Fail }));
            Assert.IsAssignableFrom<IOException>(error.InnerException);
            Assert.Equal("existing", File.ReadAllText(path));
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void RunningHeaderUsesTheConfiguredBodyFont() {
        using WordDocument document = WordDocument.Create();
        document.Settings.FontFamily = "Times New Roman";
        document.AddParagraph("BODY");
        var options = new WordPdfExportOptions {
            PdfOptions = {
                FontFamily = "Courier",
                ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(),
                PageSetup = { Header = { Show = true, Format = "HEADER" } }
            }
        };

        using var pdf = PdfPigDocument.Open(document.ToPdf(options).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        var letters = pdf.GetPage(1).Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value)).ToList();

        Assert.Equal("HEADERBODY", string.Concat(letters.Select(letter => letter.Value)));
        Assert.All(letters, letter => Assert.Contains("Courier", letter.FontName, StringComparison.Ordinal));
    }
}

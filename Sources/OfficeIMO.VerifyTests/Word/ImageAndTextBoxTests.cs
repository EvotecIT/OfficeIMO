using OfficeIMO.Word;
using VerifyXunit;
using Xunit;

namespace OfficeIMO.VerifyTests.Word;

public class ImageAndTextBoxTests {
    private static string GetSampleImagePath() {
        return Path.GetFullPath(Path.Combine(
            AppContext.BaseDirectory,
            "..",
            "..",
            "..",
            "..",
            "OfficeIMO.TestAssets",
            "Images",
            "Kulek.jpg"));
    }

    [Fact]
    public async Task ImageDocument() {
        using var document = WordDocument.Create();
        document.AddParagraph("Image");
        document.AddParagraph().AddImage(GetSampleImagePath(), OfficeIMO.OfficeLength.Pixels(50), OfficeIMO.OfficeLength.Pixels(50));

        await Verifier.Verify(document);
    }

    [Fact]
    public async Task WrappedImageDocument() {
        using var document = WordDocument.Create();
        var paragraph = document.AddParagraph("Wrapped image");
        var image = paragraph.AddImage(GetSampleImagePath(), OfficeIMO.OfficeLength.Pixels(90), OfficeIMO.OfficeLength.Pixels(45), options: new OfficeIMO.Word.WordImageOptions { Wrapping = WordTextWrapping.Square, AltText = "Wrapped sample image" });
        image.AltTextTitle = "Wrapped title";
        image.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
        image.HorizontalPositionOffset = OfficeLength.Emus(457200);
        image.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Paragraph;
        image.VerticalPositionOffset = OfficeLength.Emus(228600);

        await Verifier.Verify(document);
    }

    [Fact]
    public async Task HeaderImageDocument() {
        using var document = WordDocument.Create();
        var defaultHeader = document.Sections[0].PageSetup.Header;
        var headerParagraph = defaultHeader.AddParagraph("Header image");
        var image = headerParagraph.AddImage(GetSampleImagePath(), OfficeIMO.OfficeLength.Pixels(64), OfficeIMO.OfficeLength.Pixels(64), options: new OfficeIMO.Word.WordImageOptions { Wrapping = WordTextWrapping.Square, AltText = "Header image" });
        image.AltTextTitle = "Header logo";

        await Verifier.Verify(document);
    }

    [Fact]
    public async Task TextBoxDocument() {
        using var document = WordDocument.Create();
        document.AddParagraph("Text box");
        var textBox = document.AddTextBox("Hello from textbox", new WordTextBoxOptions { Wrapping = WordTextWrapping.Through });
        textBox.AutoFit = WordTextBoxAutoFitType.ShrinkTextOnOverflow;
        textBox.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
        textBox.HorizontalPositionOffset = OfficeLength.Centimeters(2);
        textBox.VerticalPositionOffset = OfficeLength.Centimeters(3);

        await Verifier.Verify(document);
    }

    [Fact]
    public async Task HeaderTextBoxDocument() {
        using var document = WordDocument.Create();
        var defaultHeader = document.Sections[0].PageSetup.Header;
        var textBox = defaultHeader.AddTextBox("Header textbox", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
        textBox.AutoFit = WordTextBoxAutoFitType.ResizeShapeToFitText;
        textBox.HorizontalAlignment = WordTextBoxHorizontalAlignment.Right;
        textBox.VerticalPositionOffset = OfficeLength.Centimeters(1.5);
        textBox.Paragraphs[0].AddHyperlink(" link", new Uri("https://officeimo.example/header"), new WordHyperlinkOptions { ApplyStyle = true });

        await Verifier.Verify(document);
    }
}

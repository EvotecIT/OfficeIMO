using OfficeIMO.Word;
using VerifyXunit;
using Xunit;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.VerifyTests.Word;

/// <summary>
/// Verifies custom and built‑in document property handling.
/// </summary>
public class CustomAndBuiltinPropertiesTests {
    [Fact]
    public async Task ValidateDocument() {
        using var document = WordDocument.Create();
        var paragraph = document.AddParagraph("Basic paragraph - Page 4");
        paragraph.Alignment = WordParagraphAlignment.Center;

        document.CustomProperties.Set("TestProperty", new OfficeCustomProperty(DateTime.Today));
        document.CustomProperties.Set("MyName", new OfficeCustomProperty("Some text"));
        document.CustomProperties.Set("IsTodayGreatDay", new OfficeCustomProperty(true));

        await Verifier.Verify(document);
    }

    [Fact]
    public async Task BasicDocumentProperties() {
        using var document = WordDocument.Create();
        document.Properties.Title = "This is my title";
        document.Properties.Author = "Przemysław Kłys";
        document.Properties.Keywords = "word, docx, test";

        var paragraph = document.AddParagraph("Basic paragraph");
        paragraph.Alignment = WordParagraphAlignment.Center;
        paragraph.Color = Color.Red;

        await Verifier.Verify(document);
    }
}

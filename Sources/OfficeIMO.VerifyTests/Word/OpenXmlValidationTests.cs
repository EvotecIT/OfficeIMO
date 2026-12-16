using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.VerifyTests.Word;

/// <summary>
/// Ensures documents that combine complex building blocks validate against the Open XML schema.
/// </summary>
public class OpenXmlValidationTests {
    [Fact]
    public void CoverPageTableOfContentAndPageNumberAreSchemaValid() {
        using var document = WordDocument.Create();

        document.AddCoverPage(WordCoverPageTemplate.Austin);
        document.AddTableOfContents(WordTableOfContentsStyle.Template2);
        document.AddPageBreak();
        document.AddParagraph("Section");
        document.PageSetup.Footer.AddPageNumber(new WordPageNumberOptions { Style = WordPageNumberStyle.Roman });

        using var cloneStream = new MemoryStream();
        byte[] saved = document.ToBytes();
        cloneStream.Write(saved, 0, saved.Length);
        cloneStream.Position = 0;
        using var clone = WordprocessingDocument.Open(cloneStream, true);
        var settingsPart = clone.MainDocumentPart?.DocumentSettingsPart;
        if (settingsPart != null) {
            clone.MainDocumentPart!.DeletePart(settingsPart);
        }

        var validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
        var errors = validator.Validate(clone);
        Assert.Empty(errors);
    }
}

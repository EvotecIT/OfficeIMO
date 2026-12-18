using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Word;
using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void SharedPackageCloning_AssessmentEnforcesStrictLazyPartCharacterLimit() {
        using var input = new MemoryStream(CreateStrictSharedCloneInput(true, propertiesPadding: 4096));
        using WordDocument document = WordDocument.Load(input, new WordLoadOptions {
            AccessMode = OfficeDocumentAccessMode.ReadOnly,
            PackageOptions = new OfficeOpenXmlPackageOptions { MaxCharactersInPart = 1024 }
        });

        Exception failure = Assert.ThrowsAny<Exception>(() => document.AssessLegacyDocWrite());

        Assert.Contains("MaxCharacters", failure.ToString());
        using WordprocessingDocument current = WordprocessingDocument.Open(new MemoryStream(document.CurrentPackageBytes()), false);
        AssertSharedData(current);
    }

    [Fact]
    public void SharedPackageCloning_AssessmentEnforcesTransitionalLazyPartCharacterLimit() {
        byte[] bytes = WordPackageXml.EditSaved(CreateSharedCloneInput(true), package => {
            FootnotesPart footnotes = package.MainDocumentPart!.AddNewPart<FootnotesPart>();
            using var xml = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(
                "<w:footnotes xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
                new string(' ', 4096) + "<w:footnote w:id=\"1\"><w:p><w:r><w:t>Note</w:t></w:r></w:p></w:footnote></w:footnotes>"));
            footnotes.FeedData(xml);
        });
        using var input = new MemoryStream(bytes);
        using WordDocument document = WordDocument.Load(input, new WordLoadOptions {
            AccessMode = OfficeDocumentAccessMode.ReadOnly,
            PackageOptions = new OfficeOpenXmlPackageOptions { MaxCharactersInPart = 1024 }
        });

        Exception failure = Assert.ThrowsAny<Exception>(() => document.AssessLegacyDocWrite());

        Assert.Contains("MaxCharacters", failure.ToString());
        using WordprocessingDocument current = WordprocessingDocument.Open(new MemoryStream(document.CurrentPackageBytes()), false);
        AssertSharedData(current);
    }
}

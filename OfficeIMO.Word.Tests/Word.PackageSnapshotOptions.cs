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
            AccessMode = DocumentAccessMode.ReadOnly,
            OpenSettings = new OfficeOpenXmlLoadSettings { MaxCharactersInPart = 1024 }
        });

        Exception failure = Assert.ThrowsAny<Exception>(() => document.AssessLegacyDocWrite());

        Assert.Contains("MaxCharacters", failure.ToString());
        using WordprocessingDocument current = WordprocessingDocument.Open(new MemoryStream(document.CurrentPackageBytes()), false);
        AssertSharedData(current);
    }
}

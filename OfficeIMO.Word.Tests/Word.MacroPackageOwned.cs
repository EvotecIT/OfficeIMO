using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class WordDocumentSettingsRoundTripTests {
    [Fact]
    public void MacroProjectHandleSurvivesStoryEditsAndDocxCopy() {
        byte[] binary = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Documents", "vbaProject.bin"));
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        using WordDocument document = WordDocument.Load(fixture);
        WordParagraph paragraph = document.AddParagraph("Pending edit");
        WordMacroProject project = document.AddMacro(binary);
        document.AddSection();
        paragraph.Text = "Retained macro paragraph";
        string? digest = document.InspectVbaProject(includeSha256: true)?.Sha256;

        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO-owned-vba-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string macroPath = Path.Combine(directory, "with.docm");
            string documentPath = Path.Combine(directory, "without.docx");
            document.SaveCopy(macroPath);
            document.SaveCopy(documentPath);
            Assert.Empty(document.OpenXmlSdkFallbacks);
            Assert.Equal(binary, project.ToBytes());
            using WordDocument withMacros = WordDocument.Load(macroPath);
            Assert.True(withMacros.IsSdkDeferred);
            Assert.NotNull(digest);
            Assert.Equal(digest, withMacros.InspectVbaProject(includeSha256: true)?.Sha256);
            Assert.Equal(binary, withMacros.ExtractMacros());
            Assert.Contains(withMacros.Paragraphs, item => item.Text == "Retained macro paragraph");
            using WordDocument withoutMacros = WordDocument.Load(documentPath);
            Assert.False(withoutMacros.HasMacros);
            using var downgraded = ZipFile.OpenRead(documentPath);
            Assert.Null(downgraded.GetEntry("word/vbaProject.bin"));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void EditableVbaRetainsWordSupplementalDataAndRequiresSignatureConsent() {
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        var source = OfficeVbaProject.Create();
        source.AddModule("Library", "'original\r\n");
        using (WordprocessingDocument package = WordprocessingDocument.Open(fixture, true)) {
            package.ChangeDocumentType(WordprocessingDocumentType.MacroEnabledDocument);
            VbaProjectPart project = package.MainDocumentPart!.AddNewPart<VbaProjectPart>();
            using (var binary = new MemoryStream(source.Write().GetBytes())) project.FeedData(binary);
            var data = project.AddNewPart<VbaDataPart>();
            data.VbaSuppData = new DocumentFormat.OpenXml.Office.Word.VbaSuppData();
            data.VbaSuppData.Save();
            var signature = project.AddExtendedPart("http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignature",
                "application/vnd.ms-office.vbaProjectSignature", ".bin");
            using var signatureBytes = new MemoryStream(new byte[] { 1, 2, 3 });
            signature.FeedData(signatureBytes);
        }
        EditPart(fixture, "word/vbaData.xml", root => {
            root.Add(new XComment("Imported Word VBA data"));
            root.Add(new XElement(Custom + "data", new XAttribute("revision", "3")));
            root.SetAttributeValue(XNamespace.Xmlns + "custom", Custom);
            root.Add(new XElement(Mc + "AlternateContent",
                new XElement(Mc + "Choice", new XAttribute("Requires", "custom"), new XElement(Custom + "data", "choice")),
                new XElement(Mc + "Fallback", new XElement(Custom + "data", "fallback"))));
        });
        fixture.Position = 0;
        using WordDocument document = WordDocument.Load(fixture);
        Assert.True(document.InspectVbaProjectMetadata()?.HasSignature);
        byte[] original = document.ExtractMacros();
        OfficeVbaProject edited = document.ReadVbaProject()!;
        edited.SetModuleSource("Library", "'updated\r\n");
        document.AddParagraph("Pending VBA document edit");
        Assert.Throws<InvalidOperationException>(() => document.SetVbaProject(edited));
        Assert.Equal(original, document.ExtractMacros());
        Assert.Throws<InvalidDataException>(() => document.SetVbaProject(edited,
            new OfficeVbaWriteOptions { AllowSignatureRemoval = true, MaximumRecoveryBytes = 1 }));
        Assert.True(document.InspectVbaProjectMetadata()?.HasSignature);
        document.SetVbaProject(edited, new OfficeVbaWriteOptions { AllowSignatureRemoval = true });
        byte[] bytes = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);
        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.False(reopened.InspectVbaProjectMetadata()?.HasSignature);
        Assert.Contains(reopened.Paragraphs, item => item.Text == "Pending VBA document edit");
        Assert.Contains("'updated", reopened.ReadVbaProject()!.Modules.Single(module => module.Name == "Library").Source);
        using var zip = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        using Stream xml = zip.GetEntry("word/vbaData.xml")!.Open();
        XElement dataRoot = XDocument.Load(xml).Root!;
        Assert.Equal("Imported Word VBA data", Assert.Single(dataRoot.Nodes().OfType<XComment>()).Value);
        Assert.Equal("3", (string?)dataRoot.Element(Custom + "data")?.Attribute("revision"));
        XElement alternate = dataRoot.Element(Mc + "AlternateContent")!;
        Assert.Equal("choice", alternate.Element(Mc + "Choice")?.Value);
        Assert.Equal("fallback", alternate.Element(Mc + "Fallback")?.Value);
    }
}

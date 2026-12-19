using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class WordDocumentSettingsRoundTripTests {
    [Fact]
    public void MacroProjectSurvivesStoryEditsAndDocxCopy() {
        byte[] binary = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Documents", "vbaProject.bin"));
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        using WordDocument document = WordDocument.Load(fixture);
        WordParagraph paragraph = document.AddParagraph("Pending edit");
        document.SetVbaProjectBytes(binary);
        document.AddSection();
        paragraph.Text = "Retained macro paragraph";
        string? digest = document.InspectVbaProject(includeSha256: true)?.Sha256;

        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO-owned-vba-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string macroPath = Path.Combine(directory, "with.docm");
            string documentPath = Path.Combine(directory, "without.docx");
            document.SaveCopy(macroPath);
            document.SaveCopy(documentPath, new WordSaveOptions { LossPolicy = OfficeLossPolicy.Report });
            Assert.Equal(binary, document.GetVbaProjectBytes());
            using WordDocument withMacros = WordDocument.Load(macroPath);
            Assert.NotNull(digest);
            Assert.Equal(digest, withMacros.InspectVbaProject(includeSha256: true)?.Sha256);
            Assert.Equal(binary, withMacros.GetVbaProjectBytes()!);
            Assert.Contains(withMacros.Paragraphs, item => item.Text == "Retained macro paragraph");
            using WordDocument withoutMacros = WordDocument.Load(documentPath);
            Assert.False(withoutMacros.HasVbaProject);
            using var downgraded = ZipFile.OpenRead(documentPath);
            Assert.Null(downgraded.GetEntry("word/vbaProject.bin"));
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Theory]
    [InlineData("source.docm")]
    [InlineData("source.dotx")]
    public void SavingAsAnotherDocumentTypeLimitsTheFileThatIsWritten(string sourceName) {
        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO-type-limit-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string sourcePath = Path.Combine(directory, sourceName), target = Path.Combine(directory, "target.docx");
            bool macros = sourceName.EndsWith(".docm", StringComparison.Ordinal);
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Type change");
            if (macros) document.SetVbaProjectBytes(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Documents", "vbaProject.bin")));
            document.SaveCopy(sourcePath);
            document.SaveCopy(target, new WordSaveOptions { LossPolicy = OfficeLossPolicy.Report });
            long written = new FileInfo(target).Length;
            // Macros leave with the type change, so a limit below the macro document's size still fits the saved DOCX.
            if (macros) Assert.True(new FileInfo(sourcePath).Length > written + 128);

            document.AddParagraph("Edited");
            document.SaveCopy(target, new WordSaveOptions { LossPolicy = OfficeLossPolicy.Report, MaxOutputBytes = written + 128 });
            byte[] kept = File.ReadAllBytes(target);
            Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => document.SaveCopy(target, new WordSaveOptions { LossPolicy = OfficeLossPolicy.Report, MaxOutputBytes = written / 2 })).LimitName);

            Assert.Equal(kept, File.ReadAllBytes(target));
            using WordDocument reopened = WordDocument.Load(target);
            Assert.False(reopened.HasVbaProject);
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void ATemplateWithManyImagesSavesWhenTheLimitIsItsExactSize() {
        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO-type-limit-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string path = Path.Combine(directory, "images.dotx");
            byte[] image = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Images", "EvotecLogo.png"));
            using WordDocument document = WordDocument.Create();
            for (int i = 0; i < 100; i++) {
                using var stream = new MemoryStream(image);
                document.AddParagraph().AddImage(stream, OfficeLength.Points(20), OfficeLength.Points(20), new WordImageOptions { FileName = i + ".png" });
            }
            document.SaveCopy(path);
            long written = new FileInfo(path).Length;

            document.SaveCopy(path, new WordSaveOptions { LossPolicy = OfficeLossPolicy.Report, MaxOutputBytes = written });

            Assert.Equal(written, new FileInfo(path).Length);
        } finally {
            Directory.Delete(directory, recursive: true);
        }
    }

    [Fact]
    public void MacroDowngradeDoesNotTreatDistinctUnicodePartNamesAsShared() {
        const string macroType = "application/vnd.ms-office.vbaProject";
        const string projectName = "vbaPr%C3%96ject.bin";
        const string opaqueName = "vbaPr%C3%B6ject.bin";
        const string macroRelationship = "http://schemas.microsoft.com/office/2006/relationships/vbaProject";
        using MemoryStream fixture = CopyFixture("DocumentWithFootNotes.docx");
        EditPart(fixture, "[Content_Types].xml", root => {
            XElement main = root.Elements().Single(item => (string?)item.Attribute("PartName") == "/word/document.xml");
            main.SetAttributeValue("ContentType", "application/vnd.ms-word.document.macroEnabled.main+xml");
            root.Add(new XElement(root.Name.Namespace + "Override", new XAttribute("PartName", "/word/" + projectName),
                new XAttribute("ContentType", macroType)),
                new XElement(root.Name.Namespace + "Override", new XAttribute("PartName", "/word/" + opaqueName),
                    new XAttribute("ContentType", "application/octet-stream")));
        });
        EditPart(fixture, "word/_rels/document.xml.rels", root => {
            root.Add(new XElement(root.Name.Namespace + "Relationship", new XAttribute("Id", "rIdVba"),
                new XAttribute("Type", macroRelationship), new XAttribute("Target", projectName)),
                new XElement(root.Name.Namespace + "Relationship", new XAttribute("Id", "rIdOpaque"),
                    new XAttribute("Type", "https://example.test/relationships/private"), new XAttribute("Target", opaqueName)));
        });
        using (var zip = new ZipArchive(fixture, ZipArchiveMode.Update, leaveOpen: true)) {
            using (Stream macro = zip.CreateEntry("word/" + projectName).Open()) macro.WriteByte(11);
            using Stream opaque = zip.CreateEntry("word/" + opaqueName).Open();
            opaque.WriteByte(22);
        }
        fixture.Position = 0;
        using WordDocument document = WordDocument.Load(fixture);
        Assert.Equal(new byte[] { 11 }, document.GetVbaProjectBytes()!);
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO-owned-vba-" + Guid.NewGuid().ToString("N") + ".docx");
        try {
            document.SaveCopy(path, new WordSaveOptions { LossPolicy = OfficeLossPolicy.Report });
            using var downgraded = ZipFile.OpenRead(path);
            Assert.Null(downgraded.GetEntry("word/" + projectName));
            using Stream opaque = downgraded.GetEntry("word/" + opaqueName)!.Open();
            Assert.Equal(22, opaque.ReadByte());
            using WordDocument reopened = WordDocument.Load(path);
            Assert.False(reopened.HasVbaProject);
        } finally {
            File.Delete(path);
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
            using (var binary = new MemoryStream(source.Write().ToBytes())) project.FeedData(binary);
            var data = project.AddNewPart<VbaDataPart>();
            data.VbaSuppData = new DocumentFormat.OpenXml.Office.Word.VbaSuppData();
            data.VbaSuppData.Save();
            var opaque = project.AddExtendedPart("https://example.test/relationships/media", "application/vnd.officeimo.fixture", ".bin");
            using (var binary = new MemoryStream(new byte[] { 4, 5, 6 })) opaque.FeedData(binary);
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
        byte[] original = document.GetVbaProjectBytes()!;
        OfficeVbaProject edited = document.GetVbaProject()!;
        edited.SetModuleSource("Library", "'updated\r\n");
        document.AddParagraph("Pending VBA document edit");
        Assert.Throws<InvalidOperationException>(() => document.VbaProject(edited));
        Assert.Equal(original, document.GetVbaProjectBytes()!);
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => document.VbaProject(edited,
            new OfficeVbaEditOptions { RemoveSignatures = true, MaxRecoveryBytes = 1 }));
        Assert.True(document.InspectVbaProjectMetadata()?.HasSignature);
        document.VbaProject(edited, new OfficeVbaEditOptions { RemoveSignatures = true });
        byte[] bytes = document.ToBytes();
        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.False(reopened.InspectVbaProjectMetadata()?.HasSignature);
        Assert.Contains(reopened.Paragraphs, item => item.Text == "Pending VBA document edit");
        Assert.Contains("'updated", reopened.GetVbaProject()!.Modules.Single(module => module.Name == "Library").Source);
        using var zip = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        ZipArchiveEntry extension = Assert.Single(zip.Entries.Where(entry => entry.Length == 3 && entry.Name.EndsWith(".bin", StringComparison.Ordinal)));
        using (Stream opaque = extension.Open()) {
            Assert.Equal(4, opaque.ReadByte());
            Assert.Equal(5, opaque.ReadByte());
            Assert.Equal(6, opaque.ReadByte());
        }
        using Stream xml = zip.GetEntry("word/vbaData.xml")!.Open();
        XElement dataRoot = XDocument.Load(xml).Root!;
        Assert.Equal("Imported Word VBA data", Assert.Single(dataRoot.Nodes().OfType<XComment>()).Value);
        Assert.Equal("3", (string?)dataRoot.Element(Custom + "data")?.Attribute("revision"));
        XElement alternate = dataRoot.Element(Mc + "AlternateContent")!;
        Assert.Equal("choice", alternate.Element(Mc + "Choice")?.Value);
        Assert.Equal("fallback", alternate.Element(Mc + "Fallback")?.Value);
    }
}

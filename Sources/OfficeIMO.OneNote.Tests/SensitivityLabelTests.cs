using OfficeIMO.Core.Internal;

namespace OfficeIMO.OneNote.Tests;

public sealed class SensitivityLabelTests {
    private const string LabelXml = "<clbl:labelList xmlns:clbl=\"http://schemas.microsoft.com/office/2020/mipLabelMetadata\"><clbl:label id=\"{11111111-2222-3333-4444-555555555555}\" enabled=\"1\" method=\"Standard\" siteId=\"{66666666-7777-8888-9999-000000000000}\" removed=\"0\" /></clbl:labelList>";

    [Fact]
    public void LabelledSectionsOpenFromTheUnencryptedPackageAndKeepTheLabel() {
        byte[] container = OfficeCompoundFileWriter.Write(new[] {
            new OfficeCompoundStream("\u0006DataSpaces/TransformInfo/LabelInfo", System.Text.Encoding.UTF8.GetBytes(LabelXml)),
            new OfficeCompoundStream("UnencryptedPackage", SectionBytes())
        });

        OneNoteSection section = OneNoteSection.Load(new MemoryStream(container));

        Assert.Equal("Labelled", Assert.Single(section.Pages).Title);
        Assert.Equal(LabelXml, section.SensitivityLabelInfo);
        OneNoteFormatException refused = Assert.Throws<OneNoteFormatException>(() => section.ToBytes());
        Assert.Equal("ONENOTE_WRITE_SENSITIVITY_LABEL", refused.Code);
        section.SensitivityLabelInfo = null;
        Assert.Equal("Labelled", Assert.Single(OneNoteSection.Load(new MemoryStream(section.ToBytes())).Pages).Title);
    }

    [Fact]
    public void LabelledSectionFilesOpenByPath() {
        string folder = Path.Combine(Path.GetTempPath(), "officeimo-onenote-label-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try {
            string path = Path.Combine(folder, "Labelled.one");
            File.WriteAllBytes(path, OfficeCompoundFileWriter.Write(new[] { new OfficeCompoundStream("UnencryptedPackage", SectionBytes()) }));

            OneNoteSection section = OneNoteSection.Load(path);

            Assert.Equal("Labelled", Assert.Single(section.Pages).Title);
            Assert.Null(section.SensitivityLabelInfo);
        } finally {
            Directory.Delete(folder, recursive: true);
        }
    }

    [Fact]
    public void SectionsEncryptedByALabelAreRefused() {
        byte[] container = OfficeCompoundFileWriter.Write(new[] {
            new OfficeCompoundStream("\u0006DataSpaces/TransformInfo/DRMEncryptedTransform/\u0006Primary", new byte[16]),
            new OfficeCompoundStream("EncryptedPackage", new byte[64])
        });

        OfficeInvalidFileException error = Assert.Throws<OfficeInvalidFileException>(() => OneNoteSection.Load(new MemoryStream(container)));

        Assert.Equal("ONENOTE_RIGHTS_PROTECTED", error.Code);
    }

    [Fact]
    public void SectionsStoredAsRightsProtectedContentAreRefused() {
        byte[] container = OfficeCompoundFileWriter.Write(new[] { new OfficeCompoundStream("\u0009DRMContent", new byte[64]) });

        OfficeInvalidFileException error = Assert.Throws<OfficeInvalidFileException>(() => OneNoteSection.Load(new MemoryStream(container)));

        Assert.Equal("ONENOTE_RIGHTS_PROTECTED", error.Code);
    }

    private static byte[] SectionBytes() {
        var section = new OneNoteSection { Name = "Labelled" };
        section.Pages.Add(new OneNotePage { Title = "Labelled" });
        return section.ToBytes();
    }
}

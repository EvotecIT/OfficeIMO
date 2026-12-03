using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void RemoveHiddenData_RevisionIdentifiersStayRemovedOnSectionBreaksAfterSave() {
        byte[] withSections;
        using (WordDocument document = WordDocument.Create()) {
            document.AddParagraph("First section");
            document.AddSection();
            document.AddParagraph("Second section");
            withSections = document.ToBytes();
        }

        byte[] cleaned;
        using (WordDocument document = WordDocument.Load(new MemoryStream(withSections))) {
            Assert.NotEmpty(document.InspectHiddenData().GetFindings(OfficeHiddenDataKind.RevisionIdentifiers));
            document.RemoveHiddenData(new OfficeHiddenDataOptions { Kinds = OfficeHiddenDataKind.RevisionIdentifiers });
            Assert.True(document.IsSdkDeferred);
            cleaned = document.ToBytes();
        }

        using WordDocument reopened = WordDocument.Load(new MemoryStream(cleaned));
        Assert.Equal(2, reopened.Sections.Count);
        Assert.Empty(reopened.InspectHiddenData().GetFindings(OfficeHiddenDataKind.RevisionIdentifiers));
    }
}

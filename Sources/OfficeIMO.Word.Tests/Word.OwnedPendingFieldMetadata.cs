using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class WordDocumentSettingsRoundTripTests {
    [Fact]
    public void OrdinaryFieldUpdatesUsePendingMetadataBeforeSaveAndAfterReopen() {
        using MemoryStream fixture = CopyFixture("EmptyDocumentWithSectionAndHeader.docx");
        using WordDocument document = WordDocument.Load(fixture);
        WordParagraph client = document.AddParagraph("Client ");
        client.AddField(WordFieldType.DocProperty, parameters: new List<string> { "Client" });
        document.AddParagraph("Owner ").AddField(WordFieldType.DocVariable, parameters: new List<string> { "Owner" });
        document.Properties.Title = "Quarterly report";
        document.CustomProperties.Set("Client", new OfficeCustomProperty("Pending client"));
        document.SetDocumentVariable("Owner", "Pending owner");

        var options = new WordFieldUpdateOptions();
        AssertFields(document.UpdateFields(options), "Pending client", "Pending owner");

        document.AddSection();
        document.CustomProperties.Set("Client", new OfficeCustomProperty("Final client"));
        document.SetDocumentVariable("Owner", "Final owner");
        AssertFields(document.UpdateFields(options), "Final client", "Final owner");

        byte[] bytes = document.ToBytes();
        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.Equal("Quarterly report", reopened.Properties.Title);
        AssertFields(reopened.UpdateFields(options), "Final client", "Final owner");

        static void AssertFields(WordFieldUpdateReport report, string client, string owner) {
            var clientField = Assert.Single(report.Results, result => result.FieldType == WordFieldType.DocProperty);
            var ownerField = Assert.Single(report.Results, result => result.FieldType == WordFieldType.DocVariable);
            Assert.Equal(WordFieldUpdateStatus.Updated, clientField.Status);
            Assert.Equal(WordFieldUpdateStatus.Updated, ownerField.Status);
            Assert.Equal(client, clientField.ResultText);
            Assert.Equal(owner, ownerField.ResultText);
        }
    }
}

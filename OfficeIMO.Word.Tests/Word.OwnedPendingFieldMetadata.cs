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
        document.CustomProperties["Client"] = new WordCustomProperty("Pending client");
        document.DocumentVariables["Owner"] = "Pending owner";

        var options = new WordFieldUpdateOptions();
        AssertFields(document.UpdateFieldsAndGetReport(options), "Pending client", "Pending owner");

        document.AddSection();
        document.CustomProperties["Client"] = new WordCustomProperty("Final client");
        document.DocumentVariables["Owner"] = "Final owner";
        AssertFields(document.UpdateFieldsAndGetReport(options), "Final client", "Final owner");
        Assert.Empty(document.OpenXmlSdkFallbacks);

        byte[] bytes = document.ToBytes();
        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.Equal("Quarterly report", reopened.Properties.Title);
        AssertFields(reopened.UpdateFieldsAndGetReport(options), "Final client", "Final owner");
        Assert.Empty(reopened.OpenXmlSdkFallbacks);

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

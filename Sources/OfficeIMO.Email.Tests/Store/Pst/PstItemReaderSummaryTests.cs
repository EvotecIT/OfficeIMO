using OfficeIMO.Email;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Email;

namespace OfficeIMO.Email.Store.Tests;

public sealed class PstItemReaderSummaryTests {
    private const string SenderAddress = "sender@example.test";

    [Fact]
    public void ItemReadsReturnTheSenderAddressMissingFromTheFolderRow() => WithStore(path => {
        ReaderEmailStoreItemResult item = Assert.Single(EmailStoreItemReader.Read(path));
        AssertComplete(item);

        AssertComplete(Assert.Single(EmailStoreItemReader.Read(path, emailStoreOptions: new ReaderEmailStoreOptions {
            Query = new EmailStoreQuery()
        })));
        AssertComplete(EmailStoreItemReader.ReadById(OfficeDocumentReader.Default, path, item.Reference.Id.Value));
    });

    [Fact]
    public void SkippedItemKeepsItsFolderRowSummary() => WithStore(path => {
        var options = new ReaderEmailStoreOptions {
            StoreOptions = new EmailStoreReaderOptions { MaxPropertiesPerItem = 16 }
        };

        ReaderEmailStoreItemResult item = Assert.Single(EmailStoreItemReader.Read(path, emailStoreOptions: options));

        Assert.False(item.Succeeded);
        Assert.Equal("Partial row", item.Summary!.Subject);
        Assert.Contains(item.ItemDiagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_READER_ITEM_SKIPPED");

        options.ContinueOnItemError = false;
        Assert.Throws<OfficeLimitExceededException>(
            () => EmailStoreItemReader.Read(path, emailStoreOptions: options).ToArray());
    });

    private static void AssertComplete(ReaderEmailStoreItemResult item) {
        Assert.True(item.Succeeded);
        EmailStoreItemSummary row = item.Reference.Summary!;
        Assert.NotEqual(SenderAddress, row.From?.Address);
        Assert.Equal(SenderAddress, item.Summary!.From?.Address);
        Assert.Equal(row.Subject, item.Summary.Subject);
        Assert.Equal(row.DeclaredSize, item.Summary.DeclaredSize);
        Assert.Equal(row.IsRead, item.Summary.IsRead);
    }

    private static void WithStore(Action<string> test) {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-pst-item-summary-" + Guid.NewGuid().ToString("N") + ".pst");
        try {
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(path)) {
                writer.AddItem(writer.AddFolder("Mailbox"), EmailDocument.Create().Subject("Partial row")
                    .From(new EmailAddress(SenderAddress, "Sender")));
                writer.Complete();
            }
            test(path);
        } finally {
            File.Delete(path);
        }
    }
}

using OfficeIMO.Email;
using Xunit;

namespace OfficeIMO.Email.Store.Tests;

public sealed class EmailStoreOptionContractTests {
    [Fact]
    public void LargePstOutputsAreNotCappedByDefault() {
        var options = new OfficeOutputOptions[] {
            new EmailStorePstExportOptions(), new EmailStorePstCompactionOptions(), new EmailStorePstSplitOptions(),
            new EmailStorePstMergeOptions(), new EmailStorePstMutationOptions(), new EmailStorePstWriterOptions()
        };

        Assert.All(options, item => Assert.Equal(long.MaxValue, item.MaxOutputBytes));
    }

    [Fact]
    public void ScopeSettingsAnOperationCannotApplyAreRefused() {
        EmailStoreFolderId folder = new EmailStoreFolderId("folder");

        Refused(new EmailStorePstExportOptions { Scope = { FolderId = folder } });
        Refused(new EmailStorePstExportOptions { Scope = { IncludeRegularItems = false, IncludeAssociatedItems = true } });
        Refused(new EmailStorePstCompactionOptions { Scope = { FolderId = folder } });
        Refused(new EmailStorePstMergeOptions { Scope = { FolderId = folder } });
        Refused(new EmailStoreExportOptions { Scope = { IncludeRegularItems = false } });

        static void Refused(OfficeOutputOptions options) =>
            Assert.Equal("Scope", Assert.Throws<ArgumentException>(options.Validate).ParamName);
    }

    [Fact]
    public void CopiedOptionsDoNotShareTheirScope() {
        var original = new EmailStorePstMergeOptions { Scope = { IncludeAssociatedItems = true }, MaxItems = 7 };

        EmailStorePstMergeOptions copy = original.Clone();
        copy.Scope.IncludeAssociatedItems = false;

        Assert.True(original.Scope.IncludeAssociatedItems);
        Assert.Equal(7, copy.MaxItems);
    }

    [Fact]
    public void MergeThatMustNotLoseContentPublishesNothingAndCarriesItsReport() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-merge-loss-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            string source = Path.Combine(root, "source.pst"), destination = Path.Combine(root, "merged.pst");
            using (EmailStorePstWriter writer = EmailStorePstWriter.Create(source)) {
                EmailStoreFolderId inbox = writer.AddFolder("Inbox");
                writer.AddItem(inbox, EmailDocument.Create().Subject("First"));
                writer.AddItem(inbox, EmailDocument.Create().Subject("Second"));
                writer.Complete();
            }

            OfficeConversionException refused = Assert.Throws<OfficeConversionException>(() => EmailStore.MergeToPst(
                new[] { new EmailStoreMergeSource(source) }, destination,
                new EmailStorePstMergeOptions { LossPolicy = OfficeLossPolicy.Fail, MaxItems = 1 }));

            Assert.True(refused.Report.HasLoss);
            Assert.False(File.Exists(destination));
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }
}

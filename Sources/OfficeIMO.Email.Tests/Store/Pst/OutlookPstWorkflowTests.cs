using OfficeIMO.Email.Tests;

namespace OfficeIMO.Email.Store.Tests;

/// <summary>Whole-mailbox operations with default options on a PST that Outlook wrote.</summary>
public sealed class OutlookPstWorkflowTests : IDisposable {
    private const int ItemCount = 11;
    private readonly string _root = Path.Combine(Path.GetTempPath(), "officeimo-outlook-pst-" + Guid.NewGuid().ToString("N"));
    private readonly string _source;

    public OutlookPstWorkflowTests() {
        Directory.CreateDirectory(_root);
        _source = Path.Combine(_root, "Workshop.pst");
        File.WriteAllBytes(_source, File.ReadAllBytes(Path.Combine(EmailTestRepository.FindRoot(), "Sources",
            "OfficeIMO.Email.Tests", "Corpora", "native-outlook-windows", "Workshop.pst")));
    }

    public void Dispose() => Directory.Delete(_root, recursive: true);

    [Fact]
    public void EditingKeepsEverythingElse() {
        string[] expected = Subjects(_source);
        string rootName;
        using (EmailStorePstMutationTransaction transaction = EmailStorePstMutationTransaction.Open(_source)) {
            rootName = transaction.Folders.Single(folder => folder.ParentId == null).Name;
            EmailStoreItemReference deleted = transaction.EnumerateItems()
                .First(reference => transaction.ReadItem(reference.Id).Document.Subject == expected[0]);
            transaction.DeleteItem(deleted.Id);
            transaction.CreateFolder("Added");

            EmailStorePstMutationReport report = transaction.Commit();

            Assert.True(report.Verification?.IsSuccessful);
            Assert.False(report.HasLoss, Describe(report.NativeDiagnostics));
        }

        // Outlook leaves the root folder of a PST without a name.
        Assert.Equal(string.Empty, rootName);
        Assert.Equal(expected.Skip(1), Subjects(_source));
        using EmailStoreSession edited = EmailStoreSession.Open(_source);
        Assert.Single(edited.Folders, folder => folder.Name == "Added");
        Assert.Single(edited.Folders, folder => folder.Name == "Workshop Contacts");
    }

    [Fact]
    public void ConvertingKeepsEveryItem() {
        string destination = Path.Combine(_root, "converted.pst");

        EmailStorePstConversionReport report = EmailStoreConverter.ConvertToPst(_source, destination);

        Assert.Equal(ItemCount, report.ConvertedItems);
        Assert.True(report.Verification?.IsSuccessful, Describe(report.NativeDiagnostics));
        Assert.False(report.HasLoss, Describe(report.NativeDiagnostics));
        Assert.Equal(Subjects(_source), Subjects(destination));
    }

    [Fact]
    public void CompactingKeepsEveryItem() {
        string destination = Path.Combine(_root, "compact.pst");
        using (EmailStoreSession session = EmailStoreSession.Open(_source)) {
            EmailStorePstCompactionReport report = session.CompactToPst(destination);
            Assert.True(report.IsVerified);
            Assert.False(report.HasLoss, Describe(report.Conversion.NativeDiagnostics));
        }
        Assert.Equal(Subjects(_source), Subjects(destination));
    }

    [Fact]
    public void SplittingKeepsEveryItemOnce() {
        EmailStorePstSplitReport report;
        using (EmailStoreSession session = EmailStoreSession.Open(_source)) {
            report = session.SplitToPst(Path.Combine(_root, "part.pst"),
                new EmailStorePstSplitOptions { MaxEstimatedBytesPerPart = 200_000 });
        }
        Assert.True(report.Parts.Count > 1);
        Assert.Equal(Subjects(_source), report.Parts.SelectMany(part => Subjects(part.Plan.DestinationPath))
            .OrderBy(subject => subject, StringComparer.Ordinal));
    }

    [Fact]
    public void MergingWithItselfIsVerifiedAndKeepsBothCopies() {
        string second = Path.Combine(_root, "second.pst");
        File.Copy(_source, second);
        string destination = Path.Combine(_root, "merged.pst");

        EmailStorePstMergeReport report = EmailStoreConverter.MergeToPst(
            new[] { new EmailStoreMergeSource(_source, "One"), new EmailStoreMergeSource(second, "Two") }, destination,
            new EmailStorePstMergeOptions { Deduplicate = false });

        Assert.Equal(ItemCount * 2, report.WrittenItems);
        Assert.True(report.Verification?.IsSuccessful, Describe(report.NativeDiagnostics));
        Assert.False(report.HasLoss, Describe(report.NativeDiagnostics));
        Assert.Equal(Subjects(_source).SelectMany(subject => new[] { subject, subject }), Subjects(destination));
    }

    [Theory]
    [InlineData(EmailFileFormat.Eml)]
    [InlineData(EmailFileFormat.OutlookMsg)]
    public void ExportingWritesEveryItem(EmailFileFormat format) {
        using EmailStoreSession session = EmailStoreSession.Open(_source);
        EmailStoreExportReport report = session.SaveAsMessages(Path.Combine(_root, "export"),
            new EmailStoreExportOptions { Format = format });
        Assert.Equal(ItemCount, report.SucceededCount);
        Assert.False(report.HasErrors, Describe(report.NativeDiagnostics));
    }

    private static string[] Subjects(string path) {
        using EmailStoreSession session = EmailStoreSession.Open(path);
        return session.EnumerateItems().Select(reference => session.ReadItem(reference).Document.Subject ?? string.Empty)
            .OrderBy(subject => subject, StringComparer.Ordinal).ToArray();
    }

    private static string Describe(IEnumerable<EmailStoreDiagnostic> diagnostics) =>
        string.Join(Environment.NewLine, diagnostics.Select(diagnostic =>
            diagnostic.Severity + " " + diagnostic.Code + ": " + diagnostic.Message + " @" + diagnostic.Location));
}

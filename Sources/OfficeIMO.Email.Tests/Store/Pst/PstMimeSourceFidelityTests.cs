using System.Globalization;

namespace OfficeIMO.Email.Store.Tests;

public sealed class PstMimeSourceFidelityTests {
    private const string Message =
        "From: Sender <sender@example.test>\r\nTo: recipient@example.test, Second <second@example.test>\r\n" +
        "Subject: Plain\r\nDate: Sat, 01 Jan 2022 00:00:01 +0100\r\nMessage-ID: <plain@example.test>\r\n" +
        "X-Custom: kept\r\nContent-Type: text/plain; charset=utf-8\r\n\r\nBody\r\n";

    private static readonly string AppleMetadata = PropertyList("<key>flags</key><integer>1</integer>" +
        "<key>date-sent</key><integer>1640991601</integer><key>subject</key><string>Plain</string>");

    [Theory]
    [InlineData(EmailStoreFormat.Mbox)]
    [InlineData(EmailStoreFormat.Emlx)]
    [InlineData(EmailStoreFormat.MailboxDirectory)]
    public void Plain_messages_convert_to_pst_under_the_default_settings(EmailStoreFormat format) => WithRoot(root => {
        string destination = Path.Combine(root, "converted.pst");
        EmailStorePstConversionReport report = EmailStoreConverter.ConvertToPst(
            CreateStore(root, format, "S", AppleMetadata), destination);

        Assert.True(report.Verification!.IsSuccessful);
        Assert.False(report.HasLoss);
        using EmailStoreSession written = EmailStoreSession.Open(destination);
        EmailDocument document = written.ReadItem(Assert.Single(written.EnumerateItems())).Document;
        Assert.Equal("kept", Assert.Single(document.Headers, header => header.Name == "X-Custom").Value);
        Assert.Equal("Body", document.Body.Text!.TrimEnd());
    });

    [Theory]
    [InlineData(EmailStoreFormat.MailboxDirectory, "FS", "")]
    [InlineData(EmailStoreFormat.Emlx, "", "<key>flags</key><integer>17</integer>")]
    [InlineData(EmailStoreFormat.Emlx, "", "<key>vendor-value</key><string>only here</string>")]
    public void Mailbox_state_a_pst_drops_blocks_the_default_conversion(EmailStoreFormat format, string flags,
        string metadata) => WithRoot(root => {
            string destination = Path.Combine(root, "converted.pst");
            string source = CreateStore(root, format, flags, PropertyList(metadata));

            Assert.Throws<InvalidOperationException>(() => EmailStoreConverter.ConvertToPst(source, destination));
            Assert.False(File.Exists(destination));
        });

    [Fact]
    public void Verification_rejects_every_altered_source_value() => WithRoot(root => {
        string destination = Path.Combine(root, "converted.pst");
        string source = CreateStore(root, EmailStoreFormat.Mbox, "", "");
        EmailStoreConverter.ConvertToPst(source, destination);
        using EmailStoreSession written = EmailStoreSession.Open(destination);
        EmailDocument stored = written.ReadItem(Assert.Single(written.EnumerateItems())).Document;

        AssertMatches(_ => { }, expected: true);
        // Each value below sits next to one the writer creates or stores in another form.
        AssertMatches(document => document.MessageClass = "IPM.Note.Custom");
        AssertMatches(document => document.Body.Text += "!");
        AssertMatches(document => document.Headers.Add(new EmailHeader("X-Dropped", "value")));
        AssertMatches(document => document.Date = document.Date!.Value.AddSeconds(1));
        AssertMatches(document => document.Recipients[0].Address.DisplayName = "Renamed");
        AssertMatches(document => document.Recipients.RemoveAt(1));
        AssertMatches(document => document.Recipients[0].MapiProperties.Add(
            new MapiProperty(0x3A40, MapiPropertyType.Boolean, true)));
        AssertMatches(document => document.MapiProperties.Add(
            new MapiProperty(0x0E04, MapiPropertyType.Unicode, "Original list")));

        void AssertMatches(Action<EmailDocument> change, bool expected = false) {
            using EmailStoreSession session = EmailStoreSession.Open(source);
            EmailDocument document = session.ReadItem(Assert.Single(session.EnumerateItems())).Document;
            change(document);
            Assert.Equal(expected, PstWriterProjection.Compare(document, stored,
                EmailSemanticComparisonOptions.Default, CancellationToken.None).IsMatch);
        }
    });

    private static string CreateStore(string root, EmailStoreFormat format, string maildirFlags, string appleMetadata) {
        string path = Path.Combine(root, "source" + (format == EmailStoreFormat.Emlx ? ".emlx" :
            format == EmailStoreFormat.Mbox ? ".mbox" : string.Empty));
        if (format == EmailStoreFormat.MailboxDirectory) {
            foreach (string name in new[] { "cur", "new", "tmp" }) Directory.CreateDirectory(Path.Combine(path, name));
            File.WriteAllText(Path.Combine(path, "cur", "1.host:2," + maildirFlags), Message);
        } else {
            File.WriteAllText(path, format == EmailStoreFormat.Emlx
                ? Message.Length.ToString(CultureInfo.InvariantCulture) + "\n" + Message + appleMetadata
                : "From sender@example.test Sat Jan 01 00:00:01 2022\r\n" + Message + "\r\n");
        }
        return path;
    }

    private static string PropertyList(string entries) =>
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<plist version=\"1.0\"><dict>" + entries + "</dict></plist>\n";

    private static void WithRoot(Action<string> test) {
        string root = Path.Combine(Path.GetTempPath(), "OfficeIMO.Email.PstMime." + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            test(root);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }
}

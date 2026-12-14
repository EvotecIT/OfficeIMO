using System.Security.Cryptography;
using System.Text.Json;
using OfficeIMO.Email.Store;

namespace OfficeIMO.Email.Tests;

public sealed class OutlookDesktopOracleTests {
    private static string Corpus => Path.Combine(EmailTestRepository.FindRoot(), "Sources",
        "OfficeIMO.Email.Tests", "Corpora", "native-outlook-windows");

    [Theory]
    [InlineData("plain.msg")]
    [InlineData("html.msg")]
    [InlineData("rtf.msg")]
    [InlineData("nested.msg")]
    [InlineData("appointment.msg")]
    [InlineData("meeting-request.msg")]
    [InlineData("contact.msg")]
    [InlineData("task.msg")]
    public void ReadsWhatOutlookReportsForSavedMsg(string file) {
        using JsonDocument manifest = LoadManifest();
        JsonElement record = Message(manifest, file);
        string path = Path.Combine(Corpus, file);
        VerifyHash(path, Text(record, "Sha256"));
        using EmailReadResult read = new EmailDocumentReader().ReadDocument(path);
        AssertItem(record.GetProperty("Item"), read.Document, MailObservations(manifest));
    }

    [Theory]
    [InlineData("Workshop Messages")]
    [InlineData("Workshop Calendar")]
    [InlineData("Workshop Contacts")]
    [InlineData("Workshop Tasks")]
    public void ReadsWhatOutlookReportsForPstFolder(string name) {
        using JsonDocument manifest = LoadManifest();
        string path = Path.Combine(Corpus, "Workshop.pst");
        VerifyHash(path, Text(manifest.RootElement, "PstSha256"));
        JsonElement expected = Assert.Single(manifest.RootElement.GetProperty("Folders").EnumerateArray(),
            folder => Text(folder, "Name") == name).GetProperty("Items");
        Assert.True(expected.GetArrayLength() > 0);
        using EmailStoreSession session = EmailStoreSession.Open(path);
        EmailStoreFolderInfo folder = Assert.Single(session.Folders, item => item.Name == name);
        EmailDocument[] items = session.EnumerateItems().Where(reference => reference.FolderId == folder.Id)
            .Select(reference => session.ReadItem(reference).Document).ToArray();
        Assert.Equal(expected.GetArrayLength(), items.Length);
        foreach (JsonElement record in expected.EnumerateArray()) {
            EmailDocument item = Assert.Single(items, message => message.Subject == Text(record, "Subject"));
            AssertItem(record, item, MailObservations(manifest));
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ConvertsOutlooksHtmlAndPayloadsToMime(bool fromPst) {
        using JsonDocument manifest = LoadManifest();
        JsonElement expected = Message(manifest, "html.msg").GetProperty("Item");
        using EmailReadResult read = new EmailDocumentReader().ReadDocument(Path.Combine(Corpus, "html.msg"));
        using EmailStoreSession session = EmailStoreSession.Open(Path.Combine(Corpus, "Workshop.pst"));
        EmailDocument source = fromPst
            ? Assert.Single(session.EnumerateItems().Select(reference => session.ReadItem(reference).Document),
                item => item.Subject == Text(expected, "Subject"))
            : read.Document;
        byte[] mime = source.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.Eml, LossPolicy = OfficeLossPolicy.Report });
        using EmailReadResult reopened = new EmailDocumentReader().ReadDocument(mime);
        Assert.Equal(Text(expected, "Subject"), reopened.Document.Subject);
        Assert.Equal(Normalize(Text(expected, "Body")), Normalize(reopened.Document.Body.Text));
        Assert.Contains("Workshop stock", reopened.Document.Body.Html);
        AssertAttachments(expected, reopened.Document, MailObservations(manifest), fromMime: true);
    }

    [Theory]
    [InlineData("Workshop Calendar", "Workshop calendar")]
    [InlineData("Workshop Contacts", "Jun Klein")]
    [InlineData("Workshop Tasks", "Workshop review task")]
    public void ConvertsPstItemsToMsg(string folderName, string subject) {
        using JsonDocument manifest = LoadManifest();
        JsonElement expectedFolder = Assert.Single(manifest.RootElement.GetProperty("Folders").EnumerateArray(),
            record => Text(record, "Name") == folderName);
        JsonElement expected = Assert.Single(expectedFolder.GetProperty("Items").EnumerateArray(),
            record => Text(record, "Subject") == subject);
        using EmailStoreSession session = EmailStoreSession.Open(Path.Combine(Corpus, "Workshop.pst"));
        EmailStoreFolderInfo folder = Assert.Single(session.Folders, item => item.Name == folderName);
        EmailStoreItemReference reference = Assert.Single(session.EnumerateItems(), item => item.FolderId == folder.Id);
        EmailDocument item = session.ReadItem(reference).Document;
        byte[] msg = item.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg, LossPolicy = OfficeLossPolicy.Report });
        using EmailReadResult reopened = new EmailDocumentReader().ReadDocument(msg);
        AssertItem(expected, reopened.Document, MailObservations(manifest));
    }

    private static void AssertItem(JsonElement expected, EmailDocument document,
        IReadOnlyDictionary<string, JsonElement> originals) {
        Assert.Equal(Text(expected, "Subject"), document.Subject);
        Assert.Equal(Text(expected, "Class"), document.MessageClass);
        Assert.Equal(Normalize(Text(expected, "Body")), Normalize(document.Body.Text));
        Assert.Equal(Text(expected, "Categories").Split(new[] { ';', ',' }, StringSplitOptions.RemoveEmptyEntries)
            .Select(value => value.Trim()).OrderBy(value => value), document.MessageMetadata.Categories.OrderBy(value => value));

        switch (document.MessageClass) {
            case "IPM.Note":
                Assert.Equal(!expected.GetProperty("UnRead").GetBoolean(), document.MessageMetadata.IsRead);
                int flag = expected.GetProperty("FlagStatus").GetInt32();
                Assert.Equal(flag, document.MessageMetadata.FollowUp.RawStatus ?? 0);
                Assert.Equal(Text(expected, "FlagRequest"), document.MessageMetadata.FollowUp.Request ?? string.Empty);
                if (expected.TryGetProperty("HasHtml", out JsonElement html) && html.GetBoolean())
                    Assert.Contains("Workshop stock", document.Body.Html);
                if (expected.TryGetProperty("HasRtfBold", out JsonElement bold) && bold.GetBoolean())
                    Assert.Contains(@"\b ", document.Body.Rtf);
                break;
            case "IPM.Appointment":
                Assert.NotNull(document.Appointment);
                Assert.Equal(Text(expected, "Location"), document.Appointment.Location);
                Assert.Equal(DateTimeOffset.Parse(Text(expected, "StartUtc")), document.Appointment.Start);
                Assert.Equal(DateTimeOffset.Parse(Text(expected, "EndUtc")), document.Appointment.End);
                Assert.Equal(expected.GetProperty("MeetingStatus").GetInt32(), document.Appointment.MeetingStatus);
                break;
            case "IPM.Contact":
                Assert.NotNull(document.Contact);
                Assert.Equal(Text(expected, "GivenName"), document.Contact.GivenName);
                Assert.Equal(Text(expected, "Surname"), document.Contact.Surname);
                Assert.Equal(Text(expected, "Email"), document.Contact.Email1.Address);
                Assert.Equal(Text(expected, "Company"), document.Contact.CompanyName);
                break;
            case "IPM.Task":
                Assert.NotNull(document.Task);
                Assert.Equal(expected.GetProperty("PercentComplete").GetInt32() / 100d, document.Task.PercentComplete);
                Assert.Equal(expected.GetProperty("Status").GetInt32(), document.Task.Status);
                Assert.Equal(Text(expected, "Due"), document.Task.Due?.ToString("yyyy-MM-dd",
                    System.Globalization.CultureInfo.InvariantCulture));
                break;
        }
        AssertAttachments(expected, document, originals);
    }

    private static void AssertAttachments(JsonElement expected, EmailDocument document,
        IReadOnlyDictionary<string, JsonElement> originals, bool fromMime = false) {
        JsonElement attachments = expected.GetProperty("Attachments");
        Assert.Equal(attachments.GetArrayLength(), document.Attachments.Count);
        for (int index = 0; index < attachments.GetArrayLength(); index++) {
            JsonElement record = attachments[index];
            EmailAttachment attachment = document.Attachments[index];
            int method = record.GetProperty("Method").GetInt32();
            if (!fromMime) Assert.Equal(method, attachment.MapiAttachMethod);
            if (method == 5) {
                Assert.NotNull(attachment.EmbeddedDocument);
                AssertItem(originals[Text(record, "DisplayName")], attachment.EmbeddedDocument, originals);
                continue;
            }
            Assert.Equal(Text(record, "Name"), attachment.FileName);
            Assert.Equal(Text(record, "ContentId"), attachment.ContentId ?? string.Empty);
            Assert.Equal(Text(record, "ContentId").Length > 0, attachment.IsInline);
            Assert.Equal(record.GetProperty("Length").GetInt64(), attachment.Length);
            using Stream bytes = attachment.OpenContentStream();
            Assert.Equal(Text(record, "Sha256"), Hash(bytes));
        }
    }

    private static IReadOnlyDictionary<string, JsonElement> MailObservations(JsonDocument manifest) =>
        Assert.Single(manifest.RootElement.GetProperty("Folders").EnumerateArray(),
            record => Text(record, "Name") == "Workshop Messages").GetProperty("Items")
            .EnumerateArray().ToDictionary(item => Text(item, "Subject"), StringComparer.Ordinal);

    private static JsonDocument LoadManifest() => JsonDocument.Parse(File.ReadAllText(Path.Combine(Corpus, "observations.json")));

    private static JsonElement Message(JsonDocument manifest, string file) =>
        Assert.Single(manifest.RootElement.GetProperty("Messages").EnumerateArray(), entry => Text(entry, "File") == file);

    private static string Text(JsonElement record, string property) => record.GetProperty(property).GetString() ?? string.Empty;
    private static string Normalize(string? value) => (value ?? string.Empty).Replace("\r\n", "\n").TrimEnd();

    private static void VerifyHash(string path, string expected) {
        using Stream file = File.OpenRead(path);
        Assert.Equal(expected, Hash(file));
    }

    private static string Hash(Stream bytes) {
        using SHA256 sha = SHA256.Create();
        return BitConverter.ToString(sha.ComputeHash(bytes)).Replace("-", string.Empty).ToLowerInvariant();
    }
}

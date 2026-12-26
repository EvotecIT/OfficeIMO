using OfficeIMO.Email.Store;
using static OfficeIMO.Email.Tests.NsfTestDatabase;

namespace OfficeIMO.Email.Tests;

/// <summary>Reads contacts and groups of address books. <see cref="NsfCorpusTests"/> reads those of a real one.</summary>
public sealed class NsfContactReaderTests {
    private static readonly byte[] Photo = NsfSampleDatabases.Photo;

    [Fact]
    public void CarriesAContactIntoOtherFormats() {
        using EmailStore store = Open(NsfSampleDatabases.CreateAddressBook());
        EmailStoreItemReference reference = Assert.Single(store.EnumerateItems(), item => store.ReadSummary(item).Subject == "Jane Q. Doe");
        EmailDocument document = store.ReadItem(reference).Document;

        Assert.Equal("Contacts", Assert.Single(store.Folders, folder => folder.ItemCount > 0).Name);
        AssertContact(document);
        Assert.Equal("CN=Jane Doe/O=Example at Example", document.Properties["Nsf:Contact:MailAddress"]);
        Assert.DoesNotContain(store.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_CONTACT_FIELDS_UNMAPPED");

        string card = document.ToVCard().ToVCard();
        Assert.Contains("FN:Jane Q. Doe", card);
        Assert.Contains("PHOTO;ENCODING=b;TYPE=JPEG", card);

        string destination = Path.Combine(Path.GetTempPath(), "officeimo-nsf-" + Guid.NewGuid().ToString("N") + ".pst");
        try {
            store.SaveAsPst(destination, new EmailStorePstExportOptions { LossPolicy = OfficeLossPolicy.Report });
            using EmailStore pst = EmailStore.Open(destination);
            EmailDocument[] copies = pst.EnumerateItems().Select(item => pst.ReadItem(item).Document).ToArray();
            AssertContact(Assert.Single(copies, item => item.Subject == "Jane Q. Doe"));
            var parts = new EmailStoreItemReadOptions { Parts = EmailStoreItemReadParts.All & ~EmailStoreItemReadParts.ExtendedMapiProperties };
            Assert.Contains(pst.EnumerateItems().SelectMany(item => pst.ReadItem(item, parts).Document.Attachments), file => file.IsContactPhoto);
            Assert.Equal(4, Assert.Single(copies, item => item.DistributionList != null).DistributionList!.Members.Count);
        } finally {
            File.Delete(destination);
        }
    }

    [Fact]
    public void NamesTheContactFieldsThatOtherFormatsDoNotHave() {
        var builder = new NsfTestDatabase();
        builder.AddNote(new[] { Text("Form", "Person"), Text("CompanyName", "Example Ltd"), Text("Custom1", "Blue"), Text("Birthday", "in May"),
            Text("InternetAddress", "a@example.com"), Text("email_1", "b@example.com"), Text("mobileEmail", "c@example.com"), Text("miscPhone1", "d@example.com") });
        using EmailStore store = Open(builder);

        EmailDocument document = store.ReadItem(Assert.Single(store.EnumerateItems())).Document;

        Assert.Equal("Example Ltd", document.Subject);
        Assert.Equal(("Blue", "in May", "d@example.com"),
            (document.Properties["Nsf:Contact:Custom1"], document.Properties["Nsf:Contact:Birthday"], document.Properties["Nsf:Contact:miscPhone1"]));
        EmailDiagnostic loss = Assert.Single(store.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_CONTACT_FIELDS_UNMAPPED");
        Assert.Contains("Birthday, miscPhone1, Custom1", loss.Message);
        Assert.Equal(OfficeConversionLossKind.Approximation, loss.LossKind);
    }

    [Fact]
    public void ReadsTheRichTextPictureOfOlderVersions() {
        var builder = new NsfTestDatabase();
        builder.AddNote(new[] { Text("Form", "Person"), Text("LastName", "Doe"), RichText("Photograph", Paragraph, Picture(Photo, Photo.Length)) });
        using EmailStore store = Open(builder);

        EmailDocument document = store.ReadItem(Assert.Single(store.EnumerateItems())).Document;

        Assert.Equal(Photo, Assert.Single(document.Attachments, attachment => attachment.IsContactPhoto).Content);
        Assert.True(document.Contact!.HasPicture);

        using EmailStore limited = Open(builder, new EmailStoreReaderOptions { MaxAttachmentBytes = Photo.Length - 1 });
        Assert.Throws<OfficeLimitExceededException>(() => limited.ReadItem(limited.EnumerateItems().Single()));
    }

    [Theory]
    [InlineData("Photograph")]
    [InlineData("LastName")]
    public void ReportsAContactFieldThatIsNotInTheDatabase(string name) {
        var builder = new NsfTestDatabase();
        builder.AddNote(new[] { Text("Form", "Person"), Text("FirstName", "Jane"), new Item(name, 0x0500, Summary | Placeholder, Array.Empty<byte>()) });
        using EmailStore store = Open(builder);

        EmailStoreItem item = store.ReadItem(store.EnumerateItems().Single());

        Assert.True(item.ContentAvailability.IsPotentiallyPartial);
        Assert.Contains(store.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_NSF_CONTENT_UNAVAILABLE");
    }

    [Fact]
    public void CountsTheStreamedFilesOfAllReads() {
        var content = new byte[200_000];
        var builder = new NsfTestDatabase();
        builder.AddNote(new[] { Text("Form", "Person"), Text("LastName", "Doe"), builder.AddFile("notes.bin", content, content.Length) });
        using EmailStore store = Open(builder, new EmailStoreReaderOptions { MaxTotalAttachmentBytes = content.Length });
        EmailStoreItemReference reference = store.EnumerateItems().Single();
        var options = new EmailStoreItemReadOptions { PreferStreamingAttachmentContent = true };

        store.ReadItem(reference, options);

        Assert.Throws<OfficeLimitExceededException>(() => store.ReadItem(reference, options));
    }

    [Fact]
    public void ResolvesGroupMembersOnlyThroughOneContactOfTheDatabase() {
        using EmailStore store = Open(NsfSampleDatabases.CreateAddressBook());

        EmailDocument document = Assert.Single(store.EnumerateItems().Select(item => store.ReadItem(item).Document), item => item.DistributionList != null);

        Assert.Equal((OutlookItemKind.DistributionList, "IPM.DistList", "Team", "Everyone"),
            (document.OutlookItemKind, document.MessageClass, document.DistributionList!.Name, document.Body.Text));
        // Two contacts have the third name with different addresses, and nobody has the fourth.
        Assert.Equal(new[] { "Jane Doe/Example|jane@example.com", "|ada@example.com", "John Roe/Example|", "Unknown/Example|" },
            document.DistributionList.Members.Select(member => (member.Address!.DisplayName == member.Address.Address ? null : member.Address.DisplayName) + "|" + member.Address.Address));
        Assert.EndsWith(": 2.", Assert.Single(store.Diagnostics, item => item.Code == "EMAIL_STORE_NSF_GROUP_MEMBER_UNRESOLVED").Message);
    }

    private static void AssertContact(EmailDocument document) {
        OutlookContact contact = document.Contact!;
        Assert.Equal((OutlookItemKind.Contact, "IPM.Contact"), (document.OutlookItemKind, document.MessageClass));
        Assert.Equal(("Dr.", "Jane", "Q.", "Doe", "Example Ltd", "Engineer"),
            (contact.Prefix, contact.GivenName, contact.MiddleName, contact.Surname, contact.CompanyName, contact.JobTitle));
        Assert.Equal(("1 Main St", "Springfield", "2 Side St"), (contact.BusinessAddress.Street, contact.BusinessAddress.City, contact.HomeAddress.Street));
        Assert.Equal(("555-0100", "555-0101", "555-0102", "555-0103"),
            (contact.Phones.Business, contact.Phones.Home, contact.Phones.Mobile, contact.Phones.BusinessFax));
        Assert.Equal(new[] { "jane@example.com", "jane@home.example", null }, new[] { contact.Email1.Address, contact.Email2.Address, contact.Email3.Address });
        Assert.Equal(new DateTime(1980, 2, 29), contact.Birthday!.Value.UtcDateTime);
        Assert.Equal("Met in Oslo", document.Body.Text?.Trim());
        Assert.Equal(new[] { "Friends" }, document.MessageMetadata.Categories);
        Assert.True(contact.HasPicture);
        Assert.Equal(Photo, Assert.Single(document.Attachments, attachment => attachment.IsContactPhoto).Content);
    }

    [Fact]
    public void UsesAnAddressFromAnyMailFieldOfAContact() {
        var builder = new NsfTestDatabase();
        builder.AddNote(new[] { Text("Form", "Person"), Text("FullName", "CN=Ada/O=Example"), Text("MailAddress", "CN=Ada/O=Example at Example"), Text("email_1", "ada@example.com") });
        builder.AddNote(new[] { Text("Form", "Group"), Text("ListName", "Team"), Text("Members", "CN=Ada/O=Example") });
        using EmailStore store = Open(builder);

        List<EmailDocument> documents = store.EnumerateItems().Select(reference => store.ReadItem(reference).Document).ToList();

        EmailDocument contact = Assert.Single(documents, document => document.Contact != null);
        Assert.Equal("ada@example.com", contact.Contact!.Email1.Address);
        Assert.Equal("CN=Ada/O=Example at Example", contact.Properties["Nsf:Contact:MailAddress"]);
        Assert.Equal("ada@example.com", Assert.Single(Assert.Single(documents, document => document.DistributionList != null).DistributionList!.Members).Address.Address);
        Assert.DoesNotContain(store.Diagnostics, item => item.LossKind != OfficeConversionLossKind.None);
    }

    [Fact]
    public void DoesNotWriteAContactThatLostAField() {
        var builder = new NsfTestDatabase();
        builder.AddNote(new[] { Text("Form", "Person"), Text("LastName", "Doe"), Text("Custom1", "Blue") });
        using EmailStore store = Open(builder);
        string folder = Path.Combine(Path.GetTempPath(), "officeimo-nsf-" + Guid.NewGuid().ToString("N"));
        try {
            Assert.Throws<OfficeConversionException>(() => store.SaveAsMessages(folder, new EmailStoreExportOptions {
                Format = EmailFileFormat.OutlookMsg, LossPolicy = OfficeLossPolicy.Fail
            }));
            Assert.Empty(Directory.EnumerateFiles(folder, "*.msg", SearchOption.AllDirectories));
        } finally {
            if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        }
    }

    [Fact]
    public void SummarizesAContactWhoseCommentIsOverTheLimit() {
        var builder = new NsfTestDatabase();
        builder.AddNote(new[] { Text("Form", "Person"), Text("LastName", "Doe"), RichText("Comment", Paragraph, TextRun(Encoding.ASCII.GetBytes(new string('x', 5000)))) });
        using EmailStore store = Open(builder, new EmailStoreReaderOptions { MaxDecodedPropertyBytes = 1000 });

        Assert.Equal("Doe", store.ReadSummary(store.EnumerateItems().Single()).Subject);
    }

    private static EmailStore Open(NsfTestDatabase builder, EmailStoreReaderOptions? options = null) =>
        EmailStore.Open(new MemoryStream(builder.ToArray()), "names.nsf", options);
}

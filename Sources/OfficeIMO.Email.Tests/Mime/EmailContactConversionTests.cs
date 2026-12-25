using MimeKit;
using OfficeIMO.Email;
using Xunit;

namespace OfficeIMO.Email.Tests;

public sealed class EmailContactConversionTests {
    [Fact]
    public void ConvertsContactThroughVcardWithoutLosingCommonFields() {
        var contact = new OutlookContact {
            DisplayName = "Ada Lovelace",
            GivenName = "Ada",
            Surname = "Lovelace",
            CompanyName = "Analytical Engines",
            Department = "Research",
            JobTitle = "Mathematician",
            Birthday = new DateTimeOffset(1815, 12, 10, 0, 0, 0, TimeSpan.Zero),
            BusinessHomePage = "https://example.com/ada"
        };
        contact.Email1.Address = "ada@example.com";
        contact.Phones.Business = "+44 20 0000 0000";
        contact.Phones.PrimaryFax = "+44 20 0000 0001";
        contact.Phones.Assistant = "+44 20 0000 0002";
        contact.BusinessAddress.Street = "1 Engine Way";
        contact.BusinessAddress.City = "London";
        contact.BusinessAddress.Formatted = "1 Engine Way, London";
        contact.BusinessAddress.CountryCode = "GB";
        var source = EmailDocument.Create()
            .Format(EmailFileFormat.OutlookMsg)
            .OutlookItemKind(OutlookItemKind.Contact)
            .MessageClass("IPM.Contact")
            .Subject("Ada Lovelace")
            .Contact(contact);
        source.Body.Text = "Contact notes";
        byte[] picture = { 0xFF, 0xD8, 0xFF, 1, 2, 3 };
        source.AddAttachment(new EmailAttachment { FileName = "ContactPicture.jpg", ContentType = "image/jpeg", Content = picture, IsContactPhoto = true });

        byte[] eml = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.Eml);
        EmailDocument result = new EmailDocumentReader().ReadDocument(eml).Document;
        using var oracleStream = new MemoryStream(eml);
        MimeMessage oracle = MimeMessage.Load(oracleStream);

        Assert.Equal("text/vcard", Assert.IsAssignableFrom<MimeEntity>(oracle.Body).ContentType.MimeType);
        Assert.Null(oracle.TextBody);
        Assert.Contains(oracle.BodyParts.OfType<MimePart>(), part => part.ContentType.MimeType == "text/vcard" &&
            !part.IsAttachment);
        Assert.Equal(OutlookItemKind.Contact, result.OutlookItemKind);
        Assert.Equal("Ada Lovelace", result.Contact!.DisplayName);
        Assert.Equal("Ada", result.Contact.GivenName);
        Assert.Equal("Lovelace", result.Contact.Surname);
        Assert.Equal("Analytical Engines", result.Contact.CompanyName);
        Assert.Equal("Research", result.Contact.Department);
        Assert.Equal("ada@example.com", result.Contact.Email1.Address);
        Assert.Equal("+44 20 0000 0000", result.Contact.Phones.Business);
        Assert.Equal("+44 20 0000 0001", result.Contact.Phones.PrimaryFax);
        Assert.Equal("+44 20 0000 0002", result.Contact.Phones.Assistant);
        Assert.Equal("London", result.Contact.BusinessAddress.City);
        Assert.Equal("1 Engine Way, London", result.Contact.BusinessAddress.Formatted);
        Assert.Equal("GB", result.Contact.BusinessAddress.CountryCode);
        Assert.True(result.Contact.HasPicture);
        Assert.Equal(picture, Assert.Single(result.Attachments, attachment => attachment.IsContactPhoto).Content);
        Assert.Equal("Contact notes", result.Body.Text);
    }

    [Fact]
    public void BlocksOpaqueMapiEntryIdentifiersDuringVcardConversion() {
        var contact = new OutlookContact();
        contact.Email1.Address = "/o=Example/ou=Exchange Administrative Group/cn=Recipients/cn=person";
        contact.Email1.AddressType = "EX";
        contact.Email1.OriginalEntryId = new byte[] { 1, 2, 3 };
        var source = EmailDocument.Create()
            .Format(EmailFileFormat.OutlookMsg)
            .OutlookItemKind(OutlookItemKind.Contact)
            .Contact(contact);

        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(source, EmailFileFormat.Eml);

        Assert.False(report.CanWrite);
        Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_VCARD_OPAQUE_CONTACT_IDENTITY");
    }

    [Fact]
    public void AccumulatesRepeatedVcardTypeParameters() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/vcard; charset=utf-8\r\n\r\nBEGIN:VCARD\r\nVERSION:3.0\r\n" +
            "FN:Ada Lovelace\r\nTEL;TYPE=HOME;TYPE=VOICE:+44 20 0000 0000\r\nEND:VCARD\r\n");

        EmailDocument document = new EmailDocumentReader().ReadDocument(eml).Document;

        Assert.Equal("+44 20 0000 0000", document.Contact!.Phones.Home);
        Assert.Null(document.Contact.Phones.Primary);
    }

    [Fact]
    public void ParsesQuotedVcardParameterDelimiters() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/vcard; charset=utf-8\r\n\r\nBEGIN:VCARD\r\nVERSION:3.0\r\n" +
            "FN:Ada Lovelace\r\n" +
            "ADR;TYPE=HOME;LABEL=\"12: Main; Apt\":;;Main Street;Warsaw;Mazovia;00-001;Poland\r\n" +
            "END:VCARD\r\n");

        OutlookPostalAddress address = new EmailDocumentReader().ReadDocument(eml).Document.Contact!.HomeAddress;

        Assert.Equal("12: Main; Apt", address.Formatted);
        Assert.Equal("Main Street", address.Street);
        Assert.Equal("Warsaw", address.City);
        Assert.Equal("Mazovia", address.StateOrProvince);
        Assert.Equal("00-001", address.PostalCode);
        Assert.Equal("Poland", address.Country);
    }

    [Fact]
    public void DecodesQuotedPrintableVcardValuesThroughStoreConversion() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/vcard; charset=utf-8\r\n\r\nBEGIN:VCARD\r\nVERSION:3.0\r\n" +
            "FN;CHARSET=UTF-8;ENCODING=QUOTED-PRINTABLE:Jos=C3=\r\n =A9\r\n" +
            "N;CHARSET=UTF-8;ENCODING=QUOTED-PRINTABLE:Example;Jos=C3=A9;;;\r\nEND:VCARD\r\n");
        EmailDocument document = new EmailDocumentReader().ReadDocument(eml).Document;

        EmailDocument roundTrip = new EmailDocumentReader().ReadDocument(
            new EmailDocumentWriter().ToBytes(document, EmailFileFormat.OutlookMsg)).Document;

        Assert.Equal("José", document.Contact!.DisplayName);
        Assert.Equal("José", document.Contact.GivenName);
        Assert.Equal("José", roundTrip.Contact!.DisplayName);
        Assert.Equal("José", roundTrip.Contact.GivenName);
    }

    [Fact]
    public void PreservesQuotedVcardParameterBackslashesThroughStoreConversion() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/vcard; charset=utf-8\r\n\r\nBEGIN:VCARD\r\nVERSION:3.0\r\n" +
            "FN:Ada Lovelace\r\nADR;TYPE=HOME;LABEL=\"12 \\\"Main\\\" \\\\ St\":;;Main Street;;;;\r\n" +
            "END:VCARD\r\n");
        EmailDocument document = new EmailDocumentReader().ReadDocument(eml).Document;

        EmailDocument roundTrip = new EmailDocumentReader().ReadDocument(
            new EmailDocumentWriter().ToBytes(document, EmailFileFormat.OutlookMsg)).Document;

        Assert.Equal("12 \"Main\" \\ St", document.Contact!.HomeAddress.Formatted);
        Assert.Equal("12 \"Main\" \\ St", roundTrip.Contact!.HomeAddress.Formatted);
    }

    [Fact]
    public void DecodesLegacyTextEscapesInVcardAddressLabels() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/vcard; charset=utf-8\r\n\r\nBEGIN:VCARD\r\nVERSION:3.0\r\n" +
            "FN:Ada Lovelace\r\n" +
            "ADR;TYPE=HOME;LABEL=\"Line 1\\nLine 2\\, Suite\\; East\":;;Main Street;;;;\r\n" +
            "END:VCARD\r\n");

        OutlookPostalAddress address = new EmailDocumentReader().ReadDocument(eml).Document.Contact!.HomeAddress;

        Assert.Equal("Line 1\nLine 2, Suite; East", address.Formatted);
    }

    [Fact]
    public void MimeVcardProjectionPreservesLegacyLiteralCaretParameters() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/vcard; charset=utf-8\r\n\r\nBEGIN:VCARD\r\nVERSION:3.0\r\n" +
            "FN:Ada Lovelace\r\n" +
            "ADR;TYPE=HOME;LABEL=alpha^nbeta:;;Main Street;;;;\r\nEND:VCARD\r\n");

        EmailDocument document = new EmailDocumentReader().ReadDocument(eml).Document;

        Assert.Equal("alpha^nbeta", document.Contact!.HomeAddress.Formatted);
    }

    [Fact]
    public void ProjectsTextDirectoryVcards() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/directory; profile=vCard; charset=utf-8\r\n\r\n" +
            "BEGIN:VCARD\r\nVERSION:3.0\r\nFN:Ada Lovelace\r\n" +
            "EMAIL;TYPE=WORK:ada@example.com\r\nEND:VCARD\r\n");

        EmailDocument document = new EmailDocumentReader().ReadDocument(eml).Document;

        Assert.Equal(OutlookItemKind.Contact, document.OutlookItemKind);
        Assert.Equal("Ada Lovelace", document.Contact!.DisplayName);
        Assert.Equal("ada@example.com", document.Contact.Email1.Address);
        Assert.True(Assert.Single(document.Attachments).IsProjectedSemanticContent);
    }

    [Fact]
    public void DecodesVcardProjectionUsingTheDeclaredCharset() {
        byte[] prefix = Encoding.ASCII.GetBytes("Content-Type: text/vcard; charset=windows-1252\r\n\r\n");
        byte[] vcard = Encoding.ASCII.GetBytes(
            "BEGIN:VCARD\r\nVERSION:3.0\r\nFN:Andr#\r\nN:Example;Andr#;;;\r\nEND:VCARD\r\n");
        for (int index = 0; index < vcard.Length; index++) {
            if (vcard[index] == (byte)'#') vcard[index] = 0xe9;
        }

        EmailDocument document = new EmailDocumentReader().ReadDocument(prefix.Concat(vcard).ToArray()).Document;
        EmailDocument roundTrip = new EmailDocumentReader().ReadDocument(
            new EmailDocumentWriter().ToBytes(document, EmailFileFormat.Eml)).Document;

        Assert.Equal("André", document.Contact!.DisplayName);
        Assert.Equal("André", document.Contact.GivenName);
        Assert.Equal("André", roundTrip.Contact!.DisplayName);
        EmailAttachment retained = Assert.Single(roundTrip.Attachments,
            attachment => VCardContentType(attachment.ContentType));
        Assert.Equal("windows-1252", retained.ContentTypeParameters["charset"]);
    }

    [Fact]
    public void MapsHomeAndOtherVcardEmailsToTheirOutlookSlots() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/vcard; charset=utf-8\r\n\r\nBEGIN:VCARD\r\nVERSION:3.0\r\n" +
            "FN:Ada Lovelace\r\nEMAIL;TYPE=HOME:ada@home.example\r\n" +
            "X-OFFICEIMO-EMAIL2-DISPLAY-NAME:Home Ada\r\n" +
            "X-OFFICEIMO-EMAIL2-ORIGINAL-DISPLAY-NAME:Ada Original\r\n" +
            "EMAIL;TYPE=OTHER:ada@other.example\r\nEND:VCARD\r\n");

        OutlookContact contact = new EmailDocumentReader().ReadDocument(eml).Document.Contact!;

        Assert.Null(contact.Email1.Address);
        Assert.Equal("ada@home.example", contact.Email2.Address);
        Assert.Equal("Home Ada", contact.Email2.DisplayName);
        Assert.Equal("Ada Original", contact.Email2.OriginalDisplayName);
        Assert.Equal("ada@other.example", contact.Email3.Address);
    }

    [Fact]
    public void MarksMultiContactVcardProjectionIncompleteForStoreConversion() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/vcard; charset=utf-8\r\n\r\n" +
            "BEGIN:VCARD\r\nVERSION:3.0\r\nFN:First\r\nEND:VCARD\r\n" +
            "BEGIN:VCARD\r\nVERSION:3.0\r\nFN:Second\r\nEND:VCARD\r\n");
        EmailDocument document = new EmailDocumentReader().ReadDocument(eml).Document;

        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(
            document, EmailFileFormat.OutlookMsg);

        Assert.False(report.CanWrite);
        Assert.Contains(report.Diagnostics,
            diagnostic => diagnostic.Code == "EMAIL_STORE_SEMANTIC_PROJECTION_INCOMPLETE");
    }

    [Fact]
    public void BlocksVcardsWithMoreThanThreeEmailAddressesBeforeStoreConversion() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/vcard; charset=utf-8\r\n\r\nBEGIN:VCARD\r\nVERSION:3.0\r\n" +
            "FN:Ada Lovelace\r\nEMAIL:first@example.com\r\nEMAIL:second@example.com\r\n" +
            "EMAIL:third@example.com\r\nEMAIL:fourth@example.com\r\nEND:VCARD\r\n");
        EmailDocument document = new EmailDocumentReader().ReadDocument(eml).Document;

        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(
            document, EmailFileFormat.OutlookMsg);

        Assert.False(report.CanWrite);
        Assert.Contains(report.Diagnostics,
            diagnostic => diagnostic.Code == "EMAIL_STORE_SEMANTIC_PROJECTION_INCOMPLETE");
    }

    [Fact]
    public void BlocksVcardAddressSlotOverflowBeforeStoreConversion() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/vcard; charset=utf-8\r\n\r\nBEGIN:VCARD\r\nVERSION:3.0\r\n" +
            "FN:Ada Lovelace\r\nADR;TYPE=HOME:;;First Street;Warsaw;;;\r\n" +
            "ADR;TYPE=HOME:;;Second Street;London;;;\r\nEND:VCARD\r\n");
        EmailDocument document = new EmailDocumentReader().ReadDocument(eml).Document;

        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(
            document, EmailFileFormat.OutlookMsg);

        Assert.False(report.CanWrite);
        Assert.Contains(report.Diagnostics,
            diagnostic => diagnostic.Code == "EMAIL_STORE_SEMANTIC_PROJECTION_INCOMPLETE");
    }

    [Fact]
    public void BlocksVcardExtendedAddressComponentsBeforeStoreConversion() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/vcard; charset=utf-8\r\n\r\nBEGIN:VCARD\r\nVERSION:3.0\r\n" +
            "FN:Ada Lovelace\r\nADR;TYPE=HOME:;Apt 4;123 Main;Warsaw;;;\r\nEND:VCARD\r\n");
        EmailDocument document = new EmailDocumentReader().ReadDocument(eml).Document;

        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(
            document, EmailFileFormat.OutlookMsg);

        Assert.Equal("123 Main", document.Contact!.HomeAddress.Street);
        Assert.False(report.CanWrite);
        Assert.Contains(report.Diagnostics,
            diagnostic => diagnostic.Code == "EMAIL_STORE_SEMANTIC_PROJECTION_INCOMPLETE");
    }

    [Fact]
    public void BlocksExtraVcardOrganizationUnitsBeforeStoreConversion() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/vcard; charset=utf-8\r\n\r\nBEGIN:VCARD\r\nVERSION:3.0\r\n" +
            "FN:Ada Lovelace\r\nORG:Example Corp;Sales;West\r\nEND:VCARD\r\n");
        EmailDocument document = new EmailDocumentReader().ReadDocument(eml).Document;

        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(
            document, EmailFileFormat.OutlookMsg);

        Assert.Equal("Example Corp", document.Contact!.CompanyName);
        Assert.Equal("Sales", document.Contact.Department);
        Assert.False(report.CanWrite);
        Assert.Contains(report.Diagnostics,
            diagnostic => diagnostic.Code == "EMAIL_STORE_SEMANTIC_PROJECTION_INCOMPLETE");
    }

    [Fact]
    public void BlocksVcardUrlSlotOverflowBeforeStoreConversion() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/vcard; charset=utf-8\r\n\r\nBEGIN:VCARD\r\nVERSION:3.0\r\n" +
            "FN:Ada Lovelace\r\nURL;TYPE=WORK:https://first.example\r\n" +
            "URL;TYPE=WORK:https://second.example\r\nEND:VCARD\r\n");
        EmailDocument document = new EmailDocumentReader().ReadDocument(eml).Document;

        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(
            document, EmailFileFormat.OutlookMsg);

        Assert.False(report.CanWrite);
        Assert.Contains(report.Diagnostics,
            diagnostic => diagnostic.Code == "EMAIL_STORE_SEMANTIC_PROJECTION_INCOMPLETE");
    }

    [Fact]
    public void BlocksVcardPhoneSlotOverflowBeforeStoreConversion() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/vcard; charset=utf-8\r\n\r\nBEGIN:VCARD\r\nVERSION:3.0\r\n" +
            "FN:Ada Lovelace\r\nTEL;TYPE=HOME:first\r\nTEL;TYPE=HOME:second\r\n" +
            "TEL;TYPE=HOME:third\r\nEND:VCARD\r\n");
        EmailDocument document = new EmailDocumentReader().ReadDocument(eml).Document;

        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(
            document, EmailFileFormat.OutlookMsg);

        Assert.False(report.CanWrite);
        Assert.Equal("first", document.Contact!.Phones.Home);
        Assert.Equal("third", document.Contact.Phones.Home2);
        Assert.Contains(report.Diagnostics,
            diagnostic => diagnostic.Code == "EMAIL_STORE_SEMANTIC_PROJECTION_INCOMPLETE");
    }

    [Theory]
    [InlineData("BDAY")]
    [InlineData("ANNIVERSARY")]
    public void BlocksDateTimeVcardDatesBeforeStoreConversion(string property) {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/vcard; charset=utf-8\r\n\r\nBEGIN:VCARD\r\nVERSION:3.0\r\n" +
            "FN:Ada Lovelace\r\n" + property + ":19960415T231000Z\r\nEND:VCARD\r\n");
        EmailDocument document = new EmailDocumentReader().ReadDocument(eml).Document;

        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(
            document, EmailFileFormat.OutlookMsg);

        Assert.False(report.CanWrite);
        Assert.Contains(report.Diagnostics,
            diagnostic => diagnostic.Code == "EMAIL_STORE_SEMANTIC_PROJECTION_INCOMPLETE");
    }

    [Theory]
    [InlineData("KIND:group")]
    [InlineData("KIND:org")]
    public void BlocksUnprojectedVcardIdentityMetadataBeforeStoreConversion(string property) {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/vcard; charset=utf-8\r\n\r\nBEGIN:VCARD\r\nVERSION:3.0\r\n" +
            "FN:Ada Lovelace\r\n" + property + "\r\nEND:VCARD\r\n");
        EmailDocument document = new EmailDocumentReader().ReadDocument(eml).Document;

        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(
            document, EmailFileFormat.OutlookMsg);

        Assert.False(report.CanWrite);
        Assert.Contains(report.Diagnostics,
            diagnostic => diagnostic.Code == "EMAIL_STORE_SEMANTIC_PROJECTION_INCOMPLETE");
    }

    [Theory]
    [InlineData("SOURCE:https://example.com/contact.vcf")]
    [InlineData("FBURL:https://example.com/freebusy")]
    [InlineData("CALURI:https://example.com/calendar")]
    [InlineData("CALADRURI:mailto:calendar@example.com")]
    [InlineData("SOUND:https://example.com/name.wav")]
    public void BlocksUnprojectedVcardSourceAndLinkFieldsBeforeStoreConversion(string property) {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/vcard; charset=utf-8\r\n\r\nBEGIN:VCARD\r\nVERSION:3.0\r\n" +
            "FN:Ada Lovelace\r\n" + property + "\r\nEND:VCARD\r\n");
        EmailDocument document = new EmailDocumentReader().ReadDocument(eml).Document;

        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(
            document, EmailFileFormat.OutlookMsg);

        Assert.False(report.CanWrite);
        Assert.Contains(report.Diagnostics,
            diagnostic => diagnostic.Code == "EMAIL_STORE_SEMANTIC_PROJECTION_INCOMPLETE");
    }

    [Theory]
    [InlineData("NICKNAME:Bob,Rob")]
    [InlineData("IMPP:xmpp:first@example.com\r\nIMPP:xmpp:second@example.com")]
    public void BlocksUnrepresentableMultiValueVcardPropertiesBeforeStoreConversion(string properties) {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/vcard; charset=utf-8\r\n\r\nBEGIN:VCARD\r\nVERSION:3.0\r\n" +
            "FN:Robert Example\r\n" + properties + "\r\nEND:VCARD\r\n");
        EmailDocument document = new EmailDocumentReader().ReadDocument(eml).Document;

        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(
            document, EmailFileFormat.OutlookMsg);

        Assert.False(report.CanWrite);
        Assert.Contains(report.Diagnostics,
            diagnostic => diagnostic.Code == "EMAIL_STORE_SEMANTIC_PROJECTION_INCOMPLETE");
    }

    [Fact]
    public void BlocksDistinctMimeBodyAndVcardNoteBeforeStoreConversion() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "MIME-Version: 1.0\r\nContent-Type: multipart/alternative; boundary=x\r\n\r\n" +
            "--x\r\nContent-Type: text/plain; charset=utf-8\r\n\r\nWrapper text\r\n" +
            "--x\r\nContent-Type: text/vcard; charset=utf-8\r\n\r\n" +
            "BEGIN:VCARD\r\nVERSION:3.0\r\nFN:Ada Lovelace\r\nNOTE:Contact notes\r\n" +
            "END:VCARD\r\n--x--\r\n");
        EmailDocument document = new EmailDocumentReader().ReadDocument(eml).Document;

        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(
            document, EmailFileFormat.OutlookMsg);

        Assert.False(report.CanWrite);
        Assert.Equal("Wrapper text", document.Body.Text!.Trim());
        Assert.Contains(report.Diagnostics,
            diagnostic => diagnostic.Code == "EMAIL_STORE_SEMANTIC_PROJECTION_INCOMPLETE");
    }

    [Fact]
    public void KeepsSemanticVcardAsTheMimeBodyWhenOtherAttachmentsExist() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Subject: Contact\r\nMIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=x\r\n\r\n" +
            "--x\r\nContent-Type: text/vcard; charset=utf-8\r\n\r\n" +
            "BEGIN:VCARD\r\nVERSION:3.0\r\nFN:Ada Lovelace\r\nNOTE:Contact notes\r\nEND:VCARD\r\n" +
            "--x\r\nContent-Type: text/plain; charset=utf-8; name=notes.txt\r\n" +
            "Content-Disposition: attachment; filename=notes.txt\r\n\r\nOrdinary attachment\r\n--x--\r\n");
        EmailDocument document = new EmailDocumentReader().ReadDocument(eml).Document;

        byte[] rewritten = new EmailDocumentWriter().ToBytes(document, EmailFileFormat.Eml);
        using var stream = new MemoryStream(rewritten);
        Multipart mixed = Assert.IsAssignableFrom<Multipart>(MimeMessage.Load(stream).Body);

        Assert.Equal(2, mixed.Count);
        MimePart contactBody = Assert.IsAssignableFrom<MimePart>(mixed[0]);
        Assert.True(VCardContentType(contactBody.ContentType.MimeType));
        Assert.False(contactBody.IsAttachment);
        MimePart attachment = Assert.IsAssignableFrom<MimePart>(mixed[1]);
        Assert.True(attachment.IsAttachment);
        Assert.Equal("notes.txt", attachment.FileName);
    }

    [Fact]
    public void DecodesEscapedVcardTextSequentially() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/vcard; charset=utf-8\r\n\r\nBEGIN:VCARD\r\nVERSION:3.0\r\n" +
            "FN:Ada Lovelace\r\nNOTE:Literal \\\\n value\r\nEND:VCARD\r\n");
        EmailDocument document = new EmailDocumentReader().ReadDocument(eml).Document;

        EmailDocument stored = new EmailDocumentReader().ReadDocument(
            new EmailDocumentWriter(new EmailSaveOptions {
                LossPolicy = OfficeLossPolicy.Report
            }).ToBytes(document, EmailFileFormat.OutlookMsg)).Document;
        EmailDocument roundTrip = new EmailDocumentReader().ReadDocument(
            new EmailDocumentWriter(new EmailSaveOptions {
                LossPolicy = OfficeLossPolicy.Report
            }).ToBytes(stored, EmailFileFormat.Eml)).Document;

        Assert.Equal("Literal \\n value", document.Body.Text);
        Assert.Equal("Literal \\n value", roundTrip.Body.Text);
    }

    [Fact]
    public void KeepsOrdinaryVcardAttachmentAlongsideGeneratedContact() {
        var source = EmailDocument.Create()
            .Format(EmailFileFormat.OutlookMsg)
            .OutlookItemKind(OutlookItemKind.Contact)
            .Subject("Generated contact")
            .Contact(new OutlookContact { DisplayName = "Generated contact" });
        byte[] ordinary = Encoding.ASCII.GetBytes(
            "BEGIN:VCARD\r\nVERSION:3.0\r\nFN:Ordinary file\r\nEND:VCARD\r\n");
        source.AddAttachment(new EmailAttachment {
            FileName = "ordinary.vcf",
            ContentType = "text/vcard",
            Content = ordinary,
            Length = ordinary.LongLength
        });

        byte[] output = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.Eml);
        using var stream = new MemoryStream(output);
        MimePart[] vcards = MimeMessage.Load(stream).BodyParts.OfType<MimePart>()
            .Where(part => VCardContentType(part.ContentType.MimeType)).ToArray();

        Assert.Equal(2, vcards.Length);
        Assert.Contains(vcards, part => part.IsAttachment && part.FileName == "ordinary.vcf");
        Assert.Contains(vcards, part => !part.IsAttachment && part.FileName == null);
    }

    [Fact]
    public void KeepsAttachedVcardOnAnOrdinaryMessage() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Subject: Attached contact\r\nMIME-Version: 1.0\r\n" +
            "Content-Type: multipart/mixed; boundary=x\r\n\r\n" +
            "--x\r\nContent-Type: text/plain; charset=utf-8\r\n\r\nPlease import this contact.\r\n" +
            "--x\r\nContent-Type: text/vcard; charset=utf-8\r\n" +
            "Content-Disposition: attachment; filename=ada.vcf\r\n\r\n" +
            "BEGIN:VCARD\r\nVERSION:3.0\r\nFN:Ada Lovelace\r\nEND:VCARD\r\n--x--\r\n");

        EmailDocument document = new EmailDocumentReader().ReadDocument(eml).Document;
        EmailDocument roundTrip = new EmailDocumentReader().ReadDocument(
            new EmailDocumentWriter().ToBytes(document, EmailFileFormat.Eml)).Document;

        Assert.Equal(OutlookItemKind.Message, document.OutlookItemKind);
        Assert.Null(document.Contact);
        EmailAttachment attachment = Assert.Single(document.Attachments);
        Assert.Equal("ada.vcf", attachment.FileName);
        Assert.Equal(OutlookItemKind.Message, roundTrip.OutlookItemKind);
        Assert.Null(roundTrip.Contact);
        Assert.Equal("ada.vcf", Assert.Single(roundTrip.Attachments).FileName);
    }

    [Fact]
    public void PreservesVcardCategoriesThroughMsgConversion() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/vcard; charset=utf-8\r\n\r\nBEGIN:VCARD\r\nVERSION:3.0\r\n" +
            "FN:Ada Lovelace\r\nCATEGORIES:Blue,Project\\, X\r\nEND:VCARD\r\n");
        EmailDocument document = new EmailDocumentReader().ReadDocument(eml).Document;

        byte[] msg = new EmailDocumentWriter(new EmailSaveOptions {
            LossPolicy = OfficeLossPolicy.Report
        }).ToBytes(document, EmailFileFormat.OutlookMsg);
        EmailDocument roundTrip = new EmailDocumentReader().ReadDocument(msg).Document;
        EmailDocument regeneratedVcard = new EmailDocumentReader().ReadDocument(
            new EmailDocumentWriter(new EmailSaveOptions {
                LossPolicy = OfficeLossPolicy.Report
            }).ToBytes(roundTrip, EmailFileFormat.Eml)).Document;

        Assert.Equal(new[] { "Blue", "Project, X" }, document.MessageMetadata.Categories);
        Assert.Equal(new[] { "Blue", "Project, X" }, roundTrip.MessageMetadata.Categories);
        Assert.Equal(new[] { "Blue", "Project, X" }, regeneratedVcard.MessageMetadata.Categories);
    }

    [Fact]
    public void PreservesConfidentialVcardClassThroughStoreConversion() {
        byte[] eml = Encoding.ASCII.GetBytes(
            "Content-Type: text/vcard; charset=utf-8\r\n\r\nBEGIN:VCARD\r\nVERSION:3.0\r\n" +
            "FN:Ada Lovelace\r\nCLASS:CONFIDENTIAL\r\nEND:VCARD\r\n");
        EmailDocument document = new EmailDocumentReader().ReadDocument(eml).Document;

        EmailDocument storeRoundTrip = new EmailDocumentReader().ReadDocument(
            new EmailDocumentWriter(new EmailSaveOptions {
                LossPolicy = OfficeLossPolicy.Report
            }).ToBytes(document, EmailFileFormat.OutlookMsg)).Document;
        byte[] regenerated = new EmailDocumentWriter(new EmailSaveOptions {
            LossPolicy = OfficeLossPolicy.Report
        }).ToBytes(storeRoundTrip, EmailFileFormat.Eml);
        using var stream = new MemoryStream(regenerated);
        MimePart vcard = Assert.IsAssignableFrom<MimePart>(MimeMessage.Load(stream).Body);
        using var content = new MemoryStream();
        vcard.Content!.DecodeTo(content);

        Assert.True(document.Contact!.IsPrivate);
        Assert.Equal(3, document.MessageMetadata.Sensitivity);
        Assert.True(storeRoundTrip.Contact!.IsPrivate);
        Assert.Equal(3, storeRoundTrip.MessageMetadata.Sensitivity);
        Assert.Contains("CLASS:CONFIDENTIAL", Encoding.UTF8.GetString(content.ToArray()),
            StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("PHOTO;ENCODING=b;TYPE=PNG:iVBORwECAw==")]
    [InlineData("PHOTO;PNG;ENCODING=BASE64:iVBORwECAw==")]
    [InlineData("PHOTO:data:image/png;base64\\,iVBORwECAw==")]
    public void AnEmbeddedVcardPhotoBecomesThePictureOfTheOutlookContact(string photo) {
        EmailDocument document = ReadCard(photo);

        EmailDocument msg = EmailDocument.Load(document.ToBytes(new EmailSaveOptions {
            Format = EmailFileFormat.OutlookMsg, LossPolicy = OfficeLossPolicy.Report
        }));

        Assert.True(msg.Contact!.HasPicture);
        EmailAttachment picture = Assert.Single(msg.Attachments);
        Assert.True(picture.IsContactPhoto);
        Assert.Equal("ContactPicture.png", picture.FileName);
        Assert.Equal(new byte[] { 0x89, 0x50, 0x4E, 0x47, 1, 2, 3 }, picture.Content);
    }

    [Theory]
    [InlineData("image/svg+xml", "PHOTO;ENCODING=b;TYPE=SVG+XML", "image/svg+xml", "ContactPicture.svg")]
    [InlineData("application/octet-stream", "PHOTO;ENCODING=b", "application/octet-stream", "ContactPicture")]
    public void APictureKeepsItsTypeInTheVcard(string contentType, string property, string readType, string readName) {
        EmailPortableContentExportResult<VCardDocument> card = EmailPortableContentExport.ToVCard(ContactWithPhoto(contentType));

        Assert.Contains("\r\n" + property + ":", Encoding.UTF8.GetString(card.ToBytes()));
        EmailAttachment read = Assert.Single(EmailPortableContentImport.FromVCards(card.Document).Value[0].Attachments, attachment => attachment.IsContactPhoto);
        Assert.Equal(new[] { readType, readName }, new[] { read.ContentType, read.FileName });
        Assert.Equal(new byte[] { 1, 2, 3 }, read.Content);
    }

    [Theory]
    [InlineData("cid:portrait", true)]
    [InlineData("https://example.com/portrait.png", true)]
    [InlineData("cid:other", false)]
    public void APictureShownByTheHtmlBodyStaysAPartOfTheMessage(string reference, bool shown) {
        EmailDocument source = ContactWithPhoto("image/png");
        source.Body.Html = "<img src=\"" + reference + "\">";
        source.Attachments[0].ContentId = "portrait";
        source.Attachments[0].ContentLocation = "https://example.com/portrait.png";

        EmailDocument written = EmailDocument.Load(source.ToBytes());

        Assert.Equal(shown, written.Attachments.Any(attachment => attachment.ContentId == "portrait" && attachment.Content!.Length == 3));
        Assert.Single(written.Attachments, attachment => attachment.IsContactPhoto);
    }

    [Fact]
    public void APictureHeldByTheCardIsNotCountedTwiceAgainstTheOutputLimit() {
        EmailDocument source = ContactWithPhoto("image/png");
        source.Attachments[0].Content = new byte[9000];
        EmailDocument read = EmailDocument.Load(source.ToBytes());
        byte[] written = read.ToBytes();

        Assert.Equal(written, read.ToBytes(new EmailSaveOptions { MaxOutputBytes = written.Length }));
    }

    [Fact]
    public void APictureForANewCardThatExceedsTheOutputLimitIsNotRead() {
        EmailDocument source = ContactWithPhoto("image/png");
        source.Body.Text = new string('x', 400000);
        source.Attachments[0].Content = null;
        source.Attachments[0].ContentSource = new UnreadableSource();
        source.Attachments[0].Length = 1 << 20;

        var exception = Assert.Throws<OfficeLimitExceededException>(() => source.ToBytes(new EmailSaveOptions { MaxOutputBytes = 1200000 }));

        Assert.Equal(nameof(EmailSaveOptions.MaxOutputBytes), exception.LimitName);
    }

    [Fact]
    public void AnalysisNamesOtherDataOfThePictureWithoutReadingThePicture() {
        EmailDocument source = ContactWithPhoto("image/png");
        source.Attachments[0].Content = null;
        source.Attachments[0].ContentSource = new UnreadableSource();
        source.Attachments[0].Length = 1 << 20;
        source.Attachments[0].AddMapiProperty(new MapiProperty(0x7FFF, MapiPropertyType.Boolean, true));
        source.Attachments[0].AddMapiProperty(new MapiProperty(0x7A03, MapiPropertyType.Unicode, "value"));
        source.AddMapiProperty(new MapiProperty(0x7A04, MapiPropertyType.Unicode, "value"));

        EmailConversionReport report = new EmailDocumentWriter(new EmailSaveOptions { MaxOutputBytes = 4096 })
            .AnalyzeConversion(source, EmailFileFormat.Eml);

        string message = Assert.Single(report.NativeDiagnostics, item => item.Code == EmailArtifactDiagnosticCodes.SourceMetadataNotRepresentedInEml).Message;
        Assert.Contains("7A03", message);
        Assert.Contains("7A04", message);
        Assert.DoesNotContain("ContactPhoto", message);
    }

    [Theory]
    [InlineData("PHOTO:https://pictures.example/ada.jpg")]
    [InlineData("PHOTO;VALUE=uri:https\\://pictures.example/ada.jpg")]
    public void APictureThatIsOnlyAWebAddressIsReportedAndDoesNotStopTheConversion(string photo) {
        EmailDocument document = ReadCard(photo);
        using var output = new MemoryStream();

        EmailSaveReport report = document.Save(output, new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg });

        EmailDiagnostic warning = Assert.Single(report.NativeDiagnostics);
        Assert.Equal("EMAIL_VCARD_PHOTO_ADDRESS_NOT_PROJECTED", warning.Code);
        Assert.Equal(OfficeDiagnosticSeverity.Warning, warning.Severity);
        Assert.True(report.HasLoss);
        Assert.Equal("Ada Lovelace", EmailDocument.Load(output.ToArray()).Contact!.DisplayName);
    }

    private static EmailDocument ContactWithPhoto(string contentType) {
        EmailDocument source = EmailDocument.Create().OutlookItemKind(OutlookItemKind.Contact).Contact(new OutlookContact { DisplayName = "Ada Lovelace" });
        source.AddAttachment(new EmailAttachment { FileName = "portrait", ContentType = contentType, Content = new byte[] { 1, 2, 3 }, IsContactPhoto = true });
        return source;
    }

    private sealed class UnreadableSource : IEmailContentSource {
        public long? Length => 1 << 20;
        public Stream OpenRead() => throw new InvalidOperationException("The analysis read the picture.");
        public Task<Stream> OpenReadAsync(CancellationToken cancellationToken = default) => throw new InvalidOperationException("The analysis read the picture.");
    }

    [Fact]
    public void AContactWithoutPictureBytesDoesNotClaimAPicture() {
        EmailDocument source = EmailDocument.Create().OutlookItemKind(OutlookItemKind.Contact)
            .Contact(new OutlookContact { DisplayName = "Ada Lovelace", HasPicture = true });
        Assert.False(EmailDocument.Load(source.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg })).Contact!.HasPicture);

        EmailPortableContentExportResult<VCardDocument> card = EmailPortableContentExport.ToVCard(source);

        Assert.NotEqual(true, EmailPortableContentImport.FromVCards(card.Document).Value[0].Contact!.HasPicture);
        Assert.Contains(card.Diagnostics, diagnostic => diagnostic.Location == "contact/photo");
    }

    [Theory]
    [InlineData("WORK")]
    [InlineData("HOME")]
    [InlineData("OTHER")]
    public void AMailingAddressThatRepeatsAnotherAddressIsWrittenOnce(string kind) {
        var contact = new OutlookContact { DisplayName = "Ada Lovelace" };
        OutlookPostalAddress repeated = kind == "WORK" ? contact.WorkAddress : kind == "HOME" ? contact.HomeAddress : contact.OtherAddress;
        contact.BusinessAddress.Street = repeated.Street = "1 Engine Way";
        contact.BusinessAddress.City = repeated.City = "London";
        contact.BusinessAddress.Formatted = "Ada\n1 Engine Way";
        repeated.Formatted = "1 Engine Way";
        EmailDocument msg = EmailDocument.Load(EmailDocument.Create().OutlookItemKind(OutlookItemKind.Contact).Contact(contact)
            .ToBytes(new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg }));

        VCardDocument card = EmailPortableContentExport.ToVCard(msg).Document;

        ContentLineProperty address = Assert.Single(card.Cards[0].GetProperties("ADR"));
        Assert.Equal(kind, address.GetParameter("TYPE")!.Values[0]);
        OutlookContact read = EmailPortableContentImport.FromVCards(card).Value[0].Contact!;
        Assert.Equal("1 Engine Way", read.BusinessAddress.Street);
        Assert.Equal("1 Engine Way", (kind == "WORK" ? read.WorkAddress : kind == "HOME" ? read.HomeAddress : read.OtherAddress).Street);
        Assert.Equal(kind == "HOME" ? "1 Engine Way" : null, read.HomeAddress.Street);
        Assert.Equal("Ada\n1 Engine Way", read.BusinessAddress.Formatted);
    }

    [Theory]
    [InlineData("ADR", null)]
    [InlineData("ADR", "WORK")]
    [InlineData("ADR", "HOME")]
    [InlineData("ADR", "OTHER")]
    [InlineData("ADR", "NONE")]
    [InlineData("LABEL", null)]
    [InlineData("LABEL", "WORK")]
    [InlineData("LABEL", "HOME")]
    [InlineData("LABEL", "OTHER")]
    [InlineData("LABEL", "NONE")]
    public void AnAddressThatTheContactDoesNotHoldIsReported(string name, string? mailing) {
        for (int counts = 0; counts < 64; counts++) {
            string[] kinds = Enumerable.Repeat("HOME", counts % 4).Concat(Enumerable.Repeat("WORK", counts / 4 % 4)).Concat(Enumerable.Repeat("DOM", counts / 16)).ToArray();
            string[] values = kinds.Select((kind, index) => kind + " " + index).ToArray();
            EmailDocument document = ReadCard(string.Join("\r\n", kinds.Select((kind, index) =>
                name + ";TYPE=" + kind + ":" + (name == "ADR" ? ";;" + values[index] + ";;;;" : values[index])))
                + (mailing == null ? null : "\r\nX-OFFICEIMO-MAILING-ADDRESS:" + mailing));

            OutlookContact contact = document.Contact!;
            var held = new[] { contact.HomeAddress, contact.BusinessAddress, contact.WorkAddress, contact.OtherAddress }
                .Select(address => name == "ADR" ? address.Street : address.Formatted).ToArray();
            Assert.True(values.All(value => held.Contains(value)) != document.MimeSemanticProjectionIsIncomplete, string.Join(", ", values));
        }
    }

    // Two work addresses and a home address, some of them in a group with their label, with the entries in every order.
    // Grouped labels have no type, so only the group says where they belong.
    [Fact]
    public void ALabelGoesToTheAddressOfItsGroupAndOnlyOtherLabelsGoByOrder() {
        string[] kinds = { "WORK", "WORK", "HOME" };
        for (int labels = 1; labels < 8; labels++) {
            string[] entries = kinds.Select((_, index) => "A" + index).Concat(kinds.Select((_, index) => "L" + index).Where((_, index) => (labels >> index & 1) == 1)).ToArray();
            foreach (string[] order in Permute(entries)) {
                for (int groups = 0; groups < 8; groups++) {
                    bool IsGrouped(string entry) => (groups >> entry[1] - '0' & 1) == 1;
                    // The model: a group decides, then the type, and between the work addresses that are left the order.
                    var expected = new string?[3];
                    foreach (string label in order.Where(entry => entry[0] == 'L' && (IsGrouped(entry) || entry == "L2"))) expected[label[1] - '0'] = label;
                    string[] free = order.Where(entry => entry is "A0" or "A1" && expected[entry[1] - '0'] == null).ToArray();
                    string[] waiting = order.Where(entry => entry is "L0" or "L1" && !IsGrouped(entry)).ToArray();
                    if (waiting.Length == 1) {
                        string address = order.TakeWhile(entry => entry != waiting[0]).LastOrDefault(free.Contains) ?? free[0];
                        expected[address[1] - '0'] = waiting[0];
                    } else for (int index = 0; index < waiting.Length; index++) expected[free[index][1] - '0'] = waiting[index];

                    string card = string.Join("\r\n", order.Select(entry => (IsGrouped(entry) ? "item" + entry[1] + "." : null) + (entry[0] == 'A'
                        ? "ADR;TYPE=" + kinds[entry[1] - '0'] + ":;;" + entry + ";;;;"
                        : "LABEL" + (IsGrouped(entry) ? null : ";TYPE=" + kinds[entry[1] - '0']) + ":" + entry)));
                    EmailDocument document = ReadCard(card);

                    OutlookContact contact = document.Contact!;
                    var held = new[] { contact.BusinessAddress, contact.WorkAddress, contact.HomeAddress }.OrderBy(address => address.Street, StringComparer.Ordinal).ToArray();
                    Assert.Equal(new[] { "A0", "A1", "A2" }, held.Select(address => address.Street));
                    Assert.True(expected.SequenceEqual(held.Select(address => address.Formatted)), card);
                    Assert.False(document.MimeSemanticProjectionIsIncomplete, card);
                }
            }
        }

        static IEnumerable<string[]> Permute(string[] entries) => entries.Length < 2 ? new[] { entries } : entries.SelectMany((entry, index) =>
            Permute(entries.Where((_, other) => other != index).ToArray()).Select(rest => new[] { entry }.Concat(rest).ToArray()));
    }

    [Theory]
    [InlineData("WORK.ADR;TYPE=WORK:;;A0;;;;\r\nWORK.LABEL;TYPE=WORK:L0\r\nWORK.ADR;TYPE=WORK:;;A1;;;;\r\nWORK.LABEL;TYPE=WORK:L1")]
    [InlineData("a.ADR;TYPE=WORK:;;A0;;;;\r\nB.LABEL;TYPE=WORK:L1\r\nb.ADR;TYPE=WORK:;;A1;;;;\r\nA.LABEL;TYPE=HOME:L0")]
    public void AGroupNamesTheAddressOnlyWhenItHoldsOne(string addresses) {
        OutlookContact contact = ReadCard(addresses).Contact!;

        Assert.Equal(new[] { "A0", "L0", "A1", "L1", null }, new[] { contact.BusinessAddress.Street, contact.BusinessAddress.Formatted,
            contact.WorkAddress.Street, contact.WorkAddress.Formatted, contact.HomeAddress.Formatted });
    }

    // Values are compared as they read, not as they are escaped, and a repeated value loses nothing.
    [Theory]
    [InlineData("ADR;TYPE=HOME;LABEL=\"Office: Main\":;;Main Street;;;;\r\nLABEL;TYPE=HOME:Office\\: Main", false)]
    [InlineData("ADR;TYPE=HOME;LABEL=\"Office: Main\":;;Main Street;;;;\r\nLABEL;TYPE=HOME:Office\\: Side", true)]
    [InlineData("ADR;TYPE=HOME:;;Gate\\: 1;;;;\r\nADR;TYPE=HOME:;;Gate: 1", false)]
    [InlineData("ADR;TYPE=HOME:;;Gate 1;;;;\r\nADR;TYPE=HOME:;;Gate\\;1;;;;", true)]
    [InlineData("TEL;TYPE=CELL:+48 1\r\nTEL;TYPE=CELL:tel:+48%201", false)]
    [InlineData("TEL;TYPE=CELL:+48 1\r\nTEL;TYPE=CELL:+48 2", true)]
    [InlineData("TEL;TYPE=HOME:1\r\nTEL;TYPE=HOME:2\r\nTEL;TYPE=HOME:1", false)]
    [InlineData("URL:https\\://example.com\r\nURL:https://example.com", false)]
    [InlineData("URL:https://example.com\r\nURL:https://example.org", true)]
    [InlineData("EMAIL:a@example.com\r\nEMAIL:b@example.com\r\nEMAIL:c@example.com\r\nEMAIL:a@example.com", false)]
    [InlineData("EMAIL:a@example.com\r\nEMAIL:b@example.com\r\nEMAIL:c@example.com\r\nEMAIL:a@example.com\r\nEMAIL:d@example.com", true)]
    [InlineData("NOTE:Call\\: first\r\nNOTE:Call: first", false)]
    [InlineData("NOTE:Call first\r\nNOTE:Call later", true)]
    [InlineData("NOTE:Call\r\nNOTE:Call;", true)]
    [InlineData("ORG:Engines;Sales\r\nORG:Engines;Sales;", false)]
    [InlineData("ORG:Engines;Sales\r\nORG:Engines\\;Sales", true)]
    [InlineData("ANNIVERSARY:20010506\r\nX-MS-ANNIVERSARY:2001-05-06", false)]
    [InlineData("ANNIVERSARY:20010506\r\nX-MS-ANNIVERSARY:2001-05-07", true)]
    [InlineData("ANNIVERSARY:20010506\r\nX-MS-ANNIVERSARY;X-PLACE=Turin:2001-05-06", true)]
    [InlineData("item1.X-ABDATE:2001-05-06\r\nitem1.X-ABLABEL:_$!<Anniversary>!$_\r\nANNIVERSARY:20010506", false)]
    public void ARepeatedValueIsLostOnlyWhenItSaysSomethingElse(string properties, bool lost) {
        EmailDocument document = ReadCard(properties);

        Assert.Equal(lost, document.MimeSemanticProjectionIsIncomplete);
        if (properties.StartsWith("TEL;TYPE=HOME", StringComparison.Ordinal)) {
            Assert.Equal(new[] { "1", "2" }, new[] { document.Contact!.Phones.Home, document.Contact.Phones.Home2 });
        }
    }

    [Fact]
    public void AWorkAddressWithoutAMailingAddressStaysTheWorkAddress() {
        var contact = new OutlookContact { DisplayName = "Ada Lovelace" };
        contact.WorkAddress.Street = "2 Engine Way";
        contact.WorkAddress.Formatted = "Ada\n2 Engine Way";
        EmailDocument source = EmailDocument.Create().OutlookItemKind(OutlookItemKind.Contact).Contact(contact);

        OutlookContact read = EmailDocument.Load(source.ToBytes()).Contact!;

        Assert.Equal(new[] { null, null, "2 Engine Way", "Ada\n2 Engine Way" }, new[] {
            read.BusinessAddress.Street, read.BusinessAddress.Formatted, read.WorkAddress.Street, read.WorkAddress.Formatted });
    }

    [Fact]
    public void ThePictureOfACardFollowsTheAttachmentContentOption() {
        byte[] eml = ContactWithPhoto("image/png").ToBytes();

        EmailDocument document = new EmailDocumentReader(new EmailLoadOptions { IncludeAttachmentContent = false }).ReadDocument(eml).Document;

        EmailAttachment picture = Assert.Single(document.Attachments, attachment => attachment.IsContactPhoto);
        Assert.Null(picture.Content);
        Assert.Equal((3L, "image/png", true), (picture.Length, picture.ContentType, document.Contact!.HasPicture));
        // The source card still holds the picture, so saving it again keeps the picture and adds no empty copy.
        EmailDocument again = EmailDocument.Load(document.ToBytes());
        Assert.Equal(new byte[] { 1, 2, 3 }, Assert.Single(again.Attachments, attachment => attachment.IsContactPhoto).Content);
        Assert.Equal(document.Attachments.Count, again.Attachments.Count);
    }

    [Fact]
    public void ALabelOfTheSecondWorkAddressStaysWithIt() {
        var contact = new OutlookContact { DisplayName = "Ada Lovelace" };
        contact.BusinessAddress.Street = "1 Engine Way";
        contact.WorkAddress.Street = "2 Engine Way";
        contact.WorkAddress.Formatted = "Ada\n2 Engine Way";

        OutlookContact read = EmailDocument.Load(EmailDocument.Create().OutlookItemKind(OutlookItemKind.Contact).Contact(contact).ToBytes()).Contact!;

        Assert.Equal(new[] { null, "Ada\n2 Engine Way" }, new[] { read.BusinessAddress.Formatted, read.WorkAddress.Formatted });
    }

    [Theory]
    [InlineData(700)]
    [InlineData(800)]
    [InlineData(5 * 1024)]
    public void ALargePictureSurvivesEveryContactFormat(int kilobytes) {
        EmailDocument source = ContactWithPhoto("image/png");
        byte[] picture = Enumerable.Range(0, kilobytes * 1024).Select(index => (byte)(index * 31 + index / 251)).ToArray();
        source.Attachments[0].Content = picture;

        byte[] card = EmailPortableContentExport.ToVCard(source).ToBytes();
        EmailDocument imported = EmailPortableContentImport.FromVCards(VCardDocument.Load(card)).Value[0];
        EmailDocument eml = EmailDocument.Load(source.ToBytes());
        EmailDocument again = EmailDocument.Load(eml.ToBytes());
        EmailDocument msg = EmailDocument.Load(eml.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg }));

        foreach (EmailDocument document in new[] { imported, eml, again, msg }) {
            Assert.Equal("Ada Lovelace", document.Contact!.DisplayName);
            Assert.True(picture.SequenceEqual(Assert.Single(document.Attachments, attachment => attachment.IsContactPhoto).Content!));
            Assert.DoesNotContain(document.Attachments, attachment => !attachment.IsContactPhoto && attachment.ContentType!.StartsWith("image/", StringComparison.Ordinal));
        }
    }

    [Theory]
    [InlineData("text/vcard", "VCARD", "VERSION:3.0\r\nFN:Ada Lovelace")]
    [InlineData("text/calendar", "VCALENDAR", "VERSION:2.0\r\nPRODID:test")]
    public void APartAboveAReaderLimitIsReportedWithTheLimit(string contentType, string root, string properties) {
        var part = new StringBuilder("Content-Type: " + contentType + "; charset=utf-8\r\n\r\nBEGIN:" + root + "\r\n" + properties + "\r\n");
        for (int depth = 0; depth < 32; depth++) part.Append("BEGIN:X-LEVEL\r\n");
        for (int depth = 0; depth < 32; depth++) part.Append("END:X-LEVEL\r\n");
        part.Append("END:" + root + "\r\n");

        EmailReadResult result = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(part.ToString()));

        Assert.Null(result.Document.Contact);
        Assert.Single(result.Document.Attachments);
        EmailDiagnostic limit = Assert.Single(result.Diagnostics, diagnostic => diagnostic.LimitName == nameof(ContentLineLoadOptions.MaxNestingDepth));
        Assert.Equal(32, limit.MaximumValue);
        Assert.Equal(OfficeConversionLossKind.Omission, limit.LossKind);
    }

    [Theory]
    [InlineData("BDAY:--0506")]
    [InlineData("BDAY:--05-06")]
    [InlineData("BDAY;X-APPLE-OMIT-YEAR=1604:1604-05-06")]
    public void ABirthdayWithoutAYearSurvivesAnOutlookFormat(string birthday) {
        EmailDocument document = ReadCard(birthday);
        Assert.Equal(new DateTimeOffset(1604, 5, 6, 0, 0, 0, TimeSpan.Zero), document.Contact!.Birthday);

        EmailDocument msg = EmailDocument.Load(document.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg }));
        ContentLineProperty written = EmailPortableContentExport.ToVCard(msg).Document.Cards[0].GetFirstProperty("BDAY")!;

        Assert.Equal("1604-05-06", written.Value);
        Assert.Equal("1604", written.GetParameter("X-APPLE-OMIT-YEAR")!.Values[0]);
    }

    [Theory]
    [InlineData("tel:+48-22-555-0101", "+48-22-555-0101")]
    [InlineData("tel:+48-22-555-0101;ext=12", "+48-22-555-0101 ext. 12")]
    [InlineData("tel:5550101;phone-context=+48", "tel:5550101;phone-context=+48")]
    [InlineData("tel:+48-22-555-0101;ext=12;isub=7", "tel:+48-22-555-0101;ext=12;isub=7")]
    public void ATelephoneUriBecomesAPlainNumberWhenTheNumberSaysItAll(string uri, string number) {
        Assert.Equal(number, ReadCard("TEL;VALUE=uri;TYPE=home:" + uri).Contact!.Phones.Home);
    }

    private static EmailDocument ReadCard(string property) => new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(
        "Content-Type: text/vcard; charset=utf-8\r\n\r\nBEGIN:VCARD\r\nVERSION:3.0\r\nFN:Ada Lovelace\r\n" + property + "\r\nEND:VCARD\r\n")).Document;

    private static bool VCardContentType(string? contentType) =>
        string.Equals(contentType, "text/vcard", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(contentType, "text/x-vcard", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(contentType, "application/vcard", StringComparison.OrdinalIgnoreCase);
}

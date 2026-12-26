namespace OfficeIMO.Email.Tests;

public sealed class EmailPortableContentImportTests {
    private static readonly EmailSaveOptions Msg = new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg };

    [Fact]
    public void EveryCardOfAVcardFileBecomesAContactThatKeepsItsSource() {
        VCardDocument cards = VCardDocument.Parse(
            "BEGIN:VCARD\r\nVERSION:3.0\r\nFN:Ada Lovelace\r\nEMAIL;TYPE=work:ada@example.com\r\nX-SOCIALPROFILE:https://social.example/ada\r\nEND:VCARD\r\n" +
            "BEGIN:VCARD\r\nVERSION:4.0\r\nFN:Zoë Nowak\r\nTEL;TYPE=HOME,VOICE:+48 1\r\nEND:VCARD\r\n");

        OfficeConversionResult<IReadOnlyList<EmailDocument>> result = EmailPortableContentImport.FromVCards(cards);

        Assert.Equal(new[] { "Ada Lovelace", "Zoë Nowak" }, result.Value.Select(contact => contact.Subject));
        Assert.Equal("ada@example.com", result.Value[0].Contact!.Email1.Address);
        Assert.Equal("+48 1", result.Value[1].Contact!.Phones.Home);
        OfficeDiagnostic lost = Assert.Single(result.Report.Diagnostics);
        Assert.Contains("X-SOCIALPROFILE", lost.Message);
        Assert.Equal("Zoë Nowak", EmailDocument.Load(result.Value[1].ToBytes(Msg)).Contact!.DisplayName);
        VCardDocument written = EmailPortableContentCollection.ToVCards(result.Value).Document;
        Assert.Equal("https://social.example/ada", written.Cards[0].GetFirstProperty("X-SOCIALPROFILE")!.Value);
    }

    [Fact]
    public void ImportsAndExportsReturnTheirModelAndDeliverTheReport() {
        VCardDocument cards = VCardDocument.Parse(
            "BEGIN:VCARD\r\nVERSION:3.0\r\nFN:Ada\r\nX-SOCIALPROFILE:https://social.example/ada\r\nEND:VCARD\r\n" +
            "BEGIN:VCARD\r\nVERSION:3.0\r\nFN:Ben\r\nEND:VCARD\r\n");
        var reports = new List<OfficeConversionReport>();

        IReadOnlyList<EmailDocument> contacts = cards.ToEmails(new EmailItemImportOptions { OnReport = reports.Add });
        VCardDocument written = contacts.ToVCard(new EmailPortableContentOptions { OnReport = reports.Add });

        Assert.Equal(new[] { "Ada", "Ben" }, contacts.Select(contact => contact.Subject));
        Assert.Equal(2, written.Cards.Count);
        Assert.Equal(2, reports.Count);
        Assert.True(reports[0].HasLoss);
        Assert.False(reports[1].HasLoss);
        Assert.Contains(reports[1].Diagnostics, diagnostic => diagnostic.Code == "EMAIL_PORTABLE_SOURCE_KEPT");
        Assert.Throws<OfficeConversionException>(() => cards.ToEmails(new EmailItemImportOptions { LossPolicy = OfficeLossPolicy.Fail }));
        var limit = Assert.Throws<OfficeLimitExceededException>(() => cards.ToEmails(new EmailItemImportOptions { MaxItems = 1 }));
        Assert.Equal(nameof(EmailItemImportOptions.MaxItems), limit.LimitName);
    }

    [Fact]
    public void An_Apple_card_becomes_an_Outlook_contact_and_reports_its_labels() {
        OfficeConversionResult<IReadOnlyList<EmailDocument>> result = Import("VERSION:3.0\r\nPRODID:-//Apple Inc.//macOS 15.0//EN\r\nN:Lovelace;Ada;;;\r\n" +
            "FN:Ada Lovelace\r\nORG:Engines;\r\nEMAIL;type=INTERNET;type=HOME;type=pref:ada@example.com\r\nitem1.EMAIL;type=INTERNET:boat@example.com\r\n" +
            "item1.X-ABLabel:Boat\r\nTEL;type=CELL;type=VOICE;type=pref:+48 1\r\nTEL;type=HOME;type=VOICE:+48 2\r\n" +
            "item2.ADR;type=WORK;type=pref:;;1 Main St;London;;N1;United Kingdom\r\nitem2.X-ABADR:gb\r\nBDAY;X-APPLE-OMIT-YEAR=1604:1604-05-06\r\n" +
            "item3.X-ABDATE;type=pref:2001-02-03\r\nitem3.X-ABLabel:_$!<Anniversary>!$_\r\nitem4.X-ABRELATEDNAMES;type=pref:William\r\n" +
            "item4.X-ABLabel:_$!<Spouse>!$_\r\nPHOTO;X-ABCROP-RECTANGLE=ABClipRect_1&0&0&4&4&aa==;ENCODING=b;TYPE=PNG:iVBORwECAw==\r\n" +
            "UID:1-2-3\r\nX-ABUID:1-2-3:ABPerson\r\nREV:2026-07-15T08:00:00Z\r\n");

        OutlookContact contact = SaveAsMsg(result);

        Assert.Equal(new[] { "boat@example.com", "ada@example.com" }, new[] { contact.Email1.Address, contact.Email2.Address });
        Assert.Equal(new[] { "+48 1", "+48 2" }, new[] { contact.Phones.Mobile, contact.Phones.Home });
        Assert.Equal(new[] { "1 Main St", "GB" }, new[] { contact.BusinessAddress.Street, contact.WorkAddress.CountryCode });
        Assert.Equal(new DateTime(2001, 2, 3), contact.WeddingAnniversary!.Value.Date);
        Assert.Equal(1604, contact.Birthday!.Value.Year);
        Assert.Equal("William", contact.SpouseName);
        Assert.True(contact.HasPicture);
        OfficeDiagnostic details = Assert.Single(result.Report.Diagnostics);
        Assert.Equal(OfficeDiagnosticSeverity.Information, details.Severity);
        Assert.Contains("X-ABLABEL", details.Message);
        Assert.Contains("UID", details.Message);
    }

    [Fact]
    public void A_Google_card_becomes_an_Outlook_contact() {
        OutlookContact contact = SaveAsMsg(Import("VERSION:3.0\r\nFN:Ada Lovelace\r\nN:Lovelace;Ada;;;\r\nNICKNAME:Countess\r\n" +
            "EMAIL;TYPE=INTERNET;TYPE=WORK:ada@example.com\r\nTEL;TYPE=CELL:+48 1\r\nitem1.TEL:+48 2\r\nitem1.X-ABLabel:Lab\r\n" +
            "ADR;TYPE=WORK:;;1 Main St;London;;N1;UK\r\nitem2.ORG:Engines\r\nitem2.TITLE:Analyst\r\nitem3.URL:https\\://example.com\r\n" +
            "item3.X-ABLabel:_$!<HomePage>!$_\r\nBDAY:--0506\r\nNOTE:First\\, second\r\nCATEGORIES:myContacts\r\nPHOTO:https\\://pictures.example/ada.jpg\r\n"));

        Assert.Equal("ada@example.com", contact.Email1.Address);
        Assert.Equal(new[] { "+48 1", "+48 2" }, new[] { contact.Phones.Mobile, contact.Phones.Primary });
        Assert.Equal(new[] { "Engines", "Analyst", "London" }, new[] { contact.CompanyName, contact.JobTitle, contact.BusinessAddress.City });
        Assert.Equal("https://example.com", contact.BusinessHomePage);
        Assert.Equal(new DateTime(1604, 5, 6), contact.Birthday!.Value.Date);
    }

    [Fact]
    public void An_Outlook_card_becomes_an_Outlook_contact_and_keeps_its_backslashes() {
        OfficeConversionResult<IReadOnlyList<EmailDocument>> result = Import("VERSION:2.1\r\nX-MS-SIGNATURE:YES\r\nN;LANGUAGE=en-us:Lovelace;Ada\r\n" +
            "ORG:Engines\\; Co;Research\r\nNOTE;QUOTED-PRINTABLE:C:\\new=\r\n\\notes=0D=0ASecond\r\nTEL;WORK;VOICE:+48 1\r\nTEL;PREF;FAX:+48 2\r\n" +
            "ADR;WORK;PREF:;;1 Main St;London;;N1;United Kingdom\r\nLABEL;WORK;PREF;ENCODING=QUOTED-PRINTABLE:1 Main St=0D=0ALondon\r\n" +
            "X-MS-OL-DEFAULT-POSTAL-ADDRESS:2\r\nEMAIL;PREF;INTERNET:ada@example.com\r\nX-MS-IMADDRESS:ada@chat.example\r\nX-MS-ANNIVERSARY:20010203\r\n" +
            "X-MS-OL-DESIGN;CHARSET=utf-8:<card/>\r\nREV:20260715T080000Z\r\n");

        OutlookContact contact = SaveAsMsg(result);

        Assert.Equal("Ada Lovelace", contact.DisplayName);
        Assert.Equal(new[] { "Engines; Co", "Research" }, new[] { contact.CompanyName, contact.Department });
        Assert.Equal(new[] { "+48 1", "+48 2" }, new[] { contact.Phones.Business, contact.Phones.PrimaryFax });
        Assert.Equal("1 Main St\r\nLondon", contact.BusinessAddress.Formatted!.Replace("\r\n", "\n").Replace("\n", "\r\n"));
        Assert.Equal(new[] { "ada@example.com", "ada@chat.example" }, new[] { contact.Email1.Address, contact.InstantMessagingAddress });
        Assert.Equal(new DateTime(2001, 2, 3), contact.WeddingAnniversary!.Value.Date);
        Assert.StartsWith("C:\\new\\notes", result.Value[0].Body.Text);
    }

    private static OfficeConversionResult<IReadOnlyList<EmailDocument>> Import(string properties) {
        using VCardDocument cards = VCardDocument.Load(Encoding.UTF8.GetBytes("BEGIN:VCARD\r\n" + properties + "END:VCARD\r\n"));
        return EmailPortableContentImport.FromVCards(cards);
    }

    /// <summary>Saves the imported contact after an edit, under the default loss policy.</summary>
    private static OutlookContact SaveAsMsg(OfficeConversionResult<IReadOnlyList<EmailDocument>> imported) {
        EmailDocument contact = Assert.Single(imported.Value);
        contact.Contact!.ManagerName = "Charles";
        OutlookContact saved = EmailDocument.Load(contact.ToBytes(Msg)).Contact!;
        Assert.Equal("Charles", saved.ManagerName);
        return saved;
    }
}

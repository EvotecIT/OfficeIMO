using System.Globalization;

namespace OfficeIMO.Email.Tests;

public sealed class EmailMailMergeTests {
    private static readonly EmailMailMergeOptions FixedDate = new EmailMailMergeOptions {
        Date = new DateTimeOffset(2026, 3, 1, 9, 0, 0, TimeSpan.Zero)
    };

    // ----- Every part of a message -----

    [Theory]
    [InlineData(EmailFileFormat.Eml, "template.eml")]
    [InlineData(EmailFileFormat.OutlookMsg, "template.msg")]
    [InlineData(EmailFileFormat.OutlookTemplate, "template.oft")]
    public void MergesEveryPartOfALoadedTemplateAndTheResultReloads(EmailFileFormat format, string fileName) {
        EmailDocument source = Compose("Invoice {{Number}}", "Dear {{Name}}", "<p>Dear {{Name}}</p><img src=\"cid:logo\">");
        source.From = new EmailAddress("{{RepEmail}}", "{{Rep}}");
        source.AddRecipient(new EmailRecipient(EmailRecipientKind.To, new EmailAddress("{{Email}}", "{{Name}}")));
        source.AddRecipient(new EmailRecipient(EmailRecipientKind.Cc, new EmailAddress("archive@example.test", "Archive")));
        source.AddHeader(new EmailHeader("X-Customer", "{{Number}}"));
        source.AddAttachment(new byte[] { 1, 2, 3 }, "logo.png", new EmailAttachmentOptions { ContentType = "image/png", IsInline = true, ContentId = "logo" });
        source.AddAttachment(new byte[] { 4, 5 }, "terms-{{Number}}.txt");
        EmailDocument template = new EmailDocumentReader().ReadDocument(new EmailDocumentWriter().ToBytes(source, format), fileName).Document;
        EmailMailMergeRecord record = Record(("Number", 42), ("Name", "Zoë Łęcka"), ("Email", "zoe@example.test"), ("Rep", "Ann"), ("RepEmail", "ann@example.test"))
            .AddAttachment(new byte[] { 9 }, "invoice.pdf");

        EmailDocument merged = Single(template, record).EnsureComplete().Document!;

        foreach (EmailFileFormat output in new[] { EmailFileFormat.Eml, EmailFileFormat.OutlookMsg }) {
            EmailDocument reread = new EmailDocumentReader().ReadDocument(new EmailDocumentWriter().ToBytes(merged, output)).Document;
            Assert.Equal("Invoice 42", reread.Subject);
            Assert.Equal("Dear Zoë Łęcka", reread.Body.Text!.Trim());
            Assert.Contains("<p>Dear Zoë Łęcka</p><img src=\"cid:logo\">", reread.Body.Html, StringComparison.Ordinal);
            Assert.Equal("ann@example.test", reread.From!.Address);
            Assert.Equal("Ann", reread.From.DisplayName);
            Assert.Equal(new[] { "To zoe@example.test Zoë Łęcka", "Cc archive@example.test Archive" },
                reread.Recipients.Select(item => item.Kind + " " + item.Address.Address + " " + item.Address.DisplayName));
            Assert.Equal("42", reread.Headers.Single(header => header.Name == "X-Customer").Value);
            Assert.Equal(new[] { "logo.png", "terms-42.txt", "invoice.pdf" }, reread.Attachments.Select(item => item.FileName));
            Assert.Equal(new[] { new byte[] { 1, 2, 3 }, new byte[] { 4, 5 }, new byte[] { 9 } }, reread.Attachments.Select(item => item.Content));
            Assert.Equal("logo", reread.Attachments[0].ContentId);
            Assert.True(reread.Attachments[0].IsInline);
            Assert.False(reread.Attachments[2].IsInline);
        }
    }

    [Fact]
    public void MergedMessagesDoNotCarryTheIdentityOrDeliveryRecordOfTheTemplate() {
        EmailDocument template = Load("Return-Path: <bounce@old.test>\r\nReceived: from old.test by mx.test; Mon, 2 Feb 2026 10:00:00 +0000\r\n" +
            "DKIM-Signature: v=1; a=rsa-sha256; d=old.test; b=abc\r\nMessage-ID: <template@old.test>\r\nDate: Mon, 2 Feb 2026 10:00:00 +0000\r\n" +
            "Thread-Topic: Hello {{Name}}\r\nThread-Index: AdpQ\r\nResent-To: x@old.test\r\nX-MS-Exchange-Organization-AuthAs: old.test\r\nX-Kept: yes\r\nSubject: Hello {{Name}}\r\nTo: {{Email}}\r\n\r\nText");

        EmailDocument merged = Single(template, Record(("Name", "Ann"), ("Email", "ann@example.test"))).EnsureComplete().Document!;
        string eml = Encoding.UTF8.GetString(merged.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.Eml }));

        Assert.DoesNotContain("old.test", eml, StringComparison.Ordinal);
        Assert.DoesNotContain("Thread-Index", eml, StringComparison.Ordinal);
        Assert.DoesNotContain("{{", eml, StringComparison.Ordinal);
        Assert.Contains("X-Kept: yes", eml, StringComparison.Ordinal);
        Assert.Contains("Sun, 01 Mar 2026 09:00:00", eml, StringComparison.Ordinal);
        Assert.Equal("template@old.test", template.MessageId);
        Assert.Equal("Hello {{Name}}", template.Subject);
    }

    [Theory]
    [InlineData(EmailFileFormat.Eml)]
    [InlineData(EmailFileFormat.OutlookMsg)]
    public void MessageWithoutFieldsKeepsItsCompleteModel(EmailFileFormat format) {
        EmailDocument source = Compose("Plain", "Text", "<p>Html</p>");
        source.From = new EmailAddress("a@example.test", "A");
        source.AddRecipient(new EmailRecipient(EmailRecipientKind.To, new EmailAddress("b@example.test", "B")));
        source.MessageMetadata.Importance = EmailMessageImportance.High;
        source.MessageMetadata.ReadReceiptRequested = true;
        source.MessageMetadata.Categories.Add("Blue");
        source.MessageMetadata.Voting.Options.Add(new OutlookVoteOption("Approve"));
        source.MessageMetadata.Voting.Options.Add(new OutlookVoteOption("Reject"));
        source.AddHeader(new EmailHeader("X-One", "1"));
        source.AddAttachment(new byte[] { 1 }, "a.bin");
        source.AddAttachment(new EmailAttachment { FileName = "inner.eml", EmbeddedDocument = Compose("Inner", "Inner text", null) });
        EmailDocument loaded = new EmailDocumentReader().ReadDocument(new EmailDocumentWriter().ToBytes(source, format)).Document;
        loaded.RawSource = null;
        // The bag repeats MAPI values by reference, which the fingerprint tells apart from equal copies.
        loaded.Properties.Clear();

        Assert.Equal(EmailDocumentStateFingerprint.TryCompute(loaded), EmailDocumentStateFingerprint.TryCompute(loaded.CreateMessageCopy()));
    }

    // ----- Encoding -----

    [Fact]
    public void HtmlValuesAreEncodedUnlessTheyAreMarkedAsTrustedHtml() {
        EmailDocument template = Compose("{{Note}}", "{{Note}}|{{Table}}", "<p title=\"{{Note}}\">{{Note}}</p>{{Table}}<title>{{Note}}</title>");
        EmailMailMergeRecord record = Record(("Note", "<script>alert(\"1\")</script> & 'x'\r\nnext"), ("Table", new EmailMailMergeHtml("<b>5</b>", "5")));

        EmailDocument merged = Single(template, record).EnsureComplete().Document!;

        const string encoded = "&lt;script&gt;alert(&quot;1&quot;)&lt;/script&gt; &amp; &#39;x&#39;";
        Assert.Equal("<p title=\"" + encoded + "\r\nnext\">" + encoded + "<br>next</p><b>5</b><title>" + encoded + "\r\nnext</title>", merged.Body.Html);
        Assert.Equal("<script>alert(\"1\")</script> & 'x'\r\nnext|5", merged.Body.Text);
        Assert.Equal("<script>alert(\"1\")</script> & 'x' next", merged.Subject);
    }

    [Fact]
    public void ValueWithFieldSyntaxIsNotMergedAgain() {
        EmailDocument template = Compose("{{Name}}", "{{Name}}", "<p>{{Name}}</p>");

        EmailDocument merged = Single(template, Record(("Name", "{{Secret}}{{#each X}}"), ("Secret", "hidden"))).Document!;

        Assert.Equal(new[] { "{{Secret}}{{#each X}}", "{{Secret}}{{#each X}}", "<p>{{Secret}}{{#each X}}</p>" }, new[] { merged.Subject, merged.Body.Text, merged.Body.Html });
    }

    [Fact]
    public void LinkValuesAreEncodedAsPartsOfTheAddress() {
        EmailDocument template = Compose(null, null,
            "<a href=\"https://shop.test/o?id={{Id}}&amp;n=%7B%7BName%7D%7D\">x</a><a href='{{Link}}'>y</a><a href=mailto:{{Id}}>z</a>");

        EmailDocument merged = Single(template, Record(("Id", "a&b=c#d"), ("Name", "Ann \"Lee\" é"), ("Link", "https://a.test/?x=1&y=2"))).EnsureComplete().Document!;

        Assert.Equal("<a href=\"https://shop.test/o?id=a%26b%3Dc%23d&amp;n=Ann%20%22Lee%22%20%C3%A9\">x</a>" +
            "<a href=\"https://a.test/?x=1&amp;y=2\">y</a><a href=\"mailto:a%26b%3Dc%23d\">z</a>", merged.Body.Html);
    }

    [Fact]
    public void ImageListTakesOneAddressPerEntry() {
        EmailDocument template = Compose(null, null, "<img srcset=\"{{Small}} 1x, {{Large}} 2x, https://a.test/{{Name}}.png 3x\">");

        EmailDocument merged = Single(template, Record(("Small", "https://a.test/s.png"), ("Large", "https://a.test/l.png?x=1,2"), ("Name", "a b"))).EnsureComplete().Document!;

        Assert.Equal("<img srcset=\"https://a.test/s.png 1x, https://a.test/l.png?x=1,2 2x, https://a.test/a%20b.png 3x\">", merged.Body.Html);
    }

    [Theory]
    [InlineData("<a href=\"{{X}}\">x</a>", "javascript:alert(1)")]
    [InlineData("<a href=\" {{X}}\">x</a>", " JavaScript:alert(1)")]
    [InlineData("<a href=\"{{X}}\">x</a>", "java\nscript:alert(1)")]
    [InlineData("<a href=\"{{X}}://{{Rest}}/\">x</a>", "javascript")]
    [InlineData("<a href=\"{{X}}&#9;:{{Rest}}\">x</a>", "javascript")]
    [InlineData("<img srcset=\"a.png 1x, {{X}}:{{Rest}} 2x\">", "javascript")]
    [InlineData("<img src=\"{{X}}\">", "data:text/html,<script>1</script>")]
    [InlineData("<img src=\"{{X}}\">", "data:image/svg+xml,<svg onload='1'/>")]
    [InlineData("<p style=\"color:{{X}}\">x</p>", "red;background:url(https://evil.test)")]
    [InlineData("<style>p { color: {{X}} }</style>", "red}</style><script>1</script>")]
    public void ValueThatCouldRunCodeOrLoadOtherContentFailsTheRecord(string html, string value) {
        EmailMailMergeResult result = Single(Compose(null, null, html), Record(("X", value), ("Rest", "x\nalert(1)")));

        Assert.False(result.Succeeded);
        Assert.IsType<InvalidDataException>(result.Error);
    }

    [Theory]
    [InlineData("<script>var a = '{{X}}';</script>")]
    [InlineData("<p onclick=\"show('{{X}}')\">x</p>")]
    [InlineData("<a href=\"javascript:show('{{X}}')\">x</a>")]
    [InlineData("<a href=\"java&#9;script:show('{{X}}')\">x</a>")]
    [InlineData("<iframe srcdoc=\"{{X}}\"></iframe>")]
    [InlineData("<object data=\"{{X}}\"></object>")]
    [InlineData("<svg><a><set attributeName=\"href\" to=\"{{X}}\"/></a></svg>")]
    [InlineData("<meta http-equiv=\"refresh\" content=\"0;url={{X}}\">")]
    [InlineData("<p {{X}}>x</p>")]
    public void FieldWhereAValueCouldRunCodeIsRefusedBeforeAnyRecordIsRead(string html) {
        EmailDocument template = Compose(null, null, html);

        Assert.Equal(EmailDiagnosticCodes.MergeUnsupportedLocation, Assert.Single(EmailMailMerge.InspectTemplate(template).Issues).Code);
        Assert.Throws<InvalidOperationException>(() => { EmailMailMerge.Execute(template, NeverRead()); });
    }

    [Fact]
    public void ValueAfterALooseBracketCannotStartATag() {
        EmailMailMergeResult result = Single(Compose(null, null, "<p>1 <{{X}} {{Y|a < b}}</p>"), Record(("X", "img src=x onerror=alert(1) ")));

        Assert.Equal("<p>1 &lt;img src=x onerror=alert(1)  a &lt; b</p>", result.EnsureComplete().Document!.Body.Html);
    }

    // ----- Headers and addresses -----

    [Theory]
    [InlineData(EmailFileFormat.Eml)]
    [InlineData(EmailFileFormat.OutlookMsg)]
    public void ReceiptAddressesAreMergedAndAnEmptyOneRequestsNoReceipt(EmailFileFormat format) {
        EmailDocument template = Load("From: me@example.test\r\nTo: ann@example.test\r\nSubject: Hi\r\n" +
            "Disposition-Notification-To: \"{{Rep}}\" <{{RepMail}}>\r\nReturn-Receipt-To: {{Bounce|}}\r\n\r\nText");

        EmailDocument merged = Single(template, Record(("Rep", "Lee, \"Kim\" <evil@evil.test>"), ("RepMail", "kim@example.test"), ("Bounce", ""))).EnsureComplete().Document!;
        EmailDocument reread = new EmailDocumentReader().ReadDocument(new EmailDocumentWriter().ToBytes(merged, format)).Document;

        Assert.Single(reread.Headers, header => header.Name == "Disposition-Notification-To");
        Assert.Equal("\"Lee, \\\"Kim\\\" <evil@evil.test>\" <kim@example.test>", reread.MessageMetadata.ReadReceiptDestination);
        Assert.False(reread.MessageMetadata.DeliveryReceiptRequested);
        Assert.IsType<InvalidDataException>(Single(template, Record(("Rep", "Kim"), ("RepMail", "a@example.test, b@evil.test"))).Error);
    }

    [Fact]
    public void HeaderLinkThatCouldRunCodeFailsTheRecord() {
        EmailDocument template = Compose("Hi", "Text", null);
        template.AddHeader(new EmailHeader("List-Unsubscribe", "<{{Scheme}}:alert(1)>"));

        Assert.IsType<InvalidDataException>(Single(template, Record(("Scheme", "javascript"))).Error);
        Assert.True(Single(template, Record(("Scheme", "mailto"))).Succeeded);
    }

    [Fact]
    public void ChangesStagedOnTheTemplateDoNotReplaceMergedValuesInMsg() {
        EmailDocument template = Compose("{{Name}}", "Text", null);
        template.AddRecipient(new EmailRecipient(EmailRecipientKind.To, new EmailAddress("{{Email}}")));
        template.MapiWritePatch.Set(MapiKnownProperties.PidTag.InternetMessageId, "<template@example.test>")
            .Set(MapiKnownProperties.PidTag.Subject, "Template").Set(MapiKnownProperties.PidTag.DisplayTo, "Template")
            .Set(MapiKnownProperties.PidTag.Sensitivity, 2);

        EmailDocument merged = Single(template, Record(("Name", "Ann"), ("Email", "ann@example.test"))).EnsureComplete().Document!;
        EmailDocument reread = new EmailDocumentReader().ReadDocument(new EmailDocumentWriter().ToBytes(merged, EmailFileFormat.OutlookMsg)).Document;

        Assert.Equal(("Ann", null), (reread.Subject, reread.MessageId));
        Assert.Equal("ann@example.test", reread.Mapi.GetValueOrDefault(MapiKnownProperties.PidTag.DisplayTo));
        Assert.Equal(2, reread.MessageMetadata.Sensitivity);
        Assert.Equal(4, template.MapiWritePatch.Changes.Count);
    }

    [Fact]
    public void ValuesCannotAddHeadersOrRecipients() {
        const string attack = "x\r\nBcc: evil@evil.test\r\n\r\nBody\u2028end";
        EmailDocument template = Compose("Hi {{Name}}", "Text", null);
        template.From = new EmailAddress("me@example.test", "{{Name}}");
        template.AddRecipient(new EmailRecipient(EmailRecipientKind.To, new EmailAddress("ann@example.test", "{{Name}}")));
        template.AddHeader(new EmailHeader("X-Note", "{{Name}}"));
        template.AddAttachment(new byte[] { 1 }, "{{Name}}.txt");

        EmailMailMergeResult result = Single(template, Record(("Name", attack))).EnsureComplete();
        string eml = Encoding.UTF8.GetString(result.Document!.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.Eml, IncludeBccHeader = true }));
        EmailDocument reread = EmailDocument.Load(Encoding.UTF8.GetBytes(eml));

        Assert.DoesNotContain(eml.Replace("\r\n", "\n").Split('\n'), line => line.StartsWith("Bcc", StringComparison.OrdinalIgnoreCase));
        Assert.Equal("ann@example.test", Assert.Single(reread.Recipients).Address.Address);
        Assert.Equal("Text", reread.Body.Text!.Trim());
        Assert.Equal("Hi x Bcc: evil@evil.test Body end", reread.Subject);
        Assert.Equal("x Bcc: evil@evil.test Body end", reread.Headers.Single(header => header.Name == "X-Note").Value);
        Assert.Contains(result.Diagnostics, item => item.Code == "EMAIL_MAIL_MERGE_LINE_BREAK_REMOVED");
        Assert.Contains(result.Diagnostics, item => item.Code == "EMAIL_MAIL_MERGE_FILE_NAME_CHANGED");
    }

    [Theory]
    [InlineData("a@example.test, evil@evil.test")]
    [InlineData("a@example.test; evil@evil.test")]
    [InlineData("a@example.test\r\nBcc: evil@evil.test")]
    [InlineData("a@example.test> <evil@evil.test")]
    [InlineData("Ann <a@example.test>")]
    [InlineData("not an address")]
    [InlineData("")]
    public void RecipientValueMustBeExactlyOneAddress(string value) {
        EmailDocument template = Compose("Hi", "Text", null);
        template.AddRecipient(new EmailRecipient(EmailRecipientKind.To, new EmailAddress("{{Email}}")));

        EmailMailMergeResult result = Single(template, Record(("Email", value)));

        Assert.Null(result.Document);
        Assert.IsType<InvalidDataException>(result.Error);
    }

    [Theory]
    [InlineData(EmailFileFormat.Eml)]
    [InlineData(EmailFileFormat.OutlookMsg)]
    public void NameWithAddressSyntaxDoesNotAddAReplyAddress(EmailFileFormat format) {
        const string name = "evil@evil.test; \"Ann\" <x@evil.test>, Lee";
        EmailDocument template = Compose("Hi", "Text", null);
        template.AddRecipient(new EmailRecipient(EmailRecipientKind.ReplyTo, new EmailAddress("replies@example.test", "{{Name}}")));

        EmailDocument merged = Single(template, Record(("Name", name))).EnsureComplete().Document!;
        EmailDocument reread = new EmailDocumentReader().ReadDocument(new EmailDocumentWriter().ToBytes(merged, format)).Document;

        Assert.Equal(name + " <replies@example.test>", Describe(Assert.Single(reread.Recipients).Address));
    }

    [Fact]
    public void BinaryOutlookAddressesOfTheTemplateAreLeftOut() {
        EmailDocument source = Compose("Hi", "Text", null);
        source.From = new EmailAddress("{{Rep}}");
        source.AddRecipient(new EmailRecipient(EmailRecipientKind.ReplyTo, new EmailAddress("{{Rep}}")));
        foreach (ushort id in new ushort[] { 0x004F, 0x0041, 0x003B, 0x0C1D })
            source.AddMapiProperty(new MapiProperty(id, MapiPropertyType.Binary, Encoding.Unicode.GetBytes("{{Rep}}")));
        EmailDocument template = new EmailDocumentReader().ReadDocument(new EmailDocumentWriter().ToBytes(source, EmailFileFormat.OutlookMsg)).Document;
        Assert.Contains(template.MapiProperties, property => property.PropertyId == 0x004F);

        byte[] merged = new EmailDocumentWriter().ToBytes(Single(template, Record(("Rep", "ann@example.test"))).Document!, EmailFileFormat.OutlookMsg);

        Assert.DoesNotContain("{{Rep}}", Encoding.Unicode.GetString(merged), StringComparison.Ordinal);
        Assert.DoesNotContain(new EmailDocumentReader().ReadDocument(merged).Document.MapiProperties, property => property.PropertyId == 0x004F);
    }

    [Fact]
    public void EncodedWordInAValueIsNotDecodedByTheReader() {
        EmailDocument template = Compose("Hi {{Name}}", "Text", null);
        template.AddHeader(new EmailHeader("X-Note", "{{Name}}"));
        template.AddRecipient(new EmailRecipient(EmailRecipientKind.To, new EmailAddress("{{To}}")));

        EmailMailMergeResult result = Single(template, Record(("Name", "=?utf-8?B?RXZpbA==?="), ("To", new EmailAddress("a@example.test", "=?utf-8?B?RXZpbA==?="))));
        EmailDocument reread = EmailDocument.Load(result.Document!.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.Eml }));

        Assert.DoesNotContain("Evil", reread.Subject, StringComparison.Ordinal);
        Assert.DoesNotContain("Evil", reread.Recipients[0].Address.DisplayName, StringComparison.Ordinal);
        Assert.DoesNotContain("Evil", reread.Headers.Single(header => header.Name == "X-Note").Value, StringComparison.Ordinal);
        Assert.Contains(result.Diagnostics, item => item.Code == "EMAIL_MAIL_MERGE_ENCODED_WORD");
    }

    [Fact]
    public void AddressHeadersWithFieldsKeepEveryRecipient() {
        EmailDocument template = Load("From: {{Rep|Sales}} <sales@example.test>\r\nTo: {{ Email }}, \"Lee, Bob\" <bob@example.test>, {{Name}} <{{Second Email}}>\r\n" +
            "Cc: {{Copy|}}; =?utf-8?Q?Zo=C3=AB?= <zoe@example.test>\r\nReply-To: {{Rep}} <replies+{{Id}}@example.test>\r\nSubject: x\r\n\r\nText");

        EmailMailMergeResult result = Single(template, Record(("Email", "one@example.test"), ("Name", "Two, Second"), ("Second Email", "two@example.test"), ("Rep", "Ann"), ("Id", 7)))
            .EnsureComplete();
        EmailDocument reread = EmailDocument.Load(result.Document!.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.Eml }));

        Assert.Equal("Ann <sales@example.test>", Describe(reread.From!));
        Assert.Equal(new[] {
            "To  <one@example.test>", "To Lee, Bob <bob@example.test>", "To Two, Second <two@example.test>",
            "Cc Zoë <zoe@example.test>", "ReplyTo Ann <replies+7@example.test>"
        }, reread.Recipients.Select(item => item.Kind + " " + Describe(item.Address)));
    }

    [Fact]
    public void RecipientsChangedAfterLoadingReplaceTheOriginalHeader() {
        EmailDocument template = Load("To: {{Old}}, Bob <bob@example.test>\r\nSubject: x\r\n\r\nText");
        foreach (EmailRecipient recipient in template.Recipients.ToArray()) template.RemoveRecipient(recipient);
        template.AddRecipient(new EmailRecipient(EmailRecipientKind.To, new EmailAddress("{{New}}")));

        EmailDocument merged = Single(template, Record(("Old", "old@example.test"), ("New", "new@example.test"))).Document!;

        Assert.Equal("new@example.test", Assert.Single(merged.Recipients).Address.Address);
    }

    [Fact]
    public void ListOfAddressesGivesOneRecipientEach() {
        EmailDocument template = Compose("Hi", "Text", null);
        template.AddRecipient(new EmailRecipient(EmailRecipientKind.To, new EmailAddress("{{Team}}")));
        template.AddRecipient(new EmailRecipient(EmailRecipientKind.Cc, new EmailAddress("{{Lead}}")));
        template.AddRecipient(new EmailRecipient(EmailRecipientKind.Bcc, new EmailAddress("{{Team}}", "{{Office}} team")));

        EmailDocument merged = Single(template, Record(("Office", "Oslo"), ("Team", new object[] { "a@example.test", new EmailAddress("b@example.test", "Bee") }),
            ("Lead", new EmailAddress("c@example.test", "Cee")))).EnsureComplete().Document!;

        Assert.Equal(new[] { "To  <a@example.test>", "To Bee <b@example.test>", "Cc Cee <c@example.test>",
            "Bcc Oslo team <a@example.test>", "Bcc Oslo team <b@example.test>" },
            merged.Recipients.Select(item => item.Kind + " " + Describe(item.Address)));
    }

    [Fact]
    public void HeaderLinkValuesAreEncodedAndAnEmptyHeaderIsLeftOut() {
        EmailDocument template = Compose("Hi", "Text", null);
        template.AddHeader(new EmailHeader("List-Unsubscribe", "<https://example.test/u?e={{Email}}>"));
        template.AddHeader(new EmailHeader("X-Campaign", "{{Campaign|}}"));

        EmailDocument merged = Single(template, Record(("Email", "a+b@example.test>, <https://evil.test"))).EnsureComplete().Document!;

        const string expected = "<https://example.test/u?e=a%2Bb%40example.test%3E%2C%20%3Chttps%3A%2F%2Fevil.test>";
        Assert.Equal(expected, Assert.Single(merged.Headers).Value);
        // Mail clients do not decode an encoded word here, so a long link must be written as it is.
        Assert.Contains("List-Unsubscribe: " + expected, Encoding.UTF8.GetString(merged.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.Eml })), StringComparison.Ordinal);
    }

    // ----- Fields, formats and fallbacks -----

    [Theory]
    [InlineData("{{Amount:N2}}", "pl-PL", "1\u00A0234,50")]
    [InlineData("{{Amount:N2}}", "en-US", "1,234.50")]
    [InlineData("{{Amount}}", "", "1234.5")]
    [InlineData("{{Due:d MMMM yyyy}}", "de-DE", "5 März 2026")]
    [InlineData("{{Due:d 'of|at' MMMM|none}}", "", "5 of|at March")]
    [InlineData("{{AmountText:0.00}}", "de-DE", "1234,50")]
    [InlineData("{{WholeText:D6}}", "", "000042")]
    [InlineData("{{DueText:yyyy/MM}}", "", "2026/03")]
    [InlineData("{{Empty|friend}}", "", "friend")]
    [InlineData("{{Nobody|friend}}", "", "friend")]
    [InlineData("{{amount:0|friend}}", "", "1235")]
    [InlineData("{{Customer.City}}", "", "Oslo")]
    public void FieldIsFormattedWithTheChosenCultureOrFallsBack(string field, string culture, string expected) {
        var options = new EmailMailMergeOptions { Culture = CultureInfo.GetCultureInfo(culture) };
        EmailMailMergeRecord record = Record(("Amount", 1234.5m), ("Due", new DateTime(2026, 3, 5)), ("AmountText", "1234.5"), ("WholeText", "42"), ("DueText", "2026-03-05"),
            ("Empty", " "), ("Customer", new Dictionary<string, object?> { ["City"] = "Oslo" }));

        string? text = Single(Compose(null, field, null), record, options).EnsureComplete().Document!.Body.Text;

        Assert.Equal(expected, text!.Replace('\u202F', '\u00A0'));
    }

    [Theory]
    [InlineData("1,5")]
    [InlineData("soon")]
    public void TextThatIsNotAnUnambiguousNumberIsReportedInsteadOfGuessed(string value) {
        EmailMailMergeResult result = Single(Compose(null, "{{Amount:0.00}}", null), Record(("Amount", value)));

        Assert.Equal("{{Amount:0.00}}", result.Document!.Body.Text);
        Assert.Equal(EmailMailMergeFieldStatus.UnsupportedFormatting, Assert.Single(result.Fields).Status);
        Assert.Throws<InvalidOperationException>(result.EnsureComplete);
    }

    [Theory]
    [InlineData("<p>Dear <b>{{</b><i>Na</i>me}}!</p>", "<p>Dear <b>Ann</b><i></i>!</p>")]
    [InlineData("<p>&#123;&#123;Name&#125;&#125;</p>", "<p>Ann</p>")]
    [InlineData("<p>{{&nbsp;First\r\n  Name }}</p>", "<p>Bea</p>")]
    [InlineData("<!--[if !mso]><!---><p>{{Name}}</p><!--<![endif]-->", "<!--[if !mso]><!---><p>Ann</p><!--<![endif]-->")]
    [InlineData("<!--[if mso]><p>{{Name}}</p><![endif]--><!-- {{Name}} -->", "<!--[if mso]><p>Ann</p><![endif]--><!-- {{Name}} -->")]
    public void FieldSplitOrEscapedByAnHtmlEditorIsMerged(string html, string expected) {
        EmailDocument merged = Single(Compose(null, null, html), Record(("Name", "Ann"), ("First Name", "Bea"))).EnsureComplete().Document!;

        Assert.Equal(expected, merged.Body.Html);
    }

    [Fact]
    public void BracesThatCannotBeAFieldAreKeptAndReported() {
        EmailDocument template = Compose(null, null, "<p>{{Na</p><p>me}}</p><p>{{Name}}</p>");

        EmailDiagnostic issue = Assert.Single(EmailMailMerge.InspectTemplate(template).Issues);
        EmailMailMergeResult result = Single(template, Record(("Name", "Ann")));

        Assert.Equal(EmailDiagnosticCodes.MergeMalformedField, issue.Code);
        Assert.Equal(OfficeDiagnosticSeverity.Warning, issue.Severity);
        Assert.Equal("<p>{{Na</p><p>me}}</p><p>Ann</p>", result.Document!.Body.Html);
        Assert.False(result.IsComplete);
        Assert.Equal(new[] { EmailMailMergeFieldStatus.MalformedField, EmailMailMergeFieldStatus.Merged }, result.Fields.Select(field => field.Status));
    }

    [Fact]
    public void MissingAndUnusedValuesAreReported() {
        EmailDocument template = Compose("{{Name}} {{Missing}}", null, "<p>{{Missing}}{{#Gone}}x{{/Gone}}{{Customer.City}}</p>");
        EmailMailMergeRecord record = Record(("Name", "Ann"), ("Extra", 1), ("Customer", new Dictionary<string, object?> { ["City"] = "Oslo" }));

        EmailMailMergeResult kept = Single(template, record);
        EmailMailMergeResult removed = Single(template, record, new EmailMailMergeOptions { RemoveMissingFields = true });

        Assert.Equal("Ann {{Missing}}", kept.Document!.Subject);
        Assert.Equal("<p>{{Missing}}Oslo</p>", kept.Document.Body.Html);
        Assert.Equal(new[] { "Gone", "Missing" }, kept.MissingValueNames);
        Assert.Equal(new[] { "Extra" }, kept.UnusedValueNames);
        Assert.False(kept.IsComplete);
        Assert.Equal("Ann", removed.Document!.Subject);
        Assert.Equal("<p>Oslo</p>", removed.Document.Body.Html);
        Assert.False(removed.IsComplete);
    }

    [Fact]
    public void InspectionListsNamesAndChecksThemAgainstTheSuppliedOnes() {
        EmailDocument template = Compose("{{Name}}", "{{#Vip}}{{Customer.City}}{{/Vip}}{{#each Items}}{{Sku}}{{/each Items}}{{Total}}", null);

        EmailMailMergeTemplateInspection inspection = EmailMailMerge.InspectTemplate(template, new[] { "name", "Customer", "Items", "Vip" });

        Assert.Equal(new[] { "Customer.City", "Name", "Sku", "Total" }, inspection.FieldNames);
        Assert.Equal(new[] { "Vip" }, inspection.ConditionalSectionNames);
        Assert.Equal(new[] { "Items" }, inspection.RepeatingSectionNames);
        EmailDiagnostic issue = Assert.Single(inspection.Issues);
        Assert.Equal((EmailDiagnosticCodes.MergeMissingValue, "TextBody/Total", OfficeDiagnosticSeverity.Warning), (issue.Code, issue.Location, issue.Severity));
    }

    [Fact]
    public void ThisPrefixNamesTheSameValue() {
        EmailDocument template = Compose("{{this.Name}}", null, null);

        EmailMailMerge.InspectTemplate(template, new[] { "Name" }).EnsureValid();
        EmailMailMergeResult result = Single(template, Record(("Name", "Ann"))).EnsureComplete();

        Assert.Equal("Ann", result.Document!.Subject);
        Assert.Empty(result.UnusedValueNames);
    }

    [Fact]
    public void MalformedFieldInATitleIsReported() {
        EmailDocument template = Compose("{{Name}}", null, "<title>{{bad!}}</title>");

        EmailDiagnostic issue = Assert.Single(EmailMailMerge.InspectTemplate(template).Issues);

        Assert.Equal((EmailDiagnosticCodes.MergeMalformedField, OfficeDiagnosticSeverity.Warning), (issue.Code, issue.Severity));
        Assert.Equal("<title>{{bad!}}</title>", Single(template, Record(("Name", "Ann"))).Document!.Body.Html);
    }

    // ----- Sections -----

    [Theory]
    [InlineData("<p>a</p><p>{{#On}}</p><p>b</p><p>{{/On}}</p><p>c</p>", "<p>a</p><p>b</p><p>c</p>")]
    [InlineData("<p>a</p><p>{{#Off}}</p><p>b</p><p>{{/Off}}</p><p>c</p>", "<p>a</p><p>c</p>")]
    [InlineData("<p>a{{#Off}} b{{/Off}}{{^Off}} c{{/Off}}</p>", "<p>a c</p>")]
    [InlineData("<p><b>{{#Off}}</b>x<i>{{/Off}}</i></p>", "<p></p>")]
    [InlineData("<ul>{{#each Items}}<li>{{Sku}}</li>{{/each Items}}</ul>", "<ul><li>A</li><li>B</li></ul>")]
    [InlineData("<table><tr><td>{{#each Items}}</td></tr><tr><td>{{Sku}}</td></tr><tr><td>{{/each Items}}</td></tr></table>",
        "<table><tr><td>A</td></tr><tr><td>B</td></tr></table>")]
    [InlineData("<table><tr><td>{{#each Items}}{{Sku}}</td><td>{{Price:0.0}}{{/each Items}}</td></tr></table>",
        "<table><tr><td>A</td><td>1.0</td></tr><tr><td>B</td><td>2.5</td></tr></table>")]
    [InlineData("<table><!-- {{#each Items}} --><tr><td>{{Sku}}<td>{{Shop}}</tr><!-- {{/each Items}} --></table>",
        "<table><tr><td>A<td>Main</tr><tr><td>B<td>Main</tr></table>")]
    [InlineData("<p>{{#each Tags}}[{{this}}]{{/each Tags}}</p>", "<p>[x][&lt;y&gt;]</p>")]
    [InlineData("<p>{{#each Gaps}}[{{this|none}}{{#each Tags}}{{this}}{{/each Tags}}]{{/each Gaps}}</p>", "<p>[nonex&lt;y&gt;][1x&lt;y&gt;]</p>")]
    [InlineData("<div>{{#On}}<textarea>Keep</textarea></div><p>b</p><p>{{/On}}</p>", "<div><textarea>Keep</textarea></div><p>b</p>")]
    [InlineData("<div>{{#Off}}<textarea>Keep</textarea></div><p>b</p><p>{{/Off}}</p>", "")]
    public void SectionsKeepRemoveAndRepeatWholeElements(string html, string expected) {
        EmailMailMergeRecord record = Record(("On", true), ("Off", "no"), ("Shop", "Main"), ("Tags", new[] { "x", "<y>" }), ("Gaps", new object?[] { null, 1 }), ("Items", new[] {
            new Dictionary<string, object?> { ["Sku"] = "A", ["Price"] = 1 }, new Dictionary<string, object?> { ["Sku"] = "B", ["Price"] = 2.5 }
        }));

        Assert.Equal(expected, Single(Compose(null, null, html), record).EnsureComplete().Document!.Body.Html);
    }

    [Fact]
    public void SectionMarkersOnTheirOwnLinesLeaveNoEmptyLinesInText() {
        EmailDocument template = Compose(null, "Items:\r\n{{#each Items}}\r\n- {{Sku}}{{#Gift}} (gift){{/Gift}}\r\n{{/each Items}}\r\nTotal: {{Total}}", null);
        // A source that can be read once only.
        IEnumerable<object> items = new Queue<object>(new object[] { Record(("Sku", "A"), ("Gift", false)), Record(("Sku", "B"), ("Gift", true)) }).Where(_ => true);

        EmailDocument merged = Single(template, Record(("Items", items), ("Total", 3))).EnsureComplete().Document!;

        Assert.Equal("Items:\r\n- A\r\n- B (gift)\r\nTotal: 3", merged.Body.Text);
    }

    [Theory]
    [InlineData("<p>{{#A}}x</p>", EmailDiagnosticCodes.MergeUnmatchedSectionStart)]
    [InlineData("<p>x{{/A}}</p>", EmailDiagnosticCodes.MergeUnmatchedSectionEnd)]
    [InlineData("<p>{{#A}}x{{/B}}</p>", EmailDiagnosticCodes.MergeMismatchedSectionEnd)]
    [InlineData("<p>x {{#A}}y</p><p>z{{/A}} w</p>", EmailDiagnosticCodes.MergeSectionCrossesElements)]
    public void BrokenSectionIsRefusedBeforeAnyRecordIsRead(string html, string expected) {
        EmailDocument template = Compose(null, null, html);

        Assert.Equal(expected, Assert.Single(EmailMailMerge.InspectTemplate(template).Issues).Code);
        Assert.Throws<InvalidOperationException>(() => { EmailMailMerge.Execute(template, NeverRead()); });
    }

    // ----- Records and errors -----

    [Fact]
    public void RecordsAreReadOnlyAsResultsAreRequested() {
        int read = 0;
        IEnumerable<EmailMailMergeRecord> Records() {
            while (true) yield return Record(("Name", ++read));
        }

        string?[] subjects = EmailMailMerge.Execute(Compose("{{Name}}", "x", null), Records()).Take(2).Select(result => result.Document!.Subject).ToArray();

        Assert.Equal(new[] { "1", "2" }, subjects);
        Assert.Equal(2, read);
    }

    [Theory]
    [InlineData(false, 4)]
    [InlineData(true, 2)]
    public void FailedRecordIsReportedAndEndsTheMergeOnlyWhenAsked(bool stopOnError, int expectedResults) {
        EmailDocument template = Compose("{{Name}}", "x", null);
        template.AddRecipient(new EmailRecipient(EmailRecipientKind.To, new EmailAddress("{{Email}}")));
        string missingFile = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".pdf");
        var records = new[] {
            Record(("Name", "A"), ("Email", "a@example.test")),
            Record(("Name", "B"), ("Email", "b@example.test")).AddAttachment(missingFile),
            null!,
            Record(("Name", "D"), ("Email", "d@example.test"))
        };

        EmailMailMergeResult[] results = EmailMailMerge.Execute(template, records, new EmailMailMergeOptions { ContinueOnError = !stopOnError }).ToArray();

        Assert.Equal(expectedResults, results.Length);
        Assert.Equal(Enumerable.Range(0, expectedResults), results.Select(result => result.RecordIndex));
        Assert.True(results[0].Succeeded);
        Assert.IsType<FileNotFoundException>(results[1].Error);
        Assert.Same(records[1], results[1].Record);
        if (!stopOnError) {
            Assert.NotNull(results[2].Error);
            Assert.Equal("D", results[3].EnsureComplete().Document!.Subject);
        }
    }

    [Fact]
    public void MergedMessagesDoNotShareState() {
        EmailDocument template = Compose("{{Name}}", "x", null);
        template.AddRecipient(new EmailRecipient(EmailRecipientKind.To, new EmailAddress("fixed@example.test")));
        template.AddAttachment(new byte[] { 1 }, "a.txt");
        template.MessageMetadata.InReplyToId = "<first@example.test>";
        template.MessageMetadata.ConversationIndex = new byte[22];

        EmailDocument[] merged = EmailMailMerge.Execute(template, new[] { Record(("Name", "A")), Record(("Name", "B")) }).Select(result => result.Document!).ToArray();
        merged[0].Recipients[0].Address.Address = "changed@example.test";
        merged[0].Attachments[0].FileName = "changed.txt";
        merged[0].MessageMetadata.ConversationIndex![0] = 9;

        Assert.Equal("fixed@example.test", merged[1].Recipients[0].Address.Address);
        Assert.Equal("a.txt", merged[1].Attachments[0].FileName);
        Assert.Equal("fixed@example.test", template.Recipients[0].Address.Address);
        Assert.Equal(new byte[22], merged[1].MessageMetadata.ConversationIndex);
        Assert.Equal(new byte[22], template.MessageMetadata.ConversationIndex);
    }

    [Fact]
    public void CancelledMergeDoesNotRequestAnotherRecord() {
        using var cancellation = new CancellationTokenSource();
        int read = 0;
        IEnumerable<EmailMailMergeRecord> Records() {
            while (true) yield return Record(("Name", ++read));
        }
        using IEnumerator<EmailMailMergeResult> results = EmailMailMerge.Execute(Compose("{{Name}}", "x", null), Records(), null, cancellation.Token).GetEnumerator();
        Assert.True(results.MoveNext());

        cancellation.Cancel();

        Assert.Throws<OperationCanceledException>(() => { results.MoveNext(); });
        Assert.Equal(1, read);
    }

    [Fact]
    public void RepeatedSectionCannotGrowPastTheBodyLimit() {
        var options = new EmailMailMergeOptions { MaxBodyCharacters = 1000 };
        static IEnumerable<int> Endless() {
            for (int row = 0; ; row++) yield return row < 100_000 ? row : throw new InvalidOperationException("The list was read past the limit.");
        }

        EmailMailMergeResult written = Single(Compose(null, "{{#each Rows}}0123456789{{/each Rows}}", null), Record(("Rows", Endless())), options);
        EmailMailMergeResult empty = Single(Compose(null, "{{#each Rows}}{{#Off}}x{{/Off}}{{/each Rows}}", null), Record(("Rows", Endless()), ("Off", false)), options);

        Assert.IsType<OfficeLimitExceededException>(written.Error);
        Assert.IsType<OfficeLimitExceededException>(empty.Error);
    }

    [Fact]
    public void StaleRichTextIsLeftOutAndRichTextOnlyTemplateIsRefused() {
        EmailDocument template = Compose(null, "Hi {{Name}}", null);
        template.Body.Rtf = @"{\rtf1 Hi \{\{Name\}\}}";
        EmailMailMergeResult result = Single(template, Record(("Name", "Ann"))).EnsureComplete();
        template.Body.Text = null;

        Assert.Null(result.Document!.Body.Rtf);
        Assert.Equal("Hi Ann", result.Document.Body.Text);
        Assert.Contains(result.Diagnostics, item => item.Code == "EMAIL_MAIL_MERGE_RICH_TEXT_REMOVED");
        Assert.Equal(OfficeDiagnosticSeverity.Error, Assert.Single(EmailMailMerge.InspectTemplate(template).Issues).Severity);
    }

    [Theory]
    [InlineData(@"{\rtf1 Hi \{\{Name\}\}}", false)]
    [InlineData(@"{\rtf1 Hi \b all}", true)]
    public void RichTextStaysOnlyWhenNoBodyHasFields(string rtf, bool stays) {
        EmailDocument template = Compose("{{Name}}", "Hi all", null);
        template.Body.Rtf = rtf;

        Assert.Equal(stays ? rtf : null, Single(template, Record(("Name", "Ann"))).EnsureComplete().Document!.Body.Rtf);
    }

    [Fact]
    public void AppointmentCannotBeATemplate() {
        EmailDocument template = Compose("{{Name}}", "x", null);
        template.OutlookItemKind = OutlookItemKind.Appointment;

        Assert.Throws<InvalidOperationException>(() => { EmailMailMerge.Execute(template, NeverRead()); });
    }

    private static EmailMailMergeResult Single(EmailDocument template, EmailMailMergeRecord record, EmailMailMergeOptions? options = null) =>
        Assert.Single(EmailMailMerge.Execute(template, new[] { record }, options ?? FixedDate));

    private static EmailMailMergeRecord Record(params (string Name, object? Value)[] values) =>
        new EmailMailMergeRecord(values.Select(item => new KeyValuePair<string, object?>(item.Name, item.Value)));

    private static IEnumerable<EmailMailMergeRecord> NeverRead() {
        Assert.Fail("The template must be refused first.");
        yield break;
    }

    private static EmailDocument Compose(string? subject, string? text, string? html) {
        EmailDocument document = EmailDocument.Create();
        document.Subject = subject;
        document.Body.Text = text;
        document.Body.Html = html;
        return document;
    }

    private static EmailDocument Load(string eml) => EmailDocument.Load(Encoding.UTF8.GetBytes(eml));

    private static string Describe(EmailAddress address) => address.DisplayName + " <" + address.Address + ">";
}

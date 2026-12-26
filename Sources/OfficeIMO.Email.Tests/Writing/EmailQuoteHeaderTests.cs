using System.Globalization;

namespace OfficeIMO.Email.Tests;

/// <summary>What replies and forwards say about the message they quote, and which conversation they belong to.</summary>
public sealed class EmailQuoteHeaderTests {
    private static readonly EmailAddress Me = new EmailAddress("me@example.test");
    private static readonly DateTimeOffset Sent = new DateTimeOffset(2027, 1, 7, 9, 30, 0, TimeSpan.FromHours(1));

    [Theory]
    [InlineData("Re: Topic", "Topic")]
    [InlineData("AW: Topic", "Topic")]
    [InlineData("WG: AW: Topic", "Topic")]
    [InlineData("Odp: Topic", "Topic")]
    [InlineData("SV: VS: Topic", "Topic")]
    [InlineData("TR : Topic", "Topic")]
    [InlineData("Re[2]: Topic", "Topic")]
    [InlineData("RE (3): Topic", "Topic")]
    [InlineData("Re^2: Topic", "Topic")]
    [InlineData("  RE:RE:Topic", "Topic")]
    [InlineData("RE:AW: Topic", "Topic")]
    [InlineData("FWD: Re: Topic", "Topic")]
    [InlineData("回复：主题", "主题")]
    [InlineData("答复: Re: 主题", "主题")]
    [InlineData("إعادة توجيه: موضوع", "موضوع")]
    [InlineData("İLT: Konu", "Konu")]
    [InlineData("НА: Topic", "Topic")]
    [InlineData("ОТВ: Topic", "Topic")]
    [InlineData("ΑΠ: Topic", "Topic")]
    [InlineData("ΣΧΕΤ: Topic", "Topic")]
    [InlineData("ΠΡΘ: Topic", "Topic")]
    [InlineData("转发: Topic", "Topic")]
    [InlineData("答覆: Topic", "Topic")]
    [InlineData("回覆: Topic", "Topic")]
    [InlineData("轉寄: Topic", "Topic")]
    [InlineData("返信: Topic", "Topic")]
    [InlineData("転送: Topic", "Topic")]
    [InlineData("회신: Topic", "Topic")]
    [InlineData("전달: Topic", "Topic")]
    [InlineData("השב: Topic", "Topic")]
    [InlineData("הועבר: Topic", "Topic")]
    [InlineData("رد: Topic", "Topic")]
    [InlineData("Vá: Topic", "Topic")]
    [InlineData("Re:", "")]
    [InlineData("re:Invent notes", "re:Invent notes")]
    [InlineData("Re-opening: Monday", "Re-opening: Monday")]
    [InlineData("RE2: a regex library", "RE2: a regex library")]
    [InlineData("Ref: 1234", "Ref: 1234")]
    [InlineData("R: an introduction", "R: an introduction")]
    [InlineData("TR:181 data model", "TR:181 data model")]
    [InlineData("Sven: AW: Topic", "Sven: AW: Topic")]
    [InlineData("AW:Odp:Topic", "AW:Odp:Topic")]
    [InlineData("RE: AW:SV:Topic", "AW:SV:Topic")]
    [InlineData("AW:re:AW: Topic", "Topic")]
    [InlineData("\ud83d: Topic", "\ud83d: Topic")]
    [InlineData("Research", "Research")]
    [InlineData("[list] Re: Topic", "[list] Re: Topic")]
    public void SubjectKeepsOnePrefixAndItsOwnWords(string subject, string topic) {
        var source = EmailDocument.Create().From(new EmailAddress("author@example.test")).Subject(subject);
        Assert.Equal("Re: " + topic, source.Reply(Me, "Hi").Document.Subject);
        Assert.Equal("Fwd: " + topic, source.ReplyAll(Me, "Hi").Document.Forward(Me, "Hi").Document.Subject);
    }

    [Theory]
    [InlineData("AW:", " Topic", "Topic")]
    [InlineData("AW:", "Topic", null)]
    [InlineData("Re[2]: ", "Topic", "Topic")]
    public void SubjectOfVeryManyPrefixesIsReadOnce(string prefix, string end, string? topic) {
        string subject = string.Concat(Enumerable.Repeat(prefix, 300_000)) + end;
        var source = EmailDocument.Create().From(new EmailAddress("author@example.test")).Subject(subject);
        var watch = System.Diagnostics.Stopwatch.StartNew();
        Assert.Equal("Re: " + (topic ?? subject), source.Reply(Me, "Hi").Document.Subject);
        // Reading it takes less than a second. Reading the rest again for every prefix takes minutes.
        Assert.True(watch.Elapsed < TimeSpan.FromSeconds(30));
    }

    [Fact]
    public void ReplySaysWhoWroteWhenAndAForwardHasTheDetails() {
        EmailDocument source = Message();

        Assert.Equal("Hi\r\n\r\nOn 2027-01-07 09:30 +01:00, Ann <ann@example.test> wrote:\r\n> One\r\n> Two", source.Reply(Me, "Hi").Document.Body.Text);
        EmailDocument forward = source.Forward(Me, "FYI").Document;
        Assert.Equal("FYI\r\n\r\n---------- Forwarded message ----------\r\nFrom: Ann <ann@example.test>\r\nSent: 2027-01-07 09:30 +01:00\r\n" +
            "To: Bob <bob@example.test>; cid@example.test\r\nCc: dan@example.test\r\nSubject: Plan\r\n> One\r\n> Two", forward.Body.Text);
        Assert.DoesNotContain("secret", forward.Body.Text);
        Assert.Equal("Hi\r\n\r\n> One\r\n> Two", source.Reply(Me, "Hi", new EmailCompositionOptions { QuoteHeader = EmailQuoteHeader.None }).Document.Body.Text);
        Assert.StartsWith("Hi\r\n\r\nFrom: Ann", source.Reply(Me, "Hi", new EmailCompositionOptions { QuoteHeader = EmailQuoteHeader.Details }).Document.Body.Text);
        Assert.Equal("Hi", source.Reply(Me, "Hi", new EmailCompositionOptions { QuoteOriginal = false }).Document.Body.Text);
    }

    [Theory]
    [InlineData(false, true, "\r\n\r\nAnn <ann@example.test> wrote:\r\n> One")]
    [InlineData(true, false, "\r\n\r\nOn 2027-01-07 09:30 +01:00, an unknown sender wrote:\r\n> One")]
    [InlineData(false, false, "Hi\r\n\r\n> One")]
    public void MissingDateOrSenderIsNotInvented(bool hasDate, bool hasSender, string expected) {
        EmailDocument source = Message();
        if (!hasDate) source.Date = null;
        if (!hasSender) source.From = null;
        source.ReceivedDate = Sent.AddDays(1);
        Assert.Contains(expected, source.Reply(Me, "Hi").Document.Body.Text);
        string details = source.Forward(Me, "Hi").Document.Body.Text!;
        Assert.Equal(hasDate, details.Contains("Sent:"));
        Assert.Equal(hasSender, details.Contains("From:"));
    }

    [Fact]
    public void WordingAndCultureComeFromTheCallerAndNotFromTheComputer() {
        var options = new EmailHtmlCompositionOptions();
        options.Wording.ReplyPrefix = "AW:";
        options.Wording.Line = "Am {date} schrieb {sender}: {1}";
        options.Wording.DateFormat = "dddd, d. MMMM yyyy";
        options.Wording.Culture = CultureInfo.GetCultureInfo("de-DE");
        CultureInfo before = CultureInfo.CurrentCulture;
        try {
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("ar-SA");
            EmailDocument source = Message();
            source.Subject = "Re: Plan";
            EmailDocument reply = source.ReplyAsHtml(Me, "Hallo", options).Document;
            Assert.Equal("AW: Plan", reply.Subject);
            Assert.Contains("\r\nAm Donnerstag, 7. Januar 2027 schrieb Ann <ann@example.test>: {1}\r\n> One", reply.Body.Text);
            Assert.Contains("<div>Am <bdi>Donnerstag, 7. Januar 2027</bdi> schrieb <bdi>Ann &lt;ann@example.test&gt;</bdi>: {1}</div><blockquote>", reply.Body.Html);
            Assert.Contains("On 2027-01-07 09:30 +01:00, Ann", source.Reply(Me, "Hi").Document.Body.Text);
        } finally {
            CultureInfo.CurrentCulture = before;
        }
        // The calendar of this culture ends in 2077.
        options.Wording.Culture = CultureInfo.GetCultureInfo("ar-SA");
        options.Wording.DateFormat = "yyyy";
        EmailDocument late = Message();
        late.Date = Sent.AddYears(200);
        Assert.Contains("Am 2227 schrieb", late.Reply(Me, "Hi", options).Document.Body.Text);
        options.Wording.From = null!;
        Assert.Throws<ArgumentException>(() => Message().Forward(Me, "Hi", options));
    }

    [Fact]
    public void NamesAndSubjectOfTheOriginalStayText() {
        EmailDocument source = Message();
        source.From = new EmailAddress("ann@example.test", "<img src=x onerror=alert(1)>{date}\r\n> forged\u202Eevil\u2028next");
        source.Subject = "</div><script>alert(1)</script>\r\nBcc: x@example.test";
        source.Recipients[0].Address.DisplayName = "\u202E" + new string('x', 5000);

        EmailDocument reply = source.ReplyAsHtml(Me, "Hi").Document;
        Assert.Contains("On 2027-01-07 09:30 +01:00, <img src=x onerror=alert(1)>{date} > forgedevil next <ann@example.test> wrote:\r\n> One", reply.Body.Text);
        Assert.Contains("<bdi>&lt;img src=x onerror=alert(1)&gt;{date} &gt; forgedevil next &lt;ann@example.test&gt;</bdi>", reply.Body.Html);
        EmailDocument forward = source.ForwardAsHtml(Me, "Hi").Document;
        Assert.DoesNotContain("<script", forward.Body.Html);
        Assert.Contains("<br>Subject: <bdi>&lt;/div&gt;&lt;script&gt;alert(1)&lt;/script&gt; Bcc: x@example.test</bdi></div>", forward.Body.Html);
        Assert.DoesNotContain("\u202E", forward.Body.Text, StringComparison.Ordinal);
        Assert.True(forward.Body.Text!.Length < 2000);
    }

    [Fact]
    public void ForwardOfAMessageToVeryManyPeopleSaysHowManyAreLeftOut() {
        EmailDocument source = EmailDocument.Create().From(new EmailAddress("ann@example.test"));
        source.Body.Text = "One";
        for (int index = 0; index < 60; index++) source.AddRecipient(EmailRecipientKind.To, new EmailAddress("p" + index + "@example.test"));
        string text = source.Forward(Me, "FYI").Document.Body.Text!;
        Assert.Contains("p49@example.test; \u2026 (+10)\r\n", text);
        Assert.DoesNotContain("p50@", text);
    }

    [Fact]
    public void RightToLeftTextKeepsItsDirectionNextToTheEnglishWords() {
        EmailDocument source = Message();
        source.From!.DisplayName = "דנה";
        source.Body.Text = null;
        source.Body.Html = "<html dir='rtl'><body><p>שלום</p></body></html>";

        EmailDocument reply = source.ReplyAsHtml(Me, "תודה").Document;
        Assert.Contains(", \u2068דנה <ann@example.test>\u2069 wrote:\r\n> שלום", reply.Body.Text);
        Assert.Contains("<div dir=\"auto\">תודה</div><div>On <bdi>", reply.Body.Html);
        Assert.Contains("<blockquote dir=\"rtl\"><p>שלום</p></blockquote>", reply.Body.Html);
        var options = new EmailHtmlCompositionOptions();
        options.Wording.Line = "ב-{date}, {sender} כתב:";
        Assert.Contains("<div dir=\"rtl\">ב-<bdi>", source.ReplyAsHtml(Me, "Hi", options).Document.Body.Html);
    }

    [Fact]
    public void FlowedTextIsQuotedByItsParagraphsAndReadBackTheSame() {
        using EmailDocument source = EmailDocument.Load(Encoding.ASCII.GetBytes("From: Ann <ann@example.test>\r\nDate: Thu, 7 Jan 2027 09:30:00 +0100\r\n" +
            "Content-Type: text/plain; charset=us-ascii; format=flowed\r\n\r\nOne paragraph \r\non two lines\r\n> older \r\n> text\r\n"));
        EmailDocument reply = source.Reply(Me, "Hi").Document;
        using EmailDocument sent = EmailDocument.Load(reply.ToBytes());
        Assert.Contains("Ann <ann@example.test> wrote:\r\n> One paragraph on two lines\r\n> >older text", sent.Body.Text);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LongReferencesKeepTheFirstAndTheLastMessages(bool isHuge) {
        EmailDocument source = Message().MessageId("<parent@example.test>");
        int count = isHuge ? 5000 : 200;
        source.MessageMetadata.InternetReferences = string.Join(" ", Enumerable.Range(0, count).Select(index => "<m" + index + "@example.test>"));
        EmailCompositionResult reply = source.Reply(Me, "Hi", new EmailCompositionOptions { MaxReferences = 4 });
        Assert.Equal(string.Format("<m0@example.test> <m{0}@example.test> <m{1}@example.test> <parent@example.test>", count - 2, count - 1), reply.Document.MessageMetadata.InternetReferences);
        Assert.Contains(reply.Diagnostics, item => item.Code == "EMAIL_COMPOSITION_REFERENCES_TRUNCATED");
        // Long lists fold in the header and are read back whole.
        using EmailDocument sent = EmailDocument.Load(source.Reply(Me, "Hi").Document.ToBytes());
        Assert.Equal(100, sent.MessageMetadata.InternetReferences!.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries).Length);
    }

    [Theory]
    [InlineData("01DC7F8000000000", 0, false)]
    [InlineData("01DC7F8000000000", 0, true)]
    [InlineData("01DC7F8000000000", 1, false)]
    public void ReplyStaysInTheConversationOfOutlook(string started, int years, bool isExchangeLayout) {
        // MS-OXOMSG 2.2.1.3.
        long time = Convert.ToInt64(started, 16);
        byte[] index = new byte[22];
        for (int offset = 0; offset < 6; offset++) index[offset] = (byte)(time >> (56 - 8 * offset));
        if (isExchangeLayout) {
            index[0] = 1;
            for (int offset = 0; offset < 5; offset++) index[offset + 1] = (byte)(time >> (56 - 8 * offset));
        }
        EmailDocument source = Message();
        source.Subject = "RE: Plan";
        source.MessageMetadata.ConversationTopic = "The plan";
        source.MessageMetadata.ConversationIndex = index;
        using EmailDocument stored = EmailDocument.Load(source.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg }));
        TimeSpan elapsed = years == 0 ? TimeSpan.FromHours(5) : TimeSpan.FromDays(1000);
        var options = new EmailCompositionOptions { Date = DateTimeOffset.FromFileTime(time) + elapsed };

        EmailDocument reply = stored.Reply(Me, "Hi", options).Document;

        byte[] answer = reply.MessageMetadata.ConversationIndex!;
        Assert.Equal(27, answer.Length);
        Assert.Equal(index, answer.Take(22));
        uint delta = (uint)(answer[22] << 24 | answer[23] << 16 | answer[24] << 8 | answer[25]);
        Assert.Equal(years == 0 ? (uint)(elapsed.Ticks >> 18) : 0x80000000 | (uint)(elapsed.Ticks >> 23), delta);
        Assert.Equal("The plan", reply.MessageMetadata.ConversationTopic);
        // The message headers say the same, and a second answer follows the first.
        using EmailDocument sent = EmailDocument.Load(reply.ToBytes());
        Assert.Equal(32, sent.Reply(Me, "Hi", options).Document.MessageMetadata.ConversationIndex!.Length);
        // A forward goes to other people and starts its own conversation.
        Assert.Null(stored.Forward(Me, "Hi").Document.MessageMetadata.ConversationIndex);
        source.MessageMetadata.ConversationIndex = new byte[] { 1, 2, 3 };
        Assert.Null(source.Reply(Me, "Hi").Document.MessageMetadata.ConversationIndex);
    }

    [Theory]
    [InlineData("List-Id: <team.example.test>\r\nMail-Followup-To: Team <team@example.test>, me@example.test\r\n", "team@example.test", true)]
    [InlineData("Mail-Followup-To: other@example.test\r\n", "ann@example.test bob@example.test", false)]
    [InlineData("List-Id: <team.example.test>\r\nMail-Followup-To: nobody\r\n", "ann@example.test bob@example.test", false)]
    [InlineData("List-Id: <team.example.test>\r\nMail-Followup-To: me@example.test\r\n", "ann@example.test bob@example.test", false)]
    [InlineData("List-Id: <team.example.test>\r\nReply-To: team@example.test\r\n", "team@example.test bob@example.test", false)]
    public void AnswerToAllGoesWhereAMailingListMessageAsks(string headers, string expected, bool isReported) {
        using EmailDocument source = EmailDocument.Load(Encoding.ASCII.GetBytes("From: ann@example.test\r\nTo: bob@example.test, me@example.test\r\n" + headers + "\r\nOne\r\n"));
        EmailCompositionResult reply = source.ReplyAll(Me, "Hi");
        Assert.Equal(expected, string.Join(" ", reply.Document.Recipients.Select(item => item.Address.Address)));
        Assert.Equal(isReported, reply.Diagnostics.Any(item => item.Code == "EMAIL_COMPOSITION_FOLLOWUP_ADDRESSES_USED"));
    }

    [Fact]
    public void ReplyToAMessageOfOnesOwnGoesToThePeopleWhoGotIt() {
        EmailDocument source = Message();
        EmailCompositionResult reply = source.Reply(new EmailAddress("ANN@example.test"), "One more thing");
        Assert.Equal(new[] { "bob@example.test", "cid@example.test" }, reply.Document.Recipients.Select(item => item.Address.Address));
        Assert.Empty(reply.Diagnostics);
    }

    [Theory]
    // Somebody else asks for answers to my address. Nobody else gets one because of that.
    [InlineData("From: ann@example.test\r\nReply-To: me@example.test", "")]
    [InlineData("From: ann@example.test\r\nReply-To: alias@example.test", "")]
    [InlineData("From: ann@example.test\r\nSender: me@example.test\r\nReply-To: me@example.test", "")]
    [InlineData("From: team@example.test\r\nReply-To: me@example.test\r\nList-Id: <team.example.test>", "")]
    [InlineData("From: ann@example.test\r\nReply-To: me@example.test, ann@example.test", "ann@example.test")]
    [InlineData("From: ann@example.test\r\nSender: me@example.test", "ann@example.test")]
    [InlineData("From: ann@example.test\r\nMail-Followup-To: me@example.test\r\nList-Id: <team.example.test>", "ann@example.test")]
    [InlineData("Sender: me@example.test", "")]
    [InlineData("From: me@example.test, ann@example.test\r\nSender: me@example.test", "")]
    // My own message goes to the people who got it, unless it says where answers go.
    [InlineData("From: me@example.test", "bob@example.test")]
    [InlineData("From: alias@example.test\r\nReply-To: me@example.test", "bob@example.test")]
    [InlineData("From: me@example.test\r\nSender: ann@example.test", "bob@example.test")]
    [InlineData("From: me@example.test\r\nReply-To: team@example.test\r\nList-Id: <team.example.test>", "team@example.test")]
    public void AuthorDecidesWhetherAMessageIsOnesOwn(string headers, string expected) {
        using EmailDocument source = EmailDocument.Load(Encoding.ASCII.GetBytes(headers + "\r\nTo: me@example.test, bob@example.test\r\nCc: cid@example.test\r\n\r\nOne\r\n"));
        var options = new EmailCompositionOptions();
        options.OwnAddresses.Add("alias@example.test");
        EmailCompositionResult reply = source.Reply(Me, "Hi", options);
        Assert.Equal(expected, string.Join(" ", reply.Document.Recipients.Select(item => item.Address.Address)));
        Assert.Equal(expected.Length == 0, reply.Diagnostics.Any(item => item.Code == "EMAIL_COMPOSITION_NO_RECIPIENTS"));
    }

    [Theory]
    // The other authors belong to the author that was read, as when the message is saved.
    [InlineData("me@example.test", null, "bob@example.test")]
    [InlineData("alias@example.test", "Me", "")]
    [InlineData("ann@example.test", null, "ann@example.test")]
    public void ANewAuthorReplacesAllAuthorsOfTheMessage(string from, string? name, string expected) {
        using EmailDocument source = EmailDocument.Load(Encoding.ASCII.GetBytes(
            "From: Me <alias@example.test>, ann@example.test\r\nTo: bob@example.test\r\n\r\nOne\r\n"));
        source.From = new EmailAddress(from, name);
        var options = new EmailCompositionOptions();
        options.OwnAddresses.Add("alias@example.test");
        EmailCompositionResult reply = source.Reply(Me, "Hi", options);
        Assert.Equal(expected, string.Join(" ", reply.Document.Recipients.Select(item => item.Address.Address)));
    }

    private static EmailDocument Message() {
        var source = EmailDocument.Create().From(new EmailAddress("ann@example.test", "Ann")).Subject("Plan");
        source.Date = Sent;
        source.Body.Text = "One\r\nTwo";
        source.AddRecipient(EmailRecipientKind.To, new EmailAddress("bob@example.test", "Bob"));
        source.AddRecipient(EmailRecipientKind.To, new EmailAddress("cid@example.test"));
        source.AddRecipient(EmailRecipientKind.Cc, new EmailAddress("dan@example.test"));
        source.AddRecipient(EmailRecipientKind.Bcc, new EmailAddress("secret@example.test"));
        return source;
    }
}

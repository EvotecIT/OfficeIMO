using OfficeIMO.Email;

namespace OfficeIMO.Email.Store.Tests;

public sealed class ZimbraStoreReaderTests {
    private const string TimeZone = "BEGIN:VTIMEZONE\r\nTZID:Europe/Test\r\nBEGIN:STANDARD\r\nDTSTART:19710101T030000\r\nTZOFFSETFROM:+0200\r\n" +
        "TZOFFSETTO:+0100\r\nRRULE:FREQ=YEARLY;BYDAY=-1SU;BYMONTH=10\r\nEND:STANDARD\r\nBEGIN:DAYLIGHT\r\nDTSTART:19710101T020000\r\n" +
        "TZOFFSETFROM:+0100\r\nTZOFFSETTO:+0200\r\nRRULE:FREQ=YEARLY;BYDAY=-1SU;BYMONTH=3\r\nEND:DAYLIGHT\r\nEND:VTIMEZONE\r\n";

    [Fact]
    public void DescribedExportGivesFoldersMessagesFlagsTagsAndDates() {
        string longName = "Inbox/Projects/0000000262-" + new string('ż', 80) + ".eml";
        byte[] bytes = new ZimbraExportBuilder()
            .Folder(2, "Inbox", view: 5).Folder(300, "Inbox/Projects", parent: 2, view: 5).Folder(301, "Unread mail", type: 2)
            .Item(3, 64, "Tags/Work: urgent", null, new Dictionary<string, object?> { ["name"] = "Work: urgent" })
            .Item(5, 257, "Inbox/0000000257-First.eml", Message("First", "first body"), new Dictionary<string, object?> {
                ["folder_id"] = 2, ["subject"] = "First", ["sender"] = "Ann <ann@example.com>", ["FlagStr"] = "rfa",
                ["TagStr"] = ":Work: urgent", ["TagNames"] = "Work\\: urgent:Later"
            })
            .Item(5, 262, longName, Message("Zażółć", "second body"), new Dictionary<string, object?> {
                ["folder_id"] = 300, ["subject"] = "Zażółć", ["FlagStr"] = "wdu!"
            }, unread: true)
            // A folder with more than 500 items continues in a numbered directory; old exports name no folder in the item.
            .Item(5, 900, "Inbox!1/0000000900-Batch.eml", Message("Batch", "third body"), new Dictionary<string, object?> { ["subject"] = "Batch", ["TagStr"] = "64" })
            .Item(8, 901, "Briefcase/plan.txt", Encoding.ASCII.GetBytes("plan"), new Dictionary<string, object?> { ["name"] = "plan.txt" })
            .ToTgz();

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(bytes), "ann@example.com.tgz");
        EmailStoreItemReference[] references = session.EnumerateItems().ToArray();
        Dictionary<string, EmailDocument> documents = references.Select(reference => session.ReadItem(reference).Document)
            .ToDictionary(document => document.Subject!, StringComparer.Ordinal);

        Assert.Equal(EmailStoreFormat.ZimbraTgz, session.Format);
        Assert.Equal("ann@example.com", session.DisplayName);
        EmailStoreFolderInfo inbox = Assert.Single(session.Folders, folder => folder.Name == "Inbox");
        EmailStoreFolderInfo projects = Assert.Single(session.Folders, folder => folder.Name == "Projects");
        Assert.Equal((EmailStoreSpecialFolderKind.Inbox, "IPF.Note", 2), (inbox.SpecialFolderKind, inbox.ContainerClass, inbox.ItemCount));
        Assert.Equal(inbox.Id, projects.ParentId);
        Assert.True(Assert.Single(session.Folders, folder => folder.Name == "Unread mail").IsSearchFolder);
        Assert.Equal(new[] { inbox.Id, projects.Id, inbox.Id }, references.Select(reference => reference.FolderId));

        EmailDocument first = documents["First"];
        Assert.Equal("first body", first.Body.Text!.Trim());
        Assert.Equal(ZimbraExportBuilder.Date, first.ReceivedDate);
        Assert.Equal(ZimbraExportBuilder.Date.AddHours(1), first.MessageMetadata.ModifiedDate);
        Assert.True(first.MessageMetadata.IsRead);
        Assert.Equal(new[] { "Work: urgent", "Later" }, first.MessageMetadata.Categories);
        Assert.Equal((true, true, false), (Flag(first, "Answered"), Flag(first, "Flagged"), Flag(first, "Forwarded")));
        EmailDocument second = documents["Zażółć"];
        Assert.False(second.MessageMetadata.IsRead);
        Assert.True(second.MessageMetadata.IsDraft);
        Assert.Equal(EmailMessageImportance.High, second.MessageMetadata.Importance);
        Assert.True(Flag(second, "Forwarded"));
        Assert.Equal(new[] { "Work: urgent" }, documents["Batch"].MessageMetadata.Categories);

        Assert.Equal("First", Assert.Single(session.Search(new EmailStoreQuery(subjectContains: "fir")).Results).Summary.Subject);
        Assert.Contains(session.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_ZIMBRA_ITEMS_UNSUPPORTED" &&
            diagnostic.Message.Contains("1 documents", StringComparison.Ordinal));
    }

    [Fact]
    public void ContactsKeepFieldsPhotosAndGroupMembers() {
        byte[] photo = { 0xFF, 0xD8, 0xFF, 0xE0, 1, 2, 3, 4 };
        byte[] mime = Encoding.ASCII.GetBytes("MIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=b\r\n\r\n--b\r\nContent-Type: image/jpeg\r\n" +
            "Content-Transfer-Encoding: base64\r\nContent-Disposition: attachment; filename=me.jpg\r\n\r\n" +
            System.Convert.ToBase64String(photo) + "\r\n--b--\r\n");
        string ann = ZimbraExportBuilder.Encode(new Dictionary<string, object> {
            ["fld"] = new Dictionary<string, object> {
                ["firstName"] = "Ann", ["lastName"] = "Żak", ["email"] = "ann@example.com", ["email2"] = "ann.home@example.com",
                ["mobilePhone"] = "+48 1", ["workCity"] = "Łódź", ["birthday"] = "1980-02-03", ["fileAs"] = "8:Ann the first",
                ["notes"] = "Met in 2020", ["favouriteColour"] = "green"
            },
            ["att"] = new object[] { new Dictionary<string, object> { ["name"] = "me.jpg", ["part"] = "1", ["ctype"] = "image/jpeg", ["field"] = "image", ["size"] = 8 } }
        });
        string group = ZimbraExportBuilder.Encode(new Dictionary<string, object> {
            ["fld"] = new Dictionary<string, object> {
                ["type"] = "group", ["nickname"] = "Team", ["groupMember"] = ZimbraExportBuilder.Encode(new Dictionary<string, object> {
                    ["m"] = new object[] { Member("C", "270"), Member("I", "\"Bob\" <bob@example.com>"), Member("G", "uid=carol,dc=example") }
                })
            }
        });
        byte[] bytes = new ZimbraExportBuilder().Folder(7, "Contacts", view: 6)
            .Item(6, 270, "Contacts/Żak, Ann", mime, new Dictionary<string, object?> { ["folder_id"] = 7, ["subject"] = "Żak, Ann" }, ann)
            .Item(6, 271, "Contacts/Team", null, new Dictionary<string, object?> { ["folder_id"] = 7, ["subject"] = "Team" }, group)
            .ToTgz();

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(bytes), "contacts.tgz");
        EmailDocument[] items = session.EnumerateItems().Select(reference => session.ReadItem(reference).Document).ToArray();

        OutlookContact contact = items[0].Contact!;
        Assert.Equal(("Ann", "Żak", "Łódź", "+48 1", "Ann the first"),
            (contact.GivenName, contact.Surname, contact.BusinessAddress.City, contact.Phones.Mobile, contact.FileAs));
        Assert.Equal(("ann@example.com", "ann.home@example.com"), (contact.Email1.Address, contact.Email2.Address));
        Assert.Equal(new DateTime(1980, 2, 3), contact.Birthday!.Value.Date);
        Assert.Equal("Met in 2020", items[0].Body.Text);
        Assert.Equal("green", items[0].Properties["Zimbra:Contact:favouriteColour"]);
        EmailAttachment picture = Assert.Single(items[0].Attachments);
        Assert.True(picture.IsContactPhoto);
        Assert.Equal(photo, picture.Content);

        Assert.Equal("Team", items[1].DistributionList!.Name);
        Assert.Equal(new[] { "ann@example.com", "bob@example.com" }, items[1].DistributionList!.Members.Select(member => member.Address!.Address));
        // The directory member has no address in the export.
        Assert.Contains(session.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_ZIMBRA_GROUP_MEMBER_UNRESOLVED");

        static Dictionary<string, object> Member(string type, string value) => new Dictionary<string, object> { ["t"] = type, ["v"] = value };
    }

    [Fact]
    public void CalendarItemsKeepSeriesExceptionsAndTasks() {
        string master = Event("SUMMARY:Standup\r\nDTSTART;TZID=Europe/Test:20260105T090000\r\nDTEND;TZID=Europe/Test:20260105T093000\r\nRRULE:FREQ=WEEKLY;COUNT=5\r\n");
        string moved = Event("SUMMARY:Standup moved\r\nRECURRENCE-ID;TZID=Europe/Test:20260112T090000\r\n" +
            "DTSTART;TZID=Europe/Test:20260112T110000\r\nDTEND;TZID=Europe/Test:20260112T113000\r\n");
        // The changed occurrence comes first here; the series must still be the master.
        byte[] digest = Encoding.ASCII.GetBytes("MIME-Version: 1.0\r\nContent-Type: multipart/digest; boundary=d\r\n\r\n" + Invite(moved, "room.txt") + Invite(master) + "--d--\r\n");
        string described = ZimbraExportBuilder.Encode(new Dictionary<string, object> {
            ["u"] = "uid-2", ["nc"] = 1,
            ["inv0"] = new Dictionary<string, object> {
                ["u"] = "uid-2", ["n"] = "Review; plan, next", ["l"] = "Room 1", ["st"] = "TZID=\"Europe/Test\":20260206T130000", ["et"] = "TZID=\"Europe/Test\":20260206T140000",
                ["status"] = "CONF", ["fb"] = "O", ["numAt"] = 1,
                ["at0"] = new Dictionary<string, object> { ["a"] = "bob@example.com", ["cn"] = "Bob", ["r"] = "REQ", ["ptst"] = "AC" },
                ["recurrence"] = new Dictionary<string, object> {
                    ["add"] = new Dictionary<string, object> { ["nr"] = 1, ["r0"] = new Dictionary<string, object> { ["recur"] = "FREQ=DAILY;COUNT=3" } },
                    ["sub"] = new Dictionary<string, object> { ["nr"] = 1, ["r0"] = new Dictionary<string, object> {
                        ["rexd"] = new Dictionary<string, object> { ["tzid"] = "Europe/Test", ["vt"] = "dt", ["numV"] = 1, ["v0"] = "20260207T130000" } } }
                }
            },
            ["tzm"] = new Dictionary<string, object> {
                ["0"] = new Dictionary<string, object> {
                    ["tzid"] = "Europe/Test", ["so"] = 3600000, ["do"] = 7200000, ["d2ss"] = "19710101T030000", ["s2ds"] = "19710101T020000",
                    ["d2sr"] = "FREQ=YEARLY;BYDAY=-1SU;BYMONTH=10", ["s2dr"] = "FREQ=YEARLY;BYDAY=-1SU;BYMONTH=3"
                }
            }
        });
        string task = ZimbraExportBuilder.Encode(new Dictionary<string, object> {
            ["u"] = "uid-3", ["nc"] = 1, ["inv0"] = new Dictionary<string, object> {
                ["n"] = "Send report", ["et"] = "VALUE=DATE:20260210", ["status"] = "INPR", ["pctcompl"] = 40, ["prio"] = 1
            }
        });
        byte[] bytes = new ZimbraExportBuilder().Folder(10, "Calendar", view: 11).Folder(15, "Tasks", view: 15)
            .Item(11, 280, "Calendar/0000000280-Standup.appt", digest, new Dictionary<string, object?> { ["folder_id"] = 10, ["subject"] = "Standup" })
            .Item(11, 281, "Calendar/0000000281-Review.appt", null, new Dictionary<string, object?> { ["folder_id"] = 10, ["subject"] = "Review" }, described)
            .Item(15, 282, "Tasks/0000000282-Send.task", null, new Dictionary<string, object?> { ["folder_id"] = 15, ["subject"] = "Send report" }, task)
            .ToTgz();

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(bytes), "calendar.tgz");
        EmailDocument[] items = session.EnumerateItems().Select(reference => session.ReadItem(reference).Document).ToArray();

        Assert.Equal(new[] { OutlookItemKind.Appointment, OutlookItemKind.Appointment, OutlookItemKind.Task }, items.Select(item => item.OutlookItemKind));
        Assert.Equal("Standup", items[0].Subject);
        Assert.Equal(new DateTimeOffset(2026, 1, 5, 8, 0, 0, TimeSpan.Zero), items[0].Appointment!.Start!.Value.ToUniversalTime());
        // The changed occurrence repeats the file of the series and adds its own.
        Assert.Equal(new[] { "notes.txt", "room.txt" }, items[0].Attachments.Where(attachment => attachment.ContentType == "text/plain").Select(attachment => attachment.FileName));
        EmailDocument light = session.ReadItem(session.EnumerateItems().First(), new EmailStoreItemReadOptions { Parts = EmailStoreItemReadParts.Metadata }).Document;
        Assert.Equal(items[0].Appointment!.Start, light.Appointment!.Start);
        Assert.All(light.Attachments.Where(attachment => attachment.ContentType == "text/plain"), attachment => Assert.Null(attachment.Content));
        Assert.Equal(new DateTime(2026, 1, 12, 11, 0, 0), Assert.Single(items[0].Appointment!.Recurrence!.Exceptions).Start);

        OutlookAppointment review = items[1].Appointment!;
        Assert.Equal(("Review; plan, next", "Room 1", 3), (items[1].Subject, review.Location, review.BusyStatus));
        Assert.Equal(new DateTimeOffset(2026, 2, 6, 12, 0, 0, TimeSpan.Zero), review.Start!.Value.ToUniversalTime());
        Assert.Equal(new DateTime(2026, 2, 7), Assert.Single(review.Recurrence!.DeletedOccurrenceDates).Date);
        Assert.Contains(items[1].Recipients, recipient => recipient.Address.Address == "bob@example.com");

        Assert.Equal("Send report", items[2].Subject);
        Assert.Equal(new DateTime(2026, 2, 10), items[2].Task!.Due!.Value.Date);
        Assert.Equal(0.4, items[2].Task!.PercentComplete!.Value, 3);

        static string Event(string lines) => "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:test\r\n" + TimeZone +
            "BEGIN:VEVENT\r\nUID:uid-1\r\nDTSTAMP:20260101T000000Z\r\n" + lines + "END:VEVENT\r\nEND:VCALENDAR\r\n";
        // Zimbra names the calendar part, so it looks like an attached file.
        static string Invite(string calendar, string? added = null) => "--d\r\nContent-Type: message/rfc822\r\ninvId: 1\r\n\r\nFrom: ann@example.com\r\nSubject: Standup\r\nMIME-Version: 1.0\r\n" +
            "Content-Type: multipart/mixed; \r\n\tboundary=m\r\n\r\n--m\r\nContent-Type: multipart/alternative; \r\n\tboundary=a\r\n\r\n" +
            "--a\r\nContent-Type: text/plain; charset=utf-8\r\n\r\nAgenda\r\n" +
            "--a\r\nContent-Type: text/calendar; charset=utf-8; method=PUBLISH; name=meeting.ics\r\n\r\n" + calendar + "--a--\r\n\r\n" +
            "--m\r\nContent-Type: text/plain; name=notes.txt\r\nContent-Disposition: attachment; filename=notes.txt\r\n\r\nnotes\r\n" +
            (added == null ? string.Empty : "--m\r\nContent-Type: text/plain\r\nContent-Disposition: attachment; filename=" + added + "\r\n\r\nroom\r\n") + "--m--\r\n\r\n";
    }

    [Theory]
    [InlineData("tgz")]
    [InlineData("tar")]
    [InlineData("short reads")]
    public void ExportWithoutDescriptionsUsesDirectoriesTimesAndModes(string form) {
        const string cards = "BEGIN:VCARD\r\nVERSION:3.0\r\nN:Lee;Ann\r\nFN:Ann Lee\r\nEND:VCARD\r\nBEGIN:VCARD\r\nVERSION:3.0\r\nN:Ray;Bob\r\nFN:Bob Ray\r\nEND:VCARD\r\n";
        const string calendar = "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:test\r\nBEGIN:VEVENT\r\nUID:a\r\nDTSTART:20260105T090000Z\r\nSUMMARY:Call\r\nEND:VEVENT\r\n" +
            "BEGIN:VTODO\r\nUID:b\r\nDUE:20260106T090000Z\r\nSUMMARY:Pay\r\nEND:VTODO\r\nEND:VCALENDAR\r\n";
        ZimbraExportBuilder builder = new ZimbraExportBuilder()
            .Member("Inbox/Sub/one.eml", Message("One", "body"), unread: true)
            .Member("Inbox/two.eml", Message("Two", "body"))
            .Member("Contacts/all.vcf", Encoding.ASCII.GetBytes(cards))
            .Member("Calendar/all.ics", Encoding.ASCII.GetBytes(calendar))
            .Member("Empty/", Array.Empty<byte>(), flag: '5');
        byte[] bytes = form == "tar" ? builder.ToTar() : builder.ToTgz();

        using EmailStoreSession session = EmailStoreSession.Open(form == "short reads" ? new ShortReadStream(bytes) : new MemoryStream(bytes), "export.bin");
        EmailDocument[] items = session.EnumerateItems().Select(reference => session.ReadItem(reference).Document).ToArray();

        Assert.Equal(EmailStoreFormat.ZimbraTgz, session.Format);
        Assert.Equal(new[] { "One", "Two", "Ann Lee", "Bob Ray", "Call", "Pay" }, items.Select(item => item.Subject));
        Assert.Equal((false, true), (items[0].MessageMetadata.IsRead, items[1].MessageMetadata.IsRead));
        Assert.Equal(ZimbraExportBuilder.Date, items[0].ReceivedDate);
        Assert.Equal(new[] { OutlookItemKind.Appointment, OutlookItemKind.Task }, items.Skip(4).Select(item => item.OutlookItemKind));
        EmailStoreFolderInfo inbox = Assert.Single(session.Folders, folder => folder.SpecialFolderKind == EmailStoreSpecialFolderKind.Inbox);
        Assert.Equal(inbox.Id, Assert.Single(session.Folders, folder => folder.Name == "Sub").ParentId);
        Assert.Contains(session.Folders, folder => folder.Name == "Empty");
        Assert.Empty(session.Diagnostics);
    }

    [Fact]
    public void CardWithinTheMessageLimitIsReadWhenItsFoldedFormIsLonger() {
        string card = "BEGIN:VCARD\r\nVERSION:3.0\r\nFN:Ann\r\nPHOTO;ENCODING=b;TYPE=PNG:iVBORwECAw==\r\nNOTE:";
        card += new string('x', 1000 - card.Length) + "\r\nEND:VCARD\r\n";
        byte[] bytes = new ZimbraExportBuilder().Member("Contacts/all.vcf", Encoding.ASCII.GetBytes(card)).ToTgz();

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(bytes), "export.tgz", new EmailStoreReaderOptions { MaxMessageBytes = 1024 });
        EmailStoreItemReference reference = Assert.Single(session.EnumerateItems());
        EmailDocument document = session.ReadItem(reference).Document;
        EmailDocument withoutContent = session.ReadItem(reference, new EmailStoreItemReadOptions {
            Parts = EmailStoreItemReadParts.All & ~EmailStoreItemReadParts.AttachmentContent }).Document;

        Assert.Equal("Ann", document.Contact?.DisplayName);
        Assert.Equal(7, Assert.Single(document.Attachments, attachment => attachment.IsContactPhoto).Content!.Length);
        EmailAttachment picture = Assert.Single(withoutContent.Attachments, attachment => attachment.IsContactPhoto);
        Assert.Null(picture.Content);
        Assert.Equal(7, picture.Length);
        Assert.Empty(session.Diagnostics);
    }

    [Fact]
    public void CalendarWithinTheMessageLimitIsReadWhenItsFoldedFormIsLonger() {
        const string end = "\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n";
        string calendar = "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:test\r\nBEGIN:VEVENT\r\nUID:a\r\nDTSTART:20260105T090000Z\r\nSUMMARY:Call\r\nDESCRIPTION:";
        calendar += new string('x', 4024 - calendar.Length - end.Length) + end;
        byte[] bytes = new ZimbraExportBuilder().Member("Calendar/all.ics", Encoding.ASCII.GetBytes(calendar)).ToTgz();

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(bytes), "export.tgz", new EmailStoreReaderOptions { MaxMessageBytes = 4096 });
        EmailDocument document = session.ReadItem(Assert.Single(session.EnumerateItems())).Document;

        Assert.Equal(new DateTimeOffset(2026, 1, 5, 9, 0, 0, TimeSpan.Zero), document.Appointment?.Start);
        Assert.Equal("Call", document.Subject);
        Assert.Empty(session.Diagnostics);
    }

    [Fact]
    public void DescribedSeriesKeepsExcludedDaysAndReportsWhatItLeavesOut() {
        static string Series(string name, string rules, Dictionary<string, object> dates) => ZimbraExportBuilder.Encode(new Dictionary<string, object> {
            ["u"] = name, ["nc"] = 1, ["inv0"] = new Dictionary<string, object> {
                ["n"] = name, ["st"] = "VALUE=DATE:20260105", ["et"] = "VALUE=DATE:20260106", ["recurrence"] = new Dictionary<string, object> {
                    ["add"] = new Dictionary<string, object> { ["nr"] = 1, ["r0"] = new Dictionary<string, object> { ["recur"] = "FREQ=DAILY;COUNT=5" } },
                    [rules] = new Dictionary<string, object> { ["nr"] = 1, ["r0"] = new Dictionary<string, object> { ["rexd"] = dates } }
                }
            }
        });
        byte[] bytes = new ZimbraExportBuilder()
            .Item(11, 280, "Calendar/Days.appt", null, encoded: Series("Days", "sub", new Dictionary<string, object> { ["vt"] = "d", ["numV"] = 1, ["v0"] = "20260107" }))
            .Item(11, 281, "Calendar/Period.appt", null, encoded: Series("Period", "add", new Dictionary<string, object> {
                ["vt"] = "p", ["numV"] = 1, ["v0"] = new Dictionary<string, object> { ["start"] = "20260110T090000Z" } }))
            .ToTgz();

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(bytes), "export.tgz");
        EmailDocument[] items = session.EnumerateItems().Select(reference => session.ReadItem(reference).Document).ToArray();
        var strict = new EmailPortableContentExportOptions { LossPolicy = OfficeLossPolicy.Fail };

        Assert.Equal(new DateTime(2026, 1, 7), Assert.Single(items[0].Appointment!.Recurrence!.DeletedOccurrenceDates).Date);
        Assert.Contains("EXDATE;VALUE=DATE:20260107", EmailPortableContentExport.ToCalendar(items[0], strict).Document.ToIcs(), StringComparison.Ordinal);
        Assert.Single(session.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_ZIMBRA_CALENDAR_INCOMPLETE");
        Assert.Throws<OfficeConversionException>(() => EmailPortableContentExport.ToCalendar(items[1], strict));
    }

    [Fact]
    public void ControlCharactersDoNotCostTheItemOrItsFile() {
        byte[] file = Encoding.ASCII.GetBytes("BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:test\r\nBEGIN:VEVENT\r\nUID:a\r\nDTSTART:20260105T090000Z\r\nSUMMARY:Line\vbreak\r\nEND:VEVENT\r\n" +
            "BEGIN:VEVENT\r\nUID:b\r\nDTSTART:20260106T090000Z\r\nSUMMARY:Next\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n");
        string described = ZimbraExportBuilder.Encode(new Dictionary<string, object> {
            ["u"] = "c", ["nc"] = 1, ["inv0"] = new Dictionary<string, object> { ["n"] = "Tab\vbreak", ["st"] = "20260107T090000Z" }
        });
        byte[] bytes = new ZimbraExportBuilder().Member("Calendar/all.ics", file)
            .Item(11, 280, "Calendar/0000000280-Tab.appt", null, new Dictionary<string, object?> { ["subject"] = "Tab" }, described).ToTgz();

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(bytes), "export.tgz");

        Assert.Equal(new[] { "Line break", "Next", "Tabbreak" }, session.EnumerateItems().Select(reference => session.ReadItem(reference).Document.Subject));
        Assert.Empty(session.Diagnostics);
    }

    [Fact]
    public void FolderSelectionsAndExportsKeepNestedFoldersApart() {
        byte[] bytes = new ZimbraExportBuilder()
            // The nested folder that only shares the name comes first.
            .Folder(300, "Archive").Folder(301, "Archive/Inbox", parent: 300).Folder(2, "Inbox", view: 5).Folder(3, "Trash")
            .Item(5, 400, "Archive/Inbox/0000000400-Old.eml", Message("Old", "body"), new Dictionary<string, object?> { ["folder_id"] = 301 })
            .Item(5, 401, "Inbox/0000000401-New.eml", Encoding.ASCII.GetBytes("Subject: New\r\nDate: Tue, 05 Jan 1965 09:00:00 +0000\r\n\r\nbody\r\n"), new Dictionary<string, object?> { ["folder_id"] = 2, ["date"] = -5 })
            .Item(11, 402, "Trash/0000000402-Call.appt", Encoding.ASCII.GetBytes("Subject: Call\r\nMIME-Version: 1.0\r\nContent-Type: text/calendar\r\n\r\n" +
                "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:test\r\nBEGIN:VEVENT\r\nUID:a\r\nDTSTART:20260105T090000Z\r\nSUMMARY:Call\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n"),
                new Dictionary<string, object?> { ["folder_id"] = 3 })
            .ToTgz();
        string root = Path.Combine(Path.GetTempPath(), "officeimo-zimbra-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            string source = Path.Combine(root, "source.tgz");
            string destination = Path.Combine(root, "copy.tgz");
            File.WriteAllBytes(source, bytes);
            using (EmailStoreSession session = EmailStoreSession.Open(source)) {
                EmailStoreFolderId archive = session.Folders.Single(folder => folder.Name == "Archive").Id;
                Assert.Empty(session.EnumerateItems(new EmailStoreEnumerationOptions { FolderId = archive }));
                Assert.Single(session.EnumerateItems(new EmailStoreEnumerationOptions { FolderId = archive, IncludeDescendants = true }));
            }

            EmailStoreMailboxConversionReport report = EmailStoreConverter.ConvertMailbox(source, destination, EmailStoreMailboxFormat.ZimbraTgz);

            Assert.Single(report.Folders.SelectMany(folder => folder.Diagnostics), diagnostic => diagnostic.Code == "EMAIL_STORE_ZIMBRA_DATE_NOT_WRITTEN");
            using EmailStoreSession copy = EmailStoreSession.Open(destination);
            Dictionary<string, EmailStoreItemReference> items = copy.EnumerateItems().ToDictionary(reference => copy.ReadItem(reference).Document.Subject!);
            Dictionary<string, EmailStoreFolderInfo> folders = copy.Folders.ToDictionary(folder => folder.Id.Value);
            EmailStoreFolderInfo old = folders[items["Old"].FolderId.Value];
            Assert.Equal(("Inbox", "Archive"), (old.Name, folders[old.ParentId!.Value.Value].Name));
            Assert.Null(folders[items["New"].FolderId.Value].ParentId);
            Assert.Equal(OutlookItemKind.Appointment, copy.ReadItem(items["Call"]).Document.OutlookItemKind);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void FolderDescriptionsCannotExceedTheDepthLimitOrNameTheRoot() {
        byte[] bytes = new ZimbraExportBuilder().Folder(303, "c", parent: 302).Folder(302, "b", parent: 301).Folder(301, "a")
            .Folder(304, "loop", parent: 304).Member(".meta", Encoding.ASCII.GetBytes("{\"type\":1}"))
            .Member("one.eml", Message("One", "body")).Member("b/deep/two.eml", Message("Two", "body")).ToTgz();
        var options = new EmailStoreReaderOptions { MaxDirectoryDepth = 2 };

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(bytes), "export.tgz", options);

        // Four described folders, one that only a path names, and the unnamed top that holds the message.
        Assert.Equal(6, session.Folders.Count);
        Assert.Null(session.Folders.Single(folder => folder.Name == "deep").ParentId);
        Assert.Throws<OfficeLimitExceededException>(() => EmailStoreSession.Open(new MemoryStream(new ZimbraExportBuilder()
            .Member("one.eml", Message("One", "body")).Member("x/y/z/", Array.Empty<byte>(), flag: '5').ToTgz()), "export.tgz", options));
        Assert.Null(session.Folders.Single(folder => folder.Name == "c").ParentId);
        Assert.NotNull(session.Folders.Single(folder => folder.Name == "b").ParentId);
        Assert.Equal(3, session.Diagnostics.Count(diagnostic => diagnostic.Code == "EMAIL_STORE_ZIMBRA_FOLDER_PARENT_INVALID"));
        Assert.Contains(session.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_ZIMBRA_METADATA_INVALID");
    }

    [Theory]
    [InlineData("cut stream", "EMAIL_STORE_ZIMBRA_ARCHIVE_DAMAGED")]
    [InlineData("no end marker", "EMAIL_STORE_ZIMBRA_ARCHIVE_TRUNCATED")]
    [InlineData("bad header", "EMAIL_STORE_ZIMBRA_ARCHIVE_DAMAGED")]
    [InlineData("wrapped size", "EMAIL_STORE_ZIMBRA_ARCHIVE_DAMAGED")]
    [InlineData("stray empty block", "EMAIL_STORE_ZIMBRA_ARCHIVE_DAMAGED")]
    public void DamagedExportKeepsTheItemsBeforeTheDamage(string damage, string code) {
        var random = new Random(1);
        var noise = new byte[200_000];
        random.NextBytes(noise);
        ZimbraExportBuilder builder = new ZimbraExportBuilder().Member("Inbox/one.eml", Message("One", "body"));
        int second = builder.ToTar(endMarker: false).Length;
        if (damage != "no end marker") {
            builder.Member("Inbox/two.eml", Message("Two", System.Convert.ToBase64String(noise)));
        }
        byte[] bytes;
        if (damage == "bad header") {
            bytes = builder.ToTar();
            bytes[second] ^= 0x20;
        } else if (damage == "wrapped size") {
            // A negative base-256 number whose dropped bytes would leave a size of one.
            bytes = builder.ToTar();
            new byte[] { 0xFF, 0xFF, 0xFF, 0xFF, 0, 0, 0, 0, 0, 0, 0, 1 }.CopyTo(bytes, second + 124);
            ZimbraExportBuilder.Seal(bytes, second);
        } else if (damage == "stray empty block") {
            bytes = builder.ToTar();
            bytes = bytes.Take(second).Concat(new byte[512]).Concat(bytes.Skip(second)).ToArray();
        } else {
            bytes = builder.ToTgz(endMarker: false);
            if (damage == "cut stream") Array.Resize(ref bytes, bytes.Length / 2);
        }

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(bytes), "export.tgz");

        Assert.Equal("One", session.ReadItem(Assert.Single(session.EnumerateItems())).Document.Subject);
        Assert.Contains(session.Diagnostics, diagnostic => diagnostic.Code == code);
    }

    [Theory]
    [InlineData("Contacts/bad.vcf", "BEGIN:VCARD\r\nVERSION:3.0\r\nthis line has no colon\r\nEND:VCARD\r\n")]
    [InlineData("Contacts/bad.vcf", "")]
    [InlineData("Calendar/bad.ics", "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nthis line has no colon\r\nEND:VCALENDAR\r\n")]
    [InlineData("Calendar/bad.ics", "")]
    public void AnUnreadableCardOrCalendarKeepsTheOtherItemsReadable(string path, string content) {
        byte[] bytes = new ZimbraExportBuilder()
            .Member("Inbox/one.eml", Message("One", "body"))
            .Member(path, Encoding.ASCII.GetBytes(content))
            .Member("Inbox/two.eml", Message("Two", "body")).ToTgz();

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(bytes), "export.tgz");

        Assert.Equal(new[] { "One", "Two" }, session.Search(new EmailStoreQuery(itemKind: OutlookItemKind.Message))
            .Results.Select(match => match.Summary.Subject));
        Assert.Contains(session.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_ZIMBRA_CONTENT_INVALID" &&
            diagnostic.Location == path);
    }

    [Fact]
    public void UnsafeMembersAreSkippedAndReported() {
        byte[] bytes = new ZimbraExportBuilder()
            .Member("Inbox/one.eml", Message("One", "body"))
            .Member("Inbox/../../two.eml", Message("Two", "body"))
            .Member("Inbox/link.eml", Array.Empty<byte>(), flag: '2')
            .Item(5, 257, "Inbox/lost.eml", null, new Dictionary<string, object?> { ["subject"] = "Lost" })
            .Member("Inbox/bad.eml.meta", Encoding.ASCII.GetBytes("{\"type\":5"))
            .ToTgz();

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(bytes), "export.tgz");

        Assert.Single(session.EnumerateItems());
        Assert.Equal(new[] { "EMAIL_STORE_ZIMBRA_CONTENT_MISSING", "EMAIL_STORE_ZIMBRA_MEMBER_UNSUPPORTED",
            "EMAIL_STORE_ZIMBRA_METADATA_INVALID", "EMAIL_STORE_ZIMBRA_PATH_UNSAFE" },
            session.Diagnostics.Select(diagnostic => diagnostic.Code).OrderBy(code => code, StringComparer.Ordinal));
    }

    [Theory]
    [InlineData(nameof(EmailStoreReaderOptions.MaxArchiveEntries))]
    [InlineData(nameof(EmailStoreReaderOptions.MaxArchiveEntryBytes))]
    [InlineData(nameof(EmailStoreReaderOptions.MaxArchiveDecodedBytes))]
    [InlineData(nameof(EmailStoreReaderOptions.MaxDecodedPropertyBytesPerItem))]
    [InlineData(nameof(EmailStoreReaderOptions.MaxDirectoryDepth))]
    [InlineData(nameof(EmailStoreReaderOptions.MaxFolderCount))]
    public void OpeningStopsAtTheConfiguredLimits(string limit) {
        // Highly compressible content: the decoded size decides, not the size of the file.
        byte[] bytes = new ZimbraExportBuilder().Folder(2, "Inbox").Folder(300, "Other")
            .Item(5, 257, "Inbox/a/b/c/one.eml", Message("One", new string('x', 500_000))).ToTgz();
        var options = new EmailStoreReaderOptions();
        switch (limit) {
            case nameof(EmailStoreReaderOptions.MaxArchiveEntries): options.MaxArchiveEntries = 3; break;
            case nameof(EmailStoreReaderOptions.MaxArchiveEntryBytes): options.MaxArchiveEntryBytes = 100_000; break;
            case nameof(EmailStoreReaderOptions.MaxArchiveDecodedBytes): options.MaxArchiveDecodedBytes = 100_000; break;
            case nameof(EmailStoreReaderOptions.MaxDecodedPropertyBytesPerItem): options.MaxDecodedPropertyBytesPerItem = 50; break;
            case nameof(EmailStoreReaderOptions.MaxDirectoryDepth): options.MaxDirectoryDepth = 2; break;
            default: options.MaxFolderCount = 1; break;
        }

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            EmailStoreSession.Open(new MemoryStream(bytes), "export.tgz", options));

        Assert.Equal(limit, exception.LimitName);
    }

    [Fact]
    public void OtherArchivesAreNotTakenForExports() {
        byte[] json = Encoding.ASCII.GetBytes("{\"type\":\"module\",\"name\":\"x\"}");
        byte[][] others = {
            new ZimbraExportBuilder().Member("src/readme.txt", json).Member("src/mail.eml", Message("One", "body")).ToTgz(),
            new ZimbraExportBuilder().Member("package/app.js.meta", json).ToTgz(),
            ZimbraExportBuilder.Compress(Encoding.ASCII.GetBytes(new string('a', 2000))),
            new ZimbraExportBuilder().Member("empty/", Array.Empty<byte>(), flag: '5').ToTar()
        };

        Assert.All(others, bytes => Assert.NotEqual(EmailStoreFormat.ZimbraTgz, EmailStoreReader.DetectFormat(new MemoryStream(bytes), "archive.tgz.bin")));
    }

    [Fact]
    public void GlobalPaxTimeAppliesToLaterMembers() {
        byte[] bytes = new ZimbraExportBuilder()
            .Member("global", Encoding.ASCII.GetBytes("20 mtime=1767605400\n"), flag: 'g')
            .Member("Inbox/one.eml", Message("One", "body"), seconds: 0)
            .Member("own", Encoding.ASCII.GetBytes("20 mtime=1767605401\n"), flag: 'x')
            .Member("Inbox/two.eml", Message("Two", "body"), seconds: 0)
            .Member("Inbox/three.eml", Message("Three", "body"), seconds: 0).ToTgz();

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(bytes), "export.tgz");

        Assert.Equal(new long[] { 1767605400, 1767605401, 1767605400 }, session.EnumerateItems()
            .Select(reference => session.ReadItem(reference).Document.ReceivedDate!.Value.ToUnixTimeSeconds()));
    }

    [Fact]
    public void AContactPictureNextToItsCardIsKeptInAnEmlFile() {
        byte[] photo = { 0xFF, 0xD8, 0xFF, 0xE0, 1, 2, 3, 4 };
        byte[] mime = Encoding.ASCII.GetBytes("MIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=b\r\n\r\n--b\r\nContent-Type: text/vcard\r\n\r\n" +
            "BEGIN:VCARD\r\nVERSION:3.0\r\nFN:Ann\r\nEND:VCARD\r\n--b\r\nContent-Type: image/jpeg\r\n" +
            "Content-Transfer-Encoding: base64\r\nContent-Disposition: attachment; filename=me.jpg\r\n\r\n" + System.Convert.ToBase64String(photo) + "\r\n--b--\r\n");
        string ann = ZimbraExportBuilder.Encode(new Dictionary<string, object> {
            ["fld"] = new Dictionary<string, object> { ["firstName"] = "Ann" },
            ["att"] = new object[] {
                new Dictionary<string, object> { ["name"] = "ann.vcf", ["part"] = "1", ["field"] = "card" },
                new Dictionary<string, object> { ["name"] = "me.jpg", ["part"] = "2", ["field"] = "image" }
            }
        });
        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(new ZimbraExportBuilder().Item(6, 270, "Contacts/Ann", mime, encoded: ann).ToTgz()), "contacts.tgz");
        EmailDocument contact = session.ReadItem(Assert.Single(session.EnumerateItems())).Document;
        Assert.Single(contact.Attachments, attachment => attachment.IsContactPhoto);

        EmailDocument written = EmailDocument.Load(contact.ToBytes());
        EmailPortableContentExportResult<VCardDocument> card = EmailPortableContentExport.ToVCard(contact);

        Assert.Equal(photo, Assert.Single(written.Attachments, attachment => attachment.ContentType == "image/jpeg").Content);
        Assert.Equal(card.Document.Cards[0].GetFirstProperty("PHOTO") == null, card.Diagnostics.Any(diagnostic => diagnostic.Location == "contact/photo"));
    }

    [Theory]
    [InlineData("contact")]
    [InlineData("card file")]
    [InlineData("calendar file")]
    [InlineData("appointment")]
    [InlineData("invitation")]
    [InlineData("tag")]
    public void DecodedPropertyLimitOfOneReadCoversEveryItemForm(string form) {
        string text = new string('x', 5000);
        string calendar = "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:test\r\nBEGIN:VEVENT\r\nUID:a\r\nDTSTART:20260105T090000Z\r\nSUMMARY:Call\r\n" +
            "X-LONG:" + text + "\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n";
        var builder = new ZimbraExportBuilder();
        switch (form) {
            case "contact":
                builder.Item(6, 270, "Contacts/Ann", null, encoded: ZimbraExportBuilder.Encode(new Dictionary<string, object> {
                    ["fld"] = new Dictionary<string, object> { ["firstName"] = "Ann", ["notes"] = text } }));
                break;
            case "card file":
                builder.Member("Contacts/all.vcf", Encoding.ASCII.GetBytes("BEGIN:VCARD\r\nVERSION:3.0\r\nN:Lee;Ann\r\nFN:Ann Lee\r\nNOTE:" + text + "\r\nEND:VCARD\r\n"));
                break;
            case "calendar file":
                builder.Member("Calendar/all.ics", Encoding.ASCII.GetBytes(calendar));
                break;
            case "appointment":
                builder.Item(11, 280, "Calendar/Call.appt", null, encoded: ZimbraExportBuilder.Encode(new Dictionary<string, object> {
                    ["u"] = "a", ["nc"] = 1, ["inv0"] = new Dictionary<string, object> { ["n"] = text, ["st"] = "20260107T090000Z" } }));
                break;
            case "invitation":
                builder.Item(11, 280, "Calendar/Call.appt", Encoding.ASCII.GetBytes("Subject: Call\r\nMIME-Version: 1.0\r\nContent-Type: text/calendar; name=meeting.ics\r\n\r\n" + calendar));
                break;
            default:
                builder.Item(5, 257, "Inbox/One.eml", Message("One", "body"), new Dictionary<string, object?> { ["TagNames"] = text });
                break;
        }
        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(builder.ToTgz()), "export.tgz");
        EmailStoreItemReference item = Assert.Single(session.EnumerateItems());

        Assert.NotNull(session.ReadItem(item, new EmailStoreItemReadOptions { MaxDecodedPropertyBytes = 20_000 }));
        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            session.ReadItem(item, new EmailStoreItemReadOptions { MaxDecodedPropertyBytes = 3000 }));
        Assert.True(exception.Actual > 3000);
    }

    [Fact]
    public void DamagedItemDataIsReportedAndKept() {
        const string invite = "--d\r\nContent-Type: message/rfc822\r\n\r\nSubject: Call\r\nMIME-Version: 1.0\r\nContent-Type: text/calendar; charset=iso-8859-1; name=meeting.ics\r\n\r\n";
        byte[] digest = Encoding.GetEncoding(28591).GetBytes("MIME-Version: 1.0\r\nContent-Type: multipart/digest; boundary=d\r\n\r\n" + invite +
            "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:test\r\nBEGIN:VEVENT\r\nUID:a\r\nDTSTART:20260105T090000Z\r\nSUMMARY:Call\r\nLOCATION:Café\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n" +
            invite + "not a calendar\r\n--d--\r\n");
        string group = ZimbraExportBuilder.Encode(new Dictionary<string, object> {
            ["fld"] = new Dictionary<string, object> { ["type"] = "group", ["nickname"] = "Team", ["groupMember"] = "d1:ml" }
        });
        byte[] bytes = new ZimbraExportBuilder().Item(11, 280, "Calendar/Call.appt", digest).Item(6, 271, "Contacts/Team", null, encoded: group)
            .Item(6, 272, "Contacts/Odd", null, encoded: "3:odd").ToTgz();

        using EmailStoreSession session = EmailStoreSession.Open(new MemoryStream(bytes), "export.tgz");
        EmailDocument[] items = session.EnumerateItems().Select(reference => session.ReadItem(reference).Document).ToArray();

        Assert.Equal("Café", items[0].Appointment!.Location);
        Assert.Empty(items[1].DistributionList!.Members);
        Assert.Equal("d1:ml", items[1].Properties["Zimbra:Contact:groupMember"]);
        foreach (string code in new[] { "EMAIL_STORE_ZIMBRA_OCCURRENCES_UNREADABLE", "EMAIL_STORE_ZIMBRA_GROUP_MEMBERS_INVALID", "EMAIL_STORE_ZIMBRA_ITEM_METADATA_INVALID" }) {
            Assert.Single(session.Diagnostics, diagnostic => diagnostic.Code == code);
        }
    }

    /// <summary>Returns one byte for every read, as a slow source may.</summary>
    private sealed class ShortReadStream : MemoryStream {
        internal ShortReadStream(byte[] bytes) : base(bytes) { }
        public override int Read(byte[] buffer, int offset, int count) => base.Read(buffer, offset, Math.Min(count, 1));
#if NET
        public override int Read(Span<byte> buffer) => base.Read(buffer.Length > 1 ? buffer.Slice(0, 1) : buffer);
#endif
    }

    private static bool Flag(EmailDocument document, string name) => document.Properties["Emlx:Flag:" + name] is true;

    private static byte[] Message(string subject, string body) => Encoding.UTF8.GetBytes(
        "From: ann@example.com\r\nTo: bob@example.com\r\nSubject: " + subject + "\r\nDate: Mon, 05 Jan 2026 09:00:00 +0000\r\n" +
        "Content-Type: text/plain; charset=utf-8\r\n\r\n" + body + "\r\n");
}

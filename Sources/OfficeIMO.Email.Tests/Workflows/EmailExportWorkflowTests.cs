using OfficeIMO.Email.Store;

namespace OfficeIMO.Email.Tests;

public sealed class EmailExportWorkflowTests : IDisposable {
    private readonly string _root = Path.Combine(Path.GetTempPath(), "OfficeIMO.Email.Workflow." + Guid.NewGuid().ToString("N"));
    public EmailExportWorkflowTests() => Directory.CreateDirectory(_root);
    public void Dispose() => Directory.Delete(_root, true);

    [Fact]
    public void PstSenderQueriesUseAddressesBeyondTheContentsTableRow() {
        string path = Path.Combine(_root, "senders.pst");
        var document = CreateMessage("Invoice");
        document.Sender = new EmailAddress("delegate@example.test", "Delegate");
        using (var writer = EmailStorePstWriter.Create(path)) {
            writer.AddItem(writer.AddFolder("Inbox"), document);
            writer.Complete();
        }
        using (var store = EmailStore.Open(path)) {
            var reference = Assert.Single(store.EnumerateItems());
            var summary = store.ReadSummary(reference);
            Assert.Equal("alice@example.test", summary.From!.Address);
            Assert.Equal("delegate@example.test", summary.Sender!.Address);
            Assert.Single(store.Search(new EmailStoreQuery { SenderContains = "alice@example.test" }).Results);
            Assert.Single(store.Search(new EmailStoreQuery { SenderContains = "delegate@example.test" }).Results);
        }
    }

    [Fact]
    public async Task NativeExportCancellationAfterStagingStartsPreservesDestination() {
        string destination = Path.Combine(_root, "existing.msg");
        File.WriteAllText(destination, "keep existing destination");
        using var cancellation = new CancellationTokenSource();
        var source = new ObservedContentSource(new byte[] { 1, 2, 3 }, onOpen: () => {
            Assert.Single(Directory.EnumerateFiles(_root), path => path != destination);
            cancellation.Cancel();
        });
        EmailDocument document = CreateMessage("Attachment export");
        document.Attachments[1].Content = null;
        document.Attachments[1].ContentSource = source;

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => document.SaveAsync(
            destination, cancellationToken: cancellation.Token));

        Assert.Equal(1, source.OpenCount);
        Assert.Equal(1, source.DisposeCount);
        Assert.Equal("keep existing destination", File.ReadAllText(destination));
        Assert.Equal(new[] { destination }, Directory.GetFileSystemEntries(_root));
    }

    [Fact]
    public void HtmlCopyRewritesCidAndKeepsRegularAttachmentBytes() {
        var document = CreateMessage("Invoice <2026>");
        document.Body.Html += "<script>alert(1)</script><img src=\"https://example.test/tracker.png\">";
        document.Body.Html += "<style>.banner{background-image:url(cid:logo)}</style>" +
            "<div style=\"background-image:url(cid:logo)\">Inline background</div>" +
            "<picture><source srcset=\"cid:logo 2x\"><img src=\"cid:logo\" srcset=\"cid:logo 1x, cid:logo 2x\"></picture>" +
            "<img src=\"data:image/png;base64,iVBORw0KGgo=\">";
        document.AddAttachment(new EmailAttachment { FileName = "unseen.png", ContentType = "image/png", ContentId = "unseen", IsInline = true, Content = new byte[] { 4 }, Length = 1 });
        string path = Path.Combine(_root, "message.html");
        EmailHtmlExportReport result = document.SaveAsHtml(path, new EmailHtmlExportOptions { IncludeAttachments = true });
        string html = File.ReadAllText(path);
        // The list has what the body does not show.
        Assert.Contains(">unseen.png</a>", html);
        Assert.DoesNotContain(">logo.png</a>", html);
        Assert.DoesNotContain("cid:logo", html);
        Assert.DoesNotContain("<script", html, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("https://example.test/tracker.png", html);
        Assert.Contains("Invoice &lt;2026&gt;", html);
        Assert.Contains("Attachments", html);
        Assert.Contains("invoice.bin", html);
        Assert.NotNull(result.AssetsDirectory);
        Assert.Contains("background-image:url(", html);
        Assert.Contains("srcset=\"message.assets-", html);
        Assert.Contains("data:image/png;base64,iVBORw0KGgo=", html);
        Assert.DoesNotContain(result.Diagnostics, d => d.Code == "EMAIL_HTML_RESOURCE_UNRESOLVED");
        Assert.Equal(3, result.Extraction!.Entries.Count);
        Assert.Contains(result.Extraction.Entries, e => e.OriginalName == "invoice.bin" &&
            File.ReadAllBytes(e.OutputPath!).SequenceEqual(new byte[] { 1, 2, 3 }));
        Assert.Throws<IOException>(() => document.SaveAsHtml(path, new EmailHtmlExportOptions { FileConflict = OfficeFileConflictPolicy.Fail }));
        string firstAssets = result.AssetsDirectory!;
        EmailHtmlExportReport replacement = document.SaveAsHtml(path);
        Assert.NotEqual(firstAssets, replacement.AssetsDirectory);
        Assert.True(Directory.Exists(firstAssets));
        Assert.Equal(Path.GetFullPath(path), replacement.OutputPath);
        Assert.Throws<ArgumentException>(() => document.SaveAsHtml(new MemoryStream(), new EmailHtmlExportOptions { IncludeAttachments = true }));
    }

    [Theory]
    [InlineData(EmailFileFormat.Eml)]
    [InlineData(EmailFileFormat.OutlookMsg)]
    public void HtmlContentEmbedsCidImagesAsDataUrisInMemory(EmailFileFormat format) {
        var source = CreateMessage("Invoice <2026>");
        source.AddRecipient(new EmailRecipient(EmailRecipientKind.Cc, new EmailAddress("carol@example.test", "Carol")));
        source.Attachments[0].ContentId = "<LOGO>";
        source.Body.Html += "<script>alert(1)</script><img src=\"https://example.test/tracker.png\">" +
            "<div style=\"background-image:url(cid:logo)\">Inline background</div>" +
            "<img srcset=\"cid:logo 1x, cid:logo 2x\"><p>Résumé \U0001f642</p>";
        using var stream = new MemoryStream();
        Assert.False(source.Save(stream, new EmailSaveOptions { Format = format }).HasErrors);
        stream.Position = 0;
        EmailDocument document = EmailDocument.Load(stream);
        string? authoredHtml = document.Body.Html;
        string[] authoredAttachmentIdentities = document.Attachments.Select(a =>
            a.FileName + "|" + a.ContentId + "|" + a.ContentType + "|" + a.Length).ToArray();

        OfficeConversionReport? report = null;
        string html = document.ToHtml(new EmailHtmlExportOptions { OnReport = r => report = r });

        Assert.Equal(authoredHtml, document.Body.Html);
        Assert.Equal(authoredAttachmentIdentities, document.Attachments.Select(a =>
            a.FileName + "|" + a.ContentId + "|" + a.ContentType + "|" + a.Length).ToArray());
        string png = Convert.ToBase64String(source.Attachments[0].Content!);
        Assert.Contains("<img src=\"data:image/png;base64," + png + "\"", html);
        Assert.Contains("background-image:url(&quot;data:image/png;base64," + png + "&quot;)", html);
        Assert.Contains("srcset=\"data:image/png;base64," + png + " 1x, data:image/png;base64," + png + " 2x\"", html);
        Assert.Contains("Résumé \U0001f642", html);
        Assert.DoesNotContain("cid:", html, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("<script", html, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("https://example.test/tracker.png", html);
        Assert.Contains("http-equiv=\"Content-Security-Policy\"", html);
        Assert.Contains("<h1>Invoice &lt;2026&gt;</h1>", html);
        Assert.Contains("From: Alice &lt;alice@example.test&gt;", html);
        Assert.Contains("Date: Thursday, 1 October 2026 12:00 +00:00", html);
        Assert.Contains("To: bob@example.test", html);
        Assert.Contains("Cc: Carol &lt;carol@example.test&gt;", html);
        Assert.DoesNotContain("invoice.bin", html);
        Assert.DoesNotContain(report!.Diagnostics, _ => _.Code == "EMAIL_HTML_RESOURCE_UNRESOLVED");

        using var output = new MemoryStream();
        document.SaveAsHtml(output);
        Assert.True(output.CanWrite);
        Assert.Equal(new UTF8Encoding(false).GetBytes(html), output.ToArray());
    }

    [Fact]
    public void HtmlContentReadsReferencedResourcesOnceAndClosesTheirStreams() {
        var document = CreateMessage("Repeated inline image");
        var inline = new ObservedContentSource(document.Attachments[0].Content!);
        var regular = new ObservedContentSource(new byte[] { 1, 2, 3 });
        document.Attachments[0].Content = null;
        document.Attachments[0].ContentSource = inline;
        document.Attachments[1].Content = null;
        document.Attachments[1].ContentSource = regular;
        document.Body.Html += "<img srcset=\"cid:logo 1x, cid:logo 2x\">" +
            "<div style=\"background-image:url(cid:logo)\"></div>";

        using var reused = new MemoryStream();
        reused.Write(new byte[100_000], 0, 100_000);
        document.SaveAsHtml(reused);

        string html = Encoding.UTF8.GetString(reused.ToArray());
        Assert.StartsWith("<!doctype html>", html);
        Assert.Contains("data:image/png;base64,", html);
        Assert.DoesNotContain("cid:", html, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(1, inline.OpenCount);
        Assert.Equal(1, inline.DisposeCount);
        Assert.Equal(0, regular.OpenCount);
    }

    [Fact]
    public void HtmlListsTheDetailsOfAppointmentsTasksAndContacts() {
        var start = new DateTimeOffset(2026, 3, 5, 9, 30, 0, TimeSpan.FromHours(1));
        string appointment = EmailDocument.Create().OutlookItemKind(OutlookItemKind.Appointment).Subject("Review")
            .Appointment(new OutlookAppointment { Start = start, End = start.AddHours(1), Location = "Room <1>" }).ToHtml();
        Assert.Contains("Thursday, 5 March 2026 09:30 +01:00", System.Net.WebUtility.HtmlDecode(appointment));
        Assert.Contains("Thursday, 5 March 2026 10:30 +01:00", System.Net.WebUtility.HtmlDecode(appointment));
        Assert.Contains("Room &lt;1&gt;", appointment);

        var midnight = new DateTimeOffset(2026, 3, 5, 0, 0, 0, TimeSpan.Zero);
        string allDay = EmailDocument.Create().OutlookItemKind(OutlookItemKind.Appointment).Subject("Holiday")
            .Appointment(new OutlookAppointment { Start = midnight, End = midnight.AddDays(2), IsAllDay = true }).ToHtml();
        Assert.Contains("Friday, 6 March 2026", allDay);
        Assert.DoesNotContain("Saturday, 7 March 2026", allDay);

        string task = EmailDocument.Create().OutlookItemKind(OutlookItemKind.Task).Subject("Write")
            .Task(new OutlookTask { Due = midnight, Status = 1 }).ToHtml();
        Assert.Contains("Thursday, 5 March 2026", task);

        var contact = new OutlookContact { DisplayName = "Ada Lovelace", CompanyName = "Engines", Birthday = new DateTimeOffset(1604, 5, 6, 0, 0, 0, TimeSpan.Zero) };
        contact.Email1.Address = "ada@example.com";
        contact.Phones.Mobile = "+44 20 0000 0000";
        contact.HomeAddress.City = "London";
        string card = System.Net.WebUtility.HtmlDecode(EmailDocument.Create().OutlookItemKind(OutlookItemKind.Contact).Subject("Ada Lovelace").Contact(contact).ToHtml());
        Assert.All(new[] { "ada@example.com", "+44 20 0000 0000", "London", "Engines", "6 May" }, value => Assert.Contains(value, card));
        Assert.DoesNotContain("1604", card);
    }

    // An all-day item starts and ends at midnight in its time zone. The zone is its hours from UTC, Warsaw, where summer
    // time starts on 29 March 2026, or a definition that cannot be read.
    [Theory]
    [InlineData("Warsaw", "2026-12-23T23:00Z", "2026-12-24T23:00Z", "Thursday, 24 December 2026", "Thursday, 24 December 2026")]
    [InlineData("Warsaw", "2026-03-27T23:00Z", "2026-03-29T22:00Z", "Saturday, 28 March 2026", "Sunday, 29 March 2026")]
    [InlineData("13", "2026-12-23T11:00Z", "2026-12-25T11:00Z", "Thursday, 24 December 2026", "Friday, 25 December 2026")]
    [InlineData("-8", "2026-12-24T08:00Z", "2026-12-25T08:00Z", "Thursday, 24 December 2026", "Thursday, 24 December 2026")]
    [InlineData("", "2026-12-23T23:00Z", "2026-12-24T23:00Z", "Thursday, 24 December 2026", "Thursday, 24 December 2026")]
    [InlineData("", "2026-12-24T00:00+13:00", "2026-12-25T00:00+13:00", "Thursday, 24 December 2026", "Thursday, 24 December 2026")]
    [InlineData("unreadable", "2026-12-23T11:00Z", "2026-12-24T11:00Z", "Wednesday, 23 December 2026 11:00 +00:00", "Thursday, 24 December 2026 11:00 +00:00")]
    [InlineData("1", "2026-12-23T11:00Z", "2026-12-24T11:00Z", "Wednesday, 23 December 2026 11:00 +00:00", "Thursday, 24 December 2026 11:00 +00:00")]
    public void HtmlShowsTheDaysThatAnAllDayItemHasInItsTimeZone(string zone, string start, string end, string first, string last) {
        foreach (string source in new[] { "definition", "old rule", "series" }) {
            var appointment = new OutlookAppointment { IsAllDay = true,
                Start = DateTimeOffset.Parse(start, System.Globalization.CultureInfo.InvariantCulture), End = DateTimeOffset.Parse(end, System.Globalization.CultureInfo.InvariantCulture) };
            if (zone == "unreadable") {
                if (source == "definition") appointment.StartTimeZoneDefinition = new byte[] { 1, 2, 3 };
                else if (source == "old rule") appointment.TimeZoneStructure = new byte[] { 1, 2, 3 };
                else appointment.RecurrenceTimeZoneDefinition = new byte[] { 1, 2, 3 };
            } else if (zone.Length > 0) {
                var rule = new OutlookTimeZoneRule { EffectiveYear = 1601, Flags = 2,
                    BiasMinutes = zone == "Warsaw" ? -60 : -60 * int.Parse(zone, System.Globalization.CultureInfo.InvariantCulture) };
                if (zone == "Warsaw") {
                    rule.DaylightBiasMinutes = -60;
                    rule.DaylightTransition = new OutlookTimeZoneTransition(0, 3, 0, 5, 2, 0);
                    rule.StandardTransition = new OutlookTimeZoneTransition(0, 10, 0, 5, 3, 0);
                }
                var definition = new OutlookTimeZoneDefinition { KeyName = "Zone " + zone };
                definition.Rules.Add(rule);
                if (source == "definition") appointment.StartTimeZone = appointment.EndTimeZone = definition;
                else if (source == "old rule") appointment.LegacyTimeZone = new OutlookTimeZoneStructure { Rule = rule };
                else appointment.RecurrenceTimeZone = definition;
            }
            EmailDocument document = EmailDocument.Create().OutlookItemKind(OutlookItemKind.Appointment).Subject("Holiday").Appointment(appointment);
            EmailDocument stored = EmailDocument.Load(document.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg, LossPolicy = OfficeLossPolicy.Report }));

            // The fields without the markup between a name and its value.
            foreach (EmailDocument item in new[] { document, stored }) {
                if (ReferenceEquals(item, stored) && start.EndsWith("+13:00", StringComparison.Ordinal)) continue; // The file keeps only the instant.
                string text = System.Text.RegularExpressions.Regex.Replace(System.Net.WebUtility.HtmlDecode(item.ToHtml()), "<[^>]*>|\\s+", " ");
                text = System.Text.RegularExpressions.Regex.Replace(text, " +", " ");
                Assert.Contains("Start: " + first + " End: " + last + " All day", text, StringComparison.Ordinal);
            }
        }
    }

    [Fact]
    public void HtmlMessageDateUsesTheDayAndMonthNamesOfTheCulture() {
        var document = CreateMessage("Dated");
        document.Date = new DateTimeOffset(2026, 3, 5, 9, 30, 0, TimeSpan.Zero);

        Assert.Contains("Thursday, 5 March 2026", document.ToHtml(), StringComparison.Ordinal);
        Assert.Contains("Donnerstag, 5 März 2026", System.Net.WebUtility.HtmlDecode(document.ToHtml(new EmailHtmlExportOptions {
            Culture = System.Globalization.CultureInfo.GetCultureInfo("de-DE")
        })), StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlContentEncodesActualBytesWhenDeclaredLengthOverstatesContent() {
        var document = CreateMessage("Declared metadata");
        byte[] bytes = document.Attachments[0].Content!;
        var contentSource = new ObservedContentSource(bytes);
        document.Attachments[0].Content = null;
        document.Attachments[0].ContentSource = contentSource;
        document.Attachments[0].Length = 64L * 1024 * 1024;

        string html = document.ToHtml();

        Assert.Contains("data:image/png;base64," + Convert.ToBase64String(bytes), html);
        Assert.Equal(1, contentSource.OpenCount);
        Assert.Equal(1, contentSource.DisposeCount);
        Assert.Equal(64L * 1024 * 1024, document.Attachments[0].Length);
    }

    [Fact]
    public void FlatExtractionPrefixesPreventDifferentMessagesFromColliding() {
        string destination = Path.Combine(_root, "flat");
        var document = CreateMessage("Invoice");
        var first = document.ExtractAttachments(destination,
            new EmailAttachmentExtractionOptions { SelectedAttachmentIndexes = new[] { 1 }, FileNamePrefix = "first" });
        var second = document.ExtractAttachments(destination,
            new EmailAttachmentExtractionOptions { SelectedAttachmentIndexes = new[] { 1 }, FileNamePrefix = "second" });
        Assert.NotNull(Assert.Single(first.Entries).OutputPath);
        Assert.NotNull(Assert.Single(second.Entries).OutputPath);
        Assert.NotEqual(first.Entries[0].OutputPath, second.Entries[0].OutputPath);
    }

    [Fact]
    public void FlatNamesRetainIdentityAndFitPortableAtomicSegmentBounds() {
        string destination = Path.Combine(_root, "long-flat");
        var document = CreateMessage(new string('S', 110));
        document.Attachments[1].FileName = new string('\u754c', 90) + ".bin";
        string prefix = new string('S', 100);
        var firstFile = Assert.Single(document.ExtractAttachments(destination, new EmailAttachmentExtractionOptions {
            SelectedAttachmentIndexes = new[] { 1 }, FileNamePrefix = prefix + "-first" }).Entries);
        var secondFile = Assert.Single(document.ExtractAttachments(destination, new EmailAttachmentExtractionOptions {
            SelectedAttachmentIndexes = new[] { 1 }, FileNamePrefix = prefix + "-second" }).Entries);
        Assert.NotNull(firstFile.OutputPath);
        Assert.NotNull(secondFile.OutputPath);
        Assert.NotEqual(firstFile.OutputPath, secondFile.OutputPath);
        Assert.All(new[] { firstFile, secondFile }, entry => {
            string name = Path.GetFileName(entry.OutputPath!);
            Assert.True(System.Text.Encoding.UTF8.GetByteCount(name) <= 218);
            Assert.EndsWith(".bin", name);
            Assert.Equal(new byte[] { 1, 2, 3 }, File.ReadAllBytes(entry.OutputPath!));
        });
    }

    [Fact]
    public void ExtractionTreatsAttachmentNamesAsTextOnEveryRuntime() {
        var document = CreateMessage("Untrusted names");
        document.Attachments[1].FileName = "<invoice>\"\0.bin";
        var entry = Assert.Single(document.ExtractAttachments(Path.Combine(_root, "unsafe-names"),
            new EmailAttachmentExtractionOptions { SelectedAttachmentIndexes = new[] { 1 }, FileNamePrefix = "message" }).Entries);
        Assert.NotNull(entry.OutputPath);
        Assert.Equal(new byte[] { 1, 2, 3 }, File.ReadAllBytes(entry.OutputPath!));
        Assert.EndsWith(".bin", entry.OutputPath);
        Assert.Equal("<invoice>\"\0.bin", entry.OriginalName);
    }

    private sealed class ObservedContentSource : IEmailContentSource {
        private readonly byte[] _bytes;
        private readonly Action? _onOpen;
        internal ObservedContentSource(byte[] bytes, Action? onOpen = null) {
            _bytes = bytes;
            _onOpen = onOpen;
        }
        public long? Length => _bytes.LongLength;
        internal int OpenCount { get; private set; }
        internal int DisposeCount { get; private set; }
        public Stream OpenRead() {
            OpenCount++;
            _onOpen?.Invoke();
            return new ObservedStream(_bytes, () => DisposeCount++);
        }
        public Task<Stream> OpenReadAsync(CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            return Task.FromResult(OpenRead());
        }
        private sealed class ObservedStream : MemoryStream {
            private readonly Action _closed;
            private bool _disposed;
            internal ObservedStream(byte[] bytes, Action closed) : base(bytes, writable: false) { _closed = closed; }
            protected override void Dispose(bool disposing) {
                if (disposing && !_disposed) { _disposed = true; _closed(); }
                base.Dispose(disposing);
            }
        }
    }

    private static EmailDocument CreateMessage(string subject) {
        var document = EmailDocument.Create()
.Subject(subject)
.From(new EmailAddress("alice@example.test", "Alice"))
            .Date(new DateTimeOffset(2026, 10, 1, 12, 0, 0, TimeSpan.Zero))
.MessageId("invoice@example.test");
        document.AddRecipient(new EmailRecipient(EmailRecipientKind.To, new EmailAddress("bob@example.test")));
        document.Body.Text = "Invoice body";
        document.Body.Html = "<p>Invoice body</p><img src=\"cid:logo\">";
        byte[] png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jf0sAAAAASUVORK5CYII=");
        document.AddAttachment(new EmailAttachment { FileName = "logo.png", ContentType = "image/png", ContentId = "logo", IsInline = true, Content = png, Length = png.Length });
        document.AddAttachment(new EmailAttachment { FileName = "invoice.bin", ContentType = "application/octet-stream", Content = new byte[] { 1, 2, 3 }, Length = 3 });
        return document;
    }
}

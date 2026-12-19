using OfficeIMO.Email;
using System.Reflection;

namespace OfficeIMO.Email.Store.Tests;

public sealed class EmailStoreReminderQueueTests {
    [Fact]
    public void ExcludedFoldersDoNotConsumeTheEligibleItemScanBound() {
        var backend = new ExcludedFoldersFirstBackend();
        using EmailStoreSession session = CreateSession(backend);
        var options = new EmailStoreReminderQueryOptions {
            AsOf = new DateTimeOffset(2026, 7, 19, 0, 0, 0, TimeSpan.Zero),
            MaxItemsScanned = 1
        };

        EmailStoreReminderQueue queue = session.GetReminders(options);

        EmailStoreReminderQueueItem item = Assert.Single(queue.Items);
        Assert.Equal("included", item.Reference.Id.Value);
        Assert.Equal(1, queue.ScannedItems);
        Assert.Equal(2, queue.ExcludedFolders);
        Assert.True(queue.IsComplete);
        Assert.Equal(new[] { "included" }, backend.ReadItemIds);
    }

    [Fact]
    public void ExplicitlyIncludedReminderFoldersConsumeTheSharedScanBound() {
        var backend = new ExcludedFoldersFirstBackend();
        using EmailStoreSession session = CreateSession(backend);
        var options = new EmailStoreReminderQueryOptions {
            IncludeExcludedFolders = true,
            AsOf = new DateTimeOffset(2026, 7, 19, 0, 0, 0, TimeSpan.Zero),
            MaxItemsScanned = 1
        };

        EmailStoreReminderQueue queue = session.GetReminders(options);

        Assert.Equal("excluded-draft", Assert.Single(queue.Items).Reference.Id.Value);
        Assert.Equal(1, queue.ScannedItems);
        Assert.Equal(0, queue.ExcludedFolders);
        Assert.False(queue.IsComplete);
        Assert.Contains(queue.Diagnostics, diagnostic =>
            diagnostic.Code == "EMAIL_STORE_REMINDER_SCAN_LIMIT");
        Assert.Equal(new[] { "excluded-draft" }, backend.ReadItemIds);
    }

    [Fact]
    public void ExactResultBoundRemainsCompleteWhenNoAdditionalReminderExists() {
        var backend = new ExcludedFoldersFirstBackend(includeExtraReference: true);
        using EmailStoreSession session = CreateSession(backend);
        var options = new EmailStoreReminderQueryOptions { MaxResults = 1 };

        EmailStoreReminderQueue queue = session.GetReminders(options);

        Assert.Equal("included", Assert.Single(queue.Items).Reference.Id.Value);
        Assert.True(queue.IsComplete);
        Assert.Equal(2, queue.ScannedItems);
        Assert.DoesNotContain(queue.Diagnostics, diagnostic =>
            diagnostic.Code == "EMAIL_STORE_REMINDER_RESULT_LIMIT");
        Assert.Equal(new[] { "included", "included-extra" }, backend.ReadItemIds);
    }

    [Fact]
    public void AdditionalReminderBeyondResultBoundMarksQueueIncomplete() {
        var backend = new ExcludedFoldersFirstBackend(
            includeExtraReference: true, additionalReminder: true);
        using EmailStoreSession session = CreateSession(backend);
        var options = new EmailStoreReminderQueryOptions { MaxResults = 1 };

        EmailStoreReminderQueue queue = session.GetReminders(options);

        Assert.Equal("included", Assert.Single(queue.Items).Reference.Id.Value);
        Assert.False(queue.IsComplete);
        Assert.Equal(2, queue.ScannedItems);
        Assert.Contains(queue.Diagnostics, diagnostic =>
            diagnostic.Code == "EMAIL_STORE_REMINDER_RESULT_LIMIT");
        Assert.Equal(new[] { "included", "included-extra" }, backend.ReadItemIds);
    }

    private static EmailStoreSession CreateSession(IEmailStoreSessionBackend backend) {
        ConstructorInfo? constructor = typeof(EmailStoreSession).GetConstructor(
            BindingFlags.Instance | BindingFlags.NonPublic,
            binder: null,
            new[] {
                typeof(Stream), typeof(bool), typeof(long), typeof(EmailStoreReaderOptions),
                typeof(IEmailStoreSessionBackend)
            },
            modifiers: null);
        Assert.NotNull(constructor);
        return (EmailStoreSession)constructor!.Invoke(new object[] {
            Stream.Null, true, 0L, EmailStoreReaderOptions.Defaults, backend
        });
    }

    private sealed class ExcludedFoldersFirstBackend : IEmailStoreSessionBackend {
        private readonly bool _includeExtraReference;
        private readonly bool _additionalReminder;
        private readonly EmailStoreFolderInfo[] _folders = {
            new EmailStoreFolderInfo("drafts", null, "Drafts",
                specialFolderKind: EmailStoreSpecialFolderKind.Drafts),
            new EmailStoreFolderInfo("junk", null, "Junk Email",
                specialFolderKind: EmailStoreSpecialFolderKind.JunkEmail),
            new EmailStoreFolderInfo("inbox", null, "Inbox",
                specialFolderKind: EmailStoreSpecialFolderKind.Inbox)
        };
        private readonly EmailStoreItemReference[] _references = {
            new EmailStoreItemReference("excluded-draft", "drafts", false, false),
            new EmailStoreItemReference("excluded-junk", "junk", false, false),
            new EmailStoreItemReference("included", "inbox", false, false),
            new EmailStoreItemReference("included-extra", "inbox", false, false)
        };
        private readonly List<string> _readItemIds = new List<string>();

        internal ExcludedFoldersFirstBackend(bool includeExtraReference = false,
            bool additionalReminder = false) {
            _includeExtraReference = includeExtraReference;
            _additionalReminder = additionalReminder;
        }

        public IReadOnlyList<string> ReadItemIds => _readItemIds;
        public EmailStoreFormat Format => EmailStoreFormat.Pst;
        public string? DisplayName => "Reminder test";
        public long SourceLength => 0;
        public IReadOnlyList<EmailStoreFolderInfo> Folders => _folders;
        public IReadOnlyList<EmailStoreDiagnostic> Diagnostics => Array.Empty<EmailStoreDiagnostic>();

        public IEnumerable<EmailStoreItemReference> EnumerateItems(
            EmailStoreEnumerationOptions options, CancellationToken cancellationToken) {
            IEnumerable<EmailStoreItemReference> selected = options.FolderId != null
                ? _references.Where(reference => string.Equals(
                    reference.FolderId.Value, options.FolderId?.Value, StringComparison.Ordinal))
                : _references;
            if (!_includeExtraReference)
                selected = selected.Where(reference => !string.Equals(
                    reference.Id.Value, "included-extra", StringComparison.Ordinal));
            foreach (EmailStoreItemReference reference in selected.Take(options.MaxItems)) {
                cancellationToken.ThrowIfCancellationRequested();
                yield return reference;
            }
        }

        public EmailStoreItemSummary ReadSummary(EmailStoreItemReference reference,
            CancellationToken cancellationToken) =>
            EmailStoreItemSummary.FromItem(ReadItem(
                reference, EmailStoreItemReadOptions.Defaults, cancellationToken));

        public EmailStoreItem ReadItem(EmailStoreItemReference reference,
            EmailStoreItemReadOptions options, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            _readItemIds.Add(reference.Id.Value);
            var signal = new DateTimeOffset(2026, 7, 20, 9, 0, 0, TimeSpan.Zero);
            var document = EmailDocument.Create().Subject(reference.Id.Value + " reminder");
            if (!string.Equals(reference.Id.Value, "included-extra", StringComparison.Ordinal) ||
                _additionalReminder) {
                document.MessageMetadata.Reminder.IsSet = true;
                document.MessageMetadata.Reminder.SignalTime = signal;
                document.Mapi.Set(MapiKnownProperties.PidLid.ReminderSet, true);
                document.Mapi.Set(MapiKnownProperties.PidLid.ReminderSignalTime, signal);
            }
            return new EmailStoreItem(reference.Id.Value, reference.FolderId.Value, document,
                loadedParts: options.Parts, format: Format);
        }

        public void Dispose() { }
    }
}

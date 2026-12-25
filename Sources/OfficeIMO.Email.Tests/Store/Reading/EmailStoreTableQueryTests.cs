using OfficeIMO.Email;

namespace OfficeIMO.Email.Store.Tests;

public sealed class EmailStoreTableQueryTests {
    [Fact]
    public void Typed_identifiers_reject_empty_values_and_compare_ordinally() {
        Assert.Throws<ArgumentException>(() => new EmailStoreFolderId(" "));
        Assert.Throws<ArgumentException>(() => new EmailStoreItemId(string.Empty));
        Assert.True(default(EmailStoreFolderId).IsEmpty);
        Assert.Throws<InvalidOperationException>(() => default(EmailStoreFolderId).Value);

        Assert.Equal(new EmailStoreFolderId("Inbox"), EmailStoreFolderId.Parse("Inbox"));
        Assert.NotEqual(new EmailStoreFolderId("Inbox"), new EmailStoreFolderId("inbox"));
        Assert.True(EmailStoreItemId.TryParse("42", out EmailStoreItemId itemId));
        Assert.Equal("42", itemId.Value);
    }

    [Fact]
    public void Folder_catalog_navigates_paths_descendants_and_special_folders() {
        using EmailStoreSession session = CreateSession(new TableBackend());
        EmailStoreFolderCatalog catalog = session.FolderCatalog;
        EmailStoreFolderInfo root = catalog.Get(new EmailStoreFolderId("root"));
        EmailStoreFolderInfo inbox = catalog.Get(new EmailStoreFolderId("inbox"));

        Assert.Equal(new[] { "root" }, catalog.Roots.Select(folder => folder.Id.Value));
        Assert.Equal(new[] { "inbox", "archive" }, catalog.GetChildren(root.Id).Select(folder => folder.Id.Value));
        Assert.Equal(new[] { "root", "inbox", "projects" },
            catalog.GetPath(new EmailStoreFolderId("projects")).Select(folder => folder.Id.Value));
        Assert.Equal(new[] { "inbox", "archive", "projects" },
            catalog.GetDescendants(root.Id).Select(folder => folder.Id.Value));
        Assert.Same(inbox, catalog.FindSpecialFolder(EmailStoreSpecialFolderKind.Inbox));
        Assert.Empty(catalog.FindSpecialFolders(EmailStoreSpecialFolderKind.Drafts));
    }

    [Fact]
    public void Table_query_composes_typed_filter_projection_sort_and_keyset_pages() {
        var backend = new TableBackend();
        using EmailStoreSession session = CreateSession(backend);
        EmailStoreFilter filter = EmailStoreFields.Subject.Contains("alpha") &
            EmailStoreFields.IsRead.EqualTo(true);
        var query = new EmailStoreTableQuery(
            filter: filter,
            sorts: new[] {
                EmailStoreFields.ReceivedAt.Descending(),
                EmailStoreFields.Subject.Ascending()
            },
            projection: new EmailStoreProjection(EmailStoreFields.ItemId, EmailStoreFields.Subject),
            pageSize: 2,
            maxItemsScanned: 20);

        EmailStoreQueryPlan plan = query.Explain();
        EmailStoreTablePage first = session.SearchPage(query);

        Assert.Equal(EmailStoreFilterKind.And, plan.Filter.Kind);
        Assert.Equal(new[] { "item.subject", "item.isRead" },
            plan.Filter.Children.Select(child => child.Field!.Key));
        Assert.False(plan.ReadsItemPayloads);
        Assert.True(plan.MaterializesMatchesForSort);
        Assert.Equal(new[] { "item.receivedAt", "item.subject", "folder.id", "item.id" },
            plan.EffectiveSorts.Select(sort => sort.Field.Key));
        Assert.Equal(new[] { "alpha newest", "Alpha middle" },
            first.Rows.Select(row => row.Get(EmailStoreFields.Subject)));
        Assert.All(first.Rows, row => Assert.Equal(2, row.Values.Count));
        Assert.Throws<KeyNotFoundException>(() => first.Rows[0][EmailStoreFields.SentAt]);
        Assert.NotNull(first.NextToken);
        Assert.True(EmailStoreContinuationToken.TryParse(first.NextToken!.Value,
            out EmailStoreContinuationToken? parsed));

        backend.InsertNewerMatchingItem();
        EmailStoreTablePage second = session.SearchPage(query.ContinueFrom(parsed));

        Assert.Equal(new[] { "alpha oldest" }, second.Rows.Select(row => row.Get(EmailStoreFields.Subject)));
        Assert.Null(second.NextToken);
        Assert.DoesNotContain(second.Rows, row => row.Reference.Id.Value == "inserted-before-token");
        Assert.Equal(3, first.MatchesInScan);
        Assert.Equal(4, second.MatchesInScan);
    }

    [Theory]
    [InlineData("file")]
    [InlineData("stream")]
    [InlineData("snapshot")]
    public void Pages_of_a_query_scan_the_store_a_bounded_number_of_times(string source) {
        const int count = 60;
        string path = Path.Combine(Path.GetTempPath(), "officeimo-pages-" + Guid.NewGuid().ToString("N") + ".mbox");
        try {
            File.WriteAllText(path, string.Concat(Enumerable.Range(0, count).Select(index =>
                "From a@example.com Mon Jan  5 09:30:00 2026\nSubject: Message " + (index * 7 % count).ToString("00") + "\n\nBody\n\n")));
            using FileStream? stream = source == "stream" ? File.OpenRead(path) : null;
            using EmailStoreSession session = source switch {
                "file" => EmailStoreSession.Open(path),
                "stream" => EmailStoreSession.Open(stream!, "source.mbox"),
                _ => EmailStoreSession.OpenSnapshot(path)
            };
            int evaluated = 0;
            var counted = new EmailStoreField<bool>("test.counted", "Counted", _ => {
                evaluated++;
                return true;
            });
            var query = new EmailStoreTableQuery(filter: counted.EqualTo(true),
                sorts: new[] { EmailStoreFields.Subject.Ascending() }, pageSize: 7);
            var subjects = new List<string?>();

            EmailStoreTablePage page = session.SearchPage(query);
            while (true) {
                subjects.AddRange(page.Rows.Select(row => row.Get(EmailStoreFields.Subject)));
                Assert.Equal((count, count), (page.ItemsScanned, page.MatchesInScan));
                if (page.NextToken == null) break;
                page = session.SearchPage(query.ContinueFrom(page.NextToken));
            }

            Assert.Equal(Enumerable.Range(0, count).Select(index => "Message " + index.ToString("00")), subjects);
            Assert.InRange(evaluated, count, 2 * count);
        } finally { File.Delete(path); }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Kept_rows_are_not_returned_for_a_changed_source(bool changesFileTime) {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-pages-" + Guid.NewGuid().ToString("N") + ".mbox");
        try {
            byte[] mailbox = Encoding.ASCII.GetBytes(string.Concat(Enumerable.Range(0, 4).Select(index =>
                "From a@example.com Mon Jan  5 09:30:00 2026\nSubject: Message " + index + "\n\nBody\n\n")));
            File.WriteAllBytes(path, mailbox);
            DateTime written = File.GetLastWriteTimeUtc(path);
            // Shared for writing, so that this test can change it on Windows too.
            using EmailStoreSession session = EmailStoreSession.Open(
                new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite), "source.mbox", leaveOpen: false);
            var query = new EmailStoreTableQuery(sorts: new[] { EmailStoreFields.Subject.Ascending() }, pageSize: 1);
            EmailStoreTablePage page = session.SearchPage(query);
            page = session.SearchPage(query.ContinueFrom(page.NextToken));

            mailbox[mailbox.Length - 3] = (byte)'x';
            using (var output = new FileStream(path, FileMode.Open, FileAccess.Write, FileShare.ReadWrite)) output.Write(mailbox, 0, mailbox.Length);
            File.SetLastWriteTimeUtc(path, changesFileTime ? written.AddMinutes(1) : written);

            if (changesFileTime) {
                Assert.Throws<ArgumentException>(() => session.SearchPage(query.ContinueFrom(page.NextToken)));
                return;
            }
            // Without a new length or file time, the complete comparison at the last page finds the change.
            page = session.SearchPage(query.ContinueFrom(page.NextToken));
            Assert.Throws<InvalidOperationException>(() => session.SearchPage(query.ContinueFrom(page.NextToken)));
        } finally { File.Delete(path); }
    }

    [Fact]
    public void Continuation_is_bound_to_scope_filter_order_and_scan_bound() {
        using EmailStoreSession session = CreateSession(new TableBackend());
        var query = new EmailStoreTableQuery(
            filter: EmailStoreFields.Subject.Contains("alpha"),
            sorts: new[] { EmailStoreFields.Subject.Ascending() },
            pageSize: 1,
            maxItemsScanned: 10);
        EmailStoreContinuationToken token = Assert.IsType<EmailStoreContinuationToken>(session.SearchPage(query).NextToken);

        var differentFilter = new EmailStoreTableQuery(
            filter: EmailStoreFields.Subject.Contains("beta"),
            sorts: new[] { EmailStoreFields.Subject.Ascending() },
            continuationToken: token,
            pageSize: 1,
            maxItemsScanned: 10);

        Assert.Throws<ArgumentException>(() => session.SearchPage(differentFilter));
        Assert.False(EmailStoreContinuationToken.TryParse("not-a-token", out _));
    }

    [Fact]
    public void Table_query_reports_a_reached_scan_bound_without_claiming_a_next_page() {
        using EmailStoreSession session = CreateSession(new TableBackend());
        var query = new EmailStoreTableQuery(
            filter: EmailStoreFilter.All,
            sorts: new[] { EmailStoreFields.ItemId.Ascending() },
            maxItemsScanned: 2,
            pageSize: 10);

        EmailStoreTablePage page = session.SearchPage(query);

        Assert.Equal(2, page.ItemsScanned);
        Assert.Equal(2, page.Rows.Count);
        Assert.True(page.ScanLimitReached);
        Assert.Null(page.NextToken);
    }

    private static EmailStoreSession CreateSession(IEmailStoreSessionBackend backend) {
        System.Reflection.ConstructorInfo? constructor = typeof(EmailStoreSession).GetConstructor(
            System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic,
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

    private sealed class TableBackend : IEmailStoreSessionBackend {
        private readonly List<EmailStoreItemReference> _references;
        private readonly EmailStoreFolderInfo[] _folders = {
            new EmailStoreFolderInfo("root", null, "Root"),
            new EmailStoreFolderInfo("inbox", "root", "Inbox",
                specialFolderKind: EmailStoreSpecialFolderKind.Inbox,
                classificationSource: EmailStoreFolderClassificationSource.SourceIdentifier),
            new EmailStoreFolderInfo("archive", "root", "Archive"),
            new EmailStoreFolderInfo("projects", "inbox", "Projects")
        };

        internal TableBackend() {
            _references = new List<EmailStoreItemReference> {
                Reference("a", "inbox", "alpha oldest", 1, true),
                Reference("b", "inbox", "Beta", 6, false),
                Reference("c", "inbox", "Alpha middle", 3, true),
                Reference("d", "archive", "Gamma", 2, true),
                Reference("e", "projects", "alpha newest", 5, true),
                Reference("f", "archive", "Delta", 4, false)
            };
        }

        public EmailStoreFormat Format => EmailStoreFormat.Pst;
        public string? DisplayName => "Table test";
        public long SourceLength => 0;
        public IReadOnlyList<EmailStoreFolderInfo> Folders => _folders;
        public IReadOnlyList<EmailStoreDiagnostic> Diagnostics => Array.Empty<EmailStoreDiagnostic>();

        internal void InsertNewerMatchingItem() => _references.Insert(0,
            Reference("inserted-before-token", "inbox", "alpha inserted", 10, true));

        public IEnumerable<EmailStoreItemReference> EnumerateItems(
            EmailStoreEnumerationOptions options, CancellationToken cancellationToken) {
            IEnumerable<EmailStoreItemReference> selected = _references;
            if (options.FolderId is { } folderId) {
                var ids = new HashSet<string>(StringComparer.Ordinal) { folderId.Value };
                if (options.IncludeDescendants) {
                    bool changed;
                    do {
                        changed = false;
                        foreach (EmailStoreFolderInfo folder in _folders) {
                            if (folder.ParentId != null && ids.Contains(folder.ParentId?.Value) && ids.Add(folder.Id.Value)) changed = true;
                        }
                    } while (changed);
                }
                selected = selected.Where(reference => ids.Contains(reference.FolderId.Value));
            }
            foreach (EmailStoreItemReference reference in selected.Take(options.MaxItems)) {
                cancellationToken.ThrowIfCancellationRequested();
                yield return reference;
            }
        }

        public EmailStoreItemSummary ReadSummary(EmailStoreItemReference reference,
            CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            return reference.Summary!;
        }

        public EmailStoreItem ReadItem(EmailStoreItemReference reference,
            EmailStoreItemReadOptions options, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            throw new InvalidOperationException("A table query must not read complete items.");
        }

        public void Dispose() { }

        private static EmailStoreItemReference Reference(string id, string folderId,
            string subject, int day, bool isRead) {
            var document = EmailDocument.Create()
                .MessageClass("IPM.Note")
                .Subject(subject)
                .From(new EmailAddress(string.Concat(id, "@example.test"), id.ToUpperInvariant()))
                .Date(new DateTimeOffset(2026, 1, day, 9, 0, 0, TimeSpan.Zero))
                .ReceivedDate(new DateTimeOffset(2026, 1, day, 10, 0, 0, TimeSpan.Zero));
            var summary = new EmailStoreItemSummary(document, hasAttachments: false, isRead: isRead);
            return new EmailStoreItemReference(id, folderId, false, false, summary);
        }
    }
}

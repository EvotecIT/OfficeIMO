using OfficeIMO.Email.Store;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Email;

namespace OfficeIMO.Email.Tests;

public sealed partial class DbxStoreReaderTests {
    [Fact]
    public void ReadAllUsesBoundedSourceValidation() {
        byte[] database = CreateDatabase();
        Array.Resize(ref database, 1024 * 1024);
        using var input = new ObservedDbxStream(database);

        using EmailStore session = EmailStore.Open(input, "Inbox.dbx");
        input.ResetBytesRead();
        EmailStoreReadResult result = session.ReadAll();
        Assert.Equal(2, result.Store.Folders.Sum(folder => folder.Items.Count));
        Assert.InRange(input.BytesRead, 1, 3L * database.Length);
    }

    [Fact]
    public void ReadAllRejectsSameLengthChangesBeforeReturningAndInvalidatesRetainedAttachments() {
        byte[] database = CreateDatabase();
        using var input = new ObservedDbxStream(database);
        using EmailStore session = EmailStore.Open(input, "Inbox.dbx");
        EmailStoreItem first = session.ReadItem(session.EnumerateItems().First(),
            new EmailStoreItemReadOptions { PreferStreamingAttachmentContent = true });
        IEmailContentSource retained = Assert.IsAssignableFrom<IEmailContentSource>(
            Assert.Single(first.Document.Attachments).ContentSource);
        input.BeforeRead = position => {
            if (position != OtherMessage + 16) return;
            input.BeforeRead = null;
            database[database.Length - 1] ^= 1;
        };

        Assert.Throws<InvalidDataException>(() => session.ReadAll());
        Assert.Throws<ObjectDisposedException>(() => retained.OpenRead());
        Assert.Throws<InvalidDataException>(() => session.ReadAll());
    }

    [Fact]
    public void CanceledMaterializationReleasesTheBulkScopeForAnotherRead() {
        byte[] database = CreateDatabase();
        using var input = new ObservedDbxStream(database);
        using EmailStore session = EmailStore.Open(input, "Inbox.dbx");
        using var cancellation = new CancellationTokenSource();
        input.BeforeRead = position => {
            if (position != OtherMessage + 16) return;
            input.BeforeRead = null;
            cancellation.Cancel();
        };

        Assert.Throws<OperationCanceledException>(() => session.ReadAll(cancellation.Token));
        Assert.Equal(2, session.ReadAll().Store.Folders.Sum(folder => folder.Items.Count));
    }

    [Fact]
    public void LiveSearchRejectsSameLengthChangesBetweenSearches() {
        byte[] database = CreateDatabase();
        using var input = new MemoryStream(database);
        using EmailStore session = EmailStore.Open(input, "Inbox.dbx");
        Assert.Equal("Archived receipt", session.Search(new EmailStoreQuery()).Results[0].Summary.Subject);
        database[database.Length - 1] ^= 1;

        Assert.Throws<InvalidDataException>(() => session.Search(new EmailStoreQuery()));
    }

    [Fact]
    public void StreamedMatchesBeforeAnUnreadableItemAreDeliveredAndTheErrorStillSurfaces() {
        byte[] database = CreateDatabase();
        UInt32(database, OtherMessage, 0);
        using var input = new MemoryStream(database, writable: false);
        using EmailStore session = EmailStore.Open(input, "Inbox.dbx");

        using IEnumerator<EmailStoreSearchResult> matches = session.EnumerateMatches(new EmailStoreQuery()).GetEnumerator();
        Assert.True(matches.MoveNext());
        Assert.Equal("Archived receipt", matches.Current.Summary.Subject);
        Assert.Throws<InvalidDataException>(() => matches.MoveNext());
        Assert.Throws<InvalidDataException>(() => session.Search(new EmailStoreQuery { ContinueOnError = false }));
        EmailStoreSearchReport report = session.Search(new EmailStoreQuery());
        Assert.Equal("Archived receipt", Assert.Single(report.Results).Summary.Subject);
        Assert.Equal(1, report.ItemsSkipped);
        Assert.Equal("EMAIL_STORE_SEARCH_ITEM_SKIPPED", Assert.Single(report.Diagnostics).Code);

        Assert.Single(session.EnumerateMatches(new EmailStoreQuery { MaxResults = 1 }));
        Assert.Single(session.EnumerateMatches(new EmailStoreQuery { MaxItemsScanned = 1 }));
    }

    [Fact]
    public void ItemReaderReturnsMatchesBeforeAnUnreadableItem() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-dbx-item-reader-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            byte[] database = CreateDatabase();
            UInt32(database, OtherMessage, 0);
            string path = Path.Combine(root, "Inbox.dbx");
            File.WriteAllBytes(path, database);

            using (IEnumerator<ReaderEmailStoreItemResult> items = EmailStoreItemReader.Read(path,
                emailStoreOptions: new ReaderEmailStoreOptions {
                    Query = new EmailStoreQuery(), ContinueOnItemError = false
                }).GetEnumerator()) {
                Assert.True(items.MoveNext());
                Assert.Equal("Archived receipt", items.Current.Summary!.Subject);
                Assert.Throws<InvalidDataException>(() => items.MoveNext());
            }

            Assert.Single(EmailStoreItemReader.Read(path,
                emailStoreOptions: new ReaderEmailStoreOptions { Query = new EmailStoreQuery(), MaxItems = 1 }));
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Theory]
    [InlineData(FirstFragment, "Other message")]
    [InlineData(OtherMessage, "Archived receipt")]
    public void QueriedReadsReportAndSkipAnItemWhoseSummaryIsUnreadable(int damagedMessage, string readableSubject) {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-dbx-skipped-summary-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            byte[] database = CreateDatabase();
            UInt32(database, damagedMessage, 0);
            string path = Path.Combine(root, "Inbox.dbx");
            File.WriteAllBytes(path, database);
            var options = new ReaderEmailStoreOptions { Query = new EmailStoreQuery() };

            ReaderEmailStoreItemResult[] items = EmailStoreItemReader.Read(path, emailStoreOptions: options).ToArray();
            Assert.Equal(2, items.Length);
            Assert.Equal(readableSubject, Assert.Single(items, item => item.Succeeded).Summary!.Subject);
            ReaderEmailStoreItemResult skipped = Assert.Single(items, item => !item.Succeeded);
            Assert.Null(skipped.Summary);
            Assert.Contains(skipped.ItemDiagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_READER_ITEM_SKIPPED");

            OfficeDocumentReadResult document = new OfficeDocumentReaderBuilder()
                .AddEmailStoreHandler(options).Build().ReadDocument(path);
            Assert.Contains(document.Chunks, chunk => chunk.Text.Contains(readableSubject));
            Assert.Single(document.Diagnostics, diagnostic => diagnostic.Code == "EMAIL_STORE_READER_ITEM_SKIPPED");

            options.ContinueOnItemError = false;
            OfficeDocumentReader strict = new OfficeDocumentReaderBuilder().AddEmailStoreHandler(options).Build();
            Assert.Throws<InvalidDataException>(() => strict.ReadDocument(path));
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void SkippedItemsAreReturnedBeforeTheNextItemIsRead() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-dbx-skipped-stream-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            byte[] database = CreateDatabase();
            UInt32(database, FirstFragment, 0);
            UInt32(database, OtherMessage, 0);
            string path = Path.Combine(root, "Inbox.dbx");
            File.WriteAllBytes(path, database);
            using var cancellation = new CancellationTokenSource();

            using IEnumerator<ReaderEmailStoreItemResult> items = EmailStoreItemReader.Read(path,
                emailStoreOptions: new ReaderEmailStoreOptions { Query = new EmailStoreQuery() },
                cancellationToken: cancellation.Token).GetEnumerator();
            Assert.True(items.MoveNext());
            Assert.False(items.Current.Succeeded);
            cancellation.Cancel();
            Assert.ThrowsAny<OperationCanceledException>(() => items.MoveNext());
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void CatalogBulkReadIncludesEmptySiblingsAndReleasesCanceledScopes() {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-dbx-bulk-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            string catalogPath = Path.Combine(root, "Folders.dbx");
            string emptyPath = Path.Combine(root, "Empty.dbx");
            byte[] catalog = CreateFolderCatalog("Archive.dbx", "Empty.dbx");
            WriteFolderRecord(catalog, 0x2d00, 9, 1, 3, "Empty folder", "Empty.dbx");
            byte[] empty = CreateDatabase();
            UInt32(empty, 0xc4, 0);
            UInt32(empty, 0xe4, 0);
            File.WriteAllBytes(catalogPath, catalog);
            File.WriteAllBytes(Path.Combine(root, "Archive.dbx"), CreateDatabase());
            File.WriteAllBytes(emptyPath, empty);
            using EmailStore session = EmailStore.Open(catalogPath);
            Assert.Contains(session.Folders, folder => folder.Name == "Empty folder" && folder.ItemCount == 0);
            using (var cancellation = new CancellationTokenSource()) {
                using IDisposable canceledScope = Assert.IsAssignableFrom<IDisposable>(
                    session.BeginBulkRead(cancellation.Token));
                cancellation.Cancel();
                Assert.Throws<OperationCanceledException>(() => canceledScope.Dispose());
            }
            Assert.Equal(2, session.ReadAll().Store.Folders.Sum(folder => folder.Items.Count));
            EmailStoreItem first = session.ReadItem(session.EnumerateItems().First(),
                new EmailStoreItemReadOptions { PreferStreamingAttachmentContent = true });
            IEmailContentSource retained = Assert.IsAssignableFrom<IEmailContentSource>(
                Assert.Single(first.Document.Attachments).ContentSource);
            using IDisposable scope = Assert.IsAssignableFrom<IDisposable>(session.BeginBulkRead(CancellationToken.None));
            empty[empty.Length - 1] ^= 1;
            File.WriteAllBytes(emptyPath, empty);

            Assert.Throws<InvalidDataException>(() => scope.Dispose());
            Assert.Throws<ObjectDisposedException>(() => retained.OpenRead());
            Assert.Throws<InvalidDataException>(() => session.ReadAll());
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, recursive: true);
        }
    }

    [Theory]
    [InlineData(false, false, false)]
    [InlineData(true, false, false)]
    [InlineData(false, true, false)]
    [InlineData(true, true, false)]
    [InlineData(false, false, true)]
    [InlineData(true, false, true)]
    [InlineData(false, true, true)]
    [InlineData(true, true, true)]
    public void ContentSearchValidatesTerminalSourceAndReleasesDbxScopes(bool catalog, bool cancel,
        bool exhaustedResume) {
        byte[] database = CreateDatabase();
        byte[] empty = CreateDatabase();
        using var input = new ObservedDbxStream(database);
        string root = Path.Combine(Path.GetTempPath(), "officeimo-dbx-content-search-" + Guid.NewGuid().ToString("N"));
        string catalogPath = Path.Combine(root, "Folders.dbx");
        string emptyPath = Path.Combine(root, "Empty.dbx");
        try {
            if (catalog) {
                Directory.CreateDirectory(root);
                byte[] folders = CreateFolderCatalog("Archive.dbx", "Empty.dbx");
                WriteFolderRecord(folders, 0x2d00, 9, 1, 3, "Empty folder", "Empty.dbx");
                UInt32(empty, 0xc4, 0);
                UInt32(empty, 0xe4, 0);
                File.WriteAllBytes(catalogPath, folders);
                File.WriteAllBytes(Path.Combine(root, "Archive.dbx"), database);
                File.WriteAllBytes(emptyPath, empty);
            }
            using EmailStore session = catalog
                ? EmailStore.Open(catalogPath) : EmailStore.Open(input, "Inbox.dbx");
            EmailStoreItem first = session.ReadItem(session.EnumerateItems().First(),
                new EmailStoreItemReadOptions { PreferStreamingAttachmentContent = true });
            IEmailContentSource retained = Assert.IsAssignableFrom<IEmailContentSource>(
                Assert.Single(first.Document.Attachments).ContentSource);
            int tested = 0;
            Action? secondItemTested = null;
            var observed = new EmailStoreField<bool>("test.observed", "Observed", _ => {
                if (++tested == 2) secondItemTested?.Invoke();
                return true;
            });
            var query = new EmailStoreQuery {
                Terms = { "aaa", "Body" }, TextFields = EmailStoreTextFields.TextBody, MatchMode = EmailSearchMatchMode.AnyTerm,
                MaxItemsScanned = 10, MaxResults = 10, Filter = observed.EqualTo(true), Resumable = true
            };
            EmailStoreQuery retryQuery = query.Clone();
            if (exhaustedResume) query.ContinueFrom = EmailStoreSearchCheckpoint.AfterItem(
                new EmailStoreSearchPlan(query), 3, session.GetDurableSourceFingerprint());
            using var cancellation = new CancellationTokenSource();
            bool triggered = false;
            void Trigger() {
                triggered = true;
                if (cancel) cancellation.Cancel();
                else if (catalog) {
                    empty[empty.Length - 1] ^= 1;
                    File.WriteAllBytes(emptyPath, empty);
                } else database[database.Length - 1] ^= 1;
            }
            IProgress<OfficeProgress>? progress = null;
            if (exhaustedResume) progress = new ObservedSearchProgress(Trigger);
            else secondItemTested = Trigger;

            if (cancel) {
                Assert.Throws<OperationCanceledException>(() => session.Search(query, progress, cancellation.Token));
                Assert.True(triggered);
                EmailStoreSearchReport retry = session.Search(retryQuery);
                Assert.True(retry.IsComplete);
                Assert.Equal(new[] { "Archived receipt", "Other message" }, retry.Results.Select(result => result.Summary.Subject));
                using Stream content = retained.OpenRead();
                using var text = new StreamReader(content, Encoding.ASCII);
                Assert.Equal("proof bytes", text.ReadToEnd());
            } else {
                Assert.Throws<InvalidDataException>(() => session.Search(query, progress));
                Assert.True(triggered);
                Assert.Throws<ObjectDisposedException>(() => retained.OpenRead());
                Assert.Throws<InvalidDataException>(() => session.ReadAll());
            }
        } finally {
            if (Directory.Exists(root)) Directory.Delete(root, recursive: true);
        }
    }

    private sealed class ObservedSearchProgress : IProgress<OfficeProgress> {
        private readonly Action _report;
        internal ObservedSearchProgress(Action report) => _report = report;
        public void Report(OfficeProgress value) => _report();
    }

    private sealed class ObservedDbxStream : Stream {
        private readonly MemoryStream _source;

        internal ObservedDbxStream(byte[] bytes) { _source = new MemoryStream(bytes, writable: false); }
        internal long BytesRead { get; private set; }
        internal Action<long>? BeforeRead { get; set; }
        internal void ResetBytesRead() => BytesRead = 0;

        public override int Read(byte[] buffer, int offset, int count) {
            BeforeRead?.Invoke(Position);
            int read = _source.Read(buffer, offset, count);
            BytesRead += read;
            return read;
        }

#if !NETFRAMEWORK
        public override int Read(Span<byte> buffer) {
            BeforeRead?.Invoke(Position);
            int read = _source.Read(buffer);
            BytesRead += read;
            return read;
        }
#endif

        public override bool CanRead => true;
        public override bool CanSeek => true;
        public override bool CanWrite => false;
        public override long Length => _source.Length;
        public override long Position { get => _source.Position; set => _source.Position = value; }
        public override long Seek(long offset, SeekOrigin origin) => _source.Seek(offset, origin);
        public override void Flush() { }
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        protected override void Dispose(bool disposing) {
            if (disposing) _source.Dispose();
            base.Dispose(disposing);
        }
    }
}

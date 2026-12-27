using System.Security.Cryptography;

namespace OfficeIMO.Email.Tests;

public sealed class EmailAttachmentExtractionTests {
    [Theory]
    [InlineData("Quarterly report (final).pdf", "Quarterly report (final).pdf")]
    [InlineData("Zażółć 報告.docx", "Zażółć 報告.docx")]
    [InlineData("../../etc/pass:wd", "_.._etc_pass_wd")]
    [InlineData("C:\\Users\\ada\\report.pdf", "C_Users_ada_report.pdf")]
    [InlineData("aux.txt", "_aux.txt")]
    [InlineData("invoice\u202Efdp.exe", "invoice_fdp.exe")]
    [InlineData("report.pdf ", "report.pdf")]
    [InlineData("report.", "report")]
    [InlineData("nul.", "_nul")]
    [InlineData(null, "attachment")]
    public void OriginalNamesStayRecognizableAndSafe(string? name, string expected) {
        InDirectory(root => {
            var document = EmailDocument.Create();
            document.AddAttachment(new EmailAttachment { FileName = name, Content = new byte[] { 1 } });
            var entry = Assert.Single(document.ExtractAttachments(root, new EmailAttachmentExtractionOptions { UseOriginalNames = true }).Entries);
            Assert.Equal(expected, Path.GetFileName(entry.OutputPath));
            Assert.Equal(expected, Path.GetFileName(Assert.Single(Directory.GetFiles(root))));
        });
    }

    [Fact]
    public void OriginalNamesThatAreTakenGetANumberAndNothingIsOverwritten() {
        InDirectory(root => {
            File.WriteAllText(Path.Combine(root, "report.pdf"), "existing");
            var nested = EmailDocument.Create().Subject("Release 1.5: notes");
            nested.AddAttachment(new byte[] { 3 }, "report.pdf");
            var document = EmailDocument.Create();
            document.AddAttachment(new byte[] { 1 }, "report.pdf");
            document.AddAttachment(new byte[] { 2 }, "REPORT.pdf");
            document.AddAttachment(new EmailAttachment { EmbeddedDocument = nested });
            document.AddAttachment(new byte[] { 4 }, new string('n', 400) + ".pdf");
            document.AddAttachment(new byte[] { 5 }, new string('n', 400) + ".pdf");
            var options = new EmailAttachmentExtractionOptions { UseOriginalNames = true, RecurseEmbeddedMessages = true };
            string[] names = document.ExtractAttachments(root, options).Entries.Select(entry => Path.GetFileName(entry.OutputPath)!).ToArray();
            Assert.Equal(new[] { "report (2).pdf", "REPORT (3).pdf", "Release 1.5_ notes.eml", "report (4).pdf" }, names.Take(4));
            Assert.EndsWith("n.pdf", names[4]);
            Assert.Equal(names[4].Replace(".pdf", " (2).pdf"), names[5]);
            Assert.All(names, name => Assert.True(File.Exists(Path.Combine(root, name))));
            Assert.Equal("existing", File.ReadAllText(Path.Combine(root, "report.pdf")));

            options.FileNamePrefix = "message 7";
            options.SelectedAttachmentIndexes = new[] { 0 };
            Assert.Equal("message 7-report.pdf", Path.GetFileName(Assert.Single(document.ExtractAttachments(root, options).Entries).OutputPath));
        });
    }

    [Fact]
    public void OriginalNamesThatOtherSystemsTreatAsEqualAreTaken() {
        const string composed = "Caf\u00E9.pdf";
        const string decomposed = "Cafe\u0301.pdf";
        InDirectory(root => {
            File.WriteAllText(Path.Combine(root, "Report.pdf"), "existing");
            File.WriteAllText(Path.Combine(root, decomposed), "existing");
            var document = EmailDocument.Create();
            document.AddAttachment(new byte[] { 1 }, "REPORT.PDF");
            document.AddAttachment(new byte[] { 2 }, composed);
            document.AddAttachment(new byte[] { 3 }, decomposed);
            string[] names = document.ExtractAttachments(root, new EmailAttachmentExtractionOptions { UseOriginalNames = true })
                .Entries.Select(entry => Path.GetFileName(entry.OutputPath)!).ToArray();
            Assert.Equal(new[] { "REPORT (2).PDF", "Caf\u00E9 (2).pdf", "Cafe\u0301 (3).pdf" }, names);
            Assert.Equal(5, Directory.GetFiles(root).Length);
        });
    }

    [Fact]
    public void AttachedMessageWithASignatureIsSavedWithItsOriginalBytes() {
        const string attached = "DKIM-Signature: v=1; d=example.test; b=AAAA\r\nfrom:  carl@example.test\r\nSubject: Inner\r\n\r\nInner text\r\n";
        InDirectory(root => {
            using EmailDocument document = EmailDocument.Load(EmailCompositionTests.MessageWithAttachedMessage(attached));
            EmailAttachmentExtractionEntry entry = Assert.Single(document.ExtractAttachments(root).Entries);
            Assert.Equal(attached, File.ReadAllText(entry.OutputPath!));
        });
    }

    [Theory]
    [InlineData(true, "cycle")]
    [InlineData(false, "MaxNestedMessageDepth")]
    public void CyclicOrVeryDeepAttachedMessageIsReportedAndNotSaved(bool cycle, string expected) {
        InDirectory(root => {
            var document = EmailDocument.Create();
            document.AddAttachment(new EmailAttachment { FileName = "inner.eml", Content = new byte[] { 1 }, EmbeddedDocument = EmailCompositionTests.CreateCyclicOrDeepMessage(cycle) });
            EmailAttachmentExtractionEntry entry = Assert.Single(document.ExtractAttachments(root).Entries);
            Assert.Null(entry.OutputPath);
            Assert.Contains(entry.Diagnostics, diagnostic => diagnostic.Message.Contains(expected));
            Assert.Empty(Directory.GetFiles(root));
        });
    }

    [Fact]
    public void EmbeddedExportsShareTheOperationWideAttachmentVisitBudget() {
        InDirectory(root => {
            var sources = new List<CountingSource>();
            var document = EmailDocument.Create();
            for (int message = 0; message < 8; message++) {
                var child = EmailDocument.Create();
                for (int index = 0; index < 2; index++) {
                    var source = new CountingSource(bytes: 0);
                    sources.Add(source);
                    child.AddAttachment(new EmailAttachment { ContentSource = source });
                }
                document.AddAttachment(new EmailAttachment { EmbeddedDocument = child });
            }
            var result = document.ExtractAttachments(root, new EmailAttachmentExtractionOptions { MaxAttachments = 7 });
            Assert.True(result.WasTruncated);
            Assert.True(result.Entries.Count <= 7);
            Assert.Equal(4, sources.Sum(source => source.OpenCount));
            Assert.All(sources.Skip(4), source => Assert.Equal(0, source.OpenCount));
            Assert.Equal(2, Directory.GetFiles(root).Length);
        });
    }

    [Fact]
    public void EmbeddedSerializationCannotResetTheDepthBudget() {
        InDirectory(root => {
            var source = new CountingSource(bytes: 0);
            var deep = EmailDocument.Create();
            deep.AddAttachment(new EmailAttachment { ContentSource = source });
            var nested = EmailDocument.Create();
            nested.AddAttachment(new EmailAttachment { EmbeddedDocument = deep });
            var document = EmailDocument.Create();
            document.AddAttachment(new EmailAttachment { EmbeddedDocument = nested });
            var result = document.ExtractAttachments(root, new EmailAttachmentExtractionOptions { MaxNestedMessageDepth = 1 });
            Assert.True(result.WasTruncated);
            Assert.Null(Assert.Single(result.Entries).OutputPath);
            Assert.Equal(0, source.OpenCount);
            Assert.Empty(Directory.GetFiles(root));
        });
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SynchronousExtractionDoesNotExposeBlockedCallerContextToAsyncSources(bool embedded) {
        InDirectory(root => {
            var source = new ContextAwareSource();
            var payload = EmailDocument.Create();
            payload.AddAttachment(new EmailAttachment { FileName = "content.bin", ContentSource = source });
            var document = payload;
            if (embedded) {
                document = EmailDocument.Create();
                document.AddAttachment(new EmailAttachment { EmbeddedDocument = payload });
            }
            var previous = SynchronizationContext.Current;
            EmailAttachmentExtractionResult result;
            try {
                SynchronizationContext.SetSynchronizationContext(new SynchronizationContext());
                result = document.ExtractAttachments(root);
            } finally { SynchronizationContext.SetSynchronizationContext(previous); }
            Assert.False(source.SawCallerContext);
            Assert.NotNull(Assert.Single(result.Entries).OutputPath);
            Assert.Equal(1, source.Opens);
        });
    }

    [Fact]
    public async Task AsyncEmbeddedExtractionReadsSourceOnceAndIncludesInputAndGeneratedBytes() {
        string root = Path.Combine(Path.GetTempPath(), "OfficeIMO.Email.AsyncExtraction.Tests." + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            var source = new CountingSource(bytes: 80, seekable: false);
            var nested = EmailDocument.Create().Subject("Source once");
            nested.AddAttachment(new EmailAttachment { FileName = "content.dat", ContentSource = source });
            var document = EmailDocument.Create();
            document.AddAttachment(new EmailAttachment { EmbeddedDocument = nested });
            var result = await document.ExtractAttachmentsAsync(root);
            var entry = Assert.Single(result.Entries);
            Assert.NotNull(entry.OutputPath);
            Assert.Equal(1, source.OpenCount);
            Assert.Equal(80, source.Stream!.BytesRead);
            Assert.Equal(80 + entry.BytesWritten, result.BytesRead);
            Assert.True(source.Stream.Disposed);
            using var read = new EmailDocumentReader().ReadDocument(entry.OutputPath!);
            Assert.Equal(new byte[80], Assert.Single(read.Document.Attachments).Content);
        } finally { Directory.Delete(root, true); }
    }

    [Fact]
    public void BlockedEmbeddedSignaturesDoNotOpenPayloadSources() {
        InDirectory(root => {
            var source = new CountingSource();
            var nested = EmailDocument.Create();
            nested.AddHeader(new EmailHeader("DKIM-Signature", "original"));
            nested.AddAttachment(new EmailAttachment { ContentSource = source });
            var document = EmailDocument.Create();
            document.AddAttachment(new EmailAttachment { EmbeddedDocument = nested });
            var refused = Assert.Throws<OfficeConversionException>(() =>
                document.ExtractAttachments(root, new EmailAttachmentExtractionOptions { LossPolicy = OfficeLossPolicy.Fail }));
            Assert.Contains("EMAIL_TRANSPORT_SIGNATURE_INVALIDATED", refused.Report.Diagnostics.Select(d => d.Code));
            Assert.Equal(0, source.OpenCount);
            Assert.Empty(Directory.GetFiles(root));

            var entry = Assert.Single(document.ExtractAttachments(root).Entries);
            Assert.DoesNotContain("DKIM-Signature", File.ReadAllText(entry.OutputPath!), StringComparison.Ordinal);
            Assert.Contains(entry.Diagnostics, d => d.Code == "EMAIL_TRANSPORT_SIGNATURE_INVALIDATED");
        });
    }
    [Fact]
    public void FailedEmbeddedPreparationAccountsSourceBytesAndStopsAggregateBudget() {
        InDirectory(root => {
            var first = new CountingSource(bytes: 20000, seekable: false);
            var second = new CountingSource(bytes: 20000, seekable: false);
            var document = EmailDocument.Create();
            foreach (var source in new[] { first, second }) {
                var nested = EmailDocument.Create();
                var payload = new EmailAttachment { ContentType = "multipart/mixed", ContentSource = source };
                payload.ContentTypeParameters["boundary"] = "retained";
                nested.AddAttachment(payload);
                document.AddAttachment(new EmailAttachment { EmbeddedDocument = nested });
            }
            var result = document.ExtractAttachments(root, new EmailAttachmentExtractionOptions { MaxAttachmentBytes = 4096, MaxOutputBytes = 4096 });
            Assert.True(result.WasTruncated);
            Assert.Single(result.Entries);
            Assert.Equal(4097, first.Stream!.BytesRead);
            Assert.True(first.Stream.Disposed);
            Assert.Null(second.Stream);
            Assert.Equal(4097, result.BytesRead);
            Assert.Empty(Directory.GetFiles(root));
        });
    }

    [Fact]
    public void EmbeddedPreparationCancellationWinsOverLimitFailureAndClosesSource() {
        InDirectory(root => {
            using var cancellation = new CancellationTokenSource();
            var source = new CountingSource(cancellation, bytes: 20000, seekable: false);
            var nested = EmailDocument.Create();
            var payload = new EmailAttachment { ContentType = "multipart/mixed", ContentSource = source };
            payload.ContentTypeParameters["boundary"] = "retained";
            nested.AddAttachment(payload);
            var document = EmailDocument.Create();
            document.AddAttachment(new EmailAttachment { EmbeddedDocument = nested });
            Assert.Throws<OperationCanceledException>(() => document.ExtractAttachments(root,
                new EmailAttachmentExtractionOptions { MaxAttachmentBytes = 4096 }, cancellation.Token));
            Assert.True(source.Stream!.Disposed);
            Assert.Equal(4097, source.Stream.BytesRead);
            Assert.Empty(Directory.GetFiles(root));
        });
    }
    [Fact]
    public void PortableNamesPreventTraversalCollisionsAndReservedNamesWithHashEvidence() {
        InDirectory(root => {
            var document = EmailDocument.Create();
            string[] names = { "../outside.txt", "CON", "same.txt", "same.txt", new string('\u4e2d', 250) + ".txt" };
            foreach (string name in names) document.AddAttachment(new EmailAttachment { FileName = name, Content = new byte[] { 1, 2, 3 } });
            var result = document.ExtractAttachments(root);
            Assert.False(result.WasTruncated);
            Assert.Equal(15, result.BytesRead);
            Assert.Equal(names.Length, result.Entries.Select(item => item.OutputPath).Distinct().Count());
            foreach (var entry in result.Entries) {
                // The extractor reports the resolved path, which can differ from root by a symbolic link (/var on macOS).
                Assert.True(File.Exists(Path.Combine(root, Path.GetFileName(entry.OutputPath)!)));
                Assert.True(Encoding.UTF8.GetByteCount(Path.GetFileName(entry.OutputPath)!) < 218);
                Assert.Equal(new byte[] { 1, 2, 3 }, File.ReadAllBytes(entry.OutputPath!));
                using var hash = SHA256.Create();
                Assert.Equal(BitConverter.ToString(hash.ComputeHash(new byte[] { 1, 2, 3 })).Replace("-", "").ToLowerInvariant(), entry.Sha256);
                Assert.Empty(entry.Diagnostics);
            }
            var second = document.ExtractAttachments(root);
            Assert.All(second.Entries, item => { Assert.Null(item.OutputPath); Assert.Contains(item.Diagnostics, d => d.Code == "EMAIL_EXTRACTION_FAILED"); });
            Assert.Equal(names.Length, Directory.GetFiles(root).Length);
        });
    }

    [Fact]
    public void EmbeddedMessagesReopenAndNestedPathsAreRecordedWithoutMutatingSource() {
        InDirectory(root => {
            var nested = EmailDocument.Create().Subject("Nested");
            nested.Body.Text = "Body";
            nested.AddAttachment(new EmailAttachment { FileName = "nested.txt", Content = Encoding.UTF8.GetBytes("payload") });
            var parent = EmailDocument.Create();
            parent.AddAttachment(new EmailAttachment { FileName = "original.msg", EmbeddedDocument = nested });
            var result = parent.ExtractAttachments(root, new EmailAttachmentExtractionOptions { RecurseEmbeddedMessages = true });
            Assert.Equal(new[] { "0", "0/0" }, result.Entries.Select(item => item.SourcePath));
            using var read = new EmailDocumentReader().ReadDocument(result.Entries[0].OutputPath!);
            Assert.Equal("Nested", read.Document.Subject);
            using var hash = SHA256.Create();
            Assert.Equal(BitConverter.ToString(hash.ComputeHash(File.ReadAllBytes(result.Entries[0].OutputPath!))).Replace("-", "").ToLowerInvariant(), result.Entries[0].Sha256);
            Assert.Equal("payload", File.ReadAllText(result.Entries[1].OutputPath!));
            Assert.Same(nested, parent.Attachments[0].EmbeddedDocument);
            Assert.Empty(Directory.GetFiles(root, ".officeimo-*"));
        });
    }

    [Fact]
    public void UnknownLengthSourceStopsAtBudgetAndDisposesWithoutCommittingPartialFile() {
        InDirectory(root => {
            var content = new CountingSource();
            var document = EmailDocument.Create();
            document.AddAttachment(new EmailAttachment { FileName = "large.dat", ContentSource = content });
            document.AddAttachment(new EmailAttachment { FileName = "later.dat", Content = new byte[] { 1 } });
            var result = document.ExtractAttachments(root, new EmailAttachmentExtractionOptions { MaxAttachmentBytes = 20, MaxOutputBytes = 20 });
            Assert.True(result.WasTruncated);
            Assert.Null(Assert.Single(result.Entries).OutputPath);
            Assert.Equal(21, result.BytesRead);
            Assert.Equal(21, content.Stream!.BytesRead);
            Assert.True(content.Stream.Disposed);
            Assert.Empty(Directory.GetFiles(root));
        });
    }

    [Fact]
    public void MissingLinkedAndHiddenContentIsVisibleAndDepthAndCountLimitsStopTraversal() {
        InDirectory(root => {
            var nested = EmailDocument.Create();
            nested.AddAttachment(new EmailAttachment { Content = new byte[] { 1 } });
            var document = EmailDocument.Create();
            document.AddAttachment(new EmailAttachment { LinkedPath = "must-not-open" });
            document.AddAttachment(new EmailAttachment { IsHidden = true, Content = new byte[] { 2 } });
            document.AddAttachment(new EmailAttachment { EmbeddedDocument = nested });
            var result = document.ExtractAttachments(root, new EmailAttachmentExtractionOptions { MaxNestedMessageDepth = 0, RecurseEmbeddedMessages = true });
            Assert.Equal(3, result.Entries.Count);
            Assert.Contains(result.Entries[0].Diagnostics, d => d.Code == "EMAIL_EXTRACTION_CONTENT_UNAVAILABLE");
            Assert.Contains(result.Entries[1].Diagnostics, d => d.Code == "EMAIL_EXTRACTION_SKIPPED");
            Assert.True(result.WasTruncated);
            Assert.Contains(result.Diagnostics, d => d.Code == "EMAIL_EXTRACTION_DEPTH");
            var limited = document.ExtractAttachments(root, new EmailAttachmentExtractionOptions { MaxAttachments = 1 });
            Assert.Single(limited.Entries);
            Assert.True(limited.WasTruncated);
        });
    }

    [Fact]
    public void CancellationCleansPartialOutputAndClosesContentSource() {
        InDirectory(root => {
            using var cancellation = new CancellationTokenSource();
            var content = new CountingSource(cancellation);
            var document = EmailDocument.Create();
            document.AddAttachment(new EmailAttachment { ContentSource = content });
            Assert.Throws<OperationCanceledException>(() => document.ExtractAttachments(root, cancellationToken: cancellation.Token));
            Assert.True(content.Stream!.Disposed);
            Assert.Empty(Directory.GetFiles(root));
        });
    }

    [Fact]
    public void HiddenEmbeddedMessageDoesNotLeakNestedAttachments() {
        InDirectory(root => {
            var hidden = EmailDocument.Create();
            hidden.AddAttachment(new EmailAttachment { Content = new byte[] { 1 } });
            var document = EmailDocument.Create();
            document.AddAttachment(new EmailAttachment { IsHidden = true, EmbeddedDocument = hidden });
            var result = document.ExtractAttachments(root, new EmailAttachmentExtractionOptions { RecurseEmbeddedMessages = true });
            Assert.Null(Assert.Single(result.Entries).OutputPath);
            Assert.Empty(Directory.GetFiles(root));
        });
    }

    private static void InDirectory(Action<string> action) {
        string root = Path.Combine(Path.GetTempPath(), "OfficeIMO.Email.Extraction.Tests." + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try { action(root); } finally { Directory.Delete(root, true); }
    }

    private sealed class ContextAwareSource : IEmailContentSource {
        public long? Length => null;
        public bool SawCallerContext { get; private set; }
        public int Opens { get; private set; }
        public Stream OpenRead() => new MemoryStream(new byte[] { 1, 2, 3 });
        public async Task<Stream> OpenReadAsync(CancellationToken cancellationToken = default) {
            SawCallerContext = SynchronizationContext.Current != null;
            // Fail deterministically instead of hanging the test on a blocked UI context.
            if (SawCallerContext) throw new InvalidOperationException("An awaited source would need the blocked caller context.");
            await Task.Yield();
            cancellationToken.ThrowIfCancellationRequested();
            Opens++;
            return OpenRead();
        }
    }

    private sealed class CountingSource : IEmailContentSource {
        private readonly CancellationTokenSource? _cancellation;
        private readonly int _bytes;
        private readonly bool _seekable;
        public CountingSource(CancellationTokenSource? cancellation = null, int bytes = 100, bool seekable = true) {
            _cancellation = cancellation; _bytes = bytes; _seekable = seekable;
        }
        public CountingStream? Stream { get; private set; }
        public int OpenCount { get; private set; }
        public long? Length => null;
        public Stream OpenRead() { OpenCount++; return Stream = new CountingStream(_cancellation, _bytes, _seekable); }
        public Task<Stream> OpenReadAsync(CancellationToken cancellationToken = default) => Task.FromResult(OpenRead());
    }

    private sealed class CountingStream : MemoryStream {
        private readonly CancellationTokenSource? _cancellation;
        private readonly bool _seekable;
        public CountingStream(CancellationTokenSource? cancellation, int bytes, bool seekable) : base(new byte[bytes]) {
            _cancellation = cancellation; _seekable = seekable;
        }
        public override bool CanSeek => _seekable;
        public int BytesRead { get; private set; }
        public bool Disposed { get; private set; }
        public override int Read(byte[] buffer, int offset, int count) {
            int read = base.Read(buffer, offset, count);
            BytesRead += read;
            _cancellation?.Cancel();
            return read;
        }
        public override Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            return Task.FromResult(Read(buffer, offset, count));
        }
        protected override void Dispose(bool disposing) { Disposed = true; base.Dispose(disposing); }
    }
}

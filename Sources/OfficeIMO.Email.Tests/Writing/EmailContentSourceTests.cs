using OfficeIMO.Email;
using Xunit;

namespace OfficeIMO.Email.Tests;

[Collection(EmailContentSourceMemoryCollection.Name)]
public sealed class EmailContentSourceTests {
    [Fact]
    public void Completed_writer_reports_serialization_time_attachment_loss() {
        var document = new EmailDocument { Subject = "Missing attachment content" };
        document.Attachments.Add(new EmailAttachment {
            FileName = "missing.bin",
            ContentType = "application/octet-stream",
            Length = 12
        });

        byte[] bytes = new EmailDocumentWriter().ToBytes(document, EmailFileFormat.Eml,
            out EmailWriteResult result);

        Assert.NotEmpty(bytes);
        Assert.True(result.HasErrors);
        Assert.Equal(EmailConversionLossDisposition.Accepted, result.LossDisposition);
        Assert.Throws<OfficeConversionException>(() => result.ThrowIfLoss());
    }

    [Theory]
    [InlineData(EmailFileFormat.Eml)]
    [InlineData(EmailFileFormat.OutlookMsg)]
    [InlineData(EmailFileFormat.Tnef)]
    public void WritersConsumeReopenableAttachmentSources(EmailFileFormat format) {
        byte[] payload = Encoding.UTF8.GetBytes("lazy attachment");
        var source = new CountingContentSource(payload);
        var document = new EmailDocument { Format = format, Subject = "lazy" };
        document.Attachments.Add(new EmailAttachment {
            FileName = "lazy.txt",
            ContentType = "text/plain",
            ContentSource = source,
            Length = payload.Length
        });

        byte[] artifact = new EmailDocumentWriter().ToBytes(document, format);
        if (format == EmailFileFormat.OutlookMsg) {
            Assert.True(OfficeIMO.Core.Internal.OfficeCompoundFileReader.TryRead(
                artifact, out OfficeIMO.Core.Internal.OfficeCompoundFile? compound, out string? compoundError),
                compoundError);
            Assert.True(compound!.Streams.ContainsKey(
                    "__attach_version1.0_#00000000/__substg1.0_37010102"),
                string.Join(" | ", compound.Streams.Keys));
        }
        EmailAttachment attachment = Assert.Single(new EmailDocumentReader().ReadDocument(artifact).Document.Attachments);

        Assert.Equal(payload, attachment.Content);
        Assert.Equal(1, source.OpenCount);
    }

    [Fact]
    public void BoundaryCollisionSearchIgnoresDecodedBytesOfBase64Attachments() {
        EmailDocument template = CreateBoundaryCollisionDocument();
        template.Attachments.Add(new EmailAttachment {
            FileName = "payload.bin",
            ContentType = "application/octet-stream",
            Content = Encoding.ASCII.GetBytes("placeholder")
        });
        string serialized = Encoding.ASCII.GetString(new EmailDocumentWriter().ToBytes(template, EmailFileFormat.Eml));
        const string boundaryMarker = "boundary=\"";
        int boundaryStart = serialized.IndexOf(boundaryMarker, StringComparison.Ordinal);
        Assert.True(boundaryStart >= 0);
        boundaryStart += boundaryMarker.Length;
        int boundaryEnd = serialized.IndexOf('"', boundaryStart);
        string prefix = serialized.Substring(boundaryStart, boundaryEnd - boundaryStart);

        var payload = new StringBuilder();
        payload.Append("--").Append(prefix).Append("\r\n");
        for (int attempt = 1; attempt < 256; attempt++) {
            payload.Append("--").Append(prefix).Append('_')
                .Append(attempt.ToString("x2", System.Globalization.CultureInfo.InvariantCulture))
                .Append("\r\n");
        }
        byte[] bytes = Encoding.ASCII.GetBytes(payload.ToString());
        var source = new CountingSeekableContentSource(bytes);
        EmailDocument document = CreateBoundaryCollisionDocument();
        document.Attachments.Add(new EmailAttachment {
            FileName = "payload.bin",
            ContentType = "application/octet-stream",
            ContentSource = source,
            Length = bytes.LongLength
        });

        byte[] artifact = new EmailDocumentWriter().ToBytes(document, EmailFileFormat.Eml);
        EmailAttachment attachment = Assert.Single(new EmailDocumentReader().ReadDocument(artifact).Document.Attachments);

        Assert.Equal(bytes, attachment.Content);
        Assert.Equal(1, source.OpenCount);
        Assert.Equal(bytes.LongLength, source.BytesRead);
    }

    [Fact]
    public void QuotedPrintablePayloadEscapesTheGeneratedBoundaryEqualsSign() {
        EmailDocument template = ReadQuotedPrintableBoundaryDocument("placeholder");
        string templateOutput = Encoding.ASCII.GetString(
            new EmailDocumentWriter().ToBytes(template, EmailFileFormat.Eml));
        const string boundaryMarker = "boundary=\"";
        int boundaryStart = templateOutput.IndexOf(boundaryMarker, StringComparison.Ordinal);
        Assert.True(boundaryStart >= 0);
        boundaryStart += boundaryMarker.Length;
        int boundaryEnd = templateOutput.IndexOf('"', boundaryStart);
        string boundary = templateOutput.Substring(boundaryStart, boundaryEnd - boundaryStart);
        string decodedMarker = "--" + boundary;

        EmailDocument document = ReadQuotedPrintableBoundaryDocument(
            decodedMarker.Replace("=", "=3D"));
        string serialized = Encoding.ASCII.GetString(
            new EmailDocumentWriter().ToBytes(document, EmailFileFormat.Eml));
        int regeneratedStart = serialized.IndexOf(boundaryMarker, StringComparison.Ordinal) + boundaryMarker.Length;
        string regeneratedBoundary = serialized.Substring(
            regeneratedStart,
            serialized.IndexOf('"', regeneratedStart) - regeneratedStart);
        EmailAttachment attachment = Assert.Single(
            new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(serialized)).Document.Attachments);

        Assert.Equal(boundary, regeneratedBoundary);
        Assert.Contains("--=3D_OfficeIMO_", serialized, StringComparison.Ordinal);
        Assert.Equal(decodedMarker, Encoding.ASCII.GetString(Assert.IsType<byte[]>(attachment.Content)).Trim());
    }

    [Fact]
    public async Task AttachmentCanOpenSourceSynchronouslyAndAsynchronously() {
        byte[] payload = new byte[] { 1, 2, 3 };
        var attachment = new EmailAttachment { ContentSource = new CountingContentSource(payload) };

        using Stream synchronous = attachment.OpenContentStream();
        using Stream asynchronous = await attachment.OpenContentStreamAsync();

        Assert.Equal(payload, ReadAll(synchronous));
        Assert.Equal(payload, ReadAll(asynchronous));
    }

    [Theory]
    [InlineData(EmailFileFormat.Eml)]
    [InlineData(EmailFileFormat.OutlookMsg)]
    [InlineData(EmailFileFormat.OutlookTemplate)]
    [InlineData(EmailFileFormat.Tnef)]
    public void WriteStreamsAttachmentContentIntoTheDestination(EmailFileFormat format) {
        const int payloadLength = 1024 * 1024 + 17;
        var source = new GeneratedContentSource(payloadLength, allowSynchronous: true);
        var document = CreateStreamingDocument(source, payloadLength, format);
        using var output = new GuardedWriteStream(maximumWriteSize: 128 * 1024);

        EmailWriteResult result = new EmailDocumentWriter().Write(document, output, format);
        EmailAttachment attachment = Assert.Single(new EmailDocumentReader().ReadDocument(output.ToArray()).Document.Attachments);

        Assert.False(result.HasErrors);
        Assert.Equal(EmailArtifactSourceSelection.Regenerated, result.SourceSelection);
        Assert.Equal(EmailAttachmentContentLifetime.OperationScoped, result.AttachmentContentLifetime);
        Assert.Equal(format, result.TargetFormat);
        Assert.Equal(payloadLength, attachment.Content!.Length);
        Assert.Equal(1, source.SynchronousOpenCount);
        Assert.True(source.MaximumSynchronousReadSize <= 81920);
        Assert.True(output.MaximumSynchronousWriteSize <= 81920);
    }

    [Theory]
    [InlineData(EmailFileFormat.Eml)]
    [InlineData(EmailFileFormat.OutlookMsg)]
    [InlineData(EmailFileFormat.OutlookTemplate)]
    [InlineData(EmailFileFormat.Tnef)]
    public async Task WriteAsyncUsesAsyncAttachmentAndDestinationIo(EmailFileFormat format) {
        const int payloadLength = 512 * 1024 + 11;
        var source = new GeneratedContentSource(payloadLength, allowSynchronous: false);
        var document = CreateStreamingDocument(source, payloadLength, format);
        using var output = new AsyncOnlyWriteStream();

        EmailWriteResult result = await new EmailDocumentWriter().WriteAsync(
            document, output, format);
        EmailAttachment attachment = Assert.Single(new EmailDocumentReader().ReadDocument(output.ToArray()).Document.Attachments);

        Assert.False(result.HasErrors);
        Assert.Equal(payloadLength, attachment.Content!.Length);
        Assert.Equal(0, source.SynchronousOpenCount);
        Assert.Equal(1, source.AsynchronousOpenCount);
        Assert.True(source.AsynchronousReadCount > 1);
        Assert.True(output.AsynchronousWriteCount > 1);
    }

    [Theory]
    [InlineData(EmailFileFormat.Eml)]
    [InlineData(EmailFileFormat.OutlookMsg)]
    [InlineData(EmailFileFormat.OutlookTemplate)]
    [InlineData(EmailFileFormat.Tnef)]
    public void DocumentSaveStreamsAttachmentContentIntoTheDestination(EmailFileFormat format) {
        const int payloadLength = 1024 * 1024 + 19;
        var source = new GeneratedContentSource(payloadLength, allowSynchronous: true);
        var document = CreateStreamingDocument(source, payloadLength, format);
        using var output = new GuardedWriteStream(maximumWriteSize: 128 * 1024);

        EmailWriteResult result = document.Save(output, new EmailSaveOptions { Format = format });
        EmailAttachment attachment = Assert.Single(new EmailDocumentReader().ReadDocument(output.ToArray()).Document.Attachments);

        Assert.False(result.HasErrors);
        Assert.Equal(result.BytesWritten, output.Length);
        Assert.Equal(payloadLength, attachment.Content!.Length);
        Assert.Equal(1, source.SynchronousOpenCount);
        Assert.True(source.MaximumSynchronousReadSize <= 81920);
        Assert.True(output.MaximumSynchronousWriteSize <= 81920);
    }

    [Theory]
    [InlineData(EmailFileFormat.Eml)]
    [InlineData(EmailFileFormat.OutlookMsg)]
    [InlineData(EmailFileFormat.OutlookTemplate)]
    [InlineData(EmailFileFormat.Tnef)]
    public async Task DocumentSaveAsyncUsesAsyncAttachmentAndDestinationIo(EmailFileFormat format) {
        const int payloadLength = 512 * 1024 + 13;
        var source = new GeneratedContentSource(payloadLength, allowSynchronous: false);
        var document = CreateStreamingDocument(source, payloadLength, format);
        using var output = new AsyncOnlyWriteStream();

        EmailWriteResult result = await document.SaveAsync(output, new EmailSaveOptions { Format = format });
        EmailAttachment attachment = Assert.Single(new EmailDocumentReader().ReadDocument(output.ToArray()).Document.Attachments);

        Assert.False(result.HasErrors);
        Assert.Equal(payloadLength, attachment.Content!.Length);
        Assert.Equal(0, source.SynchronousOpenCount);
        Assert.Equal(1, source.AsynchronousOpenCount);
        Assert.True(source.AsynchronousReadCount > 1);
        Assert.True(output.AsynchronousWriteCount > 1);
    }

    [Theory]
    [InlineData(EmailFileFormat.Eml, ".eml")]
    [InlineData(EmailFileFormat.OutlookMsg, ".msg")]
    [InlineData(EmailFileFormat.OutlookTemplate, ".oft")]
    [InlineData(EmailFileFormat.Tnef, ".tnef")]
    public async Task DocumentSaveAsyncToFileUsesAsyncAttachmentIo(EmailFileFormat format, string extension) {
        const int payloadLength = 512 * 1024 + 17;
        string path = Path.Combine(Path.GetTempPath(),
            string.Concat("officeimo-email-save-", Guid.NewGuid().ToString("N"), extension));
        try {
            var source = new GeneratedContentSource(payloadLength, allowSynchronous: false);
            var document = CreateStreamingDocument(source, payloadLength, format);

            EmailWriteResult result = await document.SaveAsync(path, new EmailSaveOptions { Format = format });
            EmailAttachment attachment = Assert.Single(new EmailDocumentReader().ReadDocument(path).Document.Attachments);

            Assert.False(result.HasErrors);
            Assert.Equal(result.BytesWritten, new FileInfo(path).Length);
            Assert.Equal(payloadLength, attachment.Content!.Length);
            Assert.Equal(0, source.SynchronousOpenCount);
            Assert.Equal(1, source.AsynchronousOpenCount);
            Assert.True(source.AsynchronousReadCount > 1);
        } finally {
            try { if (File.Exists(path)) File.Delete(path); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
    }

    [Theory]
    [InlineData(EmailFileFormat.Eml, "message.eml")]
    [InlineData(EmailFileFormat.OutlookMsg, "message.msg")]
    [InlineData(EmailFileFormat.OutlookTemplate, "message.oft")]
    [InlineData(EmailFileFormat.Tnef, "winmail.dat")]
    public void StreamingReaderExternalizesAttachmentContent(EmailFileFormat format, string sourceName) {
        const int payloadLength = 1024 * 1024 + 23;
        var document = CreateStreamingDocument(
            new GeneratedContentSource(payloadLength, allowSynchronous: true), payloadLength, format);
        byte[] artifact = new EmailDocumentWriter().ToBytes(document, format);
        using var input = new MemoryStream(artifact);
        EmailReadResult result = new EmailDocumentReader().ReadDocument(input, OfficeIMO.Email.EmailReadContentStorage.TemporaryFiles, sourceName);
        EmailAttachment attachment = Assert.Single(result.Document.Attachments);

        Assert.True(result.UsesFileBackedContent);
        Assert.Equal(format, result.Document.Format);
        Assert.Null(attachment.Content);
        Assert.NotNull(attachment.ContentSource);
        Assert.Equal(payloadLength, attachment.ContentSource!.Length);
        using (Stream content = attachment.OpenContentStream()) {
            AssertGeneratedContent(content, payloadLength);
        }

        result.Dispose();
        Assert.Throws<ObjectDisposedException>(() => attachment.OpenContentStream());
    }

    [Theory]
    [InlineData(EmailFileFormat.Eml, "message.eml")]
    [InlineData(EmailFileFormat.OutlookMsg, "message.msg")]
    [InlineData(EmailFileFormat.OutlookTemplate, "message.oft")]
    [InlineData(EmailFileFormat.Tnef, "winmail.dat")]
    public async Task StreamingReaderAsyncUsesAsyncSourceIo(EmailFileFormat format, string sourceName) {
        const int payloadLength = 512 * 1024 + 29;
        var document = CreateStreamingDocument(
            new GeneratedContentSource(payloadLength, allowSynchronous: true), payloadLength,
            format);
        byte[] artifact = new EmailDocumentWriter().ToBytes(document, format);
        using var input = new AsyncOnlyReadStream(artifact);
        using EmailReadResult result = await new EmailDocumentReader().ReadDocumentAsync(input, OfficeIMO.Email.EmailReadContentStorage.TemporaryFiles, sourceName);
        EmailAttachment attachment = Assert.Single(result.Document.Attachments);

        Assert.True(input.AsynchronousReadCount > 1);
        Assert.Null(attachment.Content);
        Assert.NotNull(attachment.ContentSource);
        using Stream content = await attachment.OpenContentStreamAsync();
        AssertGeneratedContent(content, payloadLength);
    }

#if NET8_0_OR_GREATER
    [Fact]
#if EMAIL_PERFORMANCE_EVIDENCE
    [Trait("Category", "Performance")]
#endif
    public void StreamingReaderExternalizesFileAttachmentContent() {
#if EMAIL_PERFORMANCE_EVIDENCE
        const int payloadLength = 16 * 1024 * 1024 + 31;
#else
        const int payloadLength = 257;
#endif
        string path = Path.Combine(Path.GetTempPath(),
            string.Concat("officeimo-stream-budget-", Guid.NewGuid().ToString("N"), ".eml"));
        try {
            var document = CreateStreamingDocument(
                new GeneratedContentSource(payloadLength, allowSynchronous: true), payloadLength,
                EmailFileFormat.Eml);
            new EmailDocumentWriter().Write(document, path, EmailFileFormat.Eml);
#if EMAIL_PERFORMANCE_EVIDENCE
            ForceCollection();
            long before = GC.GetTotalMemory(forceFullCollection: false);
#endif
            using EmailReadResult result = new EmailDocumentReader(new EmailReaderOptions(
                maxInputBytes: 32L * 1024 * 1024,
                maxAttachmentBytes: 24L * 1024 * 1024,
                maxTotalAttachmentBytes: 24L * 1024 * 1024)).ReadDocument(path, OfficeIMO.Email.EmailReadContentStorage.TemporaryFiles);
#if EMAIL_PERFORMANCE_EVIDENCE
            ForceCollection();
            long retainedGrowth = Math.Max(0, GC.GetTotalMemory(forceFullCollection: false) - before);
#endif
            EmailAttachment attachment = Assert.Single(result.Document.Attachments);

            Assert.True(result.UsesFileBackedContent);
            Assert.Null(attachment.Content);
            Assert.Equal(payloadLength, attachment.ContentSource!.Length);
#if EMAIL_PERFORMANCE_EVIDENCE
            long maximumRetainedGrowth = (payloadLength / 2L) + (1024L * 1024L);
            Assert.True(retainedGrowth <= maximumRetainedGrowth,
                $"Retained managed memory grew by {retainedGrowth:N0} bytes for a {payloadLength:N0}-byte attachment; " +
                $"the bounded allowance was {maximumRetainedGrowth:N0} bytes.");
#else
            using (Stream content = attachment.OpenContentStream()) {
                AssertGeneratedContent(content, payloadLength);
            }
            result.Dispose();
            Assert.Throws<ObjectDisposedException>(() => attachment.OpenContentStream());
#endif
        } finally {
            try { if (File.Exists(path)) File.Delete(path); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
    }
#endif

    private static void AssertGeneratedContent(Stream stream, int expectedLength) {
        var buffer = new byte[81920];
        int offset = 0;
        while (true) {
            int read = stream.Read(buffer, 0, buffer.Length);
            if (read == 0) break;
            for (int index = 0; index < read; index++) {
                Assert.Equal((byte)((offset + index) % 251), buffer[index]);
            }
            offset += read;
        }
        Assert.Equal(expectedLength, offset);
    }

    private static EmailDocument CreateStreamingDocument(IEmailContentSource source, int payloadLength,
        EmailFileFormat format) {
        var document = new EmailDocument { Format = format, Subject = "streaming" };
        document.Attachments.Add(new EmailAttachment {
            FileName = "large.bin",
            ContentType = "application/octet-stream",
            ContentSource = source,
            Length = payloadLength
        });
        return document;
    }

    private static EmailDocument CreateBoundaryCollisionDocument() => new EmailDocument {
        Format = EmailFileFormat.Eml,
        Subject = "boundary collision scan",
        Body = {
            Html = "<html><body><p>Body</p></body></html>"
        }
    };

    private static EmailDocument ReadQuotedPrintableBoundaryDocument(string encodedPayload) {
        string message = "Subject: boundary collision scan\r\nMIME-Version: 1.0\r\n" +
            "Content-Type: multipart/mixed; boundary=outer\r\n\r\n" +
            "--outer\r\nContent-Type: text/html; charset=utf-8\r\n\r\n" +
            "<html><body><p>Body</p></body></html>\r\n" +
            "--outer\r\nContent-Type: application/octet-stream; name=payload.bin\r\n" +
            "Content-Disposition: attachment; filename=payload.bin\r\n" +
            "Content-Transfer-Encoding: quoted-printable\r\n\r\n" +
            encodedPayload + "\r\n--outer--\r\n";
        EmailDocument document = new EmailDocumentReader().ReadDocument(Encoding.ASCII.GetBytes(message)).Document;
        Assert.Single(document.Attachments).PreserveMimeHeadersOnWrite = true;
        return document;
    }

    private static byte[] ReadAll(Stream stream) {
        using var output = new MemoryStream();
        stream.CopyTo(output);
        return output.ToArray();
    }

    private sealed class CountingContentSource : IEmailContentSource {
        private readonly byte[] _content;
        internal CountingContentSource(byte[] content) { _content = content; }
        public long? Length => _content.LongLength;
        internal int OpenCount { get; private set; }
        public Stream OpenRead() { OpenCount++; return new MemoryStream(_content, writable: false); }
        public Task<Stream> OpenReadAsync(CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            OpenCount++;
            return Task.FromResult<Stream>(new MemoryStream(_content, writable: false));
        }
    }

    private sealed class CountingSeekableContentSource : IEmailContentSource {
        private readonly byte[] _content;
        internal CountingSeekableContentSource(byte[] content) { _content = content; }
        public long? Length => _content.LongLength;
        internal int OpenCount { get; private set; }
        internal long BytesRead { get; private set; }
        public Stream OpenRead() {
            OpenCount++;
            return new CountingMemoryStream(_content, count => BytesRead += count);
        }
        public Task<Stream> OpenReadAsync(CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            return Task.FromResult(OpenRead());
        }
    }

    private sealed class CountingMemoryStream : MemoryStream {
        private readonly Action<int> _count;
        internal CountingMemoryStream(byte[] content, Action<int> count) : base(content, writable: false) {
            _count = count;
        }
        public override int Read(byte[] buffer, int offset, int count) {
            int read = base.Read(buffer, offset, count);
            _count(read);
            return read;
        }
    }

#if EMAIL_PERFORMANCE_EVIDENCE
    private static void ForceCollection() {
        GC.Collect();
        GC.WaitForPendingFinalizers();
        GC.Collect();
    }
#endif

    private sealed class GeneratedContentSource : IEmailContentSource {
        private readonly int _length;
        private readonly bool _allowSynchronous;
        internal GeneratedContentSource(int length, bool allowSynchronous) {
            _length = length;
            _allowSynchronous = allowSynchronous;
        }
        public long? Length => _length;
        internal int SynchronousOpenCount { get; private set; }
        internal int AsynchronousOpenCount { get; private set; }
        internal int MaximumSynchronousReadSize { get; private set; }
        internal int AsynchronousReadCount { get; private set; }

        public Stream OpenRead() {
            SynchronousOpenCount++;
            if (!_allowSynchronous) throw new InvalidOperationException("Synchronous attachment access is forbidden.");
            return new GeneratedReadStream(_length, synchronousRead =>
                MaximumSynchronousReadSize = Math.Max(MaximumSynchronousReadSize, synchronousRead), null);
        }

        public Task<Stream> OpenReadAsync(CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            AsynchronousOpenCount++;
            return Task.FromResult<Stream>(new GeneratedReadStream(_length, null,
                () => AsynchronousReadCount++));
        }
    }

    private sealed class GeneratedReadStream : Stream {
        private readonly int _length;
        private readonly Action<int>? _onSynchronousRead;
        private readonly Action? _onAsynchronousRead;
        private int _position;
        internal GeneratedReadStream(int length, Action<int>? onSynchronousRead, Action? onAsynchronousRead) {
            _length = length;
            _onSynchronousRead = onSynchronousRead;
            _onAsynchronousRead = onAsynchronousRead;
        }
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => _length;
        public override long Position { get => _position; set => throw new NotSupportedException(); }
        public override void Flush() { }
        public override int Read(byte[] buffer, int offset, int count) {
            if (_onSynchronousRead == null) throw new InvalidOperationException("Synchronous reads are forbidden.");
            _onSynchronousRead(count);
            return Fill(buffer, offset, count);
        }
        public override Task<int> ReadAsync(byte[] buffer, int offset, int count,
            CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            if (_onAsynchronousRead == null) return base.ReadAsync(buffer, offset, count, cancellationToken);
            _onAsynchronousRead();
            return Task.FromResult(Fill(buffer, offset, count));
        }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        private int Fill(byte[] buffer, int offset, int count) {
            int available = Math.Min(count, _length - _position);
            for (int i = 0; i < available; i++) buffer[offset + i] = (byte)((_position + i) % 251);
            _position += available;
            return available;
        }
    }

    private sealed class GuardedWriteStream : MemoryStream {
        private readonly int _maximumWriteSize;
        internal GuardedWriteStream(int maximumWriteSize) { _maximumWriteSize = maximumWriteSize; }
        internal int MaximumSynchronousWriteSize { get; private set; }
        public override void Write(byte[] buffer, int offset, int count) {
            if (count > _maximumWriteSize) throw new InvalidOperationException("The writer attempted a whole-artifact write.");
            MaximumSynchronousWriteSize = Math.Max(MaximumSynchronousWriteSize, count);
            base.Write(buffer, offset, count);
        }
    }

    private sealed class AsyncOnlyWriteStream : Stream {
        private readonly MemoryStream _content = new MemoryStream();
        internal int AsynchronousWriteCount { get; private set; }
        internal byte[] ToArray() => _content.ToArray();
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => _content.Length;
        public override long Position { get => _content.Position; set => throw new NotSupportedException(); }
        public override void Flush() { }
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) =>
            throw new InvalidOperationException("Synchronous destination writes are forbidden.");
        public override Task WriteAsync(byte[] buffer, int offset, int count,
            CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            AsynchronousWriteCount++;
            _content.Write(buffer, offset, count);
            return Task.CompletedTask;
        }
        protected override void Dispose(bool disposing) {
            if (disposing) _content.Dispose();
            base.Dispose(disposing);
        }
    }

    private sealed class AsyncOnlyReadStream : Stream {
        private readonly byte[] _content;
        private int _position;
        internal AsyncOnlyReadStream(byte[] content) { _content = content; }
        internal int AsynchronousReadCount { get; private set; }
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => _content.LongLength;
        public override long Position { get => _position; set => throw new NotSupportedException(); }
        public override void Flush() { }
        public override int Read(byte[] buffer, int offset, int count) =>
            throw new InvalidOperationException("Synchronous source reads are forbidden.");
        public override Task<int> ReadAsync(byte[] buffer, int offset, int count,
            CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            AsynchronousReadCount++;
            int copy = Math.Min(count, _content.Length - _position);
            if (copy > 0) Buffer.BlockCopy(_content, _position, buffer, offset, copy);
            _position += copy;
            return Task.FromResult(copy);
        }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}

[CollectionDefinition(Name, DisableParallelization = true)]
public sealed class EmailContentSourceMemoryCollection {
    public const string Name = "Email content source memory isolation";
}

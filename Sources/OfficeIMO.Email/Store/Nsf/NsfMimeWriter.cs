namespace OfficeIMO.Email.Store;

/// <summary>Puts the stored header fields and MIME parts of a note back together as an RFC message.</summary>
internal sealed class NsfMimeWriter {
    private const int PartHeaderLength = 20;
    private const int FlagStoredAsFile = 0x04;
    private const int PartBody = 2;
    private const int PartRetrieveInformation = 4;
    private const string TransferEncoding = "Content-Transfer-Encoding";

    private static readonly System.Text.Encoding Latin1 = System.Text.Encoding.GetEncoding(28591);
    private static readonly byte[] LineBreak = { (byte)'\r', (byte)'\n' };

    private readonly NsfFields _fields;
    private readonly Dictionary<string, Queue<NsfAttachment>> _attachments =
        new Dictionary<string, Queue<NsfAttachment>>(StringComparer.OrdinalIgnoreCase);
    private readonly LimitedOutput _output;
    private readonly CancellationToken _cancellationToken;

    internal NsfMimeWriter(NsfFields fields, IReadOnlyList<NsfAttachment> attachments, Stream output, long maximumLength,
        CancellationToken cancellationToken) {
        _fields = fields;
        foreach (NsfAttachment attachment in attachments) {
            if (!_attachments.TryGetValue(attachment.Name, out Queue<NsfAttachment>? named))
                _attachments.Add(attachment.Name, named = new Queue<NsfAttachment>());
            named.Enqueue(attachment);
        }
        _output = new LimitedOutput(output, maximumLength);
        _cancellationToken = cancellationToken;
    }

    /// <summary>Files whose content is part of the written message.</summary>
    internal HashSet<NsfAttachment> UsedAttachments { get; } = new HashSet<NsfAttachment>();

    /// <summary>Reasons why parts were written without their content.</summary>
    internal List<string> UnavailableParts { get; } = new List<string>();

    internal void WriteHeaders(NsfNote note) {
        bool written = false;
        foreach (NsfNote.NsfItemEntry item in note.Items) {
            if (item.IsEncrypted || item.Field.Type != NsfItemType.Rfc822Text && item.Length < 2) continue;
            // Body parts are read separately, and a field can hold a type other than its usual one.
            if (item.Field.Type is NsfItemType.MimePart or NsfItemType.Composite or NsfItemType.Object) continue;
            NsfValue value = _fields.Read(item);
            if (value.Type != NsfItemType.Rfc822Text) continue;
            if (!NsfFields.TryReadHeader(value, out NsfHeaderField field)) _fields.ReportDamagedValue();
            // A damaged field has no positions and is left out as well.
            if (field.OriginalLength == 0) continue;
            _output.Write(value.Bytes, field.OriginalOffset, field.OriginalLength);
            // Notes keeps date fields without their line end.
            if (value.Bytes[field.OriginalOffset + field.OriginalLength - 1] != '\n') _output.Write(LineBreak, 0, 2);
            written = true;
        }
        if (!written) WriteText("MIME-Version: 1.0\r\n");
    }

    // Without a file name these parts are the body or an event or contact of the message.
    private static readonly HashSet<string> MessageContentTypes = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        "text/plain", "text/html", "text/rtf", "text/calendar", "text/vcard", "text/x-vcard", "text/directory"
    };

    /// <summary>Tells whether the header of a part makes it an attachment.</summary>
    internal static bool IsAttachment(NsfValue part) {
        var layout = new PartLayout(part);
        if (layout.Type != PartBody && layout.Type != PartRetrieveInformation) return false;
        MimeValue type = ReadHeader(part.Bytes, layout, "Content-Type", "text/plain");
        MimeValue disposition = ReadHeader(part.Bytes, layout, "Content-Disposition", string.Empty);
        return string.Equals(disposition.Value, "attachment", StringComparison.OrdinalIgnoreCase) ||
            !string.IsNullOrWhiteSpace(disposition.GetParameter("filename") ?? type.GetParameter("name")) ||
            !MessageContentTypes.Contains(type.Value) &&
            !type.Value.StartsWith("multipart/", StringComparison.OrdinalIgnoreCase);
    }

    private static MimeValue ReadHeader(byte[] bytes, PartLayout layout, string header, string defaultValue) {
        string? value = null;
        foreach ((string name, string text) in SplitHeaders(Latin1.GetString(bytes, layout.Headers, layout.HeadersLength))) {
            if (!string.Equals(name, header, StringComparison.OrdinalIgnoreCase)) continue;
            value = text.Substring(text.IndexOf(':') + 1).Replace("\r", string.Empty).Replace("\n", string.Empty).Trim();
            break;
        }
        return MimeValueParser.Parse(value, defaultValue, new List<EmailDiagnostic>(), string.Empty);
    }

    /// <summary>Writes the parts, or only the headers that belong to the message itself.</summary>
    internal void WriteParts(IReadOnlyList<NsfValue> parts, bool headersOnly) {
        for (int index = 0; index < parts.Count; index++) {
            _cancellationToken.ThrowIfCancellationRequested();
            NsfValue part = parts[index];
            byte[] bytes = part.Bytes;
            var layout = new PartLayout(part);
            int headers = layout.Headers;
            int headersLength = layout.HeadersLength;
            int data = headers + headersLength;
            int boundaryLength = headers - layout.Boundary;

            _output.Write(bytes, layout.Boundary, boundaryLength);
            // The first part continues the header of the message, which ends with an empty line.
            if (index == 0 && boundaryLength == 0 && headersLength == 0) _output.Write(LineBreak, 0, 2);
            if (headersOnly) {
                _output.Write(bytes, headers, headersLength);
                return;
            }
            if (layout.Type == PartRetrieveInformation) {
                _output.Write(bytes, headers, headersLength);
                UnavailableParts.Add("A MIME part is stored outside the message.");
            } else if ((layout.Flags & FlagStoredAsFile) != 0) {
                WriteFile(bytes, headers, headersLength, NsfText.Decode(bytes, data, layout.DataLength).TrimEnd('\n'));
            } else if (layout.Type == PartBody && IsBinary(bytes, headers, headersLength)) {
                // Notes decodes named inline parts. Encoding them again keeps their bytes away from the part delimiters.
                WriteEncodedHeaders(bytes, headers, headersLength);
                using var encoded = new Base64Output(_output);
                encoded.Write(bytes, data, layout.DataLength);
                encoded.Complete();
            } else {
                _output.Write(bytes, headers, headersLength + layout.DataLength);
            }
        }
    }

    private void WriteFile(byte[] bytes, int headers, int headersLength, string name) {
        // Files with the same name belong to the parts in the same order. Each is used once, so parts of a damaged
        // message cannot repeat the same large file.
        if (!_attachments.TryGetValue(name, out Queue<NsfAttachment>? named) || named.Count == 0) {
            _output.Write(bytes, headers, headersLength);
            UnavailableParts.Add("The file of a MIME part is missing: " + name);
            return;
        }
        NsfAttachment file = named.Dequeue();
        UsedAttachments.Add(file);
        long start = _output.Position;
        string? failure;
        if (file.IsStillEncoded) {
            _output.Write(bytes, headers, headersLength);
            start = _output.Position;
            failure = file.CopyTo(_output, _cancellationToken);
        } else {
            WriteEncodedHeaders(bytes, headers, headersLength);
            start = _output.Position;
            using var encoded = new Base64Output(_output);
            failure = file.CopyTo(encoded, _cancellationToken);
            if (failure == null) encoded.Complete();
        }
        if (failure == null) return;
        _output.Truncate(start);
        UnavailableParts.Add("The file " + name + " " + failure + ".");
    }

    private void WriteEncodedHeaders(byte[] bytes, int offset, int length) {
        WriteText(TransferEncoding + ": base64\r\n");
        foreach ((string name, string text) in SplitHeaders(Latin1.GetString(bytes, offset, length))) {
            if (!string.Equals(name, TransferEncoding, StringComparison.OrdinalIgnoreCase)) WriteText(text);
        }
        if (length == 0) _output.Write(LineBreak, 0, 2);
    }

    private static bool IsBinary(byte[] bytes, int offset, int length) {
        foreach ((string name, string text) in SplitHeaders(Latin1.GetString(bytes, offset, length))) {
            if (string.Equals(name, TransferEncoding, StringComparison.OrdinalIgnoreCase))
                return text.IndexOf("binary", StringComparison.OrdinalIgnoreCase) >= 0;
        }
        return false;
    }

    /// <summary>Splits a header block into fields with their continuation lines. The empty last line has no name.</summary>
    private static IEnumerable<(string Name, string Text)> SplitHeaders(string block) {
        int start = 0;
        while (start < block.Length) {
            int end = start;
            do {
                int lineEnd = block.IndexOf('\n', end);
                end = lineEnd < 0 ? block.Length : lineEnd + 1;
            } while (end < block.Length && (block[end] == ' ' || block[end] == '\t'));
            string field = block.Substring(start, end - start);
            int colon = field.IndexOf(':');
            yield return (colon < 0 ? string.Empty : field.Substring(0, colon).Trim(), field);
            start = end;
        }
    }

    private void WriteText(string value) {
        byte[] bytes = Latin1.GetBytes(value);
        _output.Write(bytes, 0, bytes.Length);
    }

    /// <summary>Checked positions of the boundary, header fields and content of a stored part.</summary>
    private readonly struct PartLayout {
        internal PartLayout(NsfValue part) {
            byte[] bytes = part.Bytes;
            int start = part.Start;
            if (part.Length < PartHeaderLength || NsfSource.UInt16(bytes, start) != 2) throw NsfSource.Invalid("A MIME part is damaged.");
            Flags = NsfSource.UInt32(bytes, start + 2);
            Type = bytes[start + 6];
            int length = NsfSource.UInt16(bytes, start + 8);
            int boundaryLength = NsfSource.UInt16(bytes, start + 10);
            HeadersLength = NsfSource.UInt16(bytes, start + 12);
            DataLength = length - boundaryLength - HeadersLength;
            if (length > part.Length - PartHeaderLength || DataLength < 0) throw NsfSource.Invalid("A MIME part is damaged.");
            Boundary = start + PartHeaderLength;
            Headers = Boundary + boundaryLength;
        }
        internal uint Flags { get; }
        internal int Type { get; }
        internal int Boundary { get; }
        internal int Headers { get; }
        internal int HeadersLength { get; }
        internal int DataLength { get; }
    }

    private abstract class OutputStream : Stream {
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() { }
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
    }

    private sealed class LimitedOutput : OutputStream {
        private readonly Stream _inner;
        private readonly long _maximumLength;

        internal LimitedOutput(Stream inner, long maximumLength) {
            _inner = inner;
            _maximumLength = maximumLength;
        }

        public override long Position { get => _inner.Position; set => throw new NotSupportedException(); }

        public override void Write(byte[] buffer, int offset, int count) {
            long length = _inner.Position + count;
            if (length > _maximumLength)
                throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxMessageBytes), length, _maximumLength);
            _inner.Write(buffer, offset, count);
        }

        internal void Truncate(long length) {
            _inner.SetLength(length);
            _inner.Position = length;
        }
    }

    private sealed class Base64Output : OutputStream {
        private const int LineLength = 57;
        private readonly Stream _inner;
        private readonly byte[] _line = new byte[LineLength];
        private int _count;

        internal Base64Output(Stream inner) => _inner = inner;

        public override void Write(byte[] buffer, int offset, int count) {
            while (count > 0) {
                int copied = Math.Min(count, LineLength - _count);
                Buffer.BlockCopy(buffer, offset, _line, _count, copied);
                _count += copied;
                offset += copied;
                count -= copied;
                if (_count == LineLength) WriteLine();
            }
        }

        internal void Complete() {
            if (_count > 0) WriteLine();
        }

        private void WriteLine() {
            byte[] encoded = System.Text.Encoding.ASCII.GetBytes(Convert.ToBase64String(_line, 0, _count) + "\r\n");
            _inner.Write(encoded, 0, encoded.Length);
            _count = 0;
        }
    }
}

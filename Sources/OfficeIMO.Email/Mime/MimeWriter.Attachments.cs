namespace OfficeIMO.Email;

internal static partial class MimeWriter {
    /// <summary>
    /// The media type and parameters that an attachment is written with. A type that carries its own parameters is split,
    /// and a missing or invalid one, common in Outlook files, is replaced by the type of the file name.
    /// </summary>
    private static string ResolveContentType(EmailAttachment attachment, out IEnumerable<KeyValuePair<string, string>> parameters,
        out string? fileName) {
        parameters = attachment.ContentTypeParameters;
        fileName = attachment.FileName;
        if (attachment.EmbeddedDocument != null) return "message/rfc822";
        string? declared = attachment.ContentType?.Trim();
        if (string.IsNullOrEmpty(declared)) return GetContentTypeFromFileName(fileName);
        if (IsMediaType(declared!)) return declared!;

        MimeValue parsed = MimeValueParser.Parse(declared, string.Empty, new List<EmailDiagnostic>(), string.Empty);
        if (!IsMediaType(parsed.Value)) return GetContentTypeFromFileName(fileName);
        if (string.IsNullOrWhiteSpace(fileName)) fileName = parsed.GetParameter("name");
        parameters = attachment.ContentTypeParameters.Concat(parsed.Parameters.Where(parameter =>
            !attachment.ContentTypeParameters.ContainsKey(parameter.Key)));
        return parsed.Value;
    }

    private static string GetContentTypeFromFileName(string? fileName) {
        int dot = fileName == null ? -1 : fileName.LastIndexOf('.');
        // Only the extension is used: the name can hold characters that a path must not have.
        string extension = dot < 0 ? string.Empty : fileName!.Substring(dot).TrimEnd();
        return extension.Length > 1 && extension.Skip(1).All(character => character < 128 && char.IsLetterOrDigit(character))
            ? EmailAttachmentContentTypes.FromFileName("file" + extension)
            : "application/octet-stream";
    }

    private static bool IsMediaType(string value) {
        int slash = value.IndexOf('/');
        return slash > 0 && slash < value.Length - 1 && value.IndexOf('/', slash + 1) < 0 &&
            value.All(character => character > 32 && character < 127 && "()<>@,;:\\\"[]?=".IndexOf(character) < 0);
    }

    // RFC 2046 section 5.2 allows only 7bit, 8bit and binary for the message types. RFC 6532 lifts that for message/global.
    private static bool IsUnencodedMessageType(string contentType) =>
        contentType.StartsWith("message/", StringComparison.OrdinalIgnoreCase) &&
        !contentType.StartsWith("message/global", StringComparison.OrdinalIgnoreCase);

    /// <summary>Finds the transfer encoding for content that must not be encoded, or null when it cannot be sent like that.</summary>
    private static string? FindMessageTransferEncoding(Stream input, long maximumInputBytes, bool refusesQuotedFromLines = false) {
        const string QuotedFrom = ">From ";
        int quoted = 0;
        var buffer = new byte[81920];
        long total = 0;
        int lineLength = 0;
        bool afterReturn = false;
        bool has8Bit = false;
        while (true) {
            int read = input.Read(buffer, 0, buffer.Length);
            if (read == 0) return afterReturn ? null : has8Bit ? "8bit" : "7bit";
            total = checked(total + read);
            if (total > maximumInputBytes) throw EmailLimit.Exceeded(nameof(EmailSaveOptions.MaxOutputBytes), total, maximumInputBytes);
            for (int index = 0; index < read; index++) {
                byte value = buffer[index];
                if (value == '\n') {
                    lineLength = quoted = 0;
                    afterReturn = false;
                    continue;
                }
                if (afterReturn || value == 0) return null;
                if (value == '\r') {
                    afterReturn = true;
                    continue;
                }
                if (refusesQuotedFromLines && quoted == lineLength && value == QuotedFrom[quoted] && ++quoted == QuotedFrom.Length) return null;
                if (++lineLength > MaximumLineLength) return null;
                has8Bit |= value > 127;
            }
        }
    }

    /// <summary>True when a message part can hold the content byte for byte: only CR LF line ends and nothing that needs encoding.</summary>
    internal static bool CarriesMessageUnchanged(byte[] content) {
        for (int index = 0; index < content.Length; index++) {
            if (content[index] == '\n' && (index == 0 || content[index - 1] != '\r')) return false;
        }
        using var input = new MemoryStream(content, writable: false);
        return FindMessageTransferEncoding(input, long.MaxValue) != null;
    }

    /// <summary>Copies message content and gives lines that end with LF alone the CR LF that mail requires.</summary>
    private static void WriteMessageContent(Stream output, Stream input) {
        var buffer = new byte[81920];
        byte previous = 0;
        while (true) {
            int read = input.Read(buffer, 0, buffer.Length);
            if (read == 0) break;
            int start = 0;
            for (int index = 0; index < read; index++) {
                if (buffer[index] == '\n' && previous != '\r') {
                    output.Write(buffer, start, index - start);
                    output.WriteByte((byte)'\r');
                    start = index;
                }
                previous = buffer[index];
            }
            output.Write(buffer, start, read - start);
        }
        WriteLine(output, string.Empty);
    }

    // The file dates of RFC 2183 section 2.
    private static string FormatDispositionDates(EmailAttachment attachment) =>
        FormatDate("creation-date", attachment.CreatedDate) + FormatDate("modification-date", attachment.ModifiedDate);

    private static string FormatDate(string parameter, DateTimeOffset? date) =>
        date.HasValue ? string.Concat(";\r\n ", parameter, "=\"", FormatDate(date.Value), "\"") : string.Empty;

    /// <summary>Writes the description and language that a part was read with. The model has no properties for them.</summary>
    private static void WriteRetainedPartDescription(Stream output, EmailAttachment attachment) {
        if (attachment.MimeHeaders.Count == 0) return;
        string? description = MimeHeaderParser.GetValue(attachment.MimeHeaders, "Content-Description");
        // Outlook repeats the file name here. A copy of the old name must not survive a new one.
        if (!string.IsNullOrWhiteSpace(description) && (string.Equals(description, attachment.FileName, StringComparison.Ordinal) ||
            !string.Equals(description, ReadRetainedFileName(attachment.MimeHeaders), StringComparison.Ordinal))) {
            WriteLine(output, FormatHeaderField("Content-Description", description!));
        }
        string? language = MimeHeaderParser.GetValue(attachment.MimeHeaders, "Content-Language");
        if (!string.IsNullOrWhiteSpace(language)) WriteLine(output, FormatHeaderField("Content-Language", language!));
    }

    private static string? ReadRetainedFileName(IList<EmailHeader> headers) {
        var retained = new List<EmailHeader>(headers);
        var ignored = new List<EmailDiagnostic>();
        return MimeValueParser.ParseContentDisposition(retained, ignored, string.Empty).GetParameter("filename") ??
            MimeValueParser.ParseContentType(retained, string.Empty, ignored, string.Empty).GetParameter("name");
    }
}

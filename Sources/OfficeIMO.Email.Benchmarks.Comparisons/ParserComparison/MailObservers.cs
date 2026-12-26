using System.Buffers.Binary;
using System.Diagnostics;
using System.Globalization;
using System.Security.Cryptography;
using System.Text.Json;
using MimeKit;

namespace OfficeIMO.Email.Benchmarks.Comparisons.ParserComparison;

internal static class OfficeMailObserver {
    internal static MailObservation Observe(byte[] data) {
        try {
            using EmailDocument document = EmailDocument.Load(data);
            return Observe(document);
        } catch (Exception exception) {
            return new MailObservation { Error = exception.GetType().Name + ": " + exception.Message };
        }
    }

    internal static MailObservation Observe(EmailDocument document) {
        var result = new MailObservation {
            HeaderNames = document.Headers.Select(header => header.Name.ToLowerInvariant()).ToList(),
            Subject = document.Subject,
            MessageId = document.MessageId,
            Date = ObservationText.Date(document.Date),
            From = document.From == null ? [] : [Address(document.From)],
            To = Recipients(document, EmailRecipientKind.To),
            Cc = Recipients(document, EmailRecipientKind.Cc),
            Bcc = Recipients(document, EmailRecipientKind.Bcc),
            ReplyTo = Recipients(document, EmailRecipientKind.ReplyTo),
            Text = document.Body.Text,
            Html = document.Body.Html
        };
        if (document.Body.Text != null) result.Leaves.Add(new LeafObservation { Type = "text/plain", IsBody = true });
        if (document.Body.Html != null) result.Leaves.Add(new LeafObservation { Type = "text/html", IsBody = true });
        if (document.Body.Rtf != null) result.Leaves.Add(new LeafObservation { Type = "text/rtf", IsBody = true });
        foreach (EmailAttachment attachment in document.Attachments) {
            byte[]? content = attachment.Content;
            result.Leaves.Add(new LeafObservation {
                Type = attachment.ContentType?.ToLowerInvariant() ?? string.Empty,
                Name = attachment.FileName ?? string.Empty,
                Size = content?.LongLength ?? -1,
                Sha256 = content == null ? string.Empty : ObservationText.Hash(content),
                Message = attachment.EmbeddedDocument == null ? null : Observe(attachment.EmbeddedDocument)
            });
        }
        return result;
    }

    private static List<AddressObservation> Recipients(EmailDocument document, EmailRecipientKind kind) =>
        document.Recipients.Where(recipient => recipient.Kind == kind).Select(recipient => Address(recipient.Address)).ToList();

    private static AddressObservation Address(EmailAddress address) =>
        new() { Name = address.DisplayName ?? string.Empty, Address = address.Address ?? string.Empty };
}

internal static class MimeKitMailObserver {
    internal static MailObservation Observe(byte[] data) {
        try {
            using var stream = new MemoryStream(data, writable: false);
            using MimeMessage message = MimeMessage.Load(stream);
            return Observe(message);
        } catch (Exception exception) {
            return new MailObservation { Error = exception.GetType().Name + ": " + exception.Message };
        }
    }

    private static MailObservation Observe(MimeMessage message) {
        var result = new MailObservation {
            HeaderNames = message.Headers.Concat(message.Body?.Headers ?? Enumerable.Empty<Header>())
                .Select(header => header.Field.ToLowerInvariant()).ToList(),
            Subject = message.Headers[HeaderId.Subject],
            MessageId = message.MessageId,
            Date = message.Headers.Contains(HeaderId.Date) && message.Date != DateTimeOffset.MinValue
                ? ObservationText.Date(message.Date) : null,
            From = Addresses(message.From),
            To = Addresses(message.To),
            Cc = Addresses(message.Cc),
            Bcc = Addresses(message.Bcc),
            ReplyTo = Addresses(message.ReplyTo),
            Text = message.TextBody,
            Html = message.HtmlBody
        };
        var leaves = new List<(LeafObservation Leaf, MimeEntity Part)>();
        if (message.Body != null) AddLeaves(message.Body, leaves);
        result.Leaves.AddRange(leaves.Select(value => value.Leaf));
        MarkBody(leaves, "text/plain", message.TextBody);
        MarkBody(leaves, "text/html", message.HtmlBody);
        return result;
    }

    // MimeKit gives the body text but not the part it came from: a part with that text, and not one sent as an attachment.
    // Text that it joined from several parts is counted for the first of them.
    private static void MarkBody(List<(LeafObservation Leaf, MimeEntity Part)> leaves, string type, string? text) {
        if (text == null) return;
        LeafObservation? leaf = leaves.Where(value => value.Leaf.Type == type)
            .OrderBy(value => value.Part.IsAttachment)
            .ThenBy(value => (value.Part as TextPart)?.Text != text)
            .ThenBy(value => value.Leaf.Name.Length > 0)
            .Select(value => value.Leaf).FirstOrDefault();
        if (leaf != null) leaf.IsBody = true;
    }

    private static void AddLeaves(MimeEntity entity, List<(LeafObservation Leaf, MimeEntity Part)> leaves) {
        if (entity is Multipart multipart) {
            foreach (MimeEntity child in multipart) AddLeaves(child, leaves);
            return;
        }
        var leaf = new LeafObservation {
            Type = entity.ContentType.MimeType.ToLowerInvariant(),
            Name = entity.ContentDisposition?.FileName ?? entity.ContentType.Name ?? string.Empty
        };
        if (entity is MessagePart embedded) {
            leaf.Message = embedded.Message == null ? null : Observe(embedded.Message);
        } else if (entity is MimePart { Content: not null } part) {
            using var content = new MemoryStream();
            part.Content.DecodeTo(content);
            leaf.Size = content.Length;
            leaf.Sha256 = ObservationText.Hash(content.ToArray());
        }
        leaves.Add((leaf, entity));
    }

    private static List<AddressObservation> Addresses(InternetAddressList list) => list.Mailboxes
        .Select(mailbox => new AddressObservation { Name = mailbox.Name ?? string.Empty, Address = mailbox.Address ?? string.Empty }).ToList();
}

/// <summary>One Python process that reads messages with the standard email package.</summary>
internal sealed class PythonMailObserver : IDisposable {
    private static readonly JsonSerializerOptions JsonOptions = new() { PropertyNamingPolicy = JsonNamingPolicy.CamelCase, MaxDepth = 256 };
    private readonly Process _process;

    internal PythonMailObserver(string python, string script) => _process = Start(python, script);

    internal static string ReadVersion(string python, string script) {
        using Process process = Start(python, script, "--version");
        string version = process.StandardOutput.ReadToEnd().Trim();
        process.WaitForExit();
        return process.ExitCode == 0 ? version : throw new InvalidOperationException("Python could not start.");
    }

    private static Process Start(string python, string script, params string[] arguments) {
        // Isolated mode keeps the current directory and the environment out of the module search path.
        var start = new ProcessStartInfo(python) {
            RedirectStandardInput = true, RedirectStandardOutput = true, UseShellExecute = false, CreateNoWindow = true
        };
        foreach (string argument in new[] { "-I", script }.Concat(arguments)) start.ArgumentList.Add(argument);
        return Process.Start(start) ?? throw new InvalidOperationException("Python could not start.");
    }

    internal MailObservation Observe(byte[] data) {
        Stream input = _process.StandardInput.BaseStream;
        Span<byte> length = stackalloc byte[4];
        BinaryPrimitives.WriteInt32LittleEndian(length, data.Length);
        input.Write(length);
        input.Write(data);
        input.Flush();
        string line = _process.StandardOutput.ReadLine()
            ?? throw new InvalidOperationException("The Python reader stopped before it answered.");
        return JsonSerializer.Deserialize<MailObservation>(line, JsonOptions)!;
    }

    public void Dispose() {
        _process.StandardInput.Close();
        if (!_process.WaitForExit(10000)) _process.Kill();
        _process.Dispose();
    }
}

internal static class ObservationText {
    internal static string? Date(DateTimeOffset? value) => value?.ToString("yyyy-MM-dd'T'HH:mm:sszzz", CultureInfo.InvariantCulture);

    internal static string Hash(byte[] value) => Convert.ToHexStringLower(SHA256.HashData(value));
}

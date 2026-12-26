using System.Security.Cryptography;
using MimeKit;
using Outlook = MsgReader.Outlook;
using MsgReaderMime = MsgReader.Mime;
#if NET10_0_OR_GREATER
using MeziantouEmail = Meziantou.Framework.Email;
using MeziantouMapi = Meziantou.Framework.Email.Mapi;
using OneMailApi = RecursiveAI.OneMail;
#endif

namespace OfficeIMO.Email.Benchmarks.Comparisons;

/// <summary>What a workflow returned. Bodies are compared without their line-ending style and final blank lines.</summary>
internal sealed class EmailWorkflowResult {
    internal string? Subject { get; set; }
    internal string? From { get; set; }
    internal string? Text { get; set; }
    internal string? Html { get; set; }
    internal List<KeyValuePair<string, byte[]>> Attachments { get; } = new();

    internal string Describe(bool complete) {
        var parts = new List<string> { Subject ?? string.Empty, (From ?? string.Empty).Trim().ToLowerInvariant(), Normalize(Text) };
        if (complete) {
            parts.Add(Normalize(Html));
            using SHA256 hash = SHA256.Create();
            foreach (KeyValuePair<string, byte[]> attachment in Attachments)
                parts.Add(attachment.Key + ":" + attachment.Value.Length + ":" + BitConverter.ToString(hash.ComputeHash(attachment.Value)));
        }
        return string.Join("\u001f", parts);
    }

    private static string Normalize(string? body) => (body ?? string.Empty).Replace("\r\n", "\n").Replace('\r', '\n').TrimEnd();
}

/// <summary>One library's way to do a workflow over the bytes of a message.</summary>
internal sealed class EmailWorkflowLane {
    internal EmailWorkflowLane(string library, Func<byte[], EmailWorkflowResult> read) {
        Library = library;
        Read = read;
    }

    internal string Library { get; }
    internal Func<byte[], EmailWorkflowResult> Read { get; }
}

/// <summary>
/// Opening a message for its subject, sender and plain text, and reading both bodies and every attachment as an array, through
/// the usual entry point of each library.
/// </summary>
internal static class EmailWorkflowLanes {
    private static readonly EmailLoadOptions WithoutContent = new() { IncludeAttachmentContent = false };

    internal static IReadOnlyList<EmailWorkflowLane> OpenMime { get; } = new EmailWorkflowLane[] {
        new("OfficeIMO", static data => Open(EmailDocument.Load(data, WithoutContent))),
        new("MimeKit", static data => {
            using MimeMessage message = MimeMessage.Load(new MemoryStream(data, writable: false));
            return new() { Subject = message.Subject, From = message.From.Mailboxes.First().Address, Text = message.TextBody };
        }),
        new("MsgReader", static data => {
            MsgReaderMime.Message message = MsgReaderMime.Message.Load(new MemoryStream(data, writable: false));
            return new() { Subject = message.Headers.Subject, From = message.Headers.From.Address, Text = message.TextBody?.GetBodyAsText() };
        }),
#if NET10_0_OR_GREATER
        new("OneMail", static data => Open(OneMailApi.Mail.Parse(data))),
        new("Meziantou", static data => {
            MeziantouEmail.MimeMessage message = MeziantouEmail.MimeMessage.Load(data);
            return new() { Subject = message.Subject, From = message.From[0].Address, Text = message.TextBody };
        }),
#endif
    };

    internal static IReadOnlyList<EmailWorkflowLane> ReadMime { get; } = new EmailWorkflowLane[] {
        new("OfficeIMO", static data => ReadAll(EmailDocument.Load(data))),
        new("MimeKit", static data => {
            using MimeMessage message = MimeMessage.Load(new MemoryStream(data, writable: false));
            var result = new EmailWorkflowResult {
                Subject = message.Subject, From = message.From.Mailboxes.First().Address, Text = message.TextBody, Html = message.HtmlBody
            };
            foreach (MimePart part in message.Attachments.OfType<MimePart>()) {
                using var content = new MemoryStream();
                part.Content!.DecodeTo(content);
                result.Attachments.Add(new(part.FileName!, content.ToArray()));
            }
            return result;
        }),
        new("MsgReader", static data => {
            MsgReaderMime.Message message = MsgReaderMime.Message.Load(new MemoryStream(data, writable: false));
            var result = new EmailWorkflowResult {
                Subject = message.Headers.Subject, From = message.Headers.From.Address, Text = message.TextBody?.GetBodyAsText(), Html = message.HtmlBody?.GetBodyAsText()
            };
            foreach (MsgReaderMime.MessagePart part in message.Attachments) result.Attachments.Add(new(part.FileName, part.Body));
            return result;
        }),
#if NET10_0_OR_GREATER
        new("OneMail", static data => ReadAll(OneMailApi.Mail.Parse(data))),
        new("Meziantou", static data => {
            MeziantouEmail.MimeMessage message = MeziantouEmail.MimeMessage.Load(data);
            var result = new EmailWorkflowResult { Subject = message.Subject, From = message.From[0].Address, Text = message.TextBody, Html = message.HtmlBody };
            foreach (MeziantouEmail.MimePart part in message.Attachments.OfType<MeziantouEmail.MimePart>()) result.Attachments.Add(new(part.FileName!, part.GetContent()));
            return result;
        }),
#endif
    };

    internal static IReadOnlyList<EmailWorkflowLane> OpenMsg { get; } = new EmailWorkflowLane[] {
        new("OfficeIMO", static data => Open(EmailDocument.Load(data, WithoutContent))),
        new("MsgReader", static data => {
            using var message = new Outlook.Storage.Message(new MemoryStream(data, writable: false));
            return new() { Subject = message.Subject, From = message.Sender?.Email, Text = message.BodyText };
        }),
#if NET10_0_OR_GREATER
        new("OneMail", static data => EmailOutlookComparison.ReadOneMailMsg(data, Open)),
        new("Meziantou", static data => {
            MeziantouMapi.MapiMessage message = MeziantouMapi.MsgFile.Load(data);
            return new() { Subject = message.Subject, From = message.SenderSmtpAddress ?? message.SenderEmailAddress, Text = message.Body };
        }),
#endif
    };

    internal static IReadOnlyList<EmailWorkflowLane> ReadMsg { get; } = new EmailWorkflowLane[] {
        new("OfficeIMO", static data => ReadAll(EmailDocument.Load(data))),
        new("MsgReader", static data => {
            using var message = new Outlook.Storage.Message(new MemoryStream(data, writable: false));
            var result = new EmailWorkflowResult { Subject = message.Subject, From = message.Sender?.Email, Text = message.BodyText, Html = message.BodyHtml };
            foreach (Outlook.Storage.Attachment attachment in message.Attachments.OfType<Outlook.Storage.Attachment>())
                result.Attachments.Add(new(attachment.FileName, attachment.Data));
            return result;
        }),
#if NET10_0_OR_GREATER
        new("OneMail", static data => EmailOutlookComparison.ReadOneMailMsg(data, ReadAll)),
        new("Meziantou", static data => {
            MeziantouMapi.MapiMessage message = MeziantouMapi.MsgFile.Load(data);
            var result = new EmailWorkflowResult {
                Subject = message.Subject, From = message.SenderSmtpAddress ?? message.SenderEmailAddress, Text = message.Body, Html = message.BodyHtml
            };
            foreach (MeziantouMapi.MapiAttachment attachment in message.Attachments) result.Attachments.Add(new(attachment.Name!, attachment.GetContent()));
            return result;
        }),
#endif
    };

    private static EmailWorkflowResult Open(EmailDocument document) =>
        new() { Subject = document.Subject, From = document.From?.Address, Text = document.Body.Text };

    private static EmailWorkflowResult ReadAll(EmailDocument document) {
        EmailWorkflowResult result = Open(document);
        result.Html = document.Body.Html;
        foreach (EmailAttachment attachment in document.Attachments) result.Attachments.Add(new(attachment.FileName!, attachment.Content!));
        return result;
    }

#if NET10_0_OR_GREATER
    private static EmailWorkflowResult Open(OneMailApi.IMailItem item) =>
        new() { Subject = item.Subject, From = item.From[0].Address, Text = item.TextBody?.ReadText() };

    private static EmailWorkflowResult ReadAll(OneMailApi.IMailItem item) {
        EmailWorkflowResult result = Open(item);
        result.Html = item.HtmlBody?.ReadText();
        foreach (OneMailApi.IMailAttachment attachment in item.Attachments) {
            using Stream content = attachment.Open();
            using var output = new MemoryStream();
            content.CopyTo(output);
            result.Attachments.Add(new(attachment.FileName!, output.ToArray()));
        }
        return result;
    }
#endif
}

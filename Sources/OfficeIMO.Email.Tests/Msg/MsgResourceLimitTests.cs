using OfficeIMO.Email;
using Xunit;

namespace OfficeIMO.Email.Tests;

public sealed class MsgResourceLimitTests {
    [Fact]
    public void RejectsByValueAttachmentBeforeBufferingItsCompoundStream() {
        var source = new EmailDocument { Subject = "bounded attachment" };
        source.AddAttachment(new EmailAttachment {
            FileName = "large.bin",
            Content = new byte[1000],
            Length = 1000
        });
        byte[] bytes = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.OutlookMsg);

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            new EmailDocumentReader(new EmailLoadOptions { MaxAttachmentBytes = 512 }).ReadDocument(bytes));

        Assert.Equal(nameof(EmailLoadOptions.MaxAttachmentBytes), exception.LimitName);
        Assert.Equal(1000, exception.Actual);
    }

    [Fact]
    public void RejectsEmbeddedMsgStorageBeyondTheAttachmentLimit() {
        var embedded = new EmailDocument { Subject = "embedded" };
        embedded.Body.Text = new string('x', 5000);
        var source = new EmailDocument { Subject = "parent" };
        source.AddAttachment(new EmailAttachment {
            FileName = "embedded.msg",
            EmbeddedDocument = embedded
        });
        byte[] bytes = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.OutlookMsg);

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            new EmailDocumentReader(new EmailLoadOptions { MaxAttachmentBytes = 1024 }).ReadDocument(bytes));

        Assert.Equal(nameof(EmailLoadOptions.MaxAttachmentBytes), exception.LimitName);
        Assert.True(exception.Actual > 1024);
    }

    [Fact]
    public void RejectsAggregateMsgPayloadStreamsBeforeBufferingTheSecondAttachment() {
        var source = new EmailDocument { Subject = "aggregate attachments" };
        source.AddAttachment(new EmailAttachment {
            FileName = "one.bin", Content = new byte[3000], Length = 3000
        });
        source.AddAttachment(new EmailAttachment {
            FileName = "two.bin", Content = new byte[3000], Length = 3000
        });
        byte[] bytes = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.OutlookMsg);

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            new EmailDocumentReader(new EmailLoadOptions {
                MaxAttachmentBytes = 4000,
                MaxTotalAttachmentBytes = 5000
            }).ReadDocument(bytes));

        Assert.Equal(nameof(EmailLoadOptions.MaxTotalAttachmentBytes), exception.LimitName);
        Assert.Equal(6000, exception.Actual);
    }

    [Fact]
    public void AttachmentPayloadDoesNotConsumeTheDecodedPropertyBudget() {
        var source = new EmailDocument { Subject = "separate budgets" };
        source.AddAttachment(new EmailAttachment {
            FileName = "payload.bin",
            Content = new byte[1024 * 1024],
            Length = 1024 * 1024
        });
        byte[] bytes = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.OutlookMsg);

        EmailReadResult result = new EmailDocumentReader(new EmailLoadOptions {
            MaxAttachmentBytes = 2 * 1024 * 1024,
            MaxTotalAttachmentBytes = 2 * 1024 * 1024,
            MaxDecodedPropertyBytes = 64 * 1024
        }).ReadDocument(bytes);

        Assert.Equal(EmailFileFormat.OutlookMsg, result.Document.Format);
        Assert.Equal(1024 * 1024, Assert.Single(result.Document.Attachments).Content!.Length);
    }
}

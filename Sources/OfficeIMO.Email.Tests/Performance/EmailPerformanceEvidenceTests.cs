#if NET8_0_OR_GREATER
using OfficeIMO.Email;
using OfficeIMO.Email.Store;
using OfficeIMO.Email.Store.Tests.Olm;
using System.Diagnostics;
using System.Globalization;
using Xunit;
using Xunit.Abstractions;

namespace OfficeIMO.Email.Tests;

[Trait("Category", "Performance")]
public sealed class EmailPerformanceEvidenceTests {
    private readonly ITestOutputHelper _output;

    public EmailPerformanceEvidenceTests(ITestOutputHelper output) {
        _output = output;
    }

    [Fact]
    public void MegabyteMimeRead_StaysInsideLinearAllocationAndTimeEnvelopes() {
        var document = new EmailDocument {
            Format = EmailFileFormat.Eml,
            Subject = "large-body"
        };
        document.Body.Text = new string('x', 1024 * 1024);
        byte[] source = new EmailDocumentWriter().ToBytes(document);
        var reader = new EmailDocumentReader(new EmailLoadOptions { MaxInputBytes = 8L * 1024L * 1024L });
        reader.ReadDocument(Encoding.ASCII.GetBytes("Subject: warmup\r\n\r\nwarmup"));

        long before = GC.GetAllocatedBytesForCurrentThread();
        var stopwatch = Stopwatch.StartNew();
        EmailReadResult result = reader.ReadDocument(source);
        stopwatch.Stop();
        long allocated = GC.GetAllocatedBytesForCurrentThread() - before;

        Assert.Equal(1024 * 1024, result.Document.Body.Text!.Length);
        Assert.True(allocated <= (source.LongLength * 16L) + (16L * 1024L * 1024L),
            $"Allocated {allocated:N0} bytes for a {source.LongLength:N0}-byte MIME input.");
        Assert.True(stopwatch.Elapsed < TimeSpan.FromSeconds(10),
            $"Reading a {source.LongLength:N0}-byte MIME input took {stopwatch.Elapsed}.");
        _output.WriteLine("MIME bytes: {0:N0}; allocated bytes: {1:N0}; elapsed: {2}",
            source.LongLength, allocated, stopwatch.Elapsed);
    }

    [Fact]
    public void FiveHundredMessageMboxRead_StaysInsideAggregateAllocationAndTimeEnvelopes() {
        var mailbox = new EmailMailbox();
        for (int index = 0; index < 500; index++) {
            var document = new EmailDocument {
                Format = EmailFileFormat.Eml,
                Subject = string.Concat("message-", index.ToString(CultureInfo.InvariantCulture)),
                From = new EmailAddress("sender@example.test"),
                Date = new DateTimeOffset(2026, 7, 10, 12, 0, 0, TimeSpan.Zero)
            };
            document.Body.Text = string.Concat("body-", index.ToString(CultureInfo.InvariantCulture));
            mailbox.AddMessage(new EmailMailboxEntry(document) { EnvelopeSender = "sender@example.test" });
        }
        byte[] source = new EmailMailboxWriter().ToBytes(mailbox);
        var reader = new EmailMailboxReader(new EmailMailboxLoadOptions {
            MessageOptions = new EmailLoadOptions { MaxInputBytes = 16L * 1024L * 1024L, IncludeAttachmentContent = false },
            MaxMessageCount = 500
        });

        long before = GC.GetAllocatedBytesForCurrentThread();
        var stopwatch = Stopwatch.StartNew();
        EmailMailboxReadResult result = reader.Read(source);
        stopwatch.Stop();
        long allocated = GC.GetAllocatedBytesForCurrentThread() - before;

        Assert.Equal(500, result.Mailbox.Messages.Count);
        Assert.True(allocated <= (source.LongLength * 64L) + (32L * 1024L * 1024L),
            $"Allocated {allocated:N0} bytes for a {source.LongLength:N0}-byte mbox input.");
        Assert.True(stopwatch.Elapsed < TimeSpan.FromSeconds(10),
            $"Reading a 500-message mbox took {stopwatch.Elapsed}.");
        _output.WriteLine("Mbox bytes: {0:N0}; allocated bytes: {1:N0}; elapsed: {2}",
            source.LongLength, allocated, stopwatch.Elapsed);
    }

    [Fact]
    public void OlmRecovery_DoesNotRetainFullIdentifiersForUnselectedRecords() {
        const int records = 512;
        const int extraPathCharacters = 3_000;
        string xml = "<contacts>" + string.Concat(Enumerable.Repeat("<contact/>", records)) + "</contacts>";
        byte[] small = Build("contacts");
        byte[] longPath = Build("contacts" + new string('x', extraPathCharacters));
        var options = new EmailStoreSalvageOptions { MaxRecoveredItems = 1 };

        _ = Recover(small);
        long smallAllocation = Recover(small);
        long longAllocation = Recover(longPath);
        long growth = longAllocation - smallAllocation;
        _output.WriteLine("Allocated bytes with short and long paths: {0:N0}, {1:N0}; growth: {2:N0}",
            smallAllocation, longAllocation, growth);

        // The projection still builds a temporary ID and location string per record. A third copy per
        // record would mean the export catalog is creating additional path-sized strings again.
        long bytesPerPath = extraPathCharacters * sizeof(char);
        Assert.True(growth < bytesPerPath * records * 3, $"The longer entry path added {growth:N0} bytes.");

        byte[] Build(string name) {
            using var builder = new OlmTestArchiveBuilder();
            return builder.AddText("Local/Contacts/" + name + ".xml", xml).Build();
        }

        long Recover(byte[] source) {
            long allocated = 0;
            DbxStoreReaderTests.WithDestination(destination => {
                using var stream = new MemoryStream(source, writable: false);
                long before = GC.GetAllocatedBytesForCurrentThread();
                EmailStoreSalvageReport report = EmailStoreSalvage.RecoverOlmToDirectory(stream, "contacts.olm", destination, options);
                allocated = GC.GetAllocatedBytesForCurrentThread() - before;
                Assert.Equal(EmailStoreSalvageStatus.Recovered, Assert.Single(report.Entries).Status);
                Assert.True(report.StoppedAtLimit);
            });
            return allocated;
        }
    }

    [Fact]
    public void MegabyteMsgRead_StaysInsideAllocationAndTimeEnvelopes() {
        var document = new EmailDocument {
            Format = EmailFileFormat.OutlookMsg,
            Subject = "large-msg"
        };
        document.Body.Text = "body";
        document.AddAttachment(new EmailAttachment {
            FileName = "payload.bin",
            ContentType = "application/octet-stream",
            Content = new byte[1024 * 1024],
            Length = 1024 * 1024
        });
        byte[] source = new EmailDocumentWriter().ToBytes(document, EmailFileFormat.OutlookMsg);
        var reader = new EmailDocumentReader(new EmailLoadOptions { MaxInputBytes = 8L * 1024L * 1024L });

        long before = GC.GetAllocatedBytesForCurrentThread();
        var stopwatch = Stopwatch.StartNew();
        EmailReadResult result = reader.ReadDocument(source);
        stopwatch.Stop();
        long allocated = GC.GetAllocatedBytesForCurrentThread() - before;

        Assert.Equal(1024 * 1024, Assert.Single(result.Document.Attachments).Content!.Length);
        Assert.True(allocated <= (source.LongLength * 32L) + (32L * 1024L * 1024L),
            $"Allocated {allocated:N0} bytes for a {source.LongLength:N0}-byte MSG input.");
        Assert.True(stopwatch.Elapsed < TimeSpan.FromSeconds(10),
            $"Reading a {source.LongLength:N0}-byte MSG input took {stopwatch.Elapsed}.");
        _output.WriteLine("MSG bytes: {0:N0}; allocated bytes: {1:N0}; elapsed: {2}",
            source.LongLength, allocated, stopwatch.Elapsed);
    }
}
#endif

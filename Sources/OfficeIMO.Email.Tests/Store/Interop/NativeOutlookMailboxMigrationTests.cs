using System.Globalization;
using System.Security.Cryptography;
using System.Text.Json;
using MimeKit;
using Xunit.Abstractions;

namespace OfficeIMO.Email.Store.Tests;

public sealed class NativeOutlookMailboxMigrationTests {
    private const string CorpusEnvironmentVariable = "OFFICEIMO_EMAIL_NATIVE_OUTLOOK_MAILBOX_CORPUS";
    private const int ThunderbirdRead = 0x0001;
    private const int ThunderbirdMarked = 0x0004;
    private const int ThunderbirdExpunged = 0x0008;
    private readonly ITestOutputHelper _output;

    public NativeOutlookMailboxMigrationTests(ITestOutputHelper output) {
        _output = output;
    }

    [EnvironmentFact(CorpusEnvironmentVariable, requireDirectory: true)]
    public void ResumesClassicOutlookArchiveAndMimeKitReopensEveryMessageInItsThunderbirdFolder() {
        string fixtureDirectory = Environment.GetEnvironmentVariable(CorpusEnvironmentVariable)!;
        string source = Path.Combine(fixtureDirectory, "outlook-native.pst");
        using JsonDocument manifest = JsonDocument.Parse(File.ReadAllText(Path.Combine(fixtureDirectory, "fixture.json")));
        JsonElement provenance = manifest.RootElement;
        Assert.Equal(1, provenance.GetProperty("SchemaVersion").GetInt32());
        Assert.Equal("Microsoft Outlook classic", provenance.GetProperty("Producer").GetString());
        string? outlookVersion = provenance.GetProperty("OutlookVersion").GetString();
        Assert.False(string.IsNullOrWhiteSpace(outlookVersion));
        string? outlookBuild = provenance.GetProperty("OutlookBuild").GetString();
        string sourceHash = HashFile(source);
        Assert.Equal(provenance.GetProperty("ArchiveSha256").GetString(), sourceHash);
        JsonElement[] folders = provenance.GetProperty("Folders").EnumerateArray().ToArray();
        Assert.Equal(3, folders.Length);
        int expectedCount = folders.Sum(folder => folder.GetProperty("Messages").GetArrayLength());
        Assert.Equal(3, expectedCount);

        string root = Path.Combine(Path.GetTempPath(), "officeimo-native-migration-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            string resumedDestination = Path.Combine(root, "resumed");
            string uninterruptedDestination = Path.Combine(root, "uninterrupted");
            using var interrupted = new CancellationTokenSource();
            long writtenAtInterruption = 0;
            var progress = new InlineProgress(value => {
                if (value.CompletedCount <= 0) return;
                writtenAtInterruption = value.CompletedCount;
                interrupted.Cancel();
            });
            var options = new EmailStoreThunderbirdMigrationOptions {
                LossPolicy = OfficeLossPolicy.Report,
                CheckpointInterval = 1
            };

            Assert.ThrowsAny<OperationCanceledException>(() => EmailStore.MigrateToThunderbird(
                source, resumedDestination, new EmailStoreThunderbirdMigrationOptions {
                    LossPolicy = OfficeLossPolicy.Report,
                    CheckpointInterval = 1,
                    Progress = progress
                }, interrupted.Token));
            Assert.InRange(writtenAtInterruption, 1L, expectedCount - 1L);
            Assert.False(Directory.Exists(resumedDestination));

            EmailStoreThunderbirdMigrationReport resumed = EmailStore.MigrateToThunderbird(
                source, resumedDestination, new EmailStoreThunderbirdMigrationOptions {
                    LossPolicy = OfficeLossPolicy.Report,
                    Resume = true,
                    CheckpointInterval = 1
                });
            EmailStoreThunderbirdMigrationReport uninterrupted = EmailStore.MigrateToThunderbird(
                source, uninterruptedDestination, options);

            Assert.True(resumed.WasResumed);
            Assert.False(uninterrupted.WasResumed);
            Assert.Equal(uninterrupted.HasLoss, resumed.HasLoss);
            foreach (EmailStoreThunderbirdMigrationReport report in new[] { resumed, uninterrupted }) {
                Assert.True(report.IsCommitted, string.Join(", ", report.Diagnostics.Select(diagnostic => diagnostic.Code)));
                var verification = Assert.IsType<EmailStoreThunderbirdMigrationVerification>(report.Verification);
                Assert.True(verification.IsSuccessful);
                Assert.Equal(expectedCount, verification.ItemCount);
                Assert.Equal(expectedCount, verification.AttachmentCount);
                Assert.Equal(expectedCount, report.InspectedItems);
                Assert.Equal(expectedCount, report.WrittenItems);
                Assert.Equal(0, report.SkippedItems);
            }
            VerifyThunderbirdBundle(resumedDestination, folders, expectedCount);
            VerifyThunderbirdBundle(uninterruptedDestination, folders, expectedCount);
            Assert.Equal(sourceHash, HashFile(source));
            _output.WriteLine(
                "Classic Outlook {0}, source SHA-256 {1}, canceled after {2} of {3} messages. " +
                "MimeKit {4} reopened both results. Reported loss: {5}.",
                outlookBuild ?? outlookVersion, sourceHash, writtenAtInterruption, expectedCount,
                typeof(global::MimeKit.MimeParser).Assembly.GetName().Version, resumed.HasLoss);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    private static void VerifyThunderbirdBundle(string destination, IReadOnlyList<JsonElement> folders, int expectedCount) {
        string localFolders = Path.Combine(destination, "Local Folders");
        string[] mailboxes = Directory.GetFiles(localFolders, "*", SearchOption.AllDirectories);
        string parent = Assert.Single(mailboxes, path => Path.GetFileName(path) == folders[0].GetProperty("Name").GetString());
        string subfolders = parent + ".sbd";
        var fixturePaths = new[] {
            parent,
            Path.Combine(subfolders, folders[1].GetProperty("Name").GetString()!),
            Path.Combine(subfolders, folders[2].GetProperty("Name").GetString()!)
        };

        int count = 0;
        foreach (string mailbox in mailboxes) {
            using var stream = File.OpenRead(mailbox);
            var messages = new List<MimeMessage>();
            try {
                if (stream.Length != 0) {
                    var parser = new global::MimeKit.MimeParser(stream, MimeFormat.Mbox);
                    while (!parser.IsEndOfStream) messages.Add(parser.ParseMessage());
                }
                count += messages.Count;
                int folder = Array.IndexOf(fixturePaths, mailbox);
                if (folder < 0) {
                    Assert.Empty(messages);
                    continue;
                }
                JsonElement[] expected = folders[folder].GetProperty("Messages").EnumerateArray().ToArray();
                Assert.Equal(expected.Length, messages.Count);
                foreach (JsonElement message in expected) VerifyMessage(message, messages);
            } finally {
                foreach (MimeMessage message in messages) message.Dispose();
            }
        }
        Assert.All(fixturePaths, path => Assert.Contains(path, mailboxes));
        Assert.Equal(expectedCount, count);
    }

    private static void VerifyMessage(JsonElement expected, IReadOnlyList<MimeMessage> messages) {
        string marker = expected.GetProperty("BodyMarker").GetString()!;
        MimeMessage actual = Assert.Single(messages,
            message => message.TextBody?.IndexOf(marker, StringComparison.Ordinal) >= 0);
        Assert.Equal(expected.GetProperty("Subject").GetString(), actual.Subject);
        Assert.Contains("Fixture text \u0142 \u03b4.", actual.TextBody, StringComparison.Ordinal);
        string? status = actual.Headers["X-Mozilla-Status"];
        Assert.NotNull(status);
        Assert.Equal(4, status.Length);
        int flags = int.Parse(status, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture);
        Assert.Equal(expected.GetProperty("Read").GetBoolean(), (flags & ThunderbirdRead) != 0);
        Assert.Equal(expected.GetProperty("Flagged").GetBoolean(), (flags & ThunderbirdMarked) != 0);
        Assert.Equal(0, flags & ThunderbirdExpunged);

        var attachment = Assert.IsType<MimePart>(Assert.Single(actual.Attachments));
        Assert.Equal(expected.GetProperty("AttachmentName").GetString(), attachment.FileName);
        using var buffer = new MemoryStream();
        Assert.NotNull(attachment.Content);
        attachment.Content!.DecodeTo(buffer);
        Assert.Equal(expected.GetProperty("AttachmentBytes").GetInt64(), buffer.Length);
        buffer.Position = 0;
        Assert.Equal(expected.GetProperty("AttachmentSha256").GetString(), Hash(buffer));
    }

    private static string HashFile(string path) {
        using Stream stream = File.OpenRead(path);
        return Hash(stream);
    }

    private static string Hash(Stream stream) {
        using SHA256 digest = SHA256.Create();
        return BitConverter.ToString(digest.ComputeHash(stream)).Replace("-", string.Empty).ToLowerInvariant();
    }

    private sealed class InlineProgress : IProgress<OfficeProgress> {
        private readonly Action<OfficeProgress> _report;

        internal InlineProgress(Action<OfficeProgress> report) => _report = report;

        public void Report(OfficeProgress value) => _report(value);
    }
}

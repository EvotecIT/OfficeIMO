using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using MimeKit;
using OfficeIMO.Email.Store;

namespace OfficeIMO.Email.Benchmarks.Comparisons;

/// <summary>One isolated generated-PST fixture or full migration for the PowerForge scale suite.</summary>
internal static class ThunderbirdMailboxScaleProbe {
    private const string SubjectPrefix = "MailboxScale-";
    private const string ParentFolder = "ScaleMessages";
    private const string NestedFolder = "Nested";
    private const string EmptyFolder = "Empty";
    private const string Sender = "scale@example.test";
    private const string AttachmentName = "payload.bin";
    private const int AttachmentSize = 64 * 1024;
    private const int AttachmentInterval = 8;
    private const int CheckpointInterval = 128;

    internal static int Run(string[] args) {
        try {
            if (args.Length < 3 || !int.TryParse(args[2], NumberStyles.None, CultureInfo.InvariantCulture, out int count) ||
                count is < 2 or > 20_000) {
                throw new ArgumentException("Supply a message count from 2 through 20000.");
            }
            string source = Path.GetFullPath(args[1]);
            object result = args[0] switch {
                "prepare" when args.Length == 3 => Prepare(source, count),
                "migrate" when args.Length == 4 => Migrate(source, count, Path.GetFullPath(args[3])),
                _ => throw new ArgumentException("Use prepare <source.pst> <count> or migrate <source.pst> <count> <bundle>.")
            };
            Console.WriteLine(JsonSerializer.Serialize(result));
            return 0;
        } catch (Exception exception) {
            Console.Error.WriteLine(exception.Message);
            return 1;
        }
    }

    private static object Prepare(string source, int count) {
        using (var writer = EmailStorePstWriter.Create(source, new EmailStorePstWriterOptions {
            MaxItems = count,
            CheckpointIntervalItems = count,
            MaxIndexRecordsInMemory = 256,
            RetainCheckpointOnDispose = false
        })) {
            EmailStoreFolderId parent = writer.AddFolder(ParentFolder);
            EmailStoreFolderId nested = writer.AddFolder(NestedFolder, parent);
            writer.AddFolder(EmptyFolder, parent);
            for (int index = 0; index < count; index++) {
                var message = EmailDocument.Create()
                    .Subject(Subject(index))
                    .MessageClass("IPM.Note")
                    .From(new EmailAddress(Sender))
                    .Date(Timestamp(index));
                message.Body.Text = Body(index);
                message.MessageMetadata.IsRead = (Status(index) & 1) != 0;
                if ((Status(index) & 4) != 0) message.MessageMetadata.FollowUp.Status = OutlookFollowUpStatus.Flagged;
                if (HasAttachment(index)) {
                    message.AddAttachment(new EmailAttachment {
                        FileName = AttachmentName,
                        ContentType = "application/octet-stream",
                        Content = Payload(index),
                        Length = AttachmentSize
                    });
                }
                writer.AddItem(new EmailStoreFolderId(IsNested(index) ? nested.Value : parent.Value), message);
            }
            if (writer.Complete().ItemCount != count) throw new InvalidDataException("The PST writer did not create the requested count.");
        }
        return new {
            InputBytes = new FileInfo(source).Length,
            InputSha256 = HashFile(source),
            ExpectedMessages = count,
            ExpectedAttachments = (count + AttachmentInterval - 1) / AttachmentInterval
        };
    }

    private static object Migrate(string source, int count, string destination) {
        long inputBytes = new FileInfo(source).Length;
        string inputSha256 = HashFile(source);
        var options = new EmailStoreMailboxMigrationOptions {
            LossPolicy = OfficeLossPolicy.Report,
            MaxItems = count,
            CheckpointInterval = CheckpointInterval
        };
        using var process = Process.GetCurrentProcess();
        using var memorySampler = process.PeakWorkingSet64 == 0 ? new EmailMimeMemorySampler(process) : null;
        var clock = Stopwatch.StartNew();
        var checkpoint = new FirstCheckpoint(clock);
        EmailStoreMailboxMigrationReport report = EmailStoreConverter.MigrateMailbox(source, destination, options, checkpoint);
        double migrationMs = clock.Elapsed.TotalMilliseconds;
        long sampledWorkingSet = memorySampler?.Stop().WorkingSetBytes ?? 0;
        process.Refresh();
        long processPeakWorkingSet = process.PeakWorkingSet64;
        EmailStoreMailboxMigrationVerification? verification = report.Verification;
        if (!report.IsCommitted || verification == null || !verification.IsSuccessful || report.InspectedItems != count ||
            report.WrittenItems != count || report.SkippedItems != 0 || !checkpoint.Milliseconds.HasValue) {
            throw new InvalidDataException("Full migration and staged readback were not proven. Codes: " +
                string.Join(", ", report.Diagnostics.Select(diagnostic => diagnostic.Code).Distinct()));
        }

        double reopenStartedMs = clock.Elapsed.TotalMilliseconds;
        IndependentReadback independent = Reopen(destination, count);
        double reopenMs = clock.Elapsed.TotalMilliseconds - reopenStartedMs;
        if (verification.FolderCount != independent.Folders || verification.ItemCount != count ||
            verification.AttachmentCount != independent.Attachments || HashFile(source) != inputSha256) {
            throw new InvalidDataException("The independent output disagrees with engine verification or the source changed.");
        }
        long outputBytes = Directory.EnumerateFiles(destination, "*", SearchOption.AllDirectories)
            .Sum(path => new FileInfo(path).Length);
        return new {
            InputBytes = inputBytes,
            InputSha256 = inputSha256,
            OutputBytes = outputBytes,
            OutputItemDigest = independent.MessageDigest,
            VerifiedFolders = independent.Folders,
            VerifiedMessages = count,
            VerifiedAttachments = independent.Attachments,
            VerifiedAttachmentBytes = (long)independent.Attachments * AttachmentSize,
            FirstCheckpointMs = checkpoint.Milliseconds.Value,
            FirstCheckpointMessages = checkpoint.Messages,
            MigrationMs = migrationMs,
            IndependentReopenMs = reopenMs,
            MigrationPeakWorkingSetBytes = processPeakWorkingSet > 0 ? processPeakWorkingSet : sampledWorkingSet,
            WorkingSetObservation = processPeakWorkingSet > 0 ? "Process lifetime peak" : "Sampled peak during migration",
            CheckpointInterval,
            HasLoss = report.HasLoss,
            DiagnosticCodes = report.Diagnostics.Select(diagnostic => diagnostic.Code).Distinct().OrderBy(code => code, StringComparer.Ordinal),
            Runtime = RuntimeInformation.FrameworkDescription,
            Os = RuntimeInformation.OSDescription,
            Architecture = RuntimeInformation.ProcessArchitecture.ToString(),
            IndependentReader = typeof(global::MimeKit.MimeParser).Assembly.GetName().Version!.ToString()
        };
    }

    private static IndependentReadback Reopen(string destination, int count) {
        string root = Path.Combine(destination, "Local Folders");
        string[] mailboxes = Directory.GetFiles(root, "*", SearchOption.AllDirectories);
        string parent = mailboxes.Single(path => string.Equals(Path.GetFileName(path), ParentFolder, StringComparison.Ordinal));
        string childDirectory = parent + ".sbd";
        string nested = Path.Combine(childDirectory, NestedFolder);
        string empty = Path.Combine(childDirectory, EmptyFolder);
        if (!File.Exists(nested) || !File.Exists(empty) || new FileInfo(empty).Length != 0) {
            throw new InvalidDataException("The reopened Thunderbird layout did not preserve the nested and empty folders.");
        }

        var observed = new string?[count];
        int attachments = 0;
        foreach (string path in mailboxes) {
            using Stream stream = File.OpenRead(path);
            if (stream.Length == 0) continue;
            var parser = new global::MimeKit.MimeParser(stream, MimeFormat.Mbox);
            while (!parser.IsEndOfStream) {
                using MimeMessage message = parser.ParseMessage();
                string? subject = message.Subject;
                if (subject == null || !subject.StartsWith(SubjectPrefix, StringComparison.Ordinal) ||
                    !int.TryParse(subject.AsSpan(SubjectPrefix.Length), NumberStyles.None, CultureInfo.InvariantCulture, out int index) ||
                    index < 0 || index >= count || observed[index] != null || subject != Subject(index) ||
                    path != (IsNested(index) ? nested : parent) ||
                    !string.Equals(message.TextBody?.TrimEnd('\r', '\n'), Body(index), StringComparison.Ordinal) ||
                    message.From.Mailboxes.SingleOrDefault()?.Address != Sender || message.Date != Timestamp(index)) {
                    throw new InvalidDataException("Independent readback found an unexpected, duplicated, misplaced, or changed message.");
                }
                string? status = message.Headers["X-Mozilla-Status"];
                string? highStatus = message.Headers["X-Mozilla-Status2"];
                if (status != Status(index).ToString("X4", CultureInfo.InvariantCulture) || highStatus != "00000000") {
                    throw new InvalidDataException("Independent readback found changed Thunderbird flags.");
                }
                string attachmentHash = ReadAttachment(message, index);
                if (HasAttachment(index)) attachments++;
                observed[index] = string.Join("\t", subject, Path.GetFileName(path), message.TextBody?.TrimEnd('\r', '\n'),
                    Sender, message.Date.ToUniversalTime().ToString("O", CultureInfo.InvariantCulture), status, highStatus, attachmentHash);
            }
        }
        if (observed.Any(row => row == null) || attachments != (count + AttachmentInterval - 1) / AttachmentInterval) {
            throw new InvalidDataException("Independent readback missed a message or attachment.");
        }
        string digest = HashBytes(Encoding.UTF8.GetBytes(string.Join("\n", observed)));
        return new IndependentReadback(mailboxes.Length, attachments, digest);
    }

    private static string ReadAttachment(MimeMessage message, int index) {
        MimeEntity[] attachments = message.Attachments.ToArray();
        if (!HasAttachment(index)) {
            if (attachments.Length != 0) throw new InvalidDataException("Independent readback found an unexpected attachment.");
            return string.Empty;
        }
        if (attachments.Length != 1 || attachments[0] is not MimePart part || part.FileName != AttachmentName || part.Content == null) {
            throw new InvalidDataException("Independent readback did not find the expected MIME attachment.");
        }
        using var decoded = new MemoryStream(AttachmentSize);
        part.Content.DecodeTo(decoded);
        decoded.Position = 0;
        string hash = Convert.ToHexString(SHA256.HashData(decoded));
        if (decoded.Length != AttachmentSize || hash != HashBytes(Payload(index))) {
            throw new InvalidDataException("Independent readback found changed attachment bytes.");
        }
        return hash;
    }

    private static string Subject(int index) => SubjectPrefix + index.ToString("D6", CultureInfo.InvariantCulture);
    private static string Body(int index) => "Generated mailbox scale evidence for " + Subject(index) + ".";
    private static DateTimeOffset Timestamp(int index) => new DateTimeOffset(2026, 7, 17, 0, 0, 0, TimeSpan.Zero).AddSeconds(index);
    private static bool IsNested(int index) => index % 3 == 0;
    private static bool HasAttachment(int index) => index % AttachmentInterval == 0;
    private static int Status(int index) => (index % 2 == 0 ? 1 : 0) | (index % 5 == 0 ? 4 : 0);

    private static byte[] Payload(int index) {
        var bytes = new byte[AttachmentSize];
        uint state = (uint)index + 1;
        for (int offset = 0; offset < bytes.Length; offset++) {
            state = unchecked(state * 1664525 + 1013904223);
            bytes[offset] = (byte)(state >> 24);
        }
        return bytes;
    }

    private static string HashFile(string path) {
        using Stream input = File.OpenRead(path);
        return Convert.ToHexString(SHA256.HashData(input));
    }

    private static string HashBytes(byte[] bytes) => Convert.ToHexString(SHA256.HashData(bytes));

    private sealed record IndependentReadback(int Folders, int Attachments, string MessageDigest);

    private sealed class FirstCheckpoint(Stopwatch clock) : IProgress<EmailStoreMailboxMigrationProgress> {
        internal double? Milliseconds { get; private set; }
        internal int Messages { get; private set; }

        public void Report(EmailStoreMailboxMigrationProgress update) {
            if (Milliseconds.HasValue || update.WrittenItems <= 0) return;
            Milliseconds = clock.Elapsed.TotalMilliseconds;
            Messages = update.WrittenItems;
        }
    }
}

using System.Reflection;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Text.Json;
using OfficeIMO.Email;
using OfficeIMO.Email.AddressBook;
using OfficeIMO.Email.Store;
using OfficeIMO.Security;

namespace OfficeIMO.Fuzzing;

/// <summary>Address books, Apple Mail files, signatures, encryption, reports, salvage and mail that is saved and read again.</summary>
internal static class EmailTargets {
    private static JsonDocument Fixture(string name) {
        Assembly assembly = typeof(EmailTargets).Assembly;
        using Stream stream = assembly.GetManifestResourceStream(name) ?? throw new InvalidOperationException("The fixture " + name + " is not part of the harness.");
        return JsonDocument.Parse(stream);
    }

    internal static readonly Lazy<JsonDocument> DkimFixture = new(static () => Fixture("dkimpy-signed.json")), ArcFixture = new(static () => Fixture("arc-test-suite-validation.json")),
        PgpFixture = new(static () => Fixture("pgpy-messages.json"));

    private static readonly Lazy<EmailDkimStaticKeyResolver> Keys = new(static () => {
        var records = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (JsonElement test in ArcFixture.Value.RootElement.EnumerateArray()) {
            foreach (JsonProperty record in test.GetProperty("txtRecords").EnumerateObject()) records.TryAdd(record.Name, record.Value.GetString()!);
        }
        foreach (JsonProperty record in DkimFixture.Value.RootElement.GetProperty("records").EnumerateObject()) records.TryAdd(record.Name, record.Value.GetString()!);
        var keys = new EmailDkimStaticKeyResolver();
        foreach ((string name, string record) in records) keys.Add(name, record);
        return keys;
    });

    private static readonly Lazy<OfficeOpenPgpKeySet> PgpKeys = new(static () => {
        JsonElement keys = PgpFixture.Value.RootElement.GetProperty("keys");
        byte[][] Named(string kind) => keys.EnumerateObject().Where(key => key.Name.EndsWith(kind, StringComparison.Ordinal))
            .Select(static key => key.Value.GetBytesFromBase64()).ToArray();
        return new OfficeOpenPgpKeySet(Named("Public"), Named("Secret"), _ => keys.GetProperty("alicePassphrase").GetString()!.ToCharArray());
    });

    public static IReadOnlyList<FuzzTarget> All { get; } = [
        new("address-book", "OfflineAddressBook.Open on uncompressed version 4 details files, then entries, search and validation", [".oab"], ReadAddressBook, EmailSeeds.AddressBook,
            RepairChecksums: Checksums.Repair),
        new("emlx", "EmailStore.Open on Apple Mail messages with XML and binary metadata, reading every item", [".emlx"], ReadAppleMail, EmailSeeds.AppleMail),
        new("mail-folder", "EmailStore.Open on folders with Apple Mail, Maildir, mbox and Outlook Express files, reading every item", [], bytes => FolderInput.Open(bytes, ReadMailFolder), EmailSeeds.MailFolder),
        new("mail-authentication", "EmailDkim.VerifyAsync and EmailArc.VerifyAsync with the keys of the fixtures", [], bytes => Authenticate(bytes, Keys.Value), EmailSeeds.SignedMail),
        new("dkim-key", "EmailDkim.VerifyAsync on a signed message, with the input as the DNS record of its key", [], VerifyWithKey, EmailSeeds.KeyRecords),
        new("mail-pgp", "EmailDocument.Security on OpenPGP messages, verifying and decrypting with throwaway keys", [], ReadPgp, EmailSeeds.Pgp),
        new("mail-smime", "EmailDocument.Security on S/MIME messages, verifying and decrypting with a throwaway certificate", [], ReadSmime, EmailSeeds.Smime),
        new("fast-transfer", "FastTransferMessage.Load, then the message as an email", [], bytes => _ = FastTransferMessage.Load(new MemoryStream(bytes)).ToEmailDocument(), EmailSeeds.FastTransfer),
        new("mail-explain", "EmailDocument.ExplainAsync and EmailReport.TryRead on messages and delivery reports", [".eml"], Explain, EmailSeeds.Reports),
        new("mail-salvage", "EmailStore.Salvage on damaged DBX and OLM stores", [".dbx", ".olm"], Salvage, MaxSeedBytes: 160 * 1024),
        new("pst-recovery", "EmailStore validation, recoverable items, associated data, reminders and archive analysis on PST stores", [], ExamineStore, SeedGenerator.Pst),
        new("outlook-values", "The binary values inside Outlook items: recurrences, time zones, votes, user fields, address identifiers and compressed RTF", [], ReadOutlookValue, EmailSeeds.OutlookValues),
        new("store-settings", "EmailStoreConfigurationDictionary.Parse, then writing it and reading it back", [], ReadSettings, EmailSeeds.Settings),
        new("calendar-contact-writers", "IcsDocument and VCardDocument, then saving and reading the copy", [".ics", ".vcf"], RewriteContentLines, MaxSeedBytes: 64 * 1024),
        new("mail-writers", "EmailDocument.Load, then saving as EML, MSG, TNEF and EMLX and reading each copy", [".eml"], RewriteMail, SeedGenerator.Msg, MaxSeedBytes: 32 * 1024),
        new("mailbox-writers", "EmailMailbox.Load, then saving the mailbox and reading the copy", [".mbox"], RewriteMailbox, SeedGenerator.Mbox, MaxSeedBytes: 64 * 1024),
    ];

    private static void ReadAddressBook(byte[] bytes) => ArchiveTargets.EachStep(
        () => _ = OfflineAddressBook.InspectFile(new MemoryStream(bytes), "udetails.oab").Length,
        () => {
            using OfflineAddressBook book = OfflineAddressBook.Open(new MemoryStream(bytes));
            ArchiveTargets.EachStep(
                () => {
                    foreach (OfflineAddressBookEntryReference reference in book.EnumerateEntryReferences().Take(64)) {
                        OfflineAddressBookEntry entry = book.ReadEntry(reference);
                        _ = entry.ToEmailAddress().Address;
                        _ = entry.ToOutlookContact();
                        _ = entry.ToSummary().DisplayName;
                    }
                },
                () => _ = book.Validate().RecordsScanned,
                () => _ = book.Search(Query()).Results.Count,
                () => _ = book.BuildIdentityIndex().Resolve("ada@example.test"));
        });

    private static OfflineAddressBookSearchQuery Query() {
        var query = new OfflineAddressBookSearchQuery();
        query.Terms.Add("example");
        return query;
    }

    private static void ReadAppleMail(byte[] bytes) => ArchiveTargets.EachStep(
        () => FuzzTargets.OpenEmailStore(bytes, "fuzz.emlx"),
        () => FuzzTargets.OpenEmailStore(bytes, "fuzz.partial.emlx"));

    private static void ReadMailFolder(string folder) {
        using EmailStore store = EmailStore.Open(folder);
        FuzzTargets.ReadItems(store);
        _ = store.GetCatalogFingerprint();
        _ = store.Inspect();
    }

    private static void Authenticate(byte[] bytes, IEmailDkimKeyResolver keys) {
        _ = EmailDkim.VerifyAsync(bytes, keys, OfficeSecurityProvider.Default).GetAwaiter().GetResult().Signatures.Count;
        _ = EmailArc.VerifyAsync(bytes, keys, OfficeSecurityProvider.Default).GetAwaiter().GetResult().Sets.Count;
    }

    private static void VerifyWithKey(byte[] bytes) =>
        _ = EmailDkim.VerifyAsync(EmailSeeds.FirstSignedMessage.Value, new InputKeys(Encoding.UTF8.GetString(bytes)), OfficeSecurityProvider.Default).GetAwaiter().GetResult().Signatures.Count;

    private sealed class InputKeys(string record) : IEmailDkimKeyResolver {
        public Task<EmailDkimKeyLookupResult> ResolveTxtAsync(string queryName, CancellationToken cancellationToken = default) =>
            Task.FromResult(EmailDkimKeyLookupResult.Found(record.Split('\n')));
    }

    private static void ReadPgp(byte[] bytes) {
        EmailDocument document = EmailDocument.Load(bytes);
        ArchiveTargets.EachStep(
            () => _ = document.Security.Verify(OfficeSecurityProvider.Default, PgpKeys.Value).IsValid,
            () => _ = document.Security.Decrypt(OfficeSecurityProvider.Default, PgpKeys.Value).IsDecrypted);
    }

    // Without a chain nothing asks the operating system for certificates or the network for revocation lists.
    private static void ReadSmime(byte[] bytes) {
        EmailDocument document = EmailDocument.Load(bytes);
        var verification = new CmsVerificationOptions();
        verification.CertificateValidation.ValidateChain = false;
        verification.CertificateValidation.RevocationMode = X509RevocationMode.NoCheck;
        ArchiveTargets.EachStep(
            () => _ = document.Security.Verify(OfficeSecurityProvider.Default, verification).IsValid,
            () => _ = document.Security.Decrypt(EmailSeeds.Certificate.Value, OfficeSecurityProvider.Default).IsDecrypted);
    }

    private static void Explain(byte[] bytes) {
        EmailDocument document = EmailDocument.Load(bytes);
        _ = document.ExplainAsync(new EmailExplanationOptions { KeyResolver = Keys.Value, SignatureVerifier = OfficeSecurityProvider.Default }).GetAwaiter().GetResult().Findings.Count;
        _ = EmailReport.TryRead(document, out _);
    }

    private static void Salvage(byte[] bytes) => FolderInput.InTemporaryFolder(folder => {
        string destination = Path.Combine(folder, "recovered");
        EmailStoreSalvageReport report = EmailStore.Salvage(new MemoryStream(bytes), destination, new EmailStoreSalvageOptions { MaxRecoveredItems = 64 });
        string? outside = Directory.EnumerateFileSystemEntries(folder).FirstOrDefault(path => path != destination);
        if (outside is not null) throw new InvalidOperationException("Salvage wrote outside its folder: " + Path.GetFileName(outside));
        _ = report.Diagnostics.Count;
    });

    private static void ExamineStore(byte[] bytes) {
        using EmailStore store = EmailStore.Open(new MemoryStream(bytes), new EmailStoreReaderOptions { SourceName = "fuzz.pst", IncludeOrphanedItems = true, IncludeAssociatedItems = true });
        ArchiveTargets.EachStep(
            () => _ = store.Validate(new EmailStoreValidationOptions { VerifyStructuralIntegrity = true }).ItemsScanned,
            () => _ = store.DiscoverRecoverableItems().RecoveredItems.Count,
            () => _ = store.ReadAssociatedData(),
            () => _ = store.GetReminders(),
            () => _ = store.AnalyzeArchive(),
            () => _ = store.BuildConversationGraph());
    }

    // The first byte names the value, because nothing in the bytes does.
    private static void ReadOutlookValue(byte[] bytes) {
        if (bytes.Length == 0) throw new InvalidDataException("The input is empty.");
        byte[] value = bytes[1..];
        switch (bytes[0] % 8) {
            case 0:
                OutlookRecurrence appointment = OutlookRecurrenceBinary.DecodeAppointment(value);
                _ = OutlookRecurrenceBinary.EncodeRepresentableAppointment(appointment, 1252);
                break;
            case 1:
                _ = OutlookRecurrenceBinary.EncodeTask(OutlookRecurrenceBinary.DecodeTask(value));
                break;
            case 2:
                OutlookTimeZoneBinary.DecodeDefinition(OutlookTimeZoneBinary.EncodeDefinition(OutlookTimeZoneBinary.DecodeDefinition(value)));
                break;
            case 3:
                OutlookTimeZoneBinary.DecodeStructure(OutlookTimeZoneBinary.EncodeStructure(OutlookTimeZoneBinary.DecodeStructure(value)));
                break;
            case 4:
                FuzzTargets.Accept(OutlookVotingCodec.TryDecode(value, 1252, new List<OutlookVoteOption>(), out _));
                break;
            case 5:
                _ = OutlookUserPropertyDefinitionCodec.Parse(value, 1252);
                break;
            case 6:
                _ = OutlookEntryIdCodec.Classify(value);
                FuzzTargets.Accept(OutlookEntryIdCodec.TryDecodeOneOff(value, out _, out _));
                break;
            default:
                FuzzTargets.Accept(MapiCompressedRtfCodec.TryDecompress(value, 16 * 1024 * 1024, new List<EmailDiagnostic>(), "value", default, out byte[] rtf));
                byte[] packed = MapiCompressedRtfCodec.Compress(rtf);
                if (!MapiCompressedRtfCodec.TryDecompress(packed, long.MaxValue, new List<EmailDiagnostic>(), "value", default, out byte[] copy) || !copy.AsSpan().SequenceEqual(rtf)) {
                    throw new InvalidOperationException("Compressed RTF reads back differently from what was written.");
                }
                break;
        }
    }

    private static void ReadSettings(byte[] bytes) {
        EmailStoreConfigurationDictionary settings = EmailStoreConfigurationDictionary.Parse(bytes);
        if (!settings.IsProtocolEnvelopeValid) throw new InvalidDataException("The settings can be read but not written.");
        byte[] written = settings.ToXml();
        ArchiveTargets.Written("store settings", () => {
            EmailStoreConfigurationDictionary copy = EmailStoreConfigurationDictionary.Parse(written);
            if (!settings.Entries.Keys.Order(StringComparer.Ordinal).SequenceEqual(copy.Entries.Keys.Order(StringComparer.Ordinal))) {
                throw new InvalidOperationException("The saved settings hold other names than the ones that were read.");
            }
        });
    }

    private static void RewriteContentLines(byte[] bytes) => ArchiveTargets.EachStep(
        () => {
            IcsDocument calendar = IcsDocument.Load(bytes);
            byte[] written = calendar.ToBytes();
            ArchiveTargets.Written("iCalendar", () => Unchanged(written, IcsDocument.Load(written).ToBytes(), "calendar"));
            _ = calendar.ToEmails().Count;
        },
        () => {
            VCardDocument cards = VCardDocument.Load(bytes);
            byte[] written = cards.ToBytes();
            ArchiveTargets.Written("vCard", () => Unchanged(written, VCardDocument.Load(written).ToBytes(), "vCard"));
            _ = cards.ToEmails().Count;
        });

    private static void Unchanged(byte[] first, byte[] second, string name) {
        // The reader accepts the \" of older programs, so a parameter that ends with a backslash can be read in two ways.
        if (first.AsSpan().IndexOf("\\\""u8) >= 0) return;
        if (!first.AsSpan().SequenceEqual(second)) throw new InvalidOperationException("A saved " + name + " changes when it is read and saved again.");
    }

    // A save may be refused when the target cannot hold the message. A copy that was written has to say the same.
    private static void RewriteMail(byte[] bytes) {
        EmailDocument document = EmailDocument.Load(bytes);
        foreach (EmailFileFormat format in new[] { EmailFileFormat.Eml, EmailFileFormat.OutlookMsg, EmailFileFormat.Tnef }) {
            var output = new MemoryStream();
            bool same;
            try {
                EmailSaveReport report = document.Save(output, new EmailSaveOptions { Format = format, LossPolicy = OfficeLossPolicy.Report });
                // The copy may differ where the report says so.
                same = report.NativeDiagnostics.All(static diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Information);
            } catch (Exception exception) when (ContractExceptions.IsExpected(exception)) {
                continue;
            }
            byte[] written = output.ToArray();
            ArchiveTargets.Written(format, () => {
                EmailDocument copy = EmailDocument.Load(written);
                if (same) Compare(document, copy, format.ToString());
            });
        }
    }

    private static void RewriteMailbox(byte[] bytes) {
        EmailMailbox mailbox = EmailMailbox.Load(bytes);
        byte[] written = mailbox.ToBytes(new EmailMailboxSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        ArchiveTargets.Written("mbox", () => {
            EmailMailbox copy = EmailMailbox.Load(written);
            if (copy.Messages.Count != mailbox.Messages.Count) {
                throw new InvalidOperationException($"The saved mailbox holds {copy.Messages.Count} messages instead of {mailbox.Messages.Count}.");
            }
        });
    }

    private static void Compare(EmailDocument document, EmailDocument copy, string format) {
        if (Header(document.Subject) != Header(copy.Subject)) throw new InvalidOperationException("The subject changed in " + format + ".");
        if (document.Attachments.Count != copy.Attachments.Count) {
            throw new InvalidOperationException($"{format} holds {copy.Attachments.Count} attachments instead of {document.Attachments.Count}.");
        }
        if (Plain(document.Body.Text) != Plain(copy.Body.Text)) throw new InvalidOperationException("The text changed in " + format + ".");
    }

    // A header is written without control characters, so that no text can add another header.
    private static string Header(string? text) => string.Concat((text ?? string.Empty).Where(static character => !char.IsControl(character))).Trim();

    // Line ends, outer white space and the null characters that end a text belong to the format.
    private static string Plain(string? text) => (text ?? string.Empty).Replace("\0", string.Empty).ReplaceLineEndings("\n").Trim();
}

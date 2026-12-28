#if NET10_0_OR_GREATER
using BenchmarkDotNet.Attributes;
using OfficeIMO.Email.Store;
using MeziantouMapi = Meziantou.Framework.Email.Mapi;
using MeziantouPst = Meziantou.Framework.Email.Storage;
using MsgReaderOutlook = MsgReader.Outlook;
using OneMailApi = RecursiveAI.OneMail;
using OneMailMapi = RecursiveAI.OneMail.Mapi;
using OneMailPst = RecursiveAI.OneMail.Pst.Messaging;

namespace OfficeIMO.Email.Benchmarks.Comparisons;

/// <summary>
/// Outlook MSG and PST workflows of OfficeIMO.Email, OneMail and Meziantou.Framework.Email over the message contract of
/// the MIME comparison: the same subject, sender, recipients, bodies and attachments. MimeKit has neither format.
/// MsgReader takes part in reading MSG files, the only one of these jobs it does.
/// </summary>
internal static class EmailOutlookComparison {
    internal const int StoreMessages = 250;

    internal static OneMailMapi.MapiMessage CreateOneMailMapi(EmailMimeBenchmarkScale scale) =>
        new RecursiveAI.OneMail.Conversion.OxcMail.MimeToMapiConverter()
            .Convert(EmailMimeComparisonCorpus.CreateOneMailMessage(scale).ToEntity()).Value
        ?? throw new InvalidDataException("OneMail did not convert the prepared message to MAPI.");

    internal static MeziantouMapi.MapiMessageBuilder CreateMeziantouMapi(EmailMimeBenchmarkScale scale) =>
        EmailMimeComparisonCorpus.CreateMeziantouMessage(scale).ToMapiBuilder();

    internal static byte[] WriteOfficeMsg(EmailDocument document) =>
        document.ToBytes(new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg });

    internal static byte[] WriteOneMailMsg(OneMailMapi.MapiMessage message) => OneMailApi.Msg.MsgWriter.ToArray(message);

    internal static byte[] WriteMeziantouMsg(MeziantouMapi.MapiMessageBuilder message) => MeziantouMapi.MsgFile.ToByteArray(message);

    /// <summary>Opens the MSG and hands its message to <paramref name="read"/> while the file is open.</summary>
    internal static T ReadOneMailMsg<T>(byte[] msg, Func<OneMailApi.IMailItem, T> read) {
        using OneMailApi.MailContainer container = OneMailApi.Mail.Open(new MemoryStream(msg, writable: false));
        return read(container.Enumerate().Single());
    }

    internal static int Consume(MeziantouMapi.MapiMessage message) {
        int checksum = (message.Subject?.Length ?? 0) +
                       (message.Body?.Length ?? 0) +
                       (message.BodyHtml?.Length ?? 0) +
                       message.Recipients.Count;
        foreach (MeziantouMapi.MapiAttachment attachment in message.Attachments) {
            checksum = EmailMimeComparisonValidation.ConsumeBytes(checksum, attachment.GetContent());
        }
        return checksum;
    }

    internal static EmailMimeObservation Observe(MeziantouMapi.MapiMessage message) => new(
        message.Subject ?? string.Empty,
        EmailMimeComparisonValidation.NormalizeAddress(message.SenderSmtpAddress ?? message.SenderEmailAddress),
        Addresses(message, MeziantouMapi.MapiRecipientType.To),
        Addresses(message, MeziantouMapi.MapiRecipientType.Cc),
        EmailMimeComparisonValidation.NormalizeBody(message.Body),
        EmailMimeComparisonValidation.NormalizeBody(message.BodyHtml),
        message.Attachments.Select(attachment => EmailMimeComparisonValidation.ObserveAttachment(attachment.Name, attachment.GetContent())).ToArray());

    private static string[] Addresses(MeziantouMapi.MapiMessage message, MeziantouMapi.MapiRecipientType type) =>
        message.Recipients.Where(recipient => recipient.RecipientType == type)
            .Select(recipient => EmailMimeComparisonValidation.NormalizeAddress(recipient.SmtpAddress ?? recipient.EmailAddress))
            .ToArray();

    internal static int ConsumeMsgReader(byte[] msg) {
        using var message = new MsgReaderOutlook.Storage.Message(new MemoryStream(msg, writable: false));
        int checksum = (message.Subject?.Length ?? 0) +
                       (message.BodyText?.Length ?? 0) +
                       (message.BodyHtml?.Length ?? 0) +
                       message.Recipients.Count;
        foreach (object item in message.Attachments) {
            checksum = EmailMimeComparisonValidation.ConsumeBytes(checksum, ((MsgReaderOutlook.Storage.Attachment)item).Data);
        }
        return checksum;
    }

    internal static EmailMimeObservation ObserveMsgReader(byte[] msg) {
        using var message = new MsgReaderOutlook.Storage.Message(new MemoryStream(msg, writable: false));
        string[] Addresses(MsgReaderOutlook.RecipientType type) => message.Recipients.Where(recipient => recipient.Type == type)
            .Select(recipient => EmailMimeComparisonValidation.NormalizeAddress(recipient.Email)).ToArray();
        return new(
            message.Subject ?? string.Empty,
            EmailMimeComparisonValidation.NormalizeAddress(message.Sender?.Email),
            Addresses(MsgReaderOutlook.RecipientType.To),
            Addresses(MsgReaderOutlook.RecipientType.Cc),
            EmailMimeComparisonValidation.NormalizeBody(message.BodyText),
            EmailMimeComparisonValidation.NormalizeBody(message.BodyHtml),
            message.Attachments.Cast<MsgReaderOutlook.Storage.Attachment>()
                .Select(attachment => EmailMimeComparisonValidation.ObserveAttachment(attachment.FileName, attachment.Data)).ToArray());
    }

    internal static void WriteOfficePst(string path, EmailDocument document) {
        File.Delete(path);
        using EmailStorePstWriter writer = EmailStorePstWriter.Create(path);
        EmailStoreFolderId folder = writer.AddFolder("Benchmark");
        for (int index = 0; index < StoreMessages; index++) writer.AddItem(folder, document);
        writer.Complete();
    }

    internal static void WriteOneMailPst(string path, OneMailMapi.MapiMessage message) {
        File.Delete(path);
        using OneMailPst.PstBuilder writer = OneMailPst.PstBuilder.Create(path);
        OneMailPst.PstFolderWriter folder = writer.IpmSubtree.CreateFolder("Benchmark", "IPF.Note");
        for (int index = 0; index < StoreMessages; index++) folder.AddMessage(message);
        writer.Complete();
        writer.Dispose();
        FlushToDisk(path);
    }

    internal static void WriteMeziantouPst(string path, MeziantouMapi.MapiMessageBuilder message) {
        File.Delete(path);
        using MeziantouPst.PstWriter writer = MeziantouPst.PstWriter.Create(path);
        MeziantouPst.PstWriterFolder folder = writer.RootFolder.CreateFolder("Benchmark", "IPF.Note");
        for (int index = 0; index < StoreMessages; index++) folder.AddItem(message);
        writer.Complete();
        writer.Dispose();
        FlushToDisk(path);
    }

    // OfficeIMO returns from Complete once the store is on the disk. The other writers leave it in the system's cache, so
    // their lanes flush the finished file and every lane ends with the same guarantee.
    private static void FlushToDisk(string path) {
        using var file = new FileStream(path, FileMode.Open, FileAccess.Write);
        file.Flush(flushToDisk: true);
    }

    internal static IEnumerable<T> ReadOfficePst<T>(string path, Func<EmailDocument, T> read) {
        using EmailStore session = EmailStore.Open(path);
        foreach (EmailStoreItemReference reference in session.EnumerateItems()) yield return read(session.ReadItem(reference).Document);
    }

    internal static IEnumerable<T> ReadOneMailPst<T>(string path, Func<OneMailApi.IMailItem, T> read) {
        using OneMailApi.MailContainer container = OneMailApi.Mail.Open(path);
        foreach (OneMailApi.IMailItem item in container.Enumerate()) yield return read(item);
    }

    internal static IEnumerable<T> ReadMeziantouPst<T>(string path, Func<MeziantouMapi.MapiMessage, T> read) {
        using MeziantouPst.PstFile file = MeziantouPst.PstFile.Open(path);
        foreach (T value in Visit(file.RootFolder, read)) yield return value;
    }

    private static IEnumerable<T> Visit<T>(MeziantouPst.PstFolder folder, Func<MeziantouMapi.MapiMessage, T> read) {
        foreach (MeziantouMapi.MapiMessage message in folder.EnumerateItems()) yield return read(message);
        foreach (MeziantouPst.PstFolder child in folder.Folders) {
            foreach (T value in Visit(child, read)) yield return value;
        }
    }

    /// <summary>Every message of the store must match the corpus; one that differs is reported as the store's observation.</summary>
    internal static EmailMimeObservation ObserveStore(IEnumerable<EmailMimeObservation> messages, EmailMimeObservation expected, string reader) {
        EmailMimeObservation[] all = messages.ToArray();
        if (all.Length != StoreMessages) throw new InvalidDataException($"{reader} read {all.Length} of {StoreMessages} messages.");
        return all.FirstOrDefault(message => !EmailMimeComparisonValidation.Equivalent(expected, message)) ?? all[0];
    }
}

/// <summary>
/// Compares opening an Outlook MSG file, reading both bodies and the recipients, and decoding every attachment. The input
/// is written by Meziantou.Framework.Email, so OfficeIMO doesn't read its own output.
/// </summary>
[MemoryDiagnoser]
public class EmailMsgReadBenchmarks {
    private byte[] _input = [];

    [ParamsSource(nameof(Scales))]
    public string Scale { get; set; } = string.Empty;

    public IEnumerable<string> Scales() => EmailMimeComparisonCorpus.ScaleNames;

    [GlobalSetup]
    public void Setup() {
        EmailMimeBenchmarkScale scale = EmailMimeComparisonCorpus.Get(Scale);
        _input = EmailOutlookComparison.WriteMeziantouMsg(EmailOutlookComparison.CreateMeziantouMapi(scale));
        EmailMimeObservation expected = EmailMimeComparisonCorpus.CreateExpectedObservation(scale);
        EmailMimeComparisonValidation.RecordLane("OfficeIMO", Scale, expected, ("OfficeIMO", EmailMimeComparisonValidation.ObserveOffice(_input)));
        EmailMimeComparisonValidation.RecordLane("OneMail", Scale, expected,
            ("OneMail", EmailOutlookComparison.ReadOneMailMsg(_input, EmailMimeComparisonValidation.ObserveOneMail)));
        EmailMimeComparisonValidation.RecordLane("Meziantou.Framework.Email", Scale, expected,
            ("Meziantou", EmailOutlookComparison.Observe(MeziantouMapi.MsgFile.Load(_input))));
        EmailMimeComparisonValidation.RecordLane("MsgReader", Scale, expected, ("MsgReader", EmailOutlookComparison.ObserveMsgReader(_input)));
    }

    [Benchmark(Baseline = true)]
    [BenchmarkCategory("library:OfficeIMO", "case:Default")]
    public int OfficeIMO() => EmailMimeComparisonValidation.ConsumeOffice(_input);

    [Benchmark]
    [BenchmarkCategory("library:MsgReader", "case:Default")]
    public int MsgReader() => EmailOutlookComparison.ConsumeMsgReader(_input);

    [Benchmark]
    [BenchmarkCategory("library:OneMail", "case:Default")]
    public int OneMail() => EmailOutlookComparison.ReadOneMailMsg(_input, EmailMimeComparisonValidation.ConsumeOneMail);

    [Benchmark]
    [BenchmarkCategory("library:Meziantou.Framework.Email", "case:Default")]
    public int Meziantou() => EmailOutlookComparison.Consume(MeziantouMapi.MsgFile.Load(_input));
}

/// <summary>Compares serializing one equivalent prepared message as an Outlook MSG file in memory.</summary>
[MemoryDiagnoser]
public class EmailMsgWriteBenchmarks {
    private EmailDocument _office = null!;
    private OneMailMapi.MapiMessage _oneMail = null!;
    private MeziantouMapi.MapiMessageBuilder _meziantou = null!;

    [ParamsSource(nameof(Scales))]
    public string Scale { get; set; } = string.Empty;

    public IEnumerable<string> Scales() => EmailMimeComparisonCorpus.ScaleNames;

    [GlobalSetup]
    public void Setup() {
        EmailMimeBenchmarkScale scale = EmailMimeComparisonCorpus.Get(Scale);
        _office = EmailMimeComparisonCorpus.CreateOfficeDocument(scale);
        _oneMail = EmailOutlookComparison.CreateOneMailMapi(scale);
        _meziantou = EmailOutlookComparison.CreateMeziantouMapi(scale);
        EmailMimeObservation expected = EmailMimeComparisonCorpus.CreateExpectedObservation(scale);
        Validate("OfficeIMO", OfficeIMO(), expected);
        Validate("OneMail", OneMail(), expected);
        Validate("Meziantou.Framework.Email", Meziantou(), expected);
    }

    // Every output is read back by all three libraries, so no writer is checked only by its own reader.
    private void Validate(string library, byte[] output, EmailMimeObservation expected) =>
        EmailMimeComparisonValidation.RecordLane(library, Scale, expected,
            ("OfficeIMO", EmailMimeComparisonValidation.ObserveOffice(output)),
            ("OneMail", EmailOutlookComparison.ReadOneMailMsg(output, EmailMimeComparisonValidation.ObserveOneMail)),
            ("Meziantou", EmailOutlookComparison.Observe(MeziantouMapi.MsgFile.Load(output))));

    [Benchmark(Baseline = true)]
    [BenchmarkCategory("library:OfficeIMO", "case:Default")]
    public byte[] OfficeIMO() => EmailOutlookComparison.WriteOfficeMsg(_office);

    [Benchmark]
    [BenchmarkCategory("library:OneMail", "case:Default")]
    public byte[] OneMail() => EmailOutlookComparison.WriteOneMailMsg(_oneMail);

    [Benchmark]
    [BenchmarkCategory("library:Meziantou.Framework.Email", "case:Default")]
    public byte[] Meziantou() => EmailOutlookComparison.WriteMeziantouMsg(_meziantou);
}

/// <summary>
/// Compares opening a PST of 250 messages from disk, visiting every folder, and reading each message's bodies, recipients
/// and attachment. The store is written by Meziantou.Framework.Email, so OfficeIMO doesn't read its own output.
/// </summary>
[MemoryDiagnoser]
public class EmailPstReadBenchmarks {
    private string _path = string.Empty;

    [Params("Small")]
    public string Scale { get; set; } = string.Empty;

    [GlobalSetup]
    public void Setup() {
        EmailMimeBenchmarkScale scale = EmailMimeComparisonCorpus.Get(Scale);
        _path = Path.Combine(Path.GetTempPath(), "officeimo-pst-read-" + Guid.NewGuid().ToString("N") + ".pst");
        EmailOutlookComparison.WriteMeziantouPst(_path, EmailOutlookComparison.CreateMeziantouMapi(scale));
        EmailMimeObservation expected = EmailMimeComparisonCorpus.CreateExpectedObservation(scale);
        EmailMimeComparisonValidation.RecordLane("OfficeIMO", Scale, expected,
            ("OfficeIMO", EmailOutlookComparison.ObserveStore(EmailOutlookComparison.ReadOfficePst(_path, EmailMimeComparisonValidation.ObserveOffice), expected, "OfficeIMO")));
        EmailMimeComparisonValidation.RecordLane("OneMail", Scale, expected,
            ("OneMail", EmailOutlookComparison.ObserveStore(EmailOutlookComparison.ReadOneMailPst(_path, EmailMimeComparisonValidation.ObserveOneMail), expected, "OneMail")));
        EmailMimeComparisonValidation.RecordLane("Meziantou.Framework.Email", Scale, expected,
            ("Meziantou", EmailOutlookComparison.ObserveStore(EmailOutlookComparison.ReadMeziantouPst(_path, EmailOutlookComparison.Observe), expected, "Meziantou")));
    }

    [Benchmark(Baseline = true)]
    [BenchmarkCategory("library:OfficeIMO", "case:Default")]
    public int OfficeIMO() => Sum(EmailOutlookComparison.ReadOfficePst(_path, EmailMimeComparisonValidation.ConsumeOffice));

    [Benchmark]
    [BenchmarkCategory("library:OneMail", "case:Default")]
    public int OneMail() => Sum(EmailOutlookComparison.ReadOneMailPst(_path, EmailMimeComparisonValidation.ConsumeOneMail));

    [Benchmark]
    [BenchmarkCategory("library:Meziantou.Framework.Email", "case:Default")]
    public int Meziantou() => Sum(EmailOutlookComparison.ReadMeziantouPst(_path, EmailOutlookComparison.Consume));

    [GlobalCleanup]
    public void Cleanup() => File.Delete(_path);

    private static int Sum(IEnumerable<int> values) {
        int total = 0;
        foreach (int value in values) total = unchecked(total * 31 + value);
        return total;
    }
}

/// <summary>Compares writing a new Unicode PST of 250 equivalent prepared messages in one folder and flushing it to the disk.</summary>
[MemoryDiagnoser]
public class EmailPstWriteBenchmarks {
    private string _path = string.Empty;
    private EmailDocument _office = null!;
    private OneMailMapi.MapiMessage _oneMail = null!;
    private MeziantouMapi.MapiMessageBuilder _meziantou = null!;

    [Params("Small")]
    public string Scale { get; set; } = string.Empty;

    [GlobalSetup]
    public void Setup() {
        EmailMimeBenchmarkScale scale = EmailMimeComparisonCorpus.Get(Scale);
        _path = Path.Combine(Path.GetTempPath(), "officeimo-pst-write-" + Guid.NewGuid().ToString("N") + ".pst");
        _office = EmailMimeComparisonCorpus.CreateOfficeDocument(scale);
        _oneMail = EmailOutlookComparison.CreateOneMailMapi(scale);
        _meziantou = EmailOutlookComparison.CreateMeziantouMapi(scale);
        EmailMimeObservation expected = EmailMimeComparisonCorpus.CreateExpectedObservation(scale);
        OfficeIMO();
        Validate("OfficeIMO", expected);
        OneMail();
        Validate("OneMail", expected);
        Meziantou();
        Validate("Meziantou.Framework.Email", expected);
    }

    // Every store is read back by all three libraries, so no writer is checked only by its own reader.
    private void Validate(string library, EmailMimeObservation expected) =>
        EmailMimeComparisonValidation.RecordLane(library, Scale, expected,
            ("OfficeIMO", EmailOutlookComparison.ObserveStore(EmailOutlookComparison.ReadOfficePst(_path, EmailMimeComparisonValidation.ObserveOffice), expected, "OfficeIMO reading " + library)),
            ("OneMail", EmailOutlookComparison.ObserveStore(EmailOutlookComparison.ReadOneMailPst(_path, EmailMimeComparisonValidation.ObserveOneMail), expected, "OneMail reading " + library)),
            ("Meziantou", EmailOutlookComparison.ObserveStore(EmailOutlookComparison.ReadMeziantouPst(_path, EmailOutlookComparison.Observe), expected, "Meziantou reading " + library)));

    [Benchmark(Baseline = true)]
    [BenchmarkCategory("library:OfficeIMO", "case:Default")]
    public void OfficeIMO() => EmailOutlookComparison.WriteOfficePst(_path, _office);

    [Benchmark]
    [BenchmarkCategory("library:OneMail", "case:Default")]
    public void OneMail() => EmailOutlookComparison.WriteOneMailPst(_path, _oneMail);

    [Benchmark]
    [BenchmarkCategory("library:Meziantou.Framework.Email", "case:Default")]
    public void Meziantou() => EmailOutlookComparison.WriteMeziantouPst(_path, _meziantou);

    [GlobalCleanup]
    public void Cleanup() => File.Delete(_path);
}
#endif

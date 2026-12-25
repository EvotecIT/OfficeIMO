using OfficeIMO.Email.Store;

namespace OfficeIMO.Email;

/// <summary>The whole-store exports, so that one test can cover all of them.</summary>
public enum MailboxTarget { Mbox, Maildir, ZimbraTgz }

/// <summary>Opens a store and runs one conversion of it, so that tests of the conversions name only their inputs.</summary>
internal static class StoreConversion {
    internal static EmailStorePstConversionReport ToPst(string source, string destination, EmailStoreReaderOptions? readerOptions = null,
        EmailStorePstConversionOptions? conversionOptions = null, CancellationToken cancellationToken = default) {
        using EmailStore store = EmailStore.Open(source, readerOptions, cancellationToken);
        return store.SaveAsPst(destination, conversionOptions, cancellationToken);
    }

    internal static EmailStoreMailboxConversionReport ToMailbox(string source, string destination, MailboxTarget format,
        EmailStoreReaderOptions? readerOptions = null, EmailStoreMailboxConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        using EmailStore store = EmailStore.Open(source, readerOptions, cancellationToken);
        return ToMailbox(store, destination, format, options, cancellationToken);
    }

    internal static EmailStoreMailboxConversionReport ToMailbox(EmailStore store, string destination, MailboxTarget format,
        EmailStoreMailboxConversionOptions? options = null, CancellationToken cancellationToken = default) {
        return format switch {
            MailboxTarget.Mbox => store.SaveAsMboxTree(destination, options, cancellationToken),
            MailboxTarget.Maildir => store.SaveAsMaildirTree(destination, options, cancellationToken),
            _ => store.SaveAsZimbraArchive(destination, options, cancellationToken)
        };
    }

    internal static EmailStoreSalvageReport Salvage(Stream source, string sourceName, string destination,
        EmailStoreSalvageOptions? options = null, CancellationToken cancellationToken = default) {
        options ??= new EmailStoreSalvageOptions();
        options.ReaderOptions.SourceName = sourceName;
        return EmailStore.Salvage(source, destination, options, cancellationToken);
    }
}

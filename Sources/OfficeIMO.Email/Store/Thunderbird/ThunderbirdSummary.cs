using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Thunderbird message flags stored in the <c>flags</c> column of a summary row.</summary>
[Flags]
public enum ThunderbirdMessageFlags : uint {
    /// <summary>No flags.</summary>
    None = 0,
    /// <summary>The message has been read.</summary>
    Read = 0x1,
    /// <summary>The message has been replied to.</summary>
    Replied = 0x2,
    /// <summary>The message is flagged (starred).</summary>
    Marked = 0x4,
    /// <summary>The message was deleted and is waiting for compaction.</summary>
    Expunged = 0x8,
    /// <summary>The stored subject had a "Re:" prefix that was removed.</summary>
    HasRe = 0x10,
    /// <summary>The thread is collapsed in the view.</summary>
    Elided = 0x20,
    /// <summary>The message body is available offline.</summary>
    Offline = 0x80,
    /// <summary>The thread is watched.</summary>
    Watched = 0x100,
    /// <summary>The sender was authenticated.</summary>
    SenderAuthenticated = 0x200,
    /// <summary>Only part of the message was downloaded.</summary>
    Partial = 0x400,
    /// <summary>The message is queued for sending.</summary>
    Queued = 0x800,
    /// <summary>The message has been forwarded.</summary>
    Forwarded = 0x1000,
    /// <summary>The message is new since the folder was last opened.</summary>
    New = 0x10000,
    /// <summary>The thread is ignored.</summary>
    Ignored = 0x40000,
    /// <summary>The message is marked deleted on the IMAP server.</summary>
    ImapDeleted = 0x200000,
    /// <summary>A return receipt is requested and not yet sent.</summary>
    ReturnReceiptNeeded = 0x400000,
    /// <summary>A return receipt was sent.</summary>
    ReturnReceiptSent = 0x800000,
    /// <summary>The message is a template.</summary>
    Template = 0x1000000,
    /// <summary>The message has attachments.</summary>
    HasAttachments = 0x10000000
}

/// <summary>One row of a Mork table, with its cells resolved to column names and text values.</summary>
internal sealed class ThunderbirdSummaryRow {
    internal ThunderbirdSummaryRow(string id, string scope, IReadOnlyDictionary<string, string> cells) {
        Id = id;
        Scope = scope;
        Cells = cells;
    }

    /// <summary>Row identifier as stored (hexadecimal).</summary>
    public string Id { get; }

    /// <summary>Row scope, such as <c>ns:msg:db:row:scope:msgs:all</c>.</summary>
    public string Scope { get; }

    /// <summary>Cells by column name.</summary>
    public IReadOnlyDictionary<string, string> Cells { get; }
}

/// <summary>One Mork table of a summary file.</summary>
internal sealed class ThunderbirdSummaryTable {
    internal ThunderbirdSummaryTable(string id, string scope, string? kind, IReadOnlyList<ThunderbirdSummaryRow> rows) {
        Id = id;
        Scope = scope;
        Kind = kind;
        Rows = rows;
    }

    /// <summary>Table identifier as stored (hexadecimal).</summary>
    public string Id { get; }

    /// <summary>Table scope.</summary>
    public string Scope { get; }

    /// <summary>Table kind, such as <c>ns:msg:db:table:kind:msgs</c>, when declared.</summary>
    public string? Kind { get; }

    /// <summary>Rows in table order.</summary>
    public IReadOnlyList<ThunderbirdSummaryRow> Rows { get; }
}

/// <summary>Folder-level metadata from the summary's folder-info table.</summary>
public sealed class ThunderbirdSummaryFolderInfo {
    internal ThunderbirdSummaryFolderInfo(IReadOnlyDictionary<string, string> cells) {
        Cells = cells;
        MessageCount = ThunderbirdSummary.ReadHexInt(cells, "numMsgs");
        UnreadCount = ThunderbirdSummary.ReadHexInt(cells, "numNewMsgs");
        FolderLength = ThunderbirdSummary.ReadHexLong(cells, "folderSize");
        ExpungedBytes = ThunderbirdSummary.ReadHexLong(cells, "expungedBytes");
        HighWaterMessageKey = ThunderbirdSummary.ReadHexUInt(cells, "highWaterKey");
        FolderDate = ThunderbirdSummary.ReadHexDate(cells, "folderDate");
        Name = ThunderbirdSummary.Get(cells, "folderName") ?? ThunderbirdSummary.Get(cells, "mailboxName");
        CharacterSet = ThunderbirdSummary.Get(cells, "charSet");
        Version = ThunderbirdSummary.ReadHexInt(cells, "version");
    }

    /// <summary>Total message count recorded for the folder.</summary>
    public int? MessageCount { get; }

    /// <summary>Unread message count recorded for the folder.</summary>
    public int? UnreadCount { get; }

    /// <summary>Length of the folder's message store in bytes.</summary>
    public long? FolderLength { get; }

    /// <summary>Bytes held by deleted messages until the folder is compacted.</summary>
    public long? ExpungedBytes { get; }

    /// <summary>Highest message key assigned in the folder.</summary>
    public uint? HighWaterMessageKey { get; }

    /// <summary>Time the folder was last updated.</summary>
    public DateTimeOffset? FolderDate { get; }

    /// <summary>Folder name, when recorded.</summary>
    public string? Name { get; }

    /// <summary>Default character set, when recorded.</summary>
    public string? CharacterSet { get; }

    /// <summary>Summary database version.</summary>
    public int? Version { get; }

    /// <summary>All folder-info cells by column name.</summary>
    public IReadOnlyDictionary<string, string> Cells { get; }
}

/// <summary>One message summary row.</summary>
public sealed class ThunderbirdSummaryMessage {
    internal ThunderbirdSummaryMessage(uint key, IReadOnlyDictionary<string, string> cells,
        IList<EmailDiagnostic> decodeDiagnostics) {
        Key = key;
        Cells = cells;
        Flags = (ThunderbirdMessageFlags)(ThunderbirdSummary.ReadHexUInt(cells, "flags") ?? 0);
        string? subject = Decode(ThunderbirdSummary.Get(cells, "subject"), decodeDiagnostics);
        Subject = subject != null && (Flags & ThunderbirdMessageFlags.HasRe) != 0 ? "Re: " + subject : subject;
        Sender = Decode(ThunderbirdSummary.Get(cells, "sender"), decodeDiagnostics);
        Recipients = Decode(ThunderbirdSummary.Get(cells, "recipients"), decodeDiagnostics);
        CcList = Decode(ThunderbirdSummary.Get(cells, "ccList"), decodeDiagnostics);
        MessageId = ThunderbirdSummary.Get(cells, "message-id");
        References = ThunderbirdSummary.Get(cells, "references");
        Date = ThunderbirdSummary.ReadHexDate(cells, "date");
        ReceivedDate = ThunderbirdSummary.ReadHexDate(cells, "dateReceived");
        Length = ThunderbirdSummary.ReadHexLong(cells, "size");
        LineCount = ThunderbirdSummary.ReadHexLong(cells, "numLines");
        MessageOffset = ThunderbirdSummary.ReadHexLong(cells, "msgOffset");
        StoreToken = ThunderbirdSummary.Get(cells, "storeToken");
        ThreadId = ThunderbirdSummary.ReadHexUInt(cells, "msgThreadId");
        ThreadParentKey = ThunderbirdSummary.ReadHexUInt(cells, "threadParent");
        Priority = ThunderbirdSummary.ReadHexInt(cells, "priority");
        string? keywords = ThunderbirdSummary.Get(cells, "keywords");
        Keywords = string.IsNullOrWhiteSpace(keywords)
            ? Array.Empty<string>()
            : keywords!.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
    }

    /// <summary>Message key (the row identifier), unique within the folder.</summary>
    public uint Key { get; }

    /// <summary>Subject, decoded, with "Re: " restored when Thunderbird stripped it.</summary>
    public string? Subject { get; }

    /// <summary>Sender, decoded.</summary>
    public string? Sender { get; }

    /// <summary>To recipients, decoded.</summary>
    public string? Recipients { get; }

    /// <summary>Cc recipients, decoded.</summary>
    public string? CcList { get; }

    /// <summary>Message-ID without angle brackets, as Thunderbird stores it.</summary>
    public string? MessageId { get; }

    /// <summary>References as stored.</summary>
    public string? References { get; }

    /// <summary>Sent date (whole seconds, UTC).</summary>
    public DateTimeOffset? Date { get; }

    /// <summary>Received date (whole seconds, UTC), when recorded.</summary>
    public DateTimeOffset? ReceivedDate { get; }

    /// <summary>Message flags.</summary>
    public ThunderbirdMessageFlags Flags { get; }

    /// <summary>Whether the message has been read.</summary>
    public bool IsRead => (Flags & ThunderbirdMessageFlags.Read) != 0;

    /// <summary>Whether the message is flagged (starred).</summary>
    public bool IsFlagged => (Flags & ThunderbirdMessageFlags.Marked) != 0;

    /// <summary>Whether the message has been replied to.</summary>
    public bool IsReplied => (Flags & ThunderbirdMessageFlags.Replied) != 0;

    /// <summary>Whether the message was deleted and awaits compaction.</summary>
    public bool IsExpunged => (Flags & ThunderbirdMessageFlags.Expunged) != 0;

    /// <summary>Message length in bytes.</summary>
    public long? Length { get; }

    /// <summary>Body line count.</summary>
    public long? LineCount { get; }

    /// <summary>Offset of the message in the folder's mbox file, from older summaries.</summary>
    public long? MessageOffset { get; }

    /// <summary>Store token that locates the message in its folder store, from newer summaries.</summary>
    public string? StoreToken { get; }

    /// <summary>Thread identifier.</summary>
    public uint? ThreadId { get; }

    /// <summary>Key of the parent message in the thread.</summary>
    public uint? ThreadParentKey { get; }

    /// <summary>Thunderbird priority value.</summary>
    public int? Priority { get; }

    /// <summary>Tags (keywords) applied to the message.</summary>
    public IReadOnlyList<string> Keywords { get; }

    /// <summary>All cells by column name.</summary>
    public IReadOnlyDictionary<string, string> Cells { get; }

    private static string? Decode(string? value, IList<EmailDiagnostic> diagnostics) =>
        value == null ? null : MimeTextCodec.DecodeHeader(value, diagnostics, "thunderbird-summary");
}

/// <summary>A parsed Thunderbird summary file.</summary>
public sealed class ThunderbirdSummary {
    internal const string MessageTableKind = "ns:msg:db:table:kind:msgs";
    internal const string MessageRowScope = "ns:msg:db:row:scope:msgs:all";
    internal const string FolderInfoTableKind = "ns:msg:db:table:kind:dbfolderinfo";

    internal ThunderbirdSummary(ThunderbirdSummaryFolderInfo? folderInfo,
        IReadOnlyList<ThunderbirdSummaryMessage> messages, IReadOnlyList<ThunderbirdSummaryTable> tables,
        IReadOnlyList<EmailDiagnostic> diagnostics) {
        FolderInfo = folderInfo;
        Messages = messages;
        Tables = tables;
        Diagnostics = diagnostics;
    }

    /// <summary>
    /// Loads a Thunderbird summary (<c>.msf</c>) file, the Mork database Thunderbird keeps next to each mbox folder.
    /// </summary>
    /// <param name="path">Summary file, which is only read.</param>
    /// <param name="options">Limits, or null for the bounded defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    /// <exception cref="OfficeInvalidFileException">The data is malformed. The message names the byte offset and line.</exception>
    public static ThunderbirdSummary Load(string path, ThunderbirdSummaryLoadOptions? options = null,
        CancellationToken cancellationToken = default) => Core.Internal.OfficeReportDelivery.LoadValue("Thunderbird summary", options?.OnReport,
            () => ThunderbirdSummaryReader.Read(path, options, cancellationToken), static summary => EmailConversionReport.Project(summary.Diagnostics));

    /// <summary>Loads a summary from a stream, which is read to its end and stays open.</summary>
    /// <param name="stream">Readable source stream.</param>
    /// <param name="options">Limits, or null for the bounded defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static ThunderbirdSummary Load(Stream stream, ThunderbirdSummaryLoadOptions? options = null,
        CancellationToken cancellationToken = default) => Core.Internal.OfficeReportDelivery.LoadValue("Thunderbird summary", options?.OnReport,
            () => ThunderbirdSummaryReader.Read(stream, options, cancellationToken), static summary => EmailConversionReport.Project(summary.Diagnostics));

    /// <summary>Folder metadata, when the summary has a folder-info table.</summary>
    public ThunderbirdSummaryFolderInfo? FolderInfo { get; }

    /// <summary>Message summaries in table order, including expunged rows awaiting compaction.</summary>
    public IReadOnlyList<ThunderbirdSummaryMessage> Messages { get; }

    /// <summary>All tables, including thread tables and any the typed projection does not interpret.</summary>
    internal IReadOnlyList<ThunderbirdSummaryTable> Tables { get; }

    /// <summary>Non-fatal issues found while reading.</summary>
    public IReadOnlyList<EmailDiagnostic> Diagnostics { get; }

    internal static string? Get(IReadOnlyDictionary<string, string> cells, string column) =>
        cells.TryGetValue(column, out string? value) ? value : null;

    internal static long? ReadHexLong(IReadOnlyDictionary<string, string> cells, string column) {
        string? value = Get(cells, column);
        if (string.IsNullOrWhiteSpace(value)) return null;
        // A hex string with the top bit set parses as a negative long; no counted field can be negative.
        return long.TryParse(value!.Trim(), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out long parsed) &&
            parsed >= 0
            ? parsed
            : null;
    }

    internal static int? ReadHexInt(IReadOnlyDictionary<string, string> cells, string column) {
        long? value = ReadHexLong(cells, column);
        return value.HasValue && value.Value >= 0 && value.Value <= int.MaxValue ? (int)value.Value : (int?)null;
    }

    internal static uint? ReadHexUInt(IReadOnlyDictionary<string, string> cells, string column) {
        long? value = ReadHexLong(cells, column);
        return value.HasValue && value.Value >= 0 && value.Value <= uint.MaxValue ? (uint)value.Value : (uint?)null;
    }

    internal static DateTimeOffset? ReadHexDate(IReadOnlyDictionary<string, string> cells, string column) {
        long? seconds = ReadHexLong(cells, column);
        if (!seconds.HasValue || seconds.Value <= 0 || seconds.Value > 253402300799L) return null;
        return DateTimeOffset.FromUnixTimeSeconds(seconds.Value);
    }
}

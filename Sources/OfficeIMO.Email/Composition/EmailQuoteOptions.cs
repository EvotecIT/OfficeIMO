namespace OfficeIMO.Email;

/// <summary>What stands above the quoted original in a reply or forward.</summary>
public enum EmailQuoteHeader {
    /// <summary>A line about the author and time in a reply, and the details of the message in a forward.</summary>
    Automatic = 0,
    /// <summary>Nothing. The quotation follows the text.</summary>
    None = 1,
    /// <summary>One line that says who wrote the original and when.</summary>
    Line = 2,
    /// <summary>The From, Sent, To, Cc and Subject of the original, each on a line of its own. Bcc is never shown.</summary>
    Details = 3
}

/// <summary>
/// The words a reply or forward adds to the text, in English unless you change them. Names, addresses and subjects of the
/// original are filled in as text and never read as placeholders or markup.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailQuoteWording {
    /// <summary>What the subject of a reply starts with. It replaces a prefix the subject already has.</summary>
    public string ReplyPrefix { get; set; } = "Re:";
    /// <summary>What the subject of a forward starts with. It replaces a prefix the subject already has.</summary>
    public string ForwardPrefix { get; set; } = "Fwd:";
    /// <summary>The line above the quotation, with the placeholders <c>{date}</c> and <c>{sender}</c>.</summary>
    public string Line { get; set; } = "On {date}, {sender} wrote:";
    /// <summary>The line above the quotation when the original has no date, with the placeholder <c>{sender}</c>.</summary>
    public string LineWithoutDate { get; set; } = "{sender} wrote:";
    /// <summary>What <see cref="Line"/> says when the original names no sender.</summary>
    public string UnknownSender { get; set; } = "an unknown sender";
    /// <summary>The line above the details in a forward. An empty text leaves it out.</summary>
    public string ForwardedMessage { get; set; } = "---------- Forwarded message ----------";
    /// <summary>The label of the sender.</summary>
    public string From { get; set; } = "From:";
    /// <summary>The label of the date.</summary>
    public string Sent { get; set; } = "Sent:";
    /// <summary>The label of the To recipients.</summary>
    public string To { get; set; } = "To:";
    /// <summary>The label of the Cc recipients.</summary>
    public string Cc { get; set; } = "Cc:";
    /// <summary>The label of the subject.</summary>
    public string Subject { get; set; } = "Subject:";
    /// <summary>The .NET format of the date. The date is shown with the offset the original has.</summary>
    public string DateFormat { get; set; } = "yyyy-MM-dd HH:mm zzz";
    /// <summary>The culture for names of days and months in the date. The culture of the computer is never used by itself.</summary>
    public CultureInfo Culture { get; set; } = CultureInfo.InvariantCulture;

    internal void Validate(string parameter) {
        if (new object?[] { ReplyPrefix, ForwardPrefix, Line, LineWithoutDate, UnknownSender, ForwardedMessage, From, Sent, To, Cc, Subject, DateFormat, Culture }.Any(value => value == null))
            throw new ArgumentException("The wording of a quotation must not contain null. Use an empty text to leave something out.", parameter);
        if ((ReplyPrefix + ForwardPrefix).Any(char.IsControl)) throw new ArgumentException("A subject prefix must not contain control characters.", parameter);
    }
}

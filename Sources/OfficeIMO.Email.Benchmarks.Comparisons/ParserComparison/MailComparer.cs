using System.Globalization;

namespace OfficeIMO.Email.Benchmarks.Comparisons.ParserComparison;

/// <summary>Which of the three parsers read a value the same way.</summary>
internal enum Agreement { All, OfficeIMOAlone, MimeKitAlone, PythonAlone, NoneAgree }

/// <summary>
/// One value of one message that the parsers read differently. Embedded is empty for the message itself, and otherwise
/// the way to an attached one: /2/1 is the first message attached to the second attached message.
/// </summary>
internal sealed record MailDifference(string Collection, string Item, string Embedded, string Field, Agreement Agreement,
    string OfficeIMO, string MimeKit, string Python);

internal static class MailComparer {
    /// <summary>The compared values in report order.</summary>
    internal static readonly string[] Fields = [
        "headers", "subject", "message-id", "date", "date zone", "addresses", "names", "text", "html",
        "part types", "attachment names", "attachment content"
    ];

    internal static IEnumerable<(string Embedded, string Field, Agreement Agreement, string OfficeIMO, string MimeKit, string Python)> Compare(
        MailObservation office, MailObservation mimeKit, MailObservation python, string path = "") {
        foreach (var value in CompareOne(office, mimeKit, python)) yield return (path, value.Field, value.Agreement, value.OfficeIMO, value.MimeKit, value.Python);

        MailObservation[][] embedded = new[] { office, mimeKit, python }
            .Select(value => value.Leaves.Select(leaf => leaf.Message).OfType<MailObservation>().ToArray()).ToArray();
        for (int index = 0; index < embedded.Min(messages => messages.Length); index++) {
            foreach (var inner in Compare(embedded[0][index], embedded[1][index], embedded[2][index], path + "/" + (index + 1))) yield return inner;
        }
    }

    private static IEnumerable<(string Field, Agreement Agreement, string OfficeIMO, string MimeKit, string Python)> CompareOne(
        MailObservation office, MailObservation mimeKit, MailObservation python) {
        MailObservation[] all = [office, mimeKit, python];
        // MimeKit keeps the headers of the body apart, so the order between the two groups is not known.
        yield return Compare("headers", all, value => string.Join("\n", value.HeaderNames.Order(StringComparer.Ordinal)));
        yield return Compare("subject", all, value => value.Subject ?? string.Empty);
        yield return Compare("message-id", all, value => (value.MessageId ?? string.Empty).Trim().TrimStart('<').TrimEnd('>'));
        yield return Compare("date", all, value => value.Date is { } date ? Moment(date) : string.Empty);
        // A zone only says something about dates that were read as the same moment.
        yield return Compare("date zone", all, value => value.Date is { Length: > 6 } date ? date[^6..] : string.Empty);
        yield return Compare("addresses", all, value => Addresses(value, address => address.Address));
        yield return Compare("names", all, value => Addresses(value, address => address.Name));
        yield return Compare("text", all, value => Body(value.Text));
        yield return Compare("html", all, value => Body(value.Html));
        yield return Compare("part types", all, value => string.Join("\n", value.Leaves.Select(leaf => leaf.Type).Order(StringComparer.Ordinal)));
        yield return Compare("attachment names", all, value => string.Join("\n",
            Attachments(value).Select(leaf => leaf.Name).Where(name => name.Length > 0).Order(StringComparer.Ordinal)));
        // Parts whose bytes one parser does not give are left out for all of them.
        var unread = all.SelectMany(Attachments).Where(leaf => leaf.Size < 0).Select(leaf => leaf.Type).ToHashSet(StringComparer.Ordinal);
        yield return Compare("attachment content", all, value => string.Join("\n",
            Attachments(value).Where(leaf => !unread.Contains(leaf.Type)).Select(leaf => leaf.Type + " " + leaf.Size + " " + leaf.Sha256).Order(StringComparer.Ordinal)));
    }

    // Python also gives zones beyond the 14 hours that DateTimeOffset holds.
    private static string Moment(string date) {
        DateTime local = DateTime.ParseExact(date[..19], "s", CultureInfo.InvariantCulture);
        long zone = TimeSpan.ParseExact(date[20..], @"hh\:mm", CultureInfo.InvariantCulture).Ticks;
        long moment = local.Ticks - (date[19] == '-' ? -zone : zone);
        return moment >= 0 && moment <= DateTime.MaxValue.Ticks ? new DateTime(moment).ToString("s") : date;
    }

    private static IEnumerable<LeafObservation> Attachments(MailObservation value) => value.Leaves.Where(leaf => !leaf.IsBody);

    private static string Body(string? value) => (value ?? string.Empty).Replace("\r\n", "\n").Replace('\r', '\n').TrimEnd('\n');

    private static string Addresses(MailObservation value, Func<AddressObservation, string> select) => string.Join("\n",
        // OfficeIMO keeps one author, so the others are compared by their first one too.
        new[] { ("from", value.From.Take(1)), ("to", value.To), ("cc", value.Cc), ("bcc", value.Bcc), ("reply-to", value.ReplyTo) }
            .SelectMany(list => list.Item2.Select(address => list.Item1 + ": " + select(address))));

    private static (string, Agreement, string, string, string) Compare(string field, MailObservation[] all, Func<MailObservation, string> read) {
        string office = read(all[0]), mimeKit = read(all[1]), python = read(all[2]);
        Agreement agreement = office == mimeKit
            ? office == python ? Agreement.All : Agreement.PythonAlone
            : office == python ? Agreement.MimeKitAlone
            : mimeKit == python ? Agreement.OfficeIMOAlone : Agreement.NoneAgree;
        return (field, agreement, office, mimeKit, python);
    }
}

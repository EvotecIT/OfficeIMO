using System.Text;
using System.Text.RegularExpressions;

namespace OfficeIMO.Email.Benchmarks.Comparisons.ParserComparison;

/// <summary>Who reads a value as the standard says, or as the sender meant it where that is known.</summary>
internal enum Verdict { OfficeIMO, Others, Open }

/// <summary>A reason why the parsers read something differently, and which differences it explains.</summary>
internal sealed record DifferenceCause(string Id, Verdict Verdict, string Title, string Reason, Func<MailDifference, bool> Explains);

/// <summary>
/// Every known reason for a difference. A difference takes the first cause that explains it, and one that none explains
/// fails the run, so a change in any of the parsers is noticed.
/// </summary>
internal static class DifferenceCauses {
    private static readonly Regex WhiteSpace = new(@"\s+", RegexOptions.CultureInvariant);

    private static readonly Regex MisplacedDot = new(@": \.|\.\.|\.@", RegexOptions.CultureInvariant);

    private static readonly Regex TwoSigns = new(@"@[^\n]*@|"":@", RegexOptions.CultureInvariant);

    internal static readonly DifferenceCause[] All = [
        // Differences in one message that its damage explains as a whole.
        InFiles("python-header-end", Verdict.OfficeIMO, "Headers after a damaged line",
            "Python ends the headers at the first line that is not a field. The other two skip that line and read on, which RFC 5322 leaves open and mail programs do. OfficeIMO and MimeKit list a few of these lines differently.",
            @"invalid-header-field-with-space\.eml|content-length\.mbox\.txt#1[67]$|jwz\.mbox\.txt#(5|116|117)$|unmunged\.mbox|feedback-report|issue358|UTF-8_Test\.eml",
            value => value.Agreement is Agreement.PythonAlone || value.Field == "headers"),
        InFiles("multipart-without-parts", Verdict.OfficeIMO, "Multipart without a usable boundary",
            "OfficeIMO shows the whole content as text, so nothing the sender wrote is lost. MimeKit shows nothing and Python gives the container as one part.",
            @"missing-multipart-boundary|empty-multipart|simple\.mbox\.txt#", _ => true),
        InFiles("type-without-slash", Verdict.Open, "Content type without a slash",
            "RFC 2045 section 5.2 suggests text/plain for a type that is not valid, and Python follows it. MimeKit uses application/octet-stream. OfficeIMO keeps the name that was sent, for example `x-zip`, because the content is rarely text.",
            @"invalid-content-type\.eml|missing-subtype|jwz\.mbox\.txt#(1|29|134|135)$",
            value => value.Field is "part types" or "attachment content" or "attachment names" or "text"),
        InFiles("named-text-part", Verdict.Open, "First text part with a file name",
            "A text part with a name and no disposition can be the message or a file. OfficeIMO lists it as a file when the message has other parts, also when it is the first.",
            @"content-length\.mbox\.txt#25$|jwz\.mbox\.txt#(5|127)$", value => value.Field is "text" or "html" or "part types" or "attachment content" or "attachment names"),
        InFiles("multipart-file", Verdict.Open, "Multipart sent as a named attachment",
            "OfficeIMO keeps it as one file with its name. The other two open it and list the parts.",
            @"jwz\.mbox\.txt#52$", _ => true),
        InFiles("repeated-transfer-encoding", Verdict.Open, "Two different transfer encodings",
            "OfficeIMO and Python use the first header field, MimeKit the last. No standard says which one counts.",
            @"invalid-content-transfer-encoding-multiple", _ => true),
        InFiles("text-as-base64", Verdict.OfficeIMO, "Plain text declared as base64",
            "The example in RFC 2046 holds a remark where the audio data would be. OfficeIMO keeps the remark and reports it. The other two decode its letters into meaningless bytes.",
            @"partial/rfc2046\.eml", _ => true),
        InFiles("related-root", Verdict.OfficeIMO, "Page after its image",
            "The type parameter of multipart/related names the page, which comes second. Python looks at the first part only.",
            @"multipart-related-mhtml", _ => true),
        InFiles("address-syntax", Verdict.Open, "Addresses that no rule covers",
            "Addresses with two at signs or a colon in the wrong place have no right reading. OfficeIMO keeps the text as it was sent; the other two leave the address out or cut it.",
            @"content-length\.mbox\.txt#7$|jwz\.mbox\.txt#(86|88)$", value => value.Field is "addresses" or "names"),
        new("address-with-two-signs", Verdict.Open, "Addresses with two at signs",
            "Some mail has addresses such as `\"ann\"@example.com@example.net` or `\"list\":@example.com`, which no standard covers. OfficeIMO keeps them as sent, MimeKit cuts them at the second sign or leaves them out, and Python returns an empty recipient.",
            value => value.Field is "addresses" && value.Agreement is Agreement.NoneAgree && TwoSigns.IsMatch(value.OfficeIMO)),
        new("subject-lines", Verdict.Open, "Subject with line breaks",
            "The later lines of the subject stand among the headers without being folded. Python ends the headers there, and the other two go on to the next field but list these lines differently.",
            value => value.Collection == "Enron" && (value.Field == "headers" && value.MimeKit.Split('\n').Any(name => name.Length == 0 || name.Contains(' '))
                || value.Field == "text" && value.Agreement == Agreement.PythonAlone && value.Python.Contains("X-FileName:", StringComparison.Ordinal))),
        InFiles("mimekit-body-choice", Verdict.OfficeIMO, "Body inside other containers",
            "MimeKit's body properties give no text when the message starts with a digest, a parallel or a related container, or join only some of the parts. The text is still among the parts it lists.",
            @"jwz\.mbox\.txt#(13|30|40|50|70|71|76|152)$",
            value => value.Agreement is Agreement.MimeKitAlone or Agreement.NoneAgree && value.Field is "text" or "html" or "attachment content" or "attachment names"),
        InFiles("damaged-uuencode", Verdict.OfficeIMO, "Damaged uuencoded image",
            "Some characters of the data were changed on the way. MimeKit stops at one of them; OfficeIMO and Python read on, so more of the image is left.",
            @"jwz\.mbox\.txt#35$", value => value.Agreement == Agreement.MimeKitAlone),
        InFiles("date-comment", Verdict.OfficeIMO, "Zone after a comment",
            "The date reads `(EDT) -0400`. Python takes the comment for the zone and gives UTC.",
            @"disposition-notification", value => value.Agreement == Agreement.PythonAlone && value.Field.StartsWith("date", StringComparison.Ordinal)),

        InFiles("flowed-text", Verdict.OfficeIMO, "Flowed text",
            "`format=flowed` (RFC 3676) marks line breaks that belong to the transport. Python leaves them in the text.",
            @"messages/issue1130\.txt$|smime/thunderbird-signed\.txt$", value => value.Field == "text" && value.Agreement == Agreement.PythonAlone),
        InFiles("bytes-without-charset", Verdict.Open, "Raw bytes without a charset",
            "The yEnc data in this text has no charset, and any reading of it as text is a guess.",
            @"yenc/simple\.msg$", value => value.Field == "text"),
        InFiles("raw-header-charset", Verdict.OfficeIMO, "Raw header text in the charset of the body",
            "The subject has KOI8-R bytes without saying so. OfficeIMO uses the charset that the body declares; the other two show wrong characters.",
            @"raw-koi8r-header", value => value.Field == "subject"),

        // Differences that show in the values themselves.
        new("text-after-files", Verdict.OfficeIMO, "Text after a picture or a file",
            "The message goes on after a picture, or a mailing list added its footer as a part of its own. OfficeIMO shows all of it as the text of the message, as mail programs do. The body properties of the other two end at the first part, and the rest is among the parts they list.",
            value => value.Agreement == Agreement.OfficeIMOAlone && value.Field switch {
                "text" => value.OfficeIMO.StartsWith(value.MimeKit.TrimEnd('\r', '\n'), StringComparison.Ordinal) && value.OfficeIMO.Length > value.MimeKit.Length,
                "part types" or "attachment content" => OnlyLacksText(value.OfficeIMO, value.MimeKit),
                _ => false
            }),
        new("windows-1252", Verdict.Others, "Windows characters in ISO-8859-1 text",
            "Mail that names ISO-8859-1 often has quotation marks, dashes and euro signs from Windows-1252, at places where ISO-8859-1 has control characters. OfficeIMO shows them, as browsers do. The other two give the control characters.",
            value => value.Agreement == Agreement.OfficeIMOAlone && value.Field is "text" or "html" && HasWindowsCharacters(value.OfficeIMO, value.MimeKit)),
        new("folded-white-space", Verdict.Others, "Tab or several spaces where a long line was folded",
            "RFC 5322 section 2.2.3 only removes the line break, so the white space after it stays, as MimeKit and Python keep it. OfficeIMO writes one space, because many programs put a tab in place of the space at which they broke the line. Two spaces that the sender typed become one when the line was broken there.",
            value => value.Agreement is Agreement.OfficeIMOAlone or Agreement.NoneAgree && value.Field == "subject" && SameWords(value.OfficeIMO, value.MimeKit)),
        new("trailing-space", Verdict.OfficeIMO, "Space after the subject",
            "Python keeps a space at the end of the line.",
            value => value.Agreement == Agreement.PythonAlone && value.Field == "subject" && SameWords(value.OfficeIMO, value.Python)),
        new("named-zone", Verdict.OfficeIMO, "Zones such as JST",
            "RFC 5322 section 4.3 reads a zone name as UTC only when its meaning is not known. JST is always +0900, which OfficeIMO and MimeKit know. Python gives UTC, so the time is nine hours off.",
            value => value.Agreement == Agreement.PythonAlone && value.Field is "date" or "date zone" && value.Python is not ""),
        new("address-dots", Verdict.OfficeIMO, "Addresses such as `a..lee@example.com`",
            "RFC 5322 does not allow two dots in a row or a dot at the start, but old mail has such addresses. MimeKit leaves them out of the recipients; OfficeIMO and Python keep them.",
            // The names of such addresses are missing with them, so they need no look of their own.
            value => value.Agreement == Agreement.MimeKitAlone && value.Collection == "Enron" && (value.Field == "names" || value.Field == "addresses"
                && value.OfficeIMO.Split('\n').Except(value.MimeKit.Split('\n')).All(address => MisplacedDot.IsMatch(address)))),
        new("quoted-local-part", Verdict.Open, "Quotation marks in an address",
            "Python drops all quotation marks and OfficeIMO keeps them. Where they are not needed, both forms name the same mailbox. Where they are in the wrong place, as in `ann\".\"lee@example.com`, there is no right reading, and MimeKit leaves some of these addresses out.",
            value => value.Agreement is Agreement.PythonAlone or Agreement.NoneAgree && value.Field == "addresses" && value.OfficeIMO != value.Python
                && Unquoted(value.OfficeIMO) == Unquoted(value.Python)),
        new("address-without-domain", Verdict.OfficeIMO, "Addresses without a domain",
            "Old and internal mail has addresses such as `ann`. MimeKit leaves them out unless they stand in angle brackets.",
            value => value.Agreement is Agreement.MimeKitAlone or Agreement.NoneAgree && value.Field is "addresses" or "names"
                && Count(value.MimeKit) < Count(value.OfficeIMO)
                && (value.Field == "names" || value.OfficeIMO.Split('\n').Except(value.MimeKit.Split('\n')).Any(address => !address.Contains('@')))),
        new("unknown-charset-name", Verdict.OfficeIMO, "Subject in the charset `ANSI_X3.4-1968`",
            "This is another name of US-ASCII. MimeKit shows the encoded text.",
            value => value.Agreement == Agreement.MimeKitAlone && value.Field == "subject" && value.MimeKit.StartsWith("=?ANSI_X3.4-1968?", StringComparison.Ordinal)),
        new("long-header", Verdict.OfficeIMO, "Headers longer than 32 KB",
            "MimeKit refuses the message at its default limit. OfficeIMO has a limit for all headers together, which these messages stay below.",
            value => value.Field == "read" && value.OfficeIMO.Length == 0 && value.MimeKit.Contains("maximum header length", StringComparison.Ordinal)),
        new("wrong-charset-name", Verdict.OfficeIMO, "UTF-8 text that names another charset",
            "The text says ISO-2022-JP or Shift-JIS but is UTF-8, probably since a program converted the file. OfficeIMO notices that. The other two replace or garble the characters.",
            value => value.Agreement is Agreement.NoneAgree or Agreement.PythonAlone && value.Field is "text" or "html" && value.Python.Contains('\uFFFD')),
        new("python-comment-names", Verdict.OfficeIMO, "Names in parentheses",
            "`ann@example.com (Ann Lee)` is how older programs wrote names. Python does not return them.",
            value => value.Agreement is Agreement.PythonAlone or Agreement.NoneAgree && value.Field == "names"
                && Count(value.OfficeIMO) == Count(value.Python) && IsAscii(value.Python)),
        new("python-charsets", Verdict.OfficeIMO, "Characters that Python replaces",
            "Raw 8-bit names and addresses, and names whose encoding was cut in the middle of a character, become replacement characters in Python.",
            value => value.Agreement is Agreement.PythonAlone or Agreement.NoneAgree && value.Field is "subject" or "names" or "addresses" && value.Python.Contains('\uFFFD')),
        new("python-empty-recipient", Verdict.OfficeIMO, "Recipient field without an address",
            "Python returns a recipient without an address for an empty or damaged field.",
            value => value.Agreement == Agreement.PythonAlone && value.Field is "addresses" or "names"
                && Count(value.Python) > Count(value.OfficeIMO)),
        new("message-id-space", Verdict.OfficeIMO, "White space in a message identifier",
            "The obsolete syntax allows it, but it is not part of the identifier. Python keeps it.",
            value => value.Agreement == Agreement.PythonAlone && value.Field == "message-id" && WhiteSpace.Replace(value.Python, "") == value.OfficeIMO),
    ];

    internal static DifferenceCause? Find(MailDifference value) => Array.Find(All, cause => cause.Explains(value));

    private static DifferenceCause InFiles(string id, Verdict verdict, string title, string reason, string files, Func<MailDifference, bool> explains) {
        var pattern = new Regex(files, RegexOptions.CultureInvariant);
        return new DifferenceCause(id, verdict, title, reason,
            value => value.Collection != "Enron" && pattern.IsMatch(value.Item) && explains(value));
    }

    private static bool SameWords(string first, string second) => WhiteSpace.Replace(first, " ").Trim() == WhiteSpace.Replace(second, " ").Trim();

    // Parts are listed one to a line, starting with their type.
    private static bool OnlyLacksText(string fewer, string more) {
        List<string> missing = more.Split('\n').ToList();
        return fewer.Split('\n').All(part => part.Length == 0 || missing.Remove(part))
            && missing.Count > 0 && missing.All(part => part.StartsWith("text/plain", StringComparison.Ordinal) || part.StartsWith("text/html", StringComparison.Ordinal));
    }

    private static bool HasWindowsCharacters(string windows, string latin) => windows.Length == latin.Length && windows != latin
        && windows.Zip(latin).All(pair => pair.First == pair.Second
            || pair.Second is >= '\x80' and <= '\x9F' && Encoding.GetEncoding(1252).GetChars([(byte)pair.Second])[0] == pair.First);

    private static string Unquoted(string addresses) => addresses.Replace("\"", "").Replace("\\", "");

    // Addresses and names are listed one to a line.
    private static int Count(string list) => list.Length == 0 ? 0 : list.Count(character => character == '\n') + 1;

    private static bool IsAscii(string value) => value.All(character => character < 0x80);
}

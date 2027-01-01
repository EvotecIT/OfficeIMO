using OfficeIMO.Core.Internal;
using OfficeIMO.Reader.Dbf;
using OfficeIMO.Reader.Html;
using OfficeIMO.Reader.Yaml;
using System.Text;
using Xunit;

namespace OfficeIMO.Reader.Tests;

/// <summary>Content that is stored encoded, or beside the main text, and has to come out readable.</summary>
public sealed class ReaderReadableContentTests {
    private static readonly OfficeDocumentReader All = ReaderTestReaders.All;

    [Theory]
    [InlineData("notes.txt", "Zażółć gęślą jaźń, a potem wróć.", 1250, "windows-1250")]
    [InlineData("notes.md", "# Zażółć\n\nGęślą jaźń, a potem wróć.", 1250, "windows-1250")]
    [InlineData("rows.csv", "Miasto,Kraj\nŁódź,Polska\nŻywiec,Polska\n", 1250, "windows-1250")]
    [InlineData("film.srt", "1\n00:00:01,000 --> 00:00:02,000\nZażółć gęślą jaźń. A potem wróć.\n", 1250, "windows-1250")]
    [InlineData("script.py", "# Zażółć gęślą jaźń\nprint(1)\n", 1250, "windows-1250")]
    [InlineData("page.html", "<p>Zażółć gęślą jaźń, a potem wróć.</p>", 1250, "windows-1250")]
    [InlineData("notes.txt", "Совет обсудил план на следующий год и принял решение.", 1251, "windows-1251")]
    [InlineData("notes.txt", "この文章はひらがなとカタカナと漢字でできています。", 932, "shift_jis")]
    [InlineData("notes.txt", "Le café est déjà prêt à être servi.", 1252, "windows-1252")]
    [InlineData("notes.txt", "Plain words in two bytes each.", 1200, "utf-16")]
    [InlineData("marks.csv", "A\n1\n2\n3\n", 1200, "utf-16")]
    [InlineData("notes.txt", "\U00020001\U00020002\U00020003\U00020004", 12000, "utf-32")]
    [InlineData("notes.txt", "\U00020001\U00020002\U00020003\U00020004", 12001, "utf-32BE")]
    public void TextWithoutADeclaredEncodingIsReadInTheOneThatFitsIt(string name, string text, int codePage, string expected) {
        Encoding encoding = codePage == 1200 ? new UnicodeEncoding(false, false) : codePage >= 12000 ? new UTF32Encoding(codePage == 12001, false) : OfficeCodePages.GetEncoding(codePage);
        string line = text.Split('\n').Last(part => part.Length > 0 && part != "print(1)").Replace("<p>", "").Replace("</p>", "").Split(',')[0];

        OfficeDocumentReadResult result = All.ReadDocument(encoding.GetBytes(text), name);

        Assert.Contains(line, result.GetText());
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Message.Contains("It was read as " + expected));
        Assert.Contains(All.Enumerate(encoding.GetBytes(text), name), chunk => chunk.Warnings?.Any(warning => warning.Contains(expected)) == true);
    }

    [Theory]
    [InlineData("film.srt", "1\n00:00:01,000 --> 00:00:02,000\nKept words here\n", "utf-16")]
    [InlineData("script.py", "# あ", "shift_jis")]
    [InlineData("rows.csv", "Name,Note\nKept,words here\n", "utf-16")]
    public void AGuessedEncodingDoesNotHideReplacedBytes(string name, string text, string expected) {
        // The last character is cut, for the source code after the part that the guess is made from.
        byte[] bytes = expected == "utf-16" ? new UnicodeEncoding(false, false).GetBytes(text).Append((byte)'x').ToArray()
            : OfficeCodePages.GetEncoding(932).GetBytes(text + new string('あ', 40_000)).Append((byte)0x82).ToArray();

        ReaderChunk[] chunks = All.Enumerate(bytes, name).ToArray();
        string[] warnings = chunks.SelectMany(static chunk => chunk.Warnings ?? Array.Empty<string>()).ToArray();

        Assert.Contains(warnings, static warning => warning.Contains("It was read as"));
        Assert.Contains(warnings, warning => warning.Contains(expected));
        Assert.Contains(warnings, static warning => warning.Contains("U+FFFD"));
        Assert.Equal(chunks.Length, chunks.Select(static chunk => chunk.Id).Distinct().Count());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void YamlOverALimitKeepsItsTextInFourByteCharacters(bool bigEndian) {
        var options = new ReaderYamlOptions { LoadOptions = new OfficeIMO.Yaml.YamlLoadOptions { MaxNodes = 1 } };
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddYamlHandler(options).Build();

        OfficeDocumentReadResult result = reader.ReadDocument(new UTF32Encoding(bigEndian, byteOrderMark: false).GetBytes("value: [one, two]"), "values.yaml");

        Assert.Equal("value: [one, two]", result.Chunks[result.Chunks.Count - 1].Text);
    }

    [Theory]
    [InlineData("notes.txt")]
    [InlineData("notes.md")]
    [InlineData("notes.csv")]
    [InlineData("notes.html")]
    public void AnEncodingIsFoundWhenItsFirstLetterComesLate(string name) {
        string plain = string.Concat(Enumerable.Repeat("plain words in a line\n", 5_000));
        byte[] bytes = OfficeCodePages.GetEncoding(1250).GetBytes(plain + "Zażółć gęślą jaźń\n");

        OfficeDocumentReadResult result = All.ReadDocument(bytes, name);

        Assert.Contains("Zażółć gęślą jaźń", result.GetText());
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Message.Contains("windows-1250"));
    }

    [Theory]
    [InlineData("Zażółć gęślą jaźń", false)]
    [InlineData("これは", false)]
    // Greek in its own code page fits none of the others clearly, and damaged UTF-8 is still UTF-8.
    [InlineData("\u00c1\u00eb\u00f6\u00dc\u00e2\u00e7\u00f4\u00ef", true)]
    public void TextThatNoEncodingClearlyFitsKeepsUtf8(string text, bool singleBytes) {
        byte[] bytes = singleBytes ? text.Select(static character => (byte)character).ToArray() : Encoding.UTF8.GetBytes(text);

        OfficeDocumentReadResult result = All.ReadDocument(bytes, "notes.txt");

        Assert.Equal(Encoding.UTF8.GetString(bytes), result.GetText());
        Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.Message.Contains("It was read as"));
    }

    [Fact]
    public async Task ContactsShowDecodedFieldsAndKeepTheirSource() {
        byte[] source = Encoding.UTF8.GetBytes("BEGIN:VCARD\r\nVERSION:2.1\r\nN;CHARSET=UTF-8;ENCODING=QUOTED-PRINTABLE:=C5=81=C3=B3d=C5=BA;Jan\r\n" +
            "FN;CHARSET=UTF-8;ENCODING=QUOTED-PRINTABLE:Jan =C5=81=C3=B3d=\r\n=C5=BA\r\nTEL;CELL:123\r\nX-CUSTOM:kept\r\n" +
            "PHOTO;ENCODING=BASE64;JPEG:AAAABBBBCCCC\r\n\r\nEND:VCARD\r\n" +
            "BEGIN:VCARD\r\nVERSION:3.0\r\nFN:Ann Lee\r\nADR;TYPE=WORK:;;Street 1;City;;00-001;PL\r\nNOTE:First line\\nsecond\\, line\r\nEND:VCARD\r\n");

        foreach (OfficeDocumentReadResult result in new[] { All.ReadDocument(source, "contacts.vcf"), await All.ReadDocumentAsync(source, "contacts.vcf") }) {
            string markdown = result.Markdown!.Replace("\r\n", "\n");
            Assert.Contains("## Jan Łódź\n", markdown);
            Assert.Contains("- **Full name:** Jan Łódź\n", markdown);
            Assert.Contains("- **Phone (cell):** 123\n", markdown);
            Assert.Contains("- **Custom:** kept\n", markdown);
            Assert.Contains("## Ann Lee\n", markdown);
            Assert.Contains("- **Address (work):** Street 1, City, 00-001, PL\n", markdown);
            Assert.Contains("First line  \n  second, line\n", markdown);
            Assert.DoesNotContain("AAAABBBB", markdown);
            Assert.Contains("FN:Jan Łódź\n", result.GetText());
            Assert.Contains("AAAABBBBCCCC", result.GetText());
        }
    }

    [Fact]
    public void OlderContactsKeepBackslashesAndReadableTextAroundControlCharacters() {
        byte[] source = Encoding.ASCII.GetBytes("BEGIN:VCARD\r\nVERSION:2.1\r\nFN;ENCODING=QUOTED-PRINTABLE:Jan=5Cnew=0D=0Aline\r\n" +
            "NOTE:C:\\notes\r\nNOTE;ENCODING=QUOTED-PRINTABLE:before=00after\r\nORG:Example\\; Ltd;Sales\r\nEND:VCARD\r\n");

        OfficeDocumentReadResult result = All.ReadDocument(source, "contact.vcf");

        string markdown = result.Markdown!.Replace("\r\n", "\n");
        Assert.Contains("## Jan\\\\new line\n", markdown);
        Assert.Contains("C:\\\\notes\n", markdown.Replace("\\:", ":"));
        Assert.Contains("before\uFFFDafter", markdown);
        Assert.Contains("Example; Ltd, Sales", markdown);
        Assert.Contains("NOTE:C:\\notes\n", result.GetText().Replace("\r\n", "\n"));
    }

    [Fact]
    public void CalendarsShowDecodedEventsWithTheirPeopleAndTimes() {
        string markdown = All.ReadDocument(Encoding.UTF8.GetBytes("BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//Test//EN\r\nX-WR-CALNAME:Team\r\n" +
            "BEGIN:VTIMEZONE\r\nTZID:Europe/Warsaw\r\nBEGIN:STANDARD\r\nDTSTART:19701025T030000\r\nTZOFFSETFROM:+0200\r\nTZOFFSETTO:+0100\r\nEND:STANDARD\r\nEND:VTIMEZONE\r\n" +
            "BEGIN:VEVENT\r\nUID:1\r\nDTSTAMP:20240101T000000Z\r\nDTSTART;TZID=Europe/Warsaw:20240102T100000\r\nSUMMARY:Planning\\, part one\r\n" +
            "DESCRIPTION:A long text that is fol\r\n ded\\nhere\r\nATTENDEE;CN=Bob;PARTSTAT=ACCEPTED:mailto:bob@example.com\r\n" +
            "BEGIN:VALARM\r\nACTION:DISPLAY\r\nDESCRIPTION:Bring notes\r\nTRIGGER:-PT15M\r\nEND:VALARM\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n"), "team.ics")
            .Markdown!.Replace("\r\n", "\n");

        Assert.Contains("## Calendar: Team\n", markdown);
        Assert.Contains("### Event: Planning, part one\n", markdown);
        Assert.Contains("- **Start:** 2024-01-02 10:00 (Europe/Warsaw)\n", markdown);
        Assert.Contains("A long text that is folded  \n  here\n", markdown);
        Assert.Contains("- **Attendee:** Bob \\<bob@example.com\\>, accepted\n", markdown);
        Assert.Contains("#### Reminder\n", markdown);
        Assert.Contains("- **Description:** Bring notes\n", markdown);
        Assert.DoesNotContain("1970", markdown);
    }

    [Fact]
    public void PictureDataInHtmlIsAnAssetAndNotText() {
        byte[] picture = Enumerable.Range(0, 30_000).Select(static value => (byte)value).ToArray();
        string html = "<p>Before</p><p><img alt=\"Chart\" title=\"Sales\" src=\"data:image/png;base64," + Convert.ToBase64String(picture) + "\"></p><p>After</p>";

        OfficeDocumentReadResult result = All.ReadDocument(Encoding.UTF8.GetBytes(html), "page.html");

        ReaderChunk chunk = Assert.Single(result.Chunks);
        Assert.Matches("(?s)Before.*Chart.*After", chunk.Text);
        Assert.DoesNotContain("base64", chunk.Text);
        Assert.Equal(picture, Assert.Single(result.Assets).PayloadBytes);
    }

    [Fact]
    public void PicturesWithTheirDataRemovedAreStillToldApart() {
        string[] data = new[] { 1, 2 }.Select(seed => Convert.ToBase64String(Enumerable.Range(0, 3_000).Select(value => (byte)(value * seed)).ToArray())).ToArray();
        string html = "<p>One</p><img src=\"data:image/png;base64," + data[0] + "\"><p>Two</p><img src=\"data:image/png;base64," + data[1] + "\"><p>Three</p>";

        string markdown = All.ReadDocument(Encoding.UTF8.GetBytes(html), "page.html").Markdown!;

        Assert.Equal(2, System.Text.RegularExpressions.Regex.Matches(markdown, "data:image/png#[0-9a-f]{8}").Cast<System.Text.RegularExpressions.Match>().Select(static match => match.Value).Distinct().Count());
        // Chunks alone carry no assets, so their Markdown keeps the picture.
        Assert.Contains(data[0].Substring(0, 200), string.Concat(All.Enumerate(Encoding.UTF8.GetBytes(html), "page.html").Select(static chunk => chunk.Markdown)));
    }

    [Fact]
    public void APictureThatIsNoAssetKeepsItsData() {
        string address = "data:image/png;base64," + Convert.ToBase64String(new byte[3_000]);
        var markdown = new OfficeIMO.Markdown.Html.HtmlMarkdownExportOptions();
        markdown.DocumentTransforms.Add(new AddPicture(address));
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddHtmlHandler(new ReaderHtmlOptions { HtmlToMarkdownOptions = markdown }).Build();

        OfficeDocumentReadResult result = reader.ReadDocument(Encoding.UTF8.GetBytes("<p>Text</p>"), "page.html", new ReaderOptions { MaxChars = 100_000 });

        Assert.Empty(result.Assets);
        Assert.Contains(address, result.Markdown);
    }

    private sealed class AddPicture(string address) : OfficeIMO.Markdown.IMarkdownDocumentTransform {
        public OfficeIMO.Markdown.MarkdownDocument Transform(OfficeIMO.Markdown.MarkdownDocument document, OfficeIMO.Markdown.MarkdownDocumentTransformContext context) =>
            OfficeIMO.Markdown.MarkdownDocument.Parse(document.ToMarkdown() + "\n\n![Chart](" + address + ")\n");
    }

    [Fact]
    public void FrontMatterWithCodeFencesStaysInOneBlock() {
        string markdown = All.ReadDocument(Encoding.UTF8.GetBytes("---\ndescription: |\n  ````\n  ~~~~\n  Kept words\n---\n\n# Heading\n"), "post.md").Markdown!;

        Assert.Contains("`````yaml\n", markdown.Replace("\r\n", "\n"));
        Assert.EndsWith("Kept words\n`````", markdown.Replace("\r\n", "\n").Split(new[] { "\n\n" }, StringSplitOptions.None)[0]);
    }

    [Fact]
    public void AnOutlineNoteFitsItsChunksInBothForms() {
        string note = string.Concat(Enumerable.Repeat("a.b,", 200));
        OfficeDocumentReadResult result = All.ReadDocument(Encoding.UTF8.GetBytes("<opml version=\"2.0\"><head/><body><outline text=\"Topic\" _note=\"" + note + "\"/></body></opml>"),
            "list.opml", new ReaderOptions { MaxChars = 256 });

        ReaderChunk[] notes = result.Chunks.Where(static chunk => chunk.Location.SourceBlockKind == "outline-note").ToArray();
        Assert.Equal(note, string.Concat(notes.Select(static chunk => chunk.Text)));
        Assert.All(notes, static chunk => Assert.InRange(chunk.Markdown!.Length, 1, 256));
    }

    [Fact]
    public void ValueOutsideTheCodePageOfATableKeepsTheOtherValues() {
        var options = new ReaderDbfOptions();
        options.ReadOptions.Encoding = new UTF8Encoding(false, throwOnInvalidBytes: true);
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddDbfHandler(options).Build();
        // A dBASE III table that is read as UTF-8, where a space cannot follow 0xC3.
        var table = new List<byte> { 3, 124, 1, 1, 2, 0, 0, 0, 65, 0, 6, 0 };
        table.AddRange(new byte[20]);
        table.AddRange(Encoding.ASCII.GetBytes("NAME").Concat(new byte[7]).Concat(new[] { (byte)'C' }).Concat(new byte[4]).Concat(new byte[] { 5, 0 }).Concat(new byte[14]));
        table.Add(0x0D);
        table.AddRange(new byte[] { 32, 0xC3, 32, 32, 32, 32 });
        table.AddRange(Encoding.ASCII.GetBytes(" Kept "));
        table.Add(0x1A);

        OfficeDocumentReadResult result = reader.ReadDocument(table.ToArray(), "names.dbf");

        Assert.Equal(new[] { "\uFFFD", "Kept" }, Assert.Single(result.Tables).Rows.Select(static row => row[0]));
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Message.Contains("do not match the code page of the DBF table"));
    }

    [Theory]
    [InlineData("post.md", "---\ntitle: Kept words\n---\n\n# Heading\n\nBody\n")]
    [InlineData("list.opml", "<opml version=\"2.0\"><head/><body><outline text=\"Topic\" _note=\"Kept words&#10;in a note\"><outline text=\"Child\"/></outline></body></opml>")]
    [InlineData("book.ipynb", "{\"nbformat\":4,\"nbformat_minor\":5,\"metadata\":{},\"cells\":[{\"cell_type\":\"code\",\"id\":\"a\",\"metadata\":{},\"execution_count\":1,\"source\":\"1\",\"outputs\":[{\"output_type\":\"display_data\",\"metadata\":{},\"data\":{\"text/html\":\"<b>Kept words</b>\"}}]}]}")]
    [InlineData("plot.ipynb", "{\"nbformat\":4,\"nbformat_minor\":5,\"metadata\":{},\"cells\":[{\"cell_type\":\"code\",\"id\":\"a\",\"metadata\":{},\"execution_count\":1,\"source\":\"1\",\"outputs\":[{\"output_type\":\"display_data\",\"metadata\":{},\"data\":{\"image/png\":\"AAAA\"}}]}]}", "image/png")]
    public void ContentBesideTheMainTextIsRead(string name, string content, string expected = "Kept words") {
        OfficeDocumentReadResult result = All.ReadDocument(Encoding.UTF8.GetBytes(content), name);
        Assert.Contains(expected, result.GetText());
        Assert.Contains(expected, result.Markdown);
    }
}

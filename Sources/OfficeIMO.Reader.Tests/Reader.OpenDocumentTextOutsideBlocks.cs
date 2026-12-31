using Xunit;
using System.IO.Compression;
using System.Text;
using OfficeIMO.OpenDocument;
using OfficeIMO.Reader;
using OfficeIMO.Reader.OpenDocument;

namespace OfficeIMO.Tests;

public sealed class ReaderOpenDocumentTextOutsideBlocksTests {
    private const string Box = "svg:x=\"2cm\" svg:y=\"3cm\" svg:width=\"8cm\" svg:height=\"2cm\"";

    [Fact]
    public void Reader_ShowsEachCommentFormulaIndexAndTextBoxOnce() {
        byte[] file = Text("<style:header><text:p>Headerword<draw:frame " + Box + "><draw:text-box><text:p>Logoword</text:p></draw:text-box></draw:frame></text:p></style:header>",
            "<text:p>Body<text:note text:note-class=\"footnote\"><text:note-citation>1</text:note-citation><text:note-body><text:p>Noteword</text:p><table:table><table:table-row><table:table-cell><text:p>Tableword<office:annotation><text:p>Innerword</text:p></office:annotation></text:p></table:table-cell></table:table-row></table:table></text:note-body></text:note><office:annotation><dc:creator>Ann</dc:creator><text:p>Commentword</text:p></office:annotation></text:p>" +
            "<text:table-of-content><text:index-body><text:p>Entryword</text:p></text:index-body></text:table-of-content>" +
            "<draw:frame text:anchor-type=\"page\" " + Box + "><draw:text-box><text:p>Boxword</text:p></draw:text-box></draw:frame>" +
            "<text:p><draw:frame " + Box + "><draw:object><math:math><math:mi>mathword</math:mi></math:math></draw:object></draw:frame></text:p>");
        OfficeDocumentReadResult result = new OfficeDocumentReaderBuilder().AddOpenDocumentHandler().Build().ReadDocument(file, "sample.fodt");

        string text = string.Join("\n", result.Chunks.Select(chunk => chunk.Text));
        string blocks = string.Join("\n", result.Blocks.Select(block => block.Text));
        foreach (string word in new[] { "Body", "Commentword", "Entryword", "Boxword", "mathword", "Headerword", "Logoword", "Noteword", "Tableword", "Innerword" }) {
            Assert.Equal(2, text.Split(new[] { word }, StringSplitOptions.None).Length);
            Assert.Equal(2, blocks.Split(new[] { word }, StringSplitOptions.None).Length);
        }
    }

    [Fact]
    public void Reader_PutsTextBoxParagraphsOnTheirOwnLines() {
        const string TextBox = "<draw:frame text:anchor-type=\"as-char\" " + Box + "><draw:text-box>\n <text:p>TB1</text:p>\n <text:p>T<text:span>B2</text:span></text:p>"
            + "<table:table><table:table-row><table:table-cell><text:p>C1</text:p></table:table-cell><table:table-cell><text:p>C2</text:p></table:table-cell></table:table-row></table:table></draw:text-box></draw:frame>";
        byte[] file = Text(string.Empty, "<text:p>before" + TextBox + "after</text:p>");
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddOpenDocumentHandler().Build();

        OfficeDocumentReadResult result = reader.ReadDocument(file, "sample.fodt");

        const string Expected = "before\nTB1\nTB2\nC1\nC2\nafter";
        Assert.Contains(result.Blocks, block => block.Text == Expected);
        Assert.Contains(result.Chunks, chunk => chunk.Text.Replace("\r\n", "\n") == Expected);
    }

    [Fact]
    public void Reader_ShowsTheStateAndValueOfFormControlsOnce() {
        byte[] file = Text(string.Empty, "<office:forms><form:form>" +
            "<form:checkbox form:label=\"Agree\" form:state=\"unchecked\" form:current-state=\"checked\"/><form:checkbox form:label=\"Decline\" form:state=\"checked\" form:current-state=\"unchecked\"/>" +
            "<form:checkbox form:label=\"Default\" form:state=\"checked\"/><form:radio form:label=\"Air\" form:current-selected=\"true\"/><form:radio form:label=\"Sea\"/>" +
            "<form:listbox><form:option form:label=\"Red\"/><form:option form:label=\"Blue\" form:current-selected=\"true\"/></form:listbox>" +
            "<form:combobox form:current-value=\"Large\"><form:item form:label=\"Small\"/></form:combobox><form:text form:value=\"Old\" form:current-value=\"New\"/>" +
            "<form:textarea form:current-value=\"Remark\"><text:p>Remark</text:p></form:textarea><form:textarea><text:p>Rich</text:p></form:textarea>" +
            "<form:password form:value=\"Secret\"/></form:form></office:forms>" +
            // The form fields of a Word file that LibreOffice saved.
            "<text:p><field:fieldmark field:type=\"vnd.oasis.opendocument.field.FORMCHECKBOX\"><field:param field:name=\"Checkbox_Checked\" field:value=\"true\"/></field:fieldmark> Paid by " +
            "<field:fieldmark field:type=\"vnd.oasis.opendocument.field.FORMDROPDOWN\"><field:param field:name=\"Dropdown_Selected\" field:value=\"1\"/><field:param field:name=\"Dropdown_ListEntry\" field:value=\"Card\"/>" +
            "<field:param field:name=\"Dropdown_ListEntry\" field:value=\"Cash\"/></field:fieldmark></text:p>");
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddOpenDocumentHandler().Build();

        foreach (ReaderProjection projection in new[] { ReaderProjection.Full, ReaderProjection.TextAndMetadata, ReaderProjection.Text }) {
            string[] lines = reader.ReadDocument(file, "sample.fodt", new ReaderOptions { Projection = projection }).GetText()
                .Split('\n').Select(static line => line.Trim().Replace("Form field: ", string.Empty)).Where(static line => line.Length > 0).ToArray();
            Assert.Equal(new[] { "\u2612 Agree", "\u2610 Decline", "\u2612 Default", "\u25C9 Air", "\u25CB Sea", "Blue", "Large", "New", "Remark", "Rich", "\u2612 Paid by Cash" }.OrderBy(static line => line, StringComparer.Ordinal),
                lines.OrderBy(static line => line, StringComparer.Ordinal));
        }
    }

    [Fact]
    public void Reader_KeepsSlideFootersAndLeavesRowsPastTheLimitOut() {
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddOpenDocumentHandler().Build();
        const string Row = "<table:table-row><table:table-cell><text:p>{0}</text:p></table:table-cell></table:table-row>";
        byte[] text = Text("<style:header><table:table>" + string.Format(Row, "Rowone") + string.Format(Row, "Rowtwo") + "</table:table></style:header>", "<text:p>Body</text:p>");
        OfficeDocumentReadResult document = reader.ReadDocument(text, "sample.fodt", new ReaderOptions { MaxTableRows = 1 });
        Assert.Contains(document.Blocks, block => block.Text.Contains("Rowone", StringComparison.Ordinal));
        Assert.DoesNotContain(document.Blocks, block => block.Text.Contains("Rowtwo", StringComparison.Ordinal));

        byte[] slides = Encoding.UTF8.GetBytes(Encoding.UTF8.GetString(Text(string.Empty, "<presentation:footer-decl presentation:name=\"f\">Footerword</presentation:footer-decl><draw:page draw:name=\"p\" draw:master-page-name=\"Standard\" presentation:use-footer-name=\"f\"/>"))
            .Replace("opendocument.text\"", "opendocument.presentation\"").Replace("office:text>", "office:presentation>")
            .Replace("<office:document ", "<office:document xmlns:presentation=\"urn:oasis:names:tc:opendocument:xmlns:presentation:1.0\" "));
        Assert.Contains(reader.ReadDocument(slides, "sample.fodp").Blocks, block => block.Text == "Footer: Footerword" && block.Location.Slide == 1);
    }

    [Fact]
    public void Reader_ReadsTheTitlesOfALinkedChartWhoseObjectHoldsAnEmptyParagraph() {
        OdtDocument source = OdtDocument.Create();
        source.AddParagraph("Chartplace");
        byte[] file;
        using (var package = new MemoryStream()) {
            package.Write(source.ToBytes(), 0, source.ToBytes().Length);
            using (var zip = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
                Replace(zip, "content.xml", static xml => xml.Replace("Chartplace", "<draw:frame xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\"><draw:object "
                    + "xmlns:xlink=\"http://www.w3.org/1999/xlink\" xlink:href=\"./Object 1\"><loext:p xmlns:loext=\"urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0\"/></draw:object></draw:frame>"));
                Replace(zip, "META-INF/manifest.xml", static xml => xml.Replace("</manifest:manifest>",
                    "<manifest:file-entry manifest:full-path=\"Object 1/content.xml\" manifest:media-type=\"text/xml\"/></manifest:manifest>"));
                using var writer = new StreamWriter(zip.CreateEntry("Object 1/content.xml").Open());
                writer.Write("<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:chart=\"urn:oasis:names:tc:opendocument:xmlns:chart:1.0\" "
                    + "xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\"><office:body><office:chart><chart:chart><chart:title><text:p>Titleword</text:p></chart:title>"
                    + "<chart:subtitle><text:p>Subtitleword</text:p></chart:subtitle></chart:chart></office:chart></office:body></office:document-content>");
            }
            file = package.ToArray();
        }

        OfficeDocumentReadResult result = new OfficeDocumentReaderBuilder().AddOpenDocumentHandler().Build().ReadDocument(file, "chart.odt");

        Assert.Contains("Titleword; Subtitleword", result.GetText());

        static void Replace(ZipArchive zip, string name, Func<string, string> change) {
            ZipArchiveEntry entry = zip.GetEntry(name)!;
            string xml;
            using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
            entry.Delete();
            using var writer = new StreamWriter(zip.CreateEntry(name).Open());
            writer.Write(change(xml));
        }
    }

    [Fact]
    public void Reader_PutsHeadersAndFootersAfterTheBodyInTheText() {
        byte[] file = Text("<style:header><text:p>Headerone</text:p><text:p>Headertwo</text:p></style:header><style:footer><text:p>Footerword</text:p></style:footer>",
            "<text:p>Bodyone</text:p><text:p>Bodytwo</text:p><text:p>Bodythree</text:p>");

        string text = new OfficeDocumentReaderBuilder().AddOpenDocumentHandler().Build().ReadDocument(file, "sample.fodt").GetText();

        int[] order = new[] { "Bodyone", "Bodytwo", "Bodythree", "Headerone", "Headertwo", "Footerword" }.Select(word => text.IndexOf(word, StringComparison.Ordinal)).ToArray();
        Assert.DoesNotContain(-1, order);
        Assert.Equal(order.OrderBy(static index => index), order);
    }

    private static byte[] Text(string headers, string body) {
        return Encoding.UTF8.GetBytes("<office:document xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" " +
            "xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\" " +
            "xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\" xmlns:svg=\"urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" " +
            "xmlns:form=\"urn:oasis:names:tc:opendocument:xmlns:form:1.0\" xmlns:field=\"urn:openoffice:names:experimental:ooo-ms-interop:xmlns:field:1.0\" " +
            "xmlns:number=\"urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0\" xmlns:math=\"http://www.w3.org/1998/Math/MathML\" office:version=\"1.3\" " +
            "office:mimetype=\"application/vnd.oasis.opendocument.text\"><office:automatic-styles><style:page-layout style:name=\"pm1\"><style:page-layout-properties fo:page-width=\"21cm\" fo:page-height=\"29.7cm\"/></style:page-layout></office:automatic-styles>" +
            "<office:master-styles><style:master-page style:name=\"Standard\" style:page-layout-name=\"pm1\">" + headers + "</style:master-page></office:master-styles>" +
            "<office:body><office:text>" + body + "</office:text></office:body></office:document>");
    }
}

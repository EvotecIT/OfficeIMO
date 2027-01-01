using System.IO.Compression;
using OfficeIMO;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

/// <summary>
/// Word content the PDF export cannot draw as Word does is either drawn or reported, so a
/// conversion report never claims a faithful PDF while content is missing.
/// </summary>
public partial class Word {
    private const string SilentOmissionNamespaces =
        "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" " +
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" " +
        "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" " +
        "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" " +
        "xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\" " +
        "xmlns:v=\"urn:schemas-microsoft-com:vml\" " +
        "xmlns:o=\"urn:schemas-microsoft-com:office:office\" " +
        "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" " +
        "xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" mc:Ignorable=\"w14\"";

    private static string FormFieldParagraph(string label, string fieldData, string instruction) =>
        "<w:p><w:r><w:t xml:space=\"preserve\">" + label + " </w:t></w:r>" +
        "<w:r><w:fldChar w:fldCharType=\"begin\"><w:ffData><w:name w:val=\"Field\"/><w:enabled/>" + fieldData + "</w:ffData></w:fldChar></w:r>" +
        "<w:r><w:instrText xml:space=\"preserve\"> " + instruction + " </w:instrText></w:r>" +
        "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r><w:r><w:t xml:space=\"preserve\"> After</w:t></w:r></w:p>";

    [Fact]
    public void SaveAsPdf_DrawsLegacyCheckBoxState() {
        string body =
            FormFieldParagraph("Ticked", "<w:checkBox><w:sizeAuto/><w:default w:val=\"1\"/></w:checkBox>", "FORMCHECKBOX") +
            FormFieldParagraph("Cleared", "<w:checkBox><w:sizeAuto/><w:default w:val=\"1\"/><w:checked w:val=\"0\"/></w:checkBox>", "FORMCHECKBOX");

        string text = ConvertSilentOmissionDocument(body, out OfficeConversionReport report);

        Assert.Contains("Ticked☒After", text, StringComparison.Ordinal);
        Assert.Contains("Cleared☐After", text, StringComparison.Ordinal);
        Assert.DoesNotContain(report.Diagnostics, item => item.Code == "native-field-result-unavailable");
    }

    [Fact]
    public void SaveAsPdf_DrawsLegacyDropDownSelection() {
        string body = FormFieldParagraph("Pick",
            "<w:ddList><w:result w:val=\"1\"/><w:listEntry w:val=\"Apple\"/><w:listEntry w:val=\"Banana\"/></w:ddList>", "FORMDROPDOWN");

        string text = ConvertSilentOmissionDocument(body, out OfficeConversionReport report);

        Assert.Contains("PickBananaAfter", text, StringComparison.Ordinal);
        Assert.DoesNotContain("Apple", text, StringComparison.Ordinal);
        Assert.DoesNotContain(report.Diagnostics, item => item.Code == "native-field-result-unavailable");
    }

    [Fact]
    public void SaveAsPdf_ReportsDisplayFieldsWithoutResultWhatEverTheirType() {
        string body =
            "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> IF 1 = 1 \"Yes\" \"No\" </w:instrText></w:r>" +
            "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>" +
            "<w:p><w:fldSimple w:instr=\" DISPLAYBARCODE &quot;12345&quot; QR \"/></w:p>" +
            "<w:p><w:fldSimple w:instr=\" SET Total 5 \"/><w:fldSimple w:instr=\" XE &quot;Entry&quot; \"/></w:p>";

        ConvertSilentOmissionDocument(body, out OfficeConversionReport report);

        List<OfficeDiagnostic> fields = report.Diagnostics.Where(item => item.Code == "native-field-result-unavailable").ToList();
        Assert.Equal(2, fields.Count);
        Assert.All(fields, item => Assert.Equal(OfficeConversionLossKind.Omission, item.LossKind));
        Assert.True(report.HasLoss);
    }

    [Theory]
    [InlineData("Symbol", "F061", "α")]
    [InlineData("Wingdings", "F09F", "•")]
    [InlineData("Wingdings", "9F", "•")]
    public void SaveAsPdf_DrawsSymbolFontCharactersAsUnicode(string font, string code, string expected) {
        string body = "<w:p><w:r><w:t xml:space=\"preserve\">Angle </w:t></w:r>" +
            "<w:r><w:sym w:font=\"" + font + "\" w:char=\"" + code + "\"/></w:r><w:r><w:t xml:space=\"preserve\"> end</w:t></w:r></w:p>";

        string text = ConvertSilentOmissionDocument(body, out OfficeConversionReport report);

        Assert.Contains("Angle" + expected + "end", text, StringComparison.Ordinal);
        Assert.DoesNotContain(report.Diagnostics, item => item.Code == "content-omitted");
    }

    [Theory]
    [InlineData("Wingdings")]
    [InlineData("Arial")]
    public void SaveAsPdf_DrawsSymbolOfARunInTheSymbolFontOnce(string ascii) {
        // The character is code B7 of Wingdings too, a clock.
        string body = "<w:p><w:r><w:rPr><w:rFonts w:ascii=\"" + ascii + "\" w:hAnsi=\"Wingdings\"/></w:rPr>" +
            "<w:sym w:font=\"Wingdings\" w:char=\"F09E\"/></w:r></w:p>";

        Assert.Equal("\u00B7", ConvertSilentOmissionDocument(body, out _).Trim());
    }

    // Code 4A of Wingdings is a smiling face.
    [Theory]
    [InlineData("Wingdings", 1)]
    [InlineData("Webdings", 0)]
    public void SaveAsPdf_DrawsAnInsertedSymbolWithItsOwnFontWhenAvailable(string font, int drawn) {
        byte[] symbolFont = OfficeIMO.TestAssets.SymbolFontTestAsset.Create(OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(' ', 'J'), " J");
        using WordDocument document = LoadSilentOmissionDocument(
            "<w:p><w:r><w:t xml:space=\"preserve\">Face </w:t><w:sym w:font=\"" + font + "\" w:char=\"F04A\"/></w:r></w:p>", "", null, null);
        var options = new WordPdfExportOptions { PdfOptions = new PdfCreateOptions() };
        options.PdfOptions.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Wingdings", symbolFont));
        options.PdfOptions.ResourcePolicy.AllowSystemFontEmbedding = false;

        using var output = document.ToPdf(options, out _);
        using PdfPigDocument pdf = PdfPigDocument.Open(output.ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var symbols = pdf.GetPage(1).Letters.Where(letter => letter.FontName!.Contains("Wingdings", StringComparison.Ordinal)).ToList();
        Assert.Equal(drawn, symbols.Count);
        Assert.All(symbols, letter => Assert.Equal("\u263A", letter.Value));
    }

    // A font set to stand in for Symbol has the letters, not the codes.
    [Fact]
    public void SaveAsPdf_DrawsASymbolAsTheLetterOfTheFontThatStandsInForTheSymbolFont() {
        using WordDocument document = LoadSilentOmissionDocument("<w:p><w:r><w:rPr><w:rFonts w:ascii=\"Contoso Text\" w:hAnsi=\"Contoso Text\"/></w:rPr><w:sym w:font=\"Symbol\" w:char=\"F061\"/></w:r>" +
            "<w:r><w:rPr><w:rFonts w:ascii=\"Symbol\" w:hAnsi=\"Symbol\"/></w:rPr><w:t>a</w:t></w:r></w:p>", "", null, null);
        var options = new WordPdfExportOptions { PdfOptions = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() } };
        options.PdfOptions.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Contoso Text",
            OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(' ', 'a', '\u03B1')));
        options.PdfOptions.RegisterFontFamilySubstitution("Symbol", "Contoso Text");

        using var output = document.ToPdf(options, out _);
        using PdfPigDocument pdf = PdfPigDocument.Open(output.ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal("\u03B1\u03B1", string.Concat(pdf.GetPage(1).Letters.Select(letter => letter.Value)));
        Assert.All(pdf.GetPage(1).Letters, letter => Assert.Contains("Contoso", letter.FontName!, StringComparison.Ordinal));
    }

    [Fact]
    public void SaveAsPdf_KeepsCodesTypedBesideASymbolInTheSymbolFont() {
        // Codes D2 and D3 of Symbol are the registered and copyright signs, which every text font has.
        string body = "<w:p><w:r><w:rPr><w:rFonts w:ascii=\"Symbol\" w:hAnsi=\"Symbol\"/></w:rPr>" +
            "<w:t>\u00D2</w:t><w:sym w:font=\"Symbol\" w:char=\"F0B4\"/><w:t>\u00D3</w:t></w:r></w:p>";

        Assert.Equal("\u00AE\u00D7\u00A9", ConvertSilentOmissionDocument(body, out _).Trim());
    }

    [Theory]
    [InlineData("<w:rFonts w:ascii=\"Symbol\" w:hAnsi=\"Symbol\"/>", "", "\u00AE\u00A9")]
    [InlineData("", "<w:rFonts w:ascii=\"Symbol\" w:hAnsi=\"Symbol\"/>", "\u00AE\u00A9")]
    // Word draws a complex-script run with its complex-script font, so its letters are no codes.
    [InlineData("<w:rFonts w:ascii=\"Symbol\" w:hAnsi=\"Symbol\" w:cs=\"Arial\"/><w:cs/>", "", "\u00D2\u00D3")]
    public void SaveAsPdf_MapsTypedCodesWhenTheSymbolFontIsNotAvailable(string run, string style, string expected) {
        using WordDocument document = LoadSilentOmissionDocument(
            "<w:p><w:pPr><w:pStyle w:val=\"Codes\"/></w:pPr><w:r><w:rPr>" + run + "</w:rPr><w:t>\u00D2\u00D3</w:t></w:r></w:p>", "", null, null,
            "<w:style w:type=\"paragraph\" w:styleId=\"Codes\"><w:name w:val=\"Codes\"/><w:rPr>" + style + "</w:rPr></w:style>");
        var options = new WordPdfExportOptions { PdfOptions = new PdfCreateOptions { EmbedDefaultFonts = false } };
        options.PdfOptions.ResourcePolicy.AllowDocumentFontEmbedding = false;

        using var output = document.ToPdf(options, out _);
        using PdfPigDocument pdf = PdfPigDocument.Open(output.ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(expected, string.Concat(pdf.GetPage(1).Letters.Select(letter => letter.Value)));
    }

    [Theory]
    [InlineData("F050", "\u2713")]
    [InlineData("F052", "\u2611")]
    [InlineData("F0A3", "\u25A1")]
    public void SaveAsPdf_ShowsWingdings2Symbols(string code, string expected) {
        string body = "<w:p><w:r><w:sym w:font=\"Wingdings 2\" w:char=\"" + code + "\"/></w:r></w:p>";

        Assert.Equal(expected, ConvertSilentOmissionDocument(body, out OfficeConversionReport report).Trim());
        Assert.DoesNotContain(report.Diagnostics, item => item.Code == "content-omitted");
    }

    [Fact]
    public void SaveAsPdf_ReportsSymbolsWithoutUnicodeEquivalent() {
        string body = "<w:p><w:r><w:t xml:space=\"preserve\">Tick </w:t></w:r>" +
            "<w:r><w:sym w:font=\"Wingdings 3\" w:char=\"F050\"/></w:r></w:p>";

        ConvertSilentOmissionDocument(body, out OfficeConversionReport report);

        AssertSilentOmissionReported(report, "content-omitted", OfficeConversionLossKind.Omission);
    }

    [Fact]
    public void SaveAsPdf_DoesNotReportSymbolsInHiddenText() {
        string body = "<w:p><w:r><w:t xml:space=\"preserve\">Tick </w:t></w:r>" +
            "<w:r><w:rPr><w:vanish/></w:rPr><w:sym w:font=\"Wingdings 3\" w:char=\"F050\"/></w:r></w:p>";

        ConvertSilentOmissionDocument(body, out OfficeConversionReport report);

        Assert.DoesNotContain(report.Diagnostics, item => item.Code == "content-omitted");
    }

    [Fact]
    public void SaveAsPdf_ReportsInkWhoseFallbackIsNotDrawn() {
        string body = "<w:p><w:r><mc:AlternateContent><mc:Choice Requires=\"w14\">" +
            "<w14:contentPart r:id=\"rIdInk\"><w14:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"900000\" cy=\"300000\"/></w14:xfrm></w14:contentPart>" +
            "</mc:Choice><mc:Fallback><w:t>fallback</w:t></mc:Fallback></mc:AlternateContent></w:r></w:p>";

        ConvertSilentOmissionDocument(body, out OfficeConversionReport report);

        AssertSilentOmissionReported(report, "native-body-element-unsupported", OfficeConversionLossKind.Omission);
    }

    private static string InlineGraphicParagraph(string uri, string content) =>
        "<w:p><w:r><w:drawing><wp:inline><wp:extent cx=\"3600000\" cy=\"2000000\"/><wp:docPr id=\"71\" name=\"Graphic\"/>" +
        "<a:graphic><a:graphicData uri=\"" + uri + "\">" + content + "</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>" +
        "<w:p><w:r><w:t>after</w:t></w:r></w:p>";

    [Fact]
    public void SaveAsPdf_ReportsExtendedChartsWithoutFallback() {
        string body = InlineGraphicParagraph("http://schemas.microsoft.com/office/drawing/2014/chartex",
            "<cx:chart xmlns:cx=\"http://schemas.microsoft.com/office/drawing/2014/chartex\" r:id=\"rIdCx\"/>");

        ConvertSilentOmissionDocument(body, out OfficeConversionReport report);

        AssertSilentOmissionReported(report, "unsupported-chart", OfficeConversionLossKind.Omission);
    }

    [Fact]
    public void SaveAsPdf_ReportsGraphicsOfAnUnreadKind() {
        string body = InlineGraphicParagraph("http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas",
            "<lc:lockedCanvas xmlns:lc=\"http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas\"/>");

        ConvertSilentOmissionDocument(body, out OfficeConversionReport report);

        AssertSilentOmissionReported(report, "native-body-element-unsupported", OfficeConversionLossKind.Omission);
    }

    [Theory]
    [InlineData("315")]
    [InlineData("315.5")]
    public void SaveAsPdf_DrawsHeaderTextWatermarkWithoutBuildingBlock(string rotation) {
        string header = "<w:hdr " + SilentOmissionNamespaces + "><w:p><w:r><w:pict>" +
            "<v:shape id=\"PowerPlusWaterMarkObject1\" o:spid=\"_x0000_s1025\" type=\"#_x0000_t136\" " +
            "style=\"position:absolute;margin-left:0;margin-top:0;width:400pt;height:100pt;rotation:" + rotation + ";z-index:-251657216;" +
            "mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin\" " +
            "fillcolor=\"silver\" stroked=\"f\"><v:fill opacity=\".5\"/>" +
            "<v:textpath style=\"font-family:&quot;Calibri&quot;;font-size:1pt\" string=\"DRAFTCOPY\"/></v:shape></w:pict></w:r></w:p></w:hdr>";

        string text = ConvertSilentOmissionDocument("<w:p><w:r><w:t>Body under watermark</w:t></w:r></w:p>", out _, headerXml: header, inDrawingOrder: true);

        Assert.Contains("DRAFTCOPY", text, StringComparison.Ordinal);
    }

    // Word paints neither a VML shape styled visibility:hidden nor a shape in a hidden run, wrapped in a
    // watermark building block or written straight into the header paragraph.
    [Theory]
    [InlineData(false, "", "", true)]
    [InlineData(false, "visibility:hidden;", "", false)]
    [InlineData(false, "", "<w:rPr><w:vanish/></w:rPr>", false)]
    [InlineData(true, "", "", true)]
    [InlineData(true, "visibility:hidden;", "", false)]
    [InlineData(true, "", "<w:rPr><w:vanish/></w:rPr>", false)]
    public void SaveAsPdf_DrawsHeaderWatermarkOnlyWhenTheShapeIsVisible(bool buildingBlock, string shapeStyle, string runProperties, bool drawn) {
        string paragraph = "<w:p><w:r>" + runProperties + "<w:pict>" +
            "<v:shape id=\"PowerPlusWaterMarkObject1\" o:spid=\"_x0000_s1025\" type=\"#_x0000_t136\" " +
            "style=\"position:absolute;margin-left:0;margin-top:0;width:400pt;height:100pt;rotation:315;z-index:-251657216;" + shapeStyle +
            "mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin\" " +
            "fillcolor=\"silver\" stroked=\"f\"><v:fill opacity=\".5\"/>" +
            "<v:textpath style=\"font-family:&quot;Calibri&quot;;font-size:1pt\" string=\"DRAFTCOPY\"/></v:shape></w:pict></w:r></w:p>";
        if (buildingBlock) {
            paragraph = "<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val=\"Watermarks\"/><w:docPartUnique/></w:docPartObj></w:sdtPr>" +
                "<w:sdtContent>" + paragraph + "</w:sdtContent></w:sdt>";
        }
        string header = "<w:hdr " + SilentOmissionNamespaces + ">" + paragraph + "</w:hdr>";

        string text = ConvertSilentOmissionDocument("<w:p><w:r><w:t>Body under watermark</w:t></w:r></w:p>", out _, headerXml: header, inDrawingOrder: true);

        Assert.Equal(drawn, text.Contains("DRAFTCOPY", StringComparison.Ordinal));
    }

    [Fact]
    public void SaveAsPdf_DrawsTheVisibleWatermarkBehindAHiddenOne() {
        string Watermark(string text, string style) => "<w:pict><v:shape id=\"PowerPlusWaterMarkObject1\" type=\"#_x0000_t136\" " +
            "style=\"position:absolute;width:400pt;height:100pt;z-index:-251657216;" + style + "mso-position-horizontal:center;mso-position-vertical:center\" " +
            "fillcolor=\"silver\" stroked=\"f\"><v:textpath style=\"font-family:&quot;Calibri&quot;;font-size:1pt\" string=\"" + text + "\"/></v:shape></w:pict>";
        string header = "<w:hdr " + SilentOmissionNamespaces + "><w:p><w:r>" + Watermark("HIDDENMARK", "visibility:hidden;") + Watermark("DRAFTCOPY", "") + "</w:r></w:p></w:hdr>";

        string text = ConvertSilentOmissionDocument("<w:p><w:r><w:t>Body under watermark</w:t></w:r></w:p>", out _, headerXml: header, inDrawingOrder: true);

        Assert.Contains("DRAFTCOPY", text, StringComparison.Ordinal);
        Assert.DoesNotContain("HIDDENMARK", text, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_CustomMarkFootnoteShowsOnlyItsMarkAndIsNotCounted() {
        string body =
            "<w:p><w:r><w:t>Starred</w:t></w:r><w:r><w:rPr><w:vertAlign w:val=\"superscript\"/></w:rPr>" +
            "<w:footnoteReference w:customMarkFollows=\"1\" w:id=\"1\"/><w:t>*</w:t></w:r></w:p>" +
            "<w:p><w:r><w:t>Numbered</w:t></w:r><w:r><w:rPr><w:vertAlign w:val=\"superscript\"/></w:rPr><w:footnoteReference w:id=\"2\"/></w:r></w:p>";
        string footnotes = "<w:footnotes " + SilentOmissionNamespaces + ">" +
            "<w:footnote w:type=\"separator\" w:id=\"-1\"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>" +
            "<w:footnote w:type=\"continuationSeparator\" w:id=\"0\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>" +
            "<w:footnote w:id=\"1\"><w:p><w:r><w:t>StarNote</w:t></w:r></w:p></w:footnote>" +
            "<w:footnote w:id=\"2\"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>NumberedNote</w:t></w:r></w:p></w:footnote></w:footnotes>";

        string text = ConvertSilentOmissionDocument(body, out _, footnotesXml: footnotes);

        // Superscript marks sit above the baseline, so the extracted order puts them first.
        Assert.Contains("*Starred", text, StringComparison.Ordinal);
        Assert.DoesNotContain("1*", text, StringComparison.Ordinal);
        Assert.Contains("1Numbered", text, StringComparison.Ordinal);
        Assert.DoesNotContain("2", text, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_ReportsPageBordersDrawnAsPlainLines() {
        ConvertSilentOmissionDocument("<w:p><w:r><w:t>Bordered</w:t></w:r></w:p>", out OfficeConversionReport report,
            sectionProperties: "<w:pgBorders w:offsetFrom=\"page\"><w:top w:val=\"apples\" w:sz=\"12\" w:space=\"24\" w:color=\"FF0000\"/></w:pgBorders>");

        AssertSilentOmissionReported(report, "content-approximated", OfficeConversionLossKind.Approximation);
    }

    [Fact]
    public void SaveAsPdf_ReportsVerticalSectionTextDirection() {
        ConvertSilentOmissionDocument("<w:p><w:r><w:t>Vertical section</w:t></w:r></w:p>", out OfficeConversionReport report,
            sectionProperties: "<w:textDirection w:val=\"tbRl\"/>");

        AssertSilentOmissionReported(report, "content-approximated", OfficeConversionLossKind.Approximation);
    }

    [Fact]
    public void SaveAsPdf_HiddenRubyRunStaysHidden() {
        string body = "<w:p><w:r><w:t xml:space=\"preserve\">Visible </w:t></w:r><w:r><w:rPr><w:vanish/></w:rPr><w:ruby>" +
            "<w:rubyPr><w:hps w:val=\"10\"/><w:hpsRaise w:val=\"18\"/><w:hpsBaseText w:val=\"20\"/><w:lid w:val=\"ja-JP\"/></w:rubyPr>" +
            "<w:rt><w:r><w:t>GUIDE</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>HIDDENBASE</w:t></w:r></w:rubyBase></w:ruby></w:r></w:p>";

        string text = ConvertSilentOmissionDocument(body, out OfficeConversionReport report);

        Assert.Contains("Visible", text, StringComparison.Ordinal);
        Assert.DoesNotContain("HIDDENBASE", text, StringComparison.Ordinal);
        Assert.DoesNotContain(report.Diagnostics, item => item.Code == "content-omitted");
    }

    [Fact]
    public void SaveAsPdf_DrawsRubyBaseTextAndReportsTheGuide() {
        string body = "<w:p><w:r><w:t xml:space=\"preserve\">Ruby </w:t></w:r><w:r><w:ruby>" +
            "<w:rubyPr><w:rubyAlign w:val=\"distributeSpace\"/><w:hps w:val=\"10\"/><w:hpsRaise w:val=\"18\"/><w:hpsBaseText w:val=\"20\"/><w:lid w:val=\"ja-JP\"/></w:rubyPr>" +
            "<w:rt><w:r><w:t>GUIDE</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>BASE</w:t></w:r></w:rubyBase></w:ruby></w:r></w:p>";

        string text = ConvertSilentOmissionDocument(body, out OfficeConversionReport report);

        Assert.Contains("RubyBASE", text, StringComparison.Ordinal);
        Assert.DoesNotContain("GUIDE", text, StringComparison.Ordinal);
        AssertSilentOmissionReported(report, "content-omitted", OfficeConversionLossKind.Omission);
    }

    [Theory]
    [InlineData("inside")]
    [InlineData("around")]
    [InlineData("deleted")]
    public void SaveAsPdf_MarksTrackedRubyBaseText(string scenario) {
        string revision = scenario == "deleted" ? "del" : "ins";
        string Track(string content) => "<w:" + revision + " w:id=\"7\" " + ReviewMarkupRevision + ">" + content + "</w:" + revision + ">";
        string text = scenario == "deleted" ? "<w:r><w:delText>TRACKED</w:delText></w:r>" : "<w:r><w:t>TRACKED</w:t></w:r>";
        string ruby = RubyRun(scenario == "around" ? text : Track(text));

        using PdfPigDocument pdf = RenderBalloons("<w:p><w:r><w:t xml:space=\"preserve\">Plain </w:t></w:r>" + (scenario == "around" ? Track(ruby) : ruby) + "</w:p>", string.Empty);

        var words = pdf.GetPage(1).GetWords().ToList();
        Assert.Equal(new[] { "Plain", "TRACKED" }, words.Select(word => word.Text));
        Assert.NotEqual(words[0].Letters[0].Color.ToRGBValues(), words[1].Letters[0].Color.ToRGBValues());
        Assert.Single(ChangeBars(pdf.GetPage(1)));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SaveAsPdf_LinksRubyBaseText(bool inside) {
        string Link(string content) => "<w:hyperlink w:anchor=\"Target\">" + content + "</w:hyperlink>";
        const string text = "<w:r><w:t>BASE</w:t></w:r>";
        using WordDocument document = LoadReviewMarkupDocument("<w:p>" + (inside ? RubyRun(Link(text)) : Link(RubyRun(text))) +
            "</w:p><w:p><w:bookmarkStart w:id=\"1\" w:name=\"Target\"/><w:r><w:t>END</w:t></w:r><w:bookmarkEnd w:id=\"1\"/></w:p>");

        byte[] bytes = document.ToPdf().ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        Assert.Equal("Target", Assert.Single(PdfInspector.Inspect(bytes).LinkAnnotations).DestinationName);
    }

    private static string RubyRun(string baseText) =>
        "<w:r><w:ruby><w:rubyPr><w:hps w:val=\"10\"/><w:hpsRaise w:val=\"18\"/><w:hpsBaseText w:val=\"20\"/><w:lid w:val=\"ja-JP\"/></w:rubyPr>" +
        "<w:rt><w:r><w:t>GUIDE</w:t></w:r></w:rt><w:rubyBase>" + baseText + "</w:rubyBase></w:ruby></w:r>";

    // Direction marks and a field in ruby base text only wrap the runs in them.
    [Theory]
    [InlineData("<w:bdo w:val=\"ltr\"><w:r><w:t>WRAPPED</w:t></w:r></w:bdo>")]
    [InlineData("<w:dir w:val=\"ltr\"><w:r><w:t>WRAPPED</w:t></w:r></w:dir>")]
    [InlineData("<w:r><w:ruby><w:rubyPr><w:hps w:val=\"10\"/><w:hpsRaise w:val=\"18\"/><w:hpsBaseText w:val=\"20\"/><w:lid w:val=\"ja-JP\"/></w:rubyPr>" +
        "<w:rt><w:r><w:t>GUIDE</w:t></w:r></w:rt><w:rubyBase><w:fldSimple w:instr=\" QUOTE WRAPPED \"><w:r><w:t>WRAPPED</w:t></w:r></w:fldSimple></w:rubyBase></w:ruby></w:r>")]
    public void SaveAsPdf_DrawsWrappedTextBetweenOtherRuns(string wrapped) {
        string Paragraph(string before, string after) =>
            "<w:p><w:r><w:t>" + before + "</w:t></w:r>" + wrapped + "<w:r><w:t>" + after + "</w:t></w:r></w:p>";

        string text = ConvertSilentOmissionDocument(Paragraph("BODY", "END"), out _, headerXml: "<w:hdr " + SilentOmissionNamespaces + ">" + Paragraph("HEAD", "TAIL") + "</w:hdr>");

        Assert.Contains("BODYWRAPPEDEND", text, StringComparison.Ordinal);
        Assert.Contains("HEADWRAPPEDTAIL", text, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_ReportsVerticalAndCombinedEastAsianRuns() {
        string body = "<w:p><w:r><w:rPr><w:eastAsianLayout w:id=\"1\" w:vert=\"1\"/></w:rPr><w:t>Upright</w:t></w:r>" +
            "<w:r><w:rPr><w:eastAsianLayout w:id=\"2\" w:combine=\"1\"/></w:rPr><w:t>Combined</w:t></w:r></w:p>";

        ConvertSilentOmissionDocument(body, out OfficeConversionReport report);

        AssertSilentOmissionReported(report, "content-approximated", OfficeConversionLossKind.Approximation);
    }

    [Fact]
    public void SaveAsPdf_ReportsTextFittedToAWidth() {
        string body = "<w:p><w:r><w:rPr><w:fitText w:val=\"600\" w:id=\"5\"/></w:rPr><w:t>Squeezed</w:t></w:r></w:p>";

        ConvertSilentOmissionDocument(body, out OfficeConversionReport report);

        AssertSilentOmissionReported(report, "content-approximated", OfficeConversionLossKind.Approximation);
    }

    [Fact]
    public void SaveAsPdf_DoesNotReportFittedTextThatAFormattingRevisionRemoved() {
        string body = "<w:p><w:r><w:rPr><w:b/><w:rPrChange w:id=\"9\" w:author=\"Reviewer\" w:date=\"2026-01-01T00:00:00Z\">" +
            "<w:rPr><w:fitText w:val=\"600\" w:id=\"5\"/></w:rPr></w:rPrChange></w:rPr><w:t>NoLongerSqueezed</w:t></w:r></w:p>";

        ConvertSilentOmissionDocument(body, out OfficeConversionReport report);

        Assert.DoesNotContain(report.Diagnostics, item => item.Code == "content-approximated");
    }

    private static void AssertSilentOmissionReported(OfficeConversionReport report, string code, OfficeConversionLossKind lossKind) {
        OfficeDiagnostic diagnostic = Assert.Single(report.Diagnostics, item => item.Code == code);
        Assert.Equal(lossKind, diagnostic.LossKind);
        Assert.True(report.HasLoss);
    }

    /// <summary>Converts the document and returns its first page's words joined without spaces.</summary>
    private static string ConvertSilentOmissionDocument(string bodyXml, out OfficeConversionReport report,
        string sectionProperties = "", string? headerXml = null, string? footnotesXml = null, bool inDrawingOrder = false) {
        using WordDocument document = LoadSilentOmissionDocument(bodyXml, sectionProperties, headerXml, footnotesXml);
        using var output = document.ToPdf(null, out report);
        using PdfPigDocument pdf = PdfPigDocument.Open(output.ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        return inDrawingOrder ? pdf.GetPage(1).Text : string.Concat(pdf.GetPage(1).GetWords().Select(word => word.Text));
    }

    private static WordDocument LoadSilentOmissionDocument(string bodyXml, string sectionProperties, string? headerXml, string? footnotesXml, string? styleXml = null) {
        var package = new MemoryStream();
        using (WordDocument template = WordDocument.Create()) {
            template.AddParagraph("placeholder");
            template.Save(package);
        }

        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            string headerReference = headerXml == null ? string.Empty : "<w:headerReference w:type=\"default\" r:id=\"rIdSilentHeader\"/>";
            ReplaceReviewMarkupEntry(archive, "word/document.xml",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:document " + SilentOmissionNamespaces + "><w:body>" +
                bodyXml + "<w:sectPr>" + headerReference + sectionProperties +
                "<w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/></w:sectPr></w:body></w:document>");
            if (styleXml != null) {
                string styles;
                using (var reader = new StreamReader(archive.GetEntry("word/styles.xml")!.Open())) styles = reader.ReadToEnd();
                ReplaceReviewMarkupEntry(archive, "word/styles.xml", styles.Replace("</w:styles>", styleXml + "</w:styles>"));
            }
            if (headerXml != null) {
                AddSilentOmissionPart(archive, "header1.xml", "rIdSilentHeader", headerXml,
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header",
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml");
            }
            if (footnotesXml != null) {
                AddSilentOmissionPart(archive, "footnotes.xml", "rIdSilentFootnotes", footnotesXml,
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes",
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml");
            }
        }

        package.Position = 0;
        return WordDocument.Load(package);
    }

    private static void AddSilentOmissionPart(ZipArchive archive, string target, string relationshipId, string xml,
        string relationshipType, string contentType) {
        string name = "word/" + target;
        bool related = archive.GetEntry(name) != null;
        ReplaceReviewMarkupEntry(archive, name, "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" + xml);
        // The template already relates its notes part; a story found by relationship type needs no new one.
        if (related) return;
        string relationships = ReadReviewMarkupEntry(archive, "word/_rels/document.xml.rels");
        ReplaceReviewMarkupEntry(archive, "word/_rels/document.xml.rels", relationships.Replace("</Relationships>",
            "<Relationship Id=\"" + relationshipId + "\" Type=\"" + relationshipType + "\" Target=\"" + target + "\"/></Relationships>"));
        string contentTypes = ReadReviewMarkupEntry(archive, "[Content_Types].xml");
        ReplaceReviewMarkupEntry(archive, "[Content_Types].xml", contentTypes.Replace("</Types>",
            "<Override PartName=\"/" + name + "\" ContentType=\"" + contentType + "\"/></Types>"));
    }
}

using System.IO.Compression;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    private const string HyphenationWords =
        "internationalization characteristically extraordinarily administrative responsibilities representatives telecommunications infrastructure";

    [Fact]
    public void SaveAsPdf_HyphenatesByLanguageWithinTheDocumentLimits() {
        List<string> unlimited = HyphenatedLines(_ => { });
        Assert.Contains(unlimited, line => line.EndsWith("-", StringComparison.Ordinal));
        Assert.Equal(HyphenationWords, string.Join(" ", unlimited).Replace("- ", string.Empty));
        Assert.Contains(unlimited.Zip(unlimited.Skip(1), (first, second) => first.EndsWith("-", StringComparison.Ordinal) && second.EndsWith("-", StringComparison.Ordinal)), pair => pair);

        List<string> limited = HyphenatedLines(settings => settings.ConsecutiveHyphenLimit = 1);
        Assert.Contains(limited, line => line.EndsWith("-", StringComparison.Ordinal));
        Assert.DoesNotContain(limited.Zip(limited.Skip(1), (first, second) => first.EndsWith("-", StringComparison.Ordinal) && second.EndsWith("-", StringComparison.Ordinal)), pair => pair);

        // A word wider than the text column keeps to the limit as well: the line that may not end in a hyphen just breaks.
        const string wide = "Rechtsschutzversicherungsgesellschaftenrechtsschutzversicherungsgesellschaften";
        List<string> narrow = HyphenatedLines(settings => settings.ConsecutiveHyphenLimit = 1, wide, "de-DE");
        Assert.True(narrow.Count > 3);
        Assert.Contains(narrow, line => line.EndsWith("-", StringComparison.Ordinal));
        Assert.DoesNotContain(narrow.Zip(narrow.Skip(1), (first, second) => first.EndsWith("-", StringComparison.Ordinal) && second.EndsWith("-", StringComparison.Ordinal)), pair => pair);
        Assert.Equal(wide, string.Concat(narrow).Replace("-", string.Empty));

        // No line is this short of its end, so a zone as wide as the text keeps every word whole.
        Assert.DoesNotContain(HyphenatedLines(settings => settings.HyphenationZone = OfficeLength.Points(140D), mode: WordCompatibilityMode.Word2010), line => line.EndsWith("-", StringComparison.Ordinal));
        // Word 2013 and later lay a current document out with their own zone, whatever the file states.
        Assert.Equal(unlimited, HyphenatedLines(settings => settings.HyphenationZone = OfficeLength.Points(140D)));
        Assert.DoesNotContain(HyphenatedLines(settings => settings.DoNotHyphenateCaps = true, HyphenationWords.ToUpperInvariant()), line => line.EndsWith("-", StringComparison.Ordinal));
        Assert.DoesNotContain(HyphenatedLines(_ => { }, paragraphProperties: "<w:suppressAutoHyphens/>"), line => line.EndsWith("-", StringComparison.Ordinal));
        Assert.DoesNotContain(HyphenatedLines(settings => settings.AutoHyphenation = false), line => line.EndsWith("-", StringComparison.Ordinal));
    }

    [Fact]
    public void SaveAsPdf_LeavesAndReportsTextInALanguageWithoutHyphenationPatterns() {
        List<string> lines = HyphenatedLines(_ => { }, language: "pl-PL", inspect: report =>
            Assert.Contains("pl-PL", Assert.Single(report.Diagnostics, item => item.Code == "automatic-hyphenation-unavailable").Message));
        Assert.DoesNotContain(lines, line => line.EndsWith("-", StringComparison.Ordinal));
    }

    [Fact]
    public void SaveAsPdf_ReportsAHeaderLanguageWithoutHyphenationPatterns() {
        using WordDocument document = WordDocument.Create();
        document.Settings.AutoHyphenation = true;
        document.AddParagraph("Body");
        document.PageSetup.Header.AddParagraph("Odpowiedzialność").Language = "pl-PL";
        // Read before the PDF is written, which is when headers are laid out.
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions(), out OfficeConversionReport report);
        Assert.Contains("pl-PL", Assert.Single(report.Diagnostics, item => item.Code == "automatic-hyphenation-unavailable").Message);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_LeavesOnlyAuthoredHyphensInTheText(bool inTableCell) {
        const string text = "A well-known internationalization characteristically long-lived responsibilities";
        byte[] bytes = Array.Empty<byte>();
        List<string> lines = HyphenatedLines(_ => { }, text, saved: pdf => bytes = pdf, inTableCell: inTableCell);
        Assert.Contains(lines, line => line.EndsWith("-", StringComparison.Ordinal) && !line.EndsWith("well-", StringComparison.Ordinal) && !line.EndsWith("long-", StringComparison.Ordinal));

        PdfDocument saved = PdfDocument.Load(new MemoryStream(bytes));
        string extracted = saved.ExtractText();
        Assert.Equal(2, extracted.Count(character => character == '-'));
        Assert.Contains("\u00AD", extracted);
        Assert.NotEmpty(saved.TextEditor.Find("internationalization"));
        Assert.NotEmpty(saved.TextEditor.Find("responsibilities"));
    }

    [Fact]
    public void SaveAsPdf_HyphenatesTheWholeRestOfAWordInTheNextColumn() {
        // Both columns are narrower than the word, which the second one lays out again.
        const string word = "Rechtsschutzversicherungsgesellschaftenrechtsschutzversicherungsgesellschaften";
        string columns = "<w:cols w:num=\"2\" w:equalWidth=\"0\"><w:col w:w=\"1600\" w:space=\"1200\"/><w:col w:w=\"2100\"/></w:cols>";
        List<string> lines = HyphenatedLines(_ => { }, word, "de-DE", sectionProperties: columns, pageHeightTwips: 2880 + 640);
        Assert.True(lines.Count > 3);
        Assert.All(lines.Take(lines.Count - 1), line => Assert.EndsWith("-", line, StringComparison.Ordinal));
        Assert.Equal(word, string.Concat(lines).Replace("-", string.Empty));
    }

    [Fact]
    public void SaveAsPdf_ContinuesAHyphenatedWordInAWiderColumnWithoutItsHyphen() {
        // The first column holds two lines, so the paragraph is wrapped again for the wider second column.
        string columns = "<w:cols w:num=\"2\" w:equalWidth=\"0\"><w:col w:w=\"2400\" w:space=\"400\"/><w:col w:w=\"6000\"/></w:cols>";
        List<string> lines = HyphenatedLines(_ => { }, sectionProperties: columns, pageHeightTwips: 2880 + 640);
        Assert.Contains(lines, line => line.EndsWith("-", StringComparison.Ordinal));
        Assert.Equal(HyphenationWords, string.Join(" ", lines).Replace("- ", string.Empty));
    }

    // Word's order: document default, table style with its conditional formats, paragraph style, paragraph.
    [Theory]
    [InlineData("1", null, null, null, null, false)]
    [InlineData(null, "1", null, null, null, false)]
    [InlineData("1", "0", null, null, null, true)]
    [InlineData("0", null, null, null, "1", true)]
    [InlineData("1", null, "0", null, null, true)]
    [InlineData("1", null, null, "0", null, true)]
    [InlineData(null, null, null, null, "1", false)]
    public void SaveAsPdf_TakesHyphenationSuppressionFromTheTableStyle(string? table, string? firstRow, string? style, string? direct, string? documentDefault, bool hyphenates) {
        string Suppress(string? value) => value == null ? string.Empty : "<w:pPr><w:suppressAutoHyphens w:val=\"" + value + "\"/></w:pPr>";
        string body = HyphenationTable("<w:pPr><w:pStyle w:val=\"HyphenCell\"/>" + (direct == null ? string.Empty : "<w:suppressAutoHyphens w:val=\"" + direct + "\"/>") + "</w:pPr>",
            "en-US", HyphenationWords);
        using WordDocument document = LoadHyphenationTableDocument(body, header: false, Suppress(documentDefault),
            Suppress(table) + (firstRow == null ? string.Empty : "<w:tblStylePr w:type=\"firstRow\">" + Suppress(firstRow) + "</w:tblStylePr>"), Suppress(style));
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false });
        using PdfPigDocument pdf = PdfPigDocument.Open(export.ToBytes());
        Assert.Equal(hyphenates, pdf.GetPage(1).Text.Contains('-'));
    }

    [Theory]
    [InlineData("<w:rPr><w:noProof/></w:rPr>", false)]
    [InlineData("<w:pPr><w:suppressAutoHyphens/></w:pPr>", false)]
    [InlineData("", true)]
    public void SaveAsPdf_ReportsAHeaderTableLanguageOnlyWhenItsTextWouldBeHyphenated(string tableStyle, bool reported) {
        string table = HyphenationTable(string.Empty, "pl-PL", "Odpowiedzialność");
        string inControl = table.Replace("<w:tbl>", "<w:sdt><w:sdtContent><w:tbl>").Replace("</w:tbl>", "</w:tbl></w:sdtContent></w:sdt>");
        string cellInControl = table.Replace("<w:tc><w:p>", "<w:tc><w:sdt><w:sdtContent><w:p>").Replace("</w:p></w:tc>", "</w:p></w:sdtContent></w:sdt><w:p/></w:tc>");
        foreach (string body in new[] { table, inControl, cellInControl }) {
            using WordDocument document = LoadHyphenationTableDocument(body, header: true, string.Empty, tableStyle, string.Empty);
            using PdfDocument export = document.ToPdf(new WordPdfExportOptions(), out OfficeConversionReport report);
            Assert.Equal(reported, report.Diagnostics.Any(item => item.Code == "automatic-hyphenation-unavailable"));
        }
    }

    private static string HyphenationTable(string paragraphProperties, string language, string text) =>
        "<w:tbl><w:tblPr><w:tblStyle w:val=\"HyphenTable\"/><w:tblLayout w:type=\"fixed\"/><w:tblLook w:firstRow=\"1\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"2400\"/></w:tblGrid><w:tr><w:tc><w:p>" +
        paragraphProperties + "<w:r><w:rPr><w:lang w:val=\"" + language + "\"/></w:rPr><w:t>" + text + "</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>";

    private static WordDocument LoadHyphenationTableDocument(string table, bool header, string defaultParagraph, string tableStyle, string paragraphStyle) {
        var package = new MemoryStream();
        using (WordDocument template = WordDocument.Create()) {
            template.Settings.AutoHyphenation = true;
            template.AddParagraph("placeholder");
            template.PageSetup.Header.AddParagraph("placeholder");
            template.Save(package);
        }
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            string styles = ReadReviewMarkupEntry(archive, "word/styles.xml");
            int defaults = styles.IndexOf("<w:docDefaults", StringComparison.Ordinal);
            int afterDefaults = styles.IndexOf("</w:docDefaults>", StringComparison.Ordinal) + "</w:docDefaults>".Length;
            Assert.True(defaults >= 0);
            ReplaceReviewMarkupEntry(archive, "word/styles.xml", (styles.Substring(0, defaults) + "<w:docDefaults><w:pPrDefault>" + defaultParagraph +
                "</w:pPrDefault></w:docDefaults>" + styles.Substring(afterDefaults)).Replace("</w:styles>",
                "<w:style w:type=\"table\" w:customStyle=\"1\" w:styleId=\"HyphenTable\"><w:name w:val=\"Hyphen Table\"/>" + tableStyle + "</w:style>" +
                "<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"HyphenCell\"><w:name w:val=\"Hyphen Cell\"/>" + paragraphStyle + "</w:style></w:styles>"));
            string part = header ? archive.Entries.Single(entry => entry.FullName.StartsWith("word/header", StringComparison.Ordinal)).FullName : "word/document.xml";
            string xml = ReadReviewMarkupEntry(archive, part);
            int first = xml.IndexOf("<w:p>", StringComparison.Ordinal);
            if (first < 0) first = xml.IndexOf("<w:p ", StringComparison.Ordinal);
            ReplaceReviewMarkupEntry(archive, part, xml.Insert(first, table));
        }
        package.Position = 0;
        return WordDocument.Load(package);
    }

    private static List<string> HyphenatedLines(Action<WordSettings> configure, string text = HyphenationWords, string language = "en-US",
        string paragraphProperties = "", string sectionProperties = "", int pageHeightTwips = 15840, WordCompatibilityMode? mode = null, Action<OfficeConversionReport>? inspect = null,
        Action<byte[]>? saved = null, bool inTableCell = false) {
        // Text is 2400 twips (120 points) wide unless the section sets columns.
        int right = sectionProperties.Length == 0 ? 8400 : 2000;
        using WordDocument document = LoadReviewMarkupDocument((inTableCell ? "<w:tbl><w:tblPr><w:tblLayout w:type=\"fixed\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"2400\"/></w:tblGrid><w:tr><w:tc>" : string.Empty) + "<w:p><w:pPr>" + paragraphProperties + "</w:pPr><w:r><w:rPr><w:lang w:val=\"" + language +
            "\"/></w:rPr><w:t>" + text + "</w:t></w:r></w:p>" + (inTableCell ? "</w:tc></w:tr></w:tbl><w:p/>" : string.Empty), sectionXml: "<w:pgSz w:w=\"12240\" w:h=\"" + pageHeightTwips +
            "\"/><w:pgMar w:top=\"1440\" w:right=\"" + right + "\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>" + sectionProperties);
        document.Settings.AutoHyphenation = true;
        if (mode is { } value) document.CompatibilitySettings.CompatibilityMode = value;
        configure(document.Settings);
        using PdfDocument export = document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }, out OfficeConversionReport report);
        inspect?.Invoke(report);
        byte[] bytes = export.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        saved?.Invoke(bytes);
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        return pdf.GetPages().SelectMany(page => page.GetWords().GroupBy(word => (Column: word.BoundingBox.Left > 200D && sectionProperties.Length > 0,
                Line: Math.Round(word.Letters[0].StartBaseLine.Y)))
            .OrderBy(line => line.Key.Column).ThenByDescending(line => line.Key.Line)
            .Select(line => string.Join(" ", line.OrderBy(word => word.BoundingBox.Left).Select(word => word.Text)))).ToList();
    }
}

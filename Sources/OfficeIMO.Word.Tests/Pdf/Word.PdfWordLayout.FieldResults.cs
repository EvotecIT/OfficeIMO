using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

/// <summary>What fields of the body show when their stored results are out of date. Every stored result is OLD, and the expected texts are those Word exports.</summary>
public sealed partial class WordPdfWordLayoutTests {
    private const string Bookmarked = "<w:p><w:bookmarkStart w:id=\"1\" w:name=\"plain\"/><w:r><w:t>Plain text</w:t></w:r><w:bookmarkEnd w:id=\"1\"/><w:r><w:t xml:space=\"preserve\"> and </w:t></w:r>" +
        "<w:bookmarkStart w:id=\"2\" w:name=\"tabbed\"/><w:r><w:t>left</w:t><w:tab/><w:t>right</w:t></w:r><w:bookmarkEnd w:id=\"2\"/></w:p>";

    // Braces hold a field. An exclamation mark after the first one locks it, and a bar before the last one leaves out the result.
    private static string FieldLine(string text, string format = "") {
        var xml = new StringBuilder("<w:p>");
        int depth = 0;
        var part = new StringBuilder();
        for (int index = 0; index < text.Length; index++) {
            bool stores = text[index] != '|';
            if (!stores) index++;
            if (text[index] is not ('{' or '}')) {
                part.Append(text[index]);
                continue;
            }
            End();
            if (text[index] == '{') {
                bool locked = text[index + 1] == '!';
                if (locked) index++;
                xml.Append("<w:r><w:fldChar w:fldCharType=\"begin\"" + (locked ? " w:fldLock=\"1\"" : "") + "/></w:r>");
                depth++;
            } else {
                if (stores) xml.Append("<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:rPr>" + format + "</w:rPr><w:t>OLD</w:t></w:r>");
                xml.Append("<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>");
                depth--;
            }
        }
        End();
        return xml.Append("</w:p>").ToString();

        void End() {
            string name = depth > 0 ? "instrText" : "t";
            if (part.Length > 0) xml.Append("<w:r><w:" + name + " xml:space=\"preserve\">" + part.Replace("&", "&amp;").Replace("<", "&lt;") + "</w:" + name + "></w:r>");
            part.Clear();
        }
    }

    private static string ReadFieldLines(string body, WordPdfExportOptions? options = null) {
        using WordDocument document = Load(body);
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(options ?? new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        return string.Join(" ", pdf.GetPages().SelectMany(page => page.GetWords()).Select(word => word.Text));
    }

    [Theory]
    [InlineData("{SEQ A} {SEQ A} {!SEQ A} {SEQ A} {SEQ A \\c} {SEQ A \\r 9} {SEQ A \\* roman} {SEQ A \\# \"000\"} {SEQ A|}", "1 2 OLD 4 4 9 x 011 12")]
    [InlineData("{SEQ A \\q} {SEQ A} {SEQ A \\h} {SEQ A} {SEQ A \\* ALPHABETIC} {SEQ}", "OLD 1 OLD 3 D OLD")]
    [InlineData("{REF plain} {REF plain \\h \\* Upper} {REF plain \\p} {REF later \\p} {REF later}", "Plain text PLAIN TEXT above below Later 1")]
    [InlineData("{REF missing} {REF tabbed} {REF plain \\q} {!REF plain} {QUOTE {REF plain}}", "OLD OLD OLD OLD OLD")]
    [InlineData("{IF 1 = 2 \"yes\" \"no\"} {IF \"abc\" = \"a*\" \"yes\" \"no\"} {IF {REF plain} = \"Plain text\" \"same\" \"other\"} {IF {MERGEFIELD Name} = \"OLD\" \"old\" \"other\"}", "no yes same old")]
    [InlineData("{IF {REF missing} = \"OLD\" \"old\" \"other\"} {IF 1 = 2 \"yes\" \"\"} {IF \"1,000\" = \"1000\" \"yes\" \"no\"} {IF {PAGE} > 1 \"later\" \"first\"}", "OLD OLD OLD OLD")]
    [InlineData("{SEQ A \\r 781 \\* alphabetic} {SEQ A} {SEQ A \\r 28 \\* alphabetic}", "OLD 782 bb")]
    [InlineData("{SEQ A \\r 2147483647} {SEQ A \\* Ordinal} {SEQ A \\r 3}", "2147483647 OLD 3")]
    [InlineData("{REF plain \\p \\* Upper} {REF plain \\p \\* roman} {IF 100000000000000000000000000000 > 90000000000000000000000000000 \"yes\" \"no\"}", "ABOVE OLD OLD")]
    [InlineData("{= 1 + 1} {AUTHOR} {MERGEFIELD Name} {NUMWORDS}", "OLD OLD OLD OLD")]
    public void SaveAsPdf_FieldsShowTheResultsWordCalculates(string fields, string expected) =>
        Assert.Equal("Plain text and left right " + expected + " Later 1", ReadFieldLines(Bookmarked + FieldLine(fields) +
            FieldLine("Later {SEQ B}").Replace("<w:p>", "<w:p><w:bookmarkStart w:id=\"3\" w:name=\"later\"/>").Replace("</w:p>", "<w:bookmarkEnd w:id=\"3\"/></w:p>")));

    // The first section has two pages, and the second one goes on with Roman numbers from five on two more.
    [Fact]
    public void SaveAsPdf_PageFieldsShowTheNumbersWordCalculates() {
        const string page = "<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>NEXT</w:t></w:r></w:p>";
        static string Section(string numbers) => "<w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>" + numbers + "</w:sectPr>";
        string text = ReadFieldLines(Bookmarked + FieldLine("{PAGE} {NUMPAGES} {SECTION} {SECTIONPAGES} {NUMPAGES \\* CardText} {PAGEREF plain \\p} {PAGEREF roman} {PAGEREF roman \\* Arabic} {PAGEREF roman \\p} {!PAGE} {PAGEREF missing}") +
            page + FieldLine("{PAGE \\* Ordinal} {PAGE \\# \"00\"} {PAGE|}") + "<w:p><w:pPr>" + Section("") + "</w:pPr></w:p>" +
            "<w:p><w:bookmarkStart w:id=\"4\" w:name=\"roman\"/><w:r><w:t>ROMAN</w:t></w:r><w:bookmarkEnd w:id=\"4\"/></w:p>" + FieldLine("{PAGE} {PAGE \\* Arabic} {SECTION} {SECTIONPAGES} {PAGEREF plain \\p}") + page + FieldLine("{PAGE}") +
            Section("<w:pgNumType w:fmt=\"lowerRoman\" w:start=\"5\"/>"));
        Assert.Equal("Plain text and left right 1 4 1 2 four above v 5 on page v OLD OLD NEXT 2nd 02 2 ROMAN v 5 2 2 on page 1 NEXT vi", text);
    }

    [Fact]
    public void SaveAsPdf_ANumberFormatInTheHeaderLeavesThePageNumberInTheTextAlone() {
        using WordDocument document = Load(FieldLine("BODY {PAGE}") + "<w:sectPr><w:pgNumType w:fmt=\"lowerRoman\" w:start=\"5\"/></w:sectPr>");
        document.Sections[0].PageSetup.Header.AddParagraph("HEADER ").AddField(WordFieldType.Page, WordFieldFormat.Arabic);
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        Assert.Equal(new[] { "HEADER", "5", "BODY", "v" }, pdf.GetPage(1).GetWords().Select(word => word.Text));
    }

    [Theory]
    [InlineData("{PAGE} {PAGE \\* Arabic} {PAGE \\* ALPHABETIC}", "w:fmt=\"decimalZero\" w:start=\"28\"", "OLD 28 BB")]
    [InlineData("{PAGE \\# \"##\"} {PAGE}", "w:start=\"0\"", "OLD 0")]
    public void SaveAsPdf_PageFieldsFollowTheNumbersOfTheirSection(string fields, string numbers, string expected) =>
        Assert.Equal(expected, ReadFieldLines(FieldLine(fields) + "<w:sectPr><w:pgNumType " + numbers + "/></w:sectPr>"));

    [Fact]
    public void SaveAsPdf_AFieldKeepsALockedFieldInItsResult() =>
        Assert.Equal("Plain text and left right LOCKED", ReadFieldLines(Bookmarked + "<w:p><w:fldSimple w:instr=\"REF plain\"><w:fldSimple w:instr=\"REF plain\" w:fldLock=\"1\">" +
            "<w:r><w:t>LOCKED</w:t></w:r></w:fldSimple></w:fldSimple></w:p>"));

    [Fact]
    public void SaveAsPdf_ABookmarkWithinAPageNumberIsNotCertain() =>
        Assert.Equal("1 OLD", ReadFieldLines(FieldLine("{PAGE}").Replace("<w:r><w:rPr>", "<w:bookmarkStart w:id=\"5\" w:name=\"number\"/><w:r><w:rPr>")
            .Replace("<w:r><w:fldChar w:fldCharType=\"end\"/>", "<w:bookmarkEnd w:id=\"5\"/><w:r><w:fldChar w:fldCharType=\"end\"/>") + FieldLine("{IF {REF number} = \"OLD\" \"yes\" \"no\"}")));

    // Words that Word itself writes are only known in English text.
    [Fact]
    public void SaveAsPdf_FieldsInAnotherLanguageKeepWordsTheyStore() =>
        Assert.Equal("Plain text and left right OLD OLD OLD 1", ReadFieldLines(Bookmarked + FieldLine("{PAGEREF plain \\p} {PAGE \\* CardText} {SEQ A \\* CardText} {PAGE}", "<w:lang w:val=\"de-DE\"/>")));

    [Fact]
    public void SaveAsPdf_KeepCachedFieldResultsShowsWhatTheDocumentStores() =>
        Assert.Equal("Plain text and left right OLD OLD OLD OLD OLD", ReadFieldLines(Bookmarked + FieldLine("{PAGE} {PAGEREF plain} {REF plain} {SEQ A} {IF 1 = 1 \"yes\" \"no\"}"),
            new WordPdfExportOptions { IncludePageNumbers = false, KeepCachedFieldResults = true }));

    // The note about a field that stays is no loss, and the document itself keeps its results.
    [Fact]
    public void SaveAsPdf_ReportsFieldsThatKeepTheirStoredResult() {
        using WordDocument document = Load(Bookmarked + FieldLine("{REF plain} {REF missing} {REF tabbed} {!REF plain}"));
        var result = document.ConvertToPdfWithEvidence(new WordPdfExportOptions { IncludePageNumbers = false });
        OfficeDiagnostic note = Assert.Single(result.Report.Diagnostics, item => item.Code == OfficeDiagnosticCodes.NativeFieldResultUnavailable);
        Assert.Equal(OfficeDiagnosticSeverity.Information, note.Severity);
        Assert.Equal(OfficeConversionLossKind.None, note.LossKind);
        Assert.StartsWith("2 fields, the first of them REF missing,", note.Message);
        Assert.All(document.InspectFields(), field => Assert.Equal("OLD", field.ResultText));
    }
}

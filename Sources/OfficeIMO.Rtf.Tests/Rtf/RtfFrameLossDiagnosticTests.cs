using OfficeIMO.Rtf;
using OfficeIMO.Rtf.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using OfficeIMO.Word.Rtf;
using W = DocumentFormat.OpenXml.Wordprocessing;
using PdfCore = OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public class RtfFrameLossDiagnosticTests {
    [Fact]
    public void WordDocumentDefaultFrameLossIsReportedWithoutChangingSource() {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph("DEFAULTSMARKER");
        WordPartXml.EditStyles(word, stylesXml => {
            W.Styles styles = stylesXml;
            W.DocDefaults defaults = styles.DocDefaults ??= new W.DocDefaults();
            W.ParagraphPropertiesDefault paragraphDefaults = defaults.ParagraphPropertiesDefault ??=
                new W.ParagraphPropertiesDefault();
            W.ParagraphPropertiesBaseStyle properties = paragraphDefaults.ParagraphPropertiesBaseStyle ??=
                new W.ParagraphPropertiesBaseStyle();
            properties.AddChild(new W.FrameProperties { Width = "3600" }, true);
        });
        string documentXml = WordPartXml.Document(word).OuterXml;
        string stylesXml = WordPartXml.Styles(word).OuterXml;

        RtfConversionResult<RtfDocument> result = word.ConvertToRtfWithEvidence();

        RtfConversionDiagnostic warning = Assert.Single(result.Report.NativeDiagnostics, item => item.Code == "WordRtfParagraphFramesFlattened");
        Assert.Equal(RtfConversionAction.Flattened, warning.Action);
        Assert.Equal(1, warning.Count);
        Assert.True(result.HasLoss);
        Assert.Throws<RtfConversionLossException>(() => result.ThrowIfLoss());
        RtfParagraph converted = Assert.Single(result.Value.Paragraphs);
        Assert.Equal("DEFAULTSMARKER", converted.ToPlainText());
        Assert.False(converted.Frame.HasAnyValue);
        Assert.Empty(converted.TabStops);
        Assert.Equal(documentXml, WordPartXml.Document(word).OuterXml);
        Assert.Equal(stylesXml, WordPartXml.Styles(word).OuterXml);
    }

    [Theory]
    [InlineData("body", false)]
    [InlineData("header", false)]
    [InlineData("footer", false)]
    [InlineData("table", true)]
    [InlineData("footnote", true)]
    [InlineData("endnote", true)]
    public void PdfPlacesFramesAndReportsThoseItCannotPosition(string story, bool flattened) {
        RtfDocument source = RtfDocument.Create();
        source.AddStyle(7, "Positioned").Frame.Size(OfficeLength.Points(180)).Position(horizontalOffset: OfficeLength.Points(216), verticalOffset: OfficeLength.Points(36));
        source.AddParagraph("BODY");
        AddParagraph(source, story).Style(7).AddText("FRAMEDMARKER");
        string original = source.ToRtf();

        PdfCore.PdfDocumentConversionResult result = source.ConvertToPdfWithEvidence();

        Assert.Equal(flattened ? 1 : 0, result.Warnings.Count(warning => warning.Code == "ParagraphFrameFlattened"));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(result.ToBytes());
        var word = Assert.Single(pdf.GetPages().SelectMany(page => page.GetWords()), item => item.Text == "FRAMEDMARKER");
        // The offset counts from the column, which starts at the one-inch margin.
        if (!flattened) Assert.Equal(288D, word.BoundingBox.Left, 0);
        Assert.Equal(original, source.ToRtf());
    }

    [Theory]
    [InlineData("", 150)]
    [InlineData(@"\pvpg\posy3000\phpg\posx3000", 150)]
    [InlineData(@"\sl10000\slmult0", 3)]
    [InlineData(@"\nowrap\absh30000\phpg\posx30000", 1)]
    [InlineData(@"\absh30000\posx2147483647\posy2147483647", 1)]
    public void FramesLargerThanThePageStillExportAndKeepTheirText(string frame, int lines) {
        string text = string.Join(@"\par ", Enumerable.Range(1, lines).Select(line => "LINE" + line));
        RtfDocument source = RtfDocument.Parse(@"{\rtf1\ansi\pard\absw4000" + frame + " " + text + @"\par\pard BODY\par}");

        PdfCore.PdfDocumentConversionResult result = source.ConvertToPdfWithEvidence();

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(result.ToBytes());
        string[] words = pdf.GetPages().SelectMany(page => page.GetWords()).Select(word => word.Text).ToArray();
        Assert.Contains("BODY", words);
        Assert.Equal(lines, words.Count(word => word.StartsWith("LINE", StringComparison.Ordinal)));
        Assert.Equal(lines > 1, result.Warnings.Any(warning => warning.Code == "ParagraphFrameFlattened"));
    }

    [Fact]
    public void FramedHeaderTextReportsWhatItLeavesOut() {
        RtfDocument source = RtfDocument.Parse(@"{\rtf1\ansi{\header\pard\absw4000 {\field{\*\fldinst PAGE}{\fldrslt 7}}\par}\pard BODY\par}");

        Assert.Contains(source.ConvertToPdfWithEvidence().Warnings, warning => warning.Code == "HeaderFooterFieldResultUsed");
    }

    [Fact]
    public void AFrameOfWideWordsLongerThanItsPageContinuesOnTheNext() {
        RtfDocument source = RtfDocument.Parse(@"{\rtf1\ansi\paperw12240\paperh15840\margl1440\margr1440\margt1440\margb1440\pard\absw3600\posx1000 " +
            string.Concat(Enumerable.Repeat("WWW ", 300)) + @"\par\pard BODY\par}");

        var result = source.ConvertToPdfWithEvidence();

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(result.ToBytes());
        Assert.Equal(300, pdf.GetPages().Sum(page => page.GetWords().Count(word => word.Text == "WWW" && word.BoundingBox.Bottom > 0D)));
        Assert.Contains(result.Warnings, warning => warning.Code == "ParagraphFrameFlattened");
    }

    [Fact]
    public void AFrameOfPicturesLongerThanItsPageContinuesOnTheNext() {
        RtfDocument source = RtfDocument.Create();
        RtfParagraph framed = source.AddParagraph();
        framed.Frame.Size(OfficeLength.Points(180)).Position(verticalOffset: OfficeLength.Points(36));
        for (int index = 0; index < 3; index++) {
            RtfImage picture = framed.AddImage(Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="), options: new RtfImageOptions { Format = OfficeImageFormat.Png });
            picture.DesiredWidthTwips = 3600;
            picture.DesiredHeightTwips = 6000;
        }
        source.AddParagraph("BODY");

        PdfCore.PdfDocumentConversionResult result = source.ConvertToPdfWithEvidence();

        Assert.Contains(result.Warnings, warning => warning.Code == "ParagraphFrameFlattened");
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(result.ToBytes());
        double[] bottoms = pdf.GetPages().SelectMany(page => page.GetImages()).Select(image => image.BoundingBox.Bottom).ToArray();
        Assert.Equal(3, bottoms.Length);
        Assert.All(bottoms, bottom => Assert.True(bottom >= 0D));
    }

    [Theory]
    [InlineData(@"\pvpg", false)]
    [InlineData(@"\pvpg\posy0", false)]
    [InlineData(@"\pvpg\posy1000", true)]
    public void AFrameWithoutAVerticalPositionStaysAtItsParagraph(string position, bool above) {
        RtfDocument source = RtfDocument.Parse(@"{\rtf1\ansi\pard FIRST\par\pard\absw2000" + position + @"\posx6000 FRAMED\par\pard AFTER\par}");

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(source.ConvertToPdfWithEvidence().ToBytes());
        Dictionary<string, double> tops = pdf.GetPage(1).GetWords().ToDictionary(word => word.Text, word => word.BoundingBox.Top);

        Assert.Equal(above, tops["FRAMED"] > tops["FIRST"]);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AFrameReplacesThatOfItsStyleInWord(bool derivedStyle) {
        RtfDocument source = RtfDocument.Create();
        RtfParagraphFrame styled = source.AddStyle(7, "Positioned").Frame;
        styled.Size(OfficeLength.Points(180), OfficeLength.Points(90)).Position(RtfFrameHorizontalPosition.Center, verticalOffset: OfficeLength.Points(36));
        styled.TextWrapDistanceHorizontal = OfficeLength.Points(12);
        styled.AnchorLocked = true;
        styled.NoOverlap = true;
        RtfParagraph paragraph = source.AddParagraph("FRAMED").Style(7);
        RtfParagraph released = source.AddParagraph("RELEASED").Style(7);
        released.Frame.NoWrap = true;
        RtfParagraphFrame own = paragraph.Frame;
        if (derivedStyle) {
            RtfStyle derived = source.AddStyle(8, "Derived");
            derived.BasedOnStyleId = 7;
            own = derived.Frame;
            paragraph.Style(8);
        }
        own.Size(OfficeLength.Points(100));

        using WordDocument word = source.ToWord();
        RtfDocument back = word.ToRtf();

        RtfParagraphFrame actual = back.GetParagraphFormatting(Assert.Single(back.Paragraphs, item => item.ToPlainText() == "FRAMED")).Frame;
        Assert.Equal((2000, 0D, 0D), (actual.WidthTwips, actual.HorizontalDistancePoints, actual.VerticalDistancePoints));
        Assert.Null(actual.HeightTwips);
        Assert.Null(actual.TextWrapDistanceHorizontalTwips);
        Assert.False(actual.AnchorLocked);
        Assert.NotEqual(true, actual.NoOverlap);
        Assert.False(back.GetParagraphFormatting(Assert.Single(back.Paragraphs, item => item.ToPlainText() == "RELEASED")).Frame.IsPlaced);
    }

    [Fact]
    public void AFramePositionAtTheIntegerLimitStillConverts() {
        using WordDocument word = WordDocument.Create();
        word.AddParagraph("FRAMEDMARKER").Edit(xml => (xml.ParagraphProperties ??= new W.ParagraphProperties()).AddChild(new W.FrameProperties { Width = "2000", X = "-2147483648", Y = "-2147483648" }, true));

        RtfParagraphFrame frame = Assert.Single(word.ToRtf().Paragraphs, item => item.ToPlainText() == "FRAMEDMARKER").Frame;

        Assert.Equal((RtfFrameHorizontalPosition.NegativeAbsolute, RtfFrameVerticalPosition.NegativeAbsolute), (frame.HorizontalPosition, frame.VerticalPosition));
    }

    [Fact]
    public void AnOverlapSettingOfItsOwnKeepsTheFrameOfTheWordStyle() {
        RtfDocument source = RtfDocument.Create();
        RtfParagraphFrame frame = source.AddStyle(7, "Positioned").Frame;
        frame.Size(OfficeLength.Points(180)).Position(horizontalOffset: OfficeLength.Points(72), verticalOffset: OfficeLength.Points(36));
        frame.NoOverlap = true;
        source.AddParagraph("FRAMEDMARKER").Style(7);
        using WordDocument word = source.ToWord();
        word.Paragraphs.Single(paragraph => paragraph.Text == "FRAMEDMARKER").Edit(xml => xml.ParagraphProperties!.AddChild(new W.SuppressOverlap { Val = false }, true));

        RtfDocument back = RtfDocument.Parse(word.ToRtf().ToRtf());

        RtfParagraphFrame actual = Assert.Single(back.Paragraphs, item => item.ToPlainText() == "FRAMEDMARKER").Frame;
        Assert.Equal((3600, false), (actual.WidthTwips, actual.NoOverlap));
        Assert.True(Assert.Single(back.Styles, item => item.Name == "Positioned").Frame.NoOverlap);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void FramesSurviveTheWayThroughWord(bool inStyle) {
        RtfDocument source = RtfDocument.Create();
        RtfParagraph paragraph = source.AddParagraph("FRAMEDMARKER");
        RtfParagraphFrame frame = paragraph.Frame;
        if (inStyle) {
            frame = source.AddStyle(7, "Positioned").Frame;
            paragraph.Style(7);
        }
        frame.Size(OfficeLength.Points(180)).Position(horizontalOffset: OfficeLength.Points(72), verticalOffset: OfficeLength.Points(36));

        RtfConversionResult<WordDocument> converted = source.ConvertToWordWithEvidence();
        converted.ThrowIfLoss();
        using WordDocument word = converted.Value;
        RtfConversionResult<RtfDocument> back = word.ConvertToRtfWithEvidence();

        Assert.DoesNotContain(back.Report.NativeDiagnostics, item => item.Code == "WordRtfParagraphFramesFlattened");
        RtfDocument parsed = RtfDocument.Parse(back.Value.ToRtf());
        RtfParagraph result = Assert.Single(parsed.Paragraphs, item => item.ToPlainText() == "FRAMEDMARKER");
        RtfParagraphFrame actual = result.Frame.HasAnyValue ? result.Frame : Assert.Single(parsed.Styles, item => item.Name == "Positioned").Frame;
        Assert.Equal((3600, 1440, 720), (actual.WidthTwips, actual.HorizontalPositionTwips, actual.VerticalPositionTwips));
    }

    [Fact]
    public void WordTabStopsLeftOfTheMarginAreReportedAndOmitted() {
        using WordDocument word = WordDocument.Create();
        WordParagraph paragraph = word.AddParagraph("TABS");
        paragraph.Edit(xml => (xml.ParagraphProperties ??= new W.ParagraphProperties()).AddChild(new W.Tabs(
            new W.TabStop { Val = W.TabStopValues.Left, Position = -720 }, new W.TabStop { Val = W.TabStopValues.Left, Position = 1440 }), true));

        RtfConversionResult<RtfDocument> result = word.ConvertToRtfWithEvidence();

        RtfConversionDiagnostic warning = Assert.Single(result.Report.NativeDiagnostics, diagnostic => diagnostic.Code == "WordRtfNegativeTabsOmitted");
        Assert.Equal(RtfConversionAction.Omitted, warning.Action);
        Assert.Equal(1440, Assert.Single(Assert.Single(result.Value.Paragraphs).TabStops).PositionTwips);
    }

    private static RtfParagraph AddParagraph(RtfDocument document, string story) {
        switch (story) {
            case "body": return document.AddParagraph();
            case "table": return document.AddTable(1, 1).Rows[0].Cells[0].AddParagraph();
            case "header": return document.AddHeader().AddParagraph();
            case "footer": return document.AddFooter().AddParagraph();
            default:
                RtfNote note = document.AddNote(story == "endnote" ? RtfNoteKind.Endnote : RtfNoteKind.Footnote);
                document.AddParagraph().AddNoteReference(note);
                return note.AddParagraph();
        }
    }

    [Theory]
    [InlineData(@"{\rtf1\deftab-7 Text}")]
    [InlineData(@"{\rtf1\paperw-5\margl-100 Text}")]
    public void RtfSettingsWordCannotStoreAreReportedAsOmitted(string source) {
        RtfConversionResult<WordDocument> result = RtfDocument.Parse(source).ConvertToWordWithEvidence();
        using WordDocument word = result.Value;
        Assert.Contains(result.Report.NativeDiagnostics, item => item.Code == "RtfWordSettingsOutOfRangeOmitted" && item.Action == RtfConversionAction.Omitted);
    }
}

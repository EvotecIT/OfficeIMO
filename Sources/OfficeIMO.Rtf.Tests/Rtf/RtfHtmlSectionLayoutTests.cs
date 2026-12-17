using OfficeIMO.Rtf;
using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public class RtfHtmlSectionLayoutTests {
    [Fact]
    public void RtfDocument_ToHtml_RoundTrips_Document_Page_Setup_And_Note_Settings() {
        RtfDocument document = RtfDocument.Create();
        int red = document.AddColor(255, 0, 0);
        int blue = document.AddColor(0, 0, 255);
        document.PageSetup.PaperSize(OfficeLength.Points(841.9), OfficeLength.Points(595.3))
            .PrinterPaper(paperSize: 9, firstPageSource: 7, otherPagesSource: 8)
            .Margins(left: OfficeLength.Points(72), right: OfficeLength.Points(36), top: OfficeLength.Points(54), bottom: OfficeLength.Points(54))
            .Gutter(OfficeLength.Points(9), rtlGutter: true)
            .HeaderFooterDistance(headerDistance: OfficeLength.Points(18), footerDistance: OfficeLength.Points(27))
            .PageNumbering(start: 5, restart: true, format: RtfPageNumberFormat.LowerRoman, positionX: OfficeLength.Points(36), positionY: OfficeLength.Points(45))
            .Landscape()
            .DifferentFirstPageHeaderFooter();
        document.PageSetup.PageBorders.IncludeHeader = true;
        document.PageSetup.PageBorders.IncludeFooter = true;
        document.PageSetup.PageBorders.SnapToPageBorder = true;
        document.PageSetup.PageBorders.DisplayOptions(RtfPageBorderScope.AllExceptFirstPageInSection, displayBehindText: false, RtfPageBorderOffset.PageEdge);
        document.PageSetup.PageBorders.Top.Style(RtfPageBorderStyle.Single).Width(OfficeLength.Points(0.6)).Space(OfficeLength.Points(24)).Color(document.ResolveColor(red));
        document.PageSetup.PageBorders.Bottom.Style(RtfPageBorderStyle.Double).Width(OfficeLength.Points(0.9)).Space(OfficeLength.Points(30)).Color(document.ResolveColor(blue));
        document.NoteSettings
            .FootnoteNumbering(start: 5, restart: RtfNoteNumberRestart.EachSection, format: RtfNoteNumberFormat.LowerRoman)
            .FootnotePlacement(RtfFootnotePlacement.BeneathText)
            .EndnoteNumbering(start: 7, restart: RtfNoteNumberRestart.Continuous, format: RtfNoteNumberFormat.Arabic)
            .EndnotePlacement(RtfEndnotePlacement.DocumentEnd);
        document.AddParagraph("Landscape body");

        string html = document.ToHtml(new RtfHtmlExportOptions {
            IncludeRoundTripMetadata = true,
            ImageExportMode = OfficeImageExportMode.Embedded, DocumentOutput = { Shell = OfficeHtmlShell.Document, NewLine = "\n" } });

        Assert.Contains("<meta name=\"officeimo-rtf-colors\" content=\"", html, StringComparison.Ordinal);
        Assert.Contains("<meta name=\"officeimo-rtf-document-layout\" content=\"", html, StringComparison.Ordinal);

        RtfDocument roundTrip = HtmlConversionDocument.Parse(html).ToRtf();
        Assert.Equal(2, roundTrip.Colors.Count);
        Assert.Equal(16838, roundTrip.PageSetup.PaperWidthTwips);
        Assert.Equal(11906, roundTrip.PageSetup.PaperHeightTwips);
        Assert.Equal(9, roundTrip.PageSetup.PrinterPaperSize);
        Assert.Equal(7, roundTrip.PageSetup.FirstPagePaperSource);
        Assert.Equal(8, roundTrip.PageSetup.OtherPagesPaperSource);
        Assert.Equal(1440, roundTrip.PageSetup.MarginLeftTwips);
        Assert.Equal(720, roundTrip.PageSetup.MarginRightTwips);
        Assert.Equal(360, roundTrip.PageSetup.HeaderDistanceTwips);
        Assert.Equal(540, roundTrip.PageSetup.FooterDistanceTwips);
        Assert.True(roundTrip.PageSetup.RtlGutter);
        Assert.Equal(5, roundTrip.PageSetup.PageNumberStart);
        Assert.True(roundTrip.PageSetup.PageNumberRestart);
        Assert.Equal(720, roundTrip.PageSetup.PageNumberPositionXTwips);
        Assert.Equal(900, roundTrip.PageSetup.PageNumberPositionYTwips);
        Assert.Equal(RtfPageNumberFormat.LowerRoman, roundTrip.PageSetup.PageNumberFormat);
        Assert.True(roundTrip.PageSetup.PageBorders.IncludeHeader);
        Assert.True(roundTrip.PageSetup.PageBorders.IncludeFooter);
        Assert.True(roundTrip.PageSetup.PageBorders.SnapToPageBorder);
        Assert.Equal(RtfPageBorderScope.AllExceptFirstPageInSection, roundTrip.PageSetup.PageBorders.Scope);
        Assert.False(roundTrip.PageSetup.PageBorders.DisplayBehindText);
        Assert.Equal(RtfPageBorderOffset.PageEdge, roundTrip.PageSetup.PageBorders.OffsetFrom);
        Assert.Equal(RtfPageBorderStyle.Single, roundTrip.PageSetup.PageBorders.Top.Style);
        Assert.Equal(1, roundTrip.PageSetup.PageBorders.Top.ColorIndex);
        Assert.Equal(RtfPageBorderStyle.Double, roundTrip.PageSetup.PageBorders.Bottom.Style);
        Assert.Equal(2, roundTrip.PageSetup.PageBorders.Bottom.ColorIndex);
        Assert.True(roundTrip.PageSetup.Landscape);
        Assert.True(roundTrip.PageSetup.DifferentFirstPageHeaderFooter);
        Assert.Equal(5, roundTrip.NoteSettings.FootnoteStartNumber);
        Assert.Equal(RtfNoteNumberRestart.EachSection, roundTrip.NoteSettings.FootnoteRestart);
        Assert.Equal(RtfNoteNumberFormat.LowerRoman, roundTrip.NoteSettings.FootnoteNumberFormat);
        Assert.Equal(RtfFootnotePlacement.BeneathText, roundTrip.NoteSettings.FootnotePlacement);
        Assert.Equal(7, roundTrip.NoteSettings.EndnoteStartNumber);
        Assert.Equal(RtfNoteNumberRestart.Continuous, roundTrip.NoteSettings.EndnoteRestart);
        Assert.Equal(RtfNoteNumberFormat.Arabic, roundTrip.NoteSettings.EndnoteNumberFormat);
        Assert.Equal(RtfEndnotePlacement.DocumentEnd, roundTrip.NoteSettings.EndnotePlacement);
        Assert.Equal("Landscape body", Assert.Single(roundTrip.Paragraphs).ToPlainText());

        string rtf = roundTrip.ToRtf(new RtfSaveOptions { IncludeGenerator = false });
        Assert.Contains(@"\paperw16838\paperh11906", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\pgbrdrt\brdrs\brdrw12\brsp24\brdrcf1", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\ftnstart5\ftnrestart\ftnnrlc\ftntj", rtf, StringComparison.Ordinal);
    }

    [Fact]
    public void RtfDocument_ToHtml_RoundTrips_Sections_Layout_And_Block_Ownership() {
        RtfDocument document = RtfDocument.Create();
        int green = document.AddColor(0, 128, 0);
        RtfSection first = document.AddSection(RtfSectionBreakKind.OddPage);
        first.PageSetup.PaperSize(OfficeLength.Points(500), OfficeLength.Points(600))
            .Margins(left: OfficeLength.Points(36))
            .Gutter(OfficeLength.Points(12), rtlGutter: true)
            .HeaderFooterDistance(headerDistance: OfficeLength.Points(15), footerDistance: OfficeLength.Points(21))
            .PageNumbering(start: 3, restart: true, format: RtfPageNumberFormat.UpperRoman)
            .Landscape()
            .DifferentFirstPageHeaderFooter();
        first.PageSetup.PageBorders.Left.Style(RtfPageBorderStyle.Dotted).Width(OfficeLength.Points(0.4)).Space(OfficeLength.Points(12)).Color(document.ResolveColor(green));
        first.ColumnCount = 2;
        first.ColumnSpaceTwips = 720;
        first.ColumnSeparator = true;
        first.Direction = RtfTextDirection.RightToLeft;
        first.AddColumn(width: OfficeLength.Points(150), spaceAfter: OfficeLength.Points(18));
        first.AddColumn(width: OfficeLength.Points(200), spaceAfter: OfficeLength.Points(0));
        first.VerticalAlignment(OfficeSectionVerticalAlignment.Center);
        first.LineNumbering.CountBy(2).DistanceFromText(OfficeLength.Points(18)).StartNumber(10).Restart(RtfLineNumberRestart.EachPage);
        first.NoteSettings.FootnoteNumbering(start: 3, restart: RtfNoteNumberRestart.EachPage, format: RtfNoteNumberFormat.UpperLetter);
        first.AddParagraph("First");
        RtfTable table = first.AddTable(1, 1);
        table.Rows[0].Cells[0].AddParagraph("Section table");

        RtfSection second = document.AddSection(RtfSectionBreakKind.Continuous);
        second.ColumnCount = 1;
        second.VerticalAlignment = OfficeSectionVerticalAlignment.Bottom;
        second.LineNumbering.CountBy(0).Restart(RtfLineNumberRestart.Continuous);
        second.AddParagraph("Second");

        string html = document.ToHtml(new RtfHtmlExportOptions {
            IncludeRoundTripMetadata = true,
            ImageExportMode = OfficeImageExportMode.Embedded, DocumentOutput = { Shell = OfficeHtmlShell.Fragment, NewLine = "\n" } });

        Assert.Contains("data-officeimo-rtf-section=\"true\"", html, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-rtf-section-layout=\"", html, StringComparison.Ordinal);
        Assert.Contains("<table>", html, StringComparison.Ordinal);

        RtfDocument roundTrip = HtmlConversionDocument.Parse(html).ToRtf();
        Assert.Equal(2, roundTrip.Sections.Count);
        Assert.Equal(2, roundTrip.Paragraphs.Count);
        RtfSection roundTripFirst = roundTrip.Sections[0];
        Assert.Equal(RtfSectionBreakKind.OddPage, roundTripFirst.BreakKind);
        Assert.Equal(2, roundTripFirst.Blocks.Count);
        Assert.Equal("First", Assert.IsType<RtfParagraph>(roundTripFirst.Blocks[0]).ToPlainText());
        Assert.IsType<RtfTable>(roundTripFirst.Blocks[1]);
        Assert.Equal(2, roundTripFirst.ColumnCount);
        Assert.Equal(720, roundTripFirst.ColumnSpaceTwips);
        Assert.True(roundTripFirst.ColumnSeparator);
        Assert.Equal(2, roundTripFirst.Columns.Count);
        Assert.Equal(3000, roundTripFirst.Columns[0].WidthTwips);
        Assert.Equal(360, roundTripFirst.Columns[0].SpaceAfterTwips);
        Assert.Equal(4000, roundTripFirst.Columns[1].WidthTwips);
        Assert.Equal(0, roundTripFirst.Columns[1].SpaceAfterTwips);
        Assert.Equal(RtfTextDirection.RightToLeft, roundTripFirst.Direction);
        Assert.Equal(OfficeSectionVerticalAlignment.Center, roundTripFirst.VerticalAlignment);
        Assert.Equal(10000, roundTripFirst.PageSetup.PaperWidthTwips);
        Assert.Equal(12000, roundTripFirst.PageSetup.PaperHeightTwips);
        Assert.Equal(240, roundTripFirst.PageSetup.GutterWidthTwips);
        Assert.True(roundTripFirst.PageSetup.RtlGutter);
        Assert.Equal(RtfPageNumberFormat.UpperRoman, roundTripFirst.PageSetup.PageNumberFormat);
        Assert.Equal(RtfPageBorderStyle.Dotted, roundTripFirst.PageSetup.PageBorders.Left.Style);
        Assert.Equal(1, roundTripFirst.PageSetup.PageBorders.Left.ColorIndex);
        Assert.Equal(2, roundTripFirst.LineNumbering.CountBy);
        Assert.Equal(360, roundTripFirst.LineNumbering.DistanceFromTextTwips);
        Assert.Equal(10, roundTripFirst.LineNumbering.StartNumber);
        Assert.Equal(RtfLineNumberRestart.EachPage, roundTripFirst.LineNumbering.Restart);
        Assert.Equal(3, roundTripFirst.NoteSettings.FootnoteStartNumber);
        Assert.Equal(RtfNoteNumberFormat.UpperLetter, roundTripFirst.NoteSettings.FootnoteNumberFormat);

        RtfSection roundTripSecond = roundTrip.Sections[1];
        Assert.Equal(RtfSectionBreakKind.Continuous, roundTripSecond.BreakKind);
        Assert.Equal("Second", Assert.IsType<RtfParagraph>(Assert.Single(roundTripSecond.Blocks)).ToPlainText());
        Assert.Equal(OfficeSectionVerticalAlignment.Bottom, roundTripSecond.VerticalAlignment);
        Assert.Equal(0, roundTripSecond.LineNumbering.CountBy);
        Assert.Equal(RtfLineNumberRestart.Continuous, roundTripSecond.LineNumbering.Restart);

        string rtf = roundTrip.ToRtf(new RtfSaveOptions { IncludeGenerator = false });
        Assert.Contains(@"\sectd\sbkodd", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\cols2\colsx720", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\colno1\colw3000\colsr360", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\sectd\sbknone", rtf, StringComparison.Ordinal);
    }
}

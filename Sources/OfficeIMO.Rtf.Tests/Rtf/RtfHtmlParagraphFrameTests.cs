using OfficeIMO.Rtf;
using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public class RtfHtmlParagraphFrameTests {
    [Fact]
    public void RtfDocument_ToHtml_RoundTrips_Paragraph_Frame_Metadata() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph("Framed").Frame(frame => {
            frame.Size(width: OfficeLength.Points(180), height: OfficeLength.Points(0))
                .Anchors(RtfParagraphFrameHorizontalAnchor.Margin, RtfParagraphFrameVerticalAnchor.Paragraph)
                .Position(RtfParagraphFrameHorizontalPosition.NegativeAbsolute, horizontalOffset: OfficeLength.Points(-9), RtfParagraphFrameVerticalPosition.Absolute, verticalOffset: OfficeLength.Points(36))
                .Wrapping(noWrap: true, allDirections: OfficeLength.Points(6), horizontal: OfficeLength.Points(12), vertical: OfficeLength.Points(18), overlayText: true, noOverlap: true)
                .DropCap(2, RtfDropCapKind.InText);
            frame.AnchorLocked = true;
        });
        document.AddParagraph("Plain");

        string html = document.ToHtml(new RtfHtmlExportOptions {
            IncludeRoundTripMetadata = true,
            ImageExportMode = OfficeImageExportMode.Embedded, DocumentOutput = { NewLine = "\n" } });

        Assert.Contains("data-officeimo-rtf-paragraph-frame=\"", html, StringComparison.Ordinal);

        RtfDocument roundTrip = HtmlConversionDocument.Parse(html).ToRtf();
        Assert.Equal(2, roundTrip.Paragraphs.Count);
        RtfParagraph framed = roundTrip.Paragraphs[0];
        AssertFrame(
            framed.Frame,
            width: OfficeLength.Points(180),
            height: OfficeLength.Points(0),
            horizontalAnchor: RtfParagraphFrameHorizontalAnchor.Margin,
            verticalAnchor: RtfParagraphFrameVerticalAnchor.Paragraph,
            horizontalPosition: RtfParagraphFrameHorizontalPosition.NegativeAbsolute,
            horizontal: OfficeLength.Points(-9),
            verticalPosition: RtfParagraphFrameVerticalPosition.Absolute,
            vertical: OfficeLength.Points(36),
            anchorLocked: true,
            noOverlap: true,
            noWrap: true,
            wrapDistance: 120,
            wrapDistanceHorizontal: 240,
            wrapDistanceVertical: 360,
            overlayText: true,
            dropCapLines: 2,
            dropCapKind: RtfDropCapKind.InText);
        Assert.False(roundTrip.Paragraphs[1].Frame.HasAnyValue);

        string rtf = roundTrip.ToRtf(new RtfSaveOptions { IncludeGenerator = false }).Value;
        Assert.Contains(@"\absw3600\absh0\phmrg\posnegx-180\pvpara\posy720\abslock\absnoovrlp1\nowrap\dxfrtext120\dfrmtxtx240\dfrmtxty360\overlay\dropcapli2\dropcapt1", rtf, StringComparison.Ordinal);
    }

    [Fact]
    public void RtfDocument_ToHtml_RoundTrips_Stylesheet_Frame_Metadata() {
        RtfDocument document = RtfDocument.Create();
        RtfStyle style = document.AddStyle(12, "Framed Block");
        style.Frame(frame => {
            frame.Size(width: OfficeLength.Points(252), height: OfficeLength.Points(-36))
                .Anchors(RtfParagraphFrameHorizontalAnchor.Page, RtfParagraphFrameVerticalAnchor.Page)
                .Position(RtfParagraphFrameHorizontalPosition.Center, null, RtfParagraphFrameVerticalPosition.Top, null)
                .Wrapping(noWrap: true, allDirections: OfficeLength.Points(8.65), horizontal: OfficeLength.Points(12), vertical: OfficeLength.Points(18), overlayText: true, noOverlap: false)
                .DropCap(3, RtfDropCapKind.Margin);
            frame.AnchorLocked = true;
        });
        document.AddParagraph("Styled").Style(style.Id);

        string html = document.ToHtml(new RtfHtmlExportOptions {
            IncludeRoundTripMetadata = true,
            ImageExportMode = OfficeImageExportMode.Embedded, DocumentOutput = { Shell = OfficeHtmlShell.Document, NewLine = "\n" } });

        Assert.Contains("<meta name=\"officeimo-rtf-styles\" content=\"", html, StringComparison.Ordinal);

        RtfDocument roundTrip = HtmlConversionDocument.Parse(html).ToRtf();
        RtfStyle roundTripStyle = Assert.Single(roundTrip.Styles);
        Assert.Equal(style.Id, roundTripStyle.Id);
        AssertFrame(
            roundTripStyle.Frame,
            width: OfficeLength.Points(252),
            height: OfficeLength.Points(-36),
            horizontalAnchor: RtfParagraphFrameHorizontalAnchor.Page,
            verticalAnchor: RtfParagraphFrameVerticalAnchor.Page,
            horizontalPosition: RtfParagraphFrameHorizontalPosition.Center,
            horizontal: null,
            verticalPosition: RtfParagraphFrameVerticalPosition.Top,
            vertical: null,
            anchorLocked: true,
            noOverlap: false,
            noWrap: true,
            wrapDistance: 173,
            wrapDistanceHorizontal: 240,
            wrapDistanceVertical: 360,
            overlayText: true,
            dropCapLines: 3,
            dropCapKind: RtfDropCapKind.Margin);

        string rtf = roundTrip.ToRtf(new RtfSaveOptions { IncludeGenerator = false }).Value;
        Assert.Contains(@"\absw5040\absh-720\phpg\posxc\pvpg\posyt\abslock\absnoovrlp0\nowrap\dxfrtext173\dfrmtxtx240\dfrmtxty360\overlay\dropcapli3\dropcapt2", rtf, StringComparison.Ordinal);
    }

    private static void AssertFrame(
        RtfParagraphFrame frame,
        OfficeLength width,
        OfficeLength height,
        RtfParagraphFrameHorizontalAnchor horizontalAnchor,
        RtfParagraphFrameVerticalAnchor verticalAnchor,
        RtfParagraphFrameHorizontalPosition horizontalPosition,
        OfficeLength? horizontal,
        RtfParagraphFrameVerticalPosition verticalPosition,
        OfficeLength? vertical,
        bool anchorLocked,
        bool? noOverlap,
        bool noWrap,
        int wrapDistance,
        int wrapDistanceHorizontal,
        int wrapDistanceVertical,
        bool overlayText,
        int dropCapLines,
        RtfDropCapKind dropCapKind) {
        Assert.True(frame.HasAnyValue);
        Assert.Equal(width, frame.Width);
        Assert.Equal(height, frame.Height);
        Assert.Equal(horizontalAnchor, frame.HorizontalAnchor);
        Assert.Equal(verticalAnchor, frame.VerticalAnchor);
        Assert.Equal(horizontalPosition, frame.HorizontalPosition);
        Assert.Equal(horizontal, frame.HorizontalOffset);
        Assert.Equal(verticalPosition, frame.VerticalPosition);
        Assert.Equal(vertical, frame.VerticalOffset);
        Assert.Equal(anchorLocked, frame.AnchorLocked);
        Assert.Equal(noOverlap, frame.NoOverlap);
        Assert.Equal(noWrap, frame.NoWrap);
        Assert.Equal(wrapDistance, frame.TextWrapDistanceTwips);
        Assert.Equal(wrapDistanceHorizontal, frame.TextWrapDistanceHorizontalTwips);
        Assert.Equal(wrapDistanceVertical, frame.TextWrapDistanceVerticalTwips);
        Assert.Equal(overlayText, frame.OverlayText);
        Assert.Equal(dropCapLines, frame.DropCapLines);
        Assert.Equal(dropCapKind, frame.DropCapKind);
    }
}

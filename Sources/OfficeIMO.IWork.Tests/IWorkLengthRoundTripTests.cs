using OfficeIMO.IWork;

namespace OfficeIMO.IWork.Tests;

public sealed class IWorkLengthRoundTripTests {
    [Fact]
    public void PagesLengthsRoundTripThroughTheNativeFloatPoints() {
        var document = IWorkPagesDocument.Create(new IWorkPagesCreateOptions { Width = OfficeLength.Inches(8.27), Height = OfficeLength.Inches(11.69), LeftMargin = OfficeLength.Centimeters(2), RightMargin = OfficeLength.Centimeters(2), TopMargin = OfficeLength.Inches(1), BottomMargin = OfficeLength.Inches(1) });
        document.AddParagraph("Spaced\tvalue", new IWorkPagesParagraphLayout(1, OfficeLength.Points(6), OfficeLength.Points(9),
            new[] { IWorkTabStop.Create(OfficeLength.Inches(2), OfficeTabAlignment.Decimal) }), fontSize: OfficeLength.Points(13.5));

        var projection = IWorkDocument.Load(new MemoryStream(document.ToBytes())).ReadPages();

        IWorkPageLayout layout = projection.PageLayout!;
        Assert.Equal(AsStored(OfficeLength.Inches(8.27)), layout.Width);
        Assert.Equal(AsStored(OfficeLength.Inches(11.69)), layout.Height);
        Assert.Equal(AsStored(OfficeLength.Centimeters(2)), layout.LeftMargin);
        Assert.Equal(OfficeLength.Inches(1), layout.TopMargin);
        IWorkParagraphStyle style = projection.Body.Paragraphs[0].Style;
        Assert.Equal(OfficeLength.Points(6), style.SpacingBefore);
        Assert.Equal(OfficeLength.Points(9), style.SpacingAfter);
        Assert.Equal(OfficeLength.Inches(2), Assert.Single(style.TabStops!).Position);
        Assert.Equal(OfficeLength.Points(13.5), style.TextStyle.FontSize);
    }

    [Fact]
    public void KeynoteFramesRoundTripThroughTheNativeFloatPoints() {
        var deck = IWorkKeynoteDocument.Create(new IWorkKeynoteCreateOptions { Width = OfficeLength.Points(1024), Height = OfficeLength.Points(768) });
        deck.AddSlide().AddText("Framed", OfficeLength.Points(60.25), OfficeLength.Inches(1), OfficeLength.Points(840), OfficeLength.Points(120),
            fontSize: OfficeLength.Points(40));

        var projection = IWorkDocument.Load(new MemoryStream(deck.ToBytes())).ReadKeynote();

        Assert.Equal(OfficeLength.Points(1024), projection.SlideSize!.Width);
        IWorkGeometry frame = Assert.Single(projection.Slides[0].TextBoxes).Geometry!;
        Assert.Equal(OfficeLength.Points(60.25), frame.Left);
        Assert.Equal(OfficeLength.Inches(1), frame.Top);
        Assert.Equal(OfficeLength.Points(840), frame.Width);
    }

    // The writer stores single-precision points, so a length that is not a whole float point reads back at the stored float.
    private static OfficeLength AsStored(OfficeLength length) => OfficeLength.Points((float)length.ToPoints());
}

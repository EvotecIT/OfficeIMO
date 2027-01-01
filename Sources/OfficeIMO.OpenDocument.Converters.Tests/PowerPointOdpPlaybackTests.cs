using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenDocument;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class PowerPointOdpPlaybackTests {
    private static OfficeRect Box(double left, double top, double width = 80D, double height = 40D) =>
        new(OfficeLength.Points(left), OfficeLength.Points(top), OfficeLength.Points(width), OfficeLength.Points(height));

    [Fact]
    public void AnimationsKeepTheirEffectsOrderAndTriggers() {
        using PowerPointDocument source = PowerPointDocument.Create();
        PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
        PowerPointTextBox first = slide.AddTextBox("First", Box(10D, 10D)), second = slide.AddTextBox("Second", Box(10D, 80D)), button = slide.AddTextBox("Button", Box(10D, 150D));
        slide.AddEmphasisAnimation(first, PowerPointEmphasisEffect.Spin);
        slide.AddEmphasisAnimation(second, PowerPointEmphasisEffect.GrowShrink, new PowerPointTimelineOptions { Start = PowerPointTimelineStart.WithPrevious, DurationMilliseconds = 1500U, DelayMilliseconds = 250U });
        slide.AddMotionAnimation(first, "M 0 0 L 0.25 0.1");
        slide.AddExitAnimation(second, PowerPointExitEffect.Wipe, new PowerPointTimelineOptions { Start = PowerPointTimelineStart.AfterPrevious });
        slide.AddExitAnimation(first, PowerPointExitEffect.Fade, new PowerPointTimelineOptions { Trigger = button });

        OdfConversionResult<OdpDocument> conversion = source.ConvertToOdpWithEvidence();
        Assert.DoesNotContain(conversion.Report.Mappings, static mapping => mapping.Feature.Contains("animation") && mapping.Status != OdfConversionMappingStatus.Converted);
        OdpDocument odp = OdpDocument.Load(new MemoryStream(conversion.Value.ToBytes()));
        using PowerPointDocument back = odp.ConvertToPowerPointWithEvidence().Value;

        Assert.Equal(Describe(source), Describe(back));
        Assert.Empty(back.ValidateDocument());

        static string[] Describe(PowerPointDocument document) {
            XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
            using var bytes = new MemoryStream(document.ToBytes());
            using var package = new System.IO.Compression.ZipArchive(bytes);
            using Stream part = package.GetEntry("ppt/slides/slide1.xml")!.Open();
            XElement root = XDocument.Load(part).Root!;
            Dictionary<string, string> names = root.Descendants(p + "sp").ToDictionary(shape => shape.Descendants(p + "cNvPr").Single().Attribute("id")!.Value, static shape => shape.Value);
            return root.Descendants(p + "cTn").Where(static node => node.Attribute("presetClass") != null).Select(node => string.Join(" ",
                node.Attribute("nodeType")?.Value, node.Attribute("presetClass")!.Value, node.Attribute("presetID")!.Value,
                node.Element(p + "stCondLst")?.Element(p + "cond")?.Attribute("delay")?.Value,
                string.Join(",", node.Descendants(p + "spTgt").Select(target => names[target.Attribute("spid")!.Value]).Distinct()),
                string.Join(",", node.Element(p + "childTnLst")!.Elements().Select(action => action.Name.LocalName + "/" + action.Descendants(p + "cTn").Single().Attribute("dur")?.Value)),
                node.Ancestors(p + "seq").First().Elements(p + "cTn").Single().Attribute("nodeType")?.Value)).ToArray();
        }
    }

    [Fact]
    public void SoundsKeepTheirDataPictureAndRepetition() {
        byte[] data = { 0x52, 0x49, 0x46, 0x46, 4, 0, 0, 0, 0x57, 0x41, 0x56, 0x45 };
        using PowerPointDocument source = PowerPointDocument.Create();
        PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
        using var stream = new MemoryStream(data);
        PowerPointMedia media = slide.AddAudio(stream, "audio/wav", ".wav", OfficeLength.Points(20D), OfficeLength.Points(30D), OfficeLength.Points(50D), OfficeLength.Points(50D));
        media.PlaybackOptions(new PowerPointMediaPlaybackOptions { Loop = true });

        OdfConversionResult<OdpDocument> conversion = source.ConvertToOdpWithEvidence();
        Assert.DoesNotContain(conversion.Report.Mappings, static mapping => mapping.Feature is "media-playback" or "shape-hyperlinks");
        using PowerPointDocument back = OdpDocument.Load(new MemoryStream(conversion.Value.ToBytes())).ConvertToPowerPointWithEvidence().Value;
        PowerPointMedia again = Assert.Single(back.Slides[0].Shapes.OfType<PowerPointMedia>());
        Assert.Equal(PowerPointMediaKind.Audio, again.Kind);
        Assert.Equal(data, again.ToBytes());
        Assert.True(again.GetPlaybackOptions().Loop);
        Assert.Equal(20D, again.Left.ToPoints(), 1);

        // ODP has no place for a cut recording.
        media.PlaybackOptions(new PowerPointMediaPlaybackOptions { TrimStartMilliseconds = 100U });
        Assert.Contains(source.ConvertToOdpWithEvidence().Report.Mappings, static mapping => mapping.Feature == "media-playback" && mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Fact]
    public void SlidesShareTheShapesOfTheirMaster() {
        using PowerPointDocument source = PowerPointDocument.Create();
        PowerPointSlide[] slides = { source.AddSlide(PowerPointSlideLayoutType.Blank), source.AddSlide(PowerPointSlideLayoutType.Blank), source.AddSlide(PowerPointSlideLayoutType.TitleOnly) };
        slides[0].Layout!.AddTextBox("Brand", OfficeLength.Points(10D), OfficeLength.Points(500D), OfficeLength.Points(80D), OfficeLength.Points(40D));

        OdpDocument odp = OdpDocument.Load(new MemoryStream(source.ConvertToOdpWithEvidence().Value.ToBytes()));
        Assert.Equal(odp.Slides[0].MasterPageName, odp.Slides[1].MasterPageName);
        Assert.NotEqual(odp.Slides[0].MasterPageName, odp.Slides[2].MasterPageName);
        Assert.All(odp.Slides.Take(2), static slide => Assert.Empty(slide.Shapes));
        Assert.Equal("Brand", Assert.Single(odp.MasterPages, page => page.Name == odp.Slides[0].MasterPageName).Element.Value);

        using PowerPointDocument back = odp.ConvertToPowerPointWithEvidence().Value;
        Assert.All(back.Slides.Take(2), static slide => Assert.Empty(slide.Shapes));
        Assert.Equal(back.Slides[0].Layout!.Index, back.Slides[1].Layout!.Index);
        Assert.Single(back.Slides[0].Layout!.Shapes.OfType<PowerPointTextBox>(), static box => box.Text == "Brand");
        Assert.DoesNotContain(back.Slides[2].Layout!.Shapes.OfType<PowerPointTextBox>(), static box => box.Text == "Brand");
        Assert.Empty(back.ValidateDocument());
    }

    [Fact]
    public void StaticOutputReportsWhatDoesNotPlay() {
        OdpDocument source = OdpDocument.Create();
        OdpSlide slide = source.AddSlide("Animated");
        slide.AddFadeInAnimation(slide.AddRectangle(OdfTestGeometry.Cm(1, 1, 2, 2)), TimeSpan.FromSeconds(1));

        Assert.DoesNotContain(source.ConvertToPowerPointWithEvidence().Report.Mappings, static mapping => mapping.Feature.Contains("animation") && mapping.Status != OdfConversionMappingStatus.Converted);
        Assert.Throws<OdfConversionLossException>(() => source.ConvertToStaticPowerPointWithEvidence(new OdpPowerPointExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }
}

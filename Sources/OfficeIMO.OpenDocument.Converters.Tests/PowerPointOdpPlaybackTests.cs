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

        // Other programs write the same references relative to the document and escaped.
        using (PowerPointDocument relative = OdpDocument.Load(new MemoryStream(Rename(conversion.Value.ToBytes()))).ConvertToPowerPointWithEvidence().Value) {
            PowerPointMedia moved = Assert.Single(relative.Slides[0].Shapes.OfType<PowerPointMedia>());
            Assert.Equal(data, moved.ToBytes());
            Assert.Equal(MediaParts(back), MediaParts(relative));
        }

        // Pictures of sounds are pictures too.
        using (PowerPointDocument plain = conversion.Value.ConvertToPowerPointWithEvidence(new OdpPowerPointExportOptions { IncludeImages = false }) is var kept ? kept.Value : throw new InvalidOperationException()) {
            Assert.Single(plain.Slides[0].Shapes.OfType<PowerPointMedia>());
            Assert.Contains(kept.Report.Mappings, static mapping => mapping.Feature == "images" && mapping.Status == OdfConversionMappingStatus.Unsupported);
        }

        // ODP files hold no EMF pictures here, so this one is lost and reported.
        byte[] emf = new byte[108];
        foreach ((int place, int value) in new[] { (0, 1), (4, 88), (16, 99), (20, 99), (32, 2646), (36, 2646), (40, 0x464D4520), (44, 0x10000), (48, 108), (52, 2), (72, 1000), (76, 1000), (80, 265), (84, 265), (88, 14), (92, 20), (104, 20) })
            BitConverter.GetBytes(value).CopyTo(emf, place);
        media.ReplacePosterImage(emf);
        Assert.Contains(source.ConvertToOdpWithEvidence().Report.Mappings, static mapping => mapping.Feature == "images" && mapping.Status == OdfConversionMappingStatus.Unsupported);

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
    public void WordsOfAMasterStayReadableOnEachBackground() {
        using PowerPointDocument source = PowerPointDocument.Create();
        PowerPointSlide[] slides = { source.AddSlide(PowerPointSlideLayoutType.Blank), source.AddSlide(PowerPointSlideLayoutType.Blank), source.AddSlide(PowerPointSlideLayoutType.Blank) };
        PowerPointTextBox brand = slides[0].Layout!.AddTextBox("Brand", OfficeLength.Points(10D), OfficeLength.Points(500D), OfficeLength.Points(80D), OfficeLength.Points(40D));
        brand.Paragraphs[0].Runs[0].Color = OfficeColor.Background;
        slides[0].BackgroundColor = OfficeColor.Navy;
        slides[1].BackgroundColor = OfficeColor.White;
        slides[2].BackgroundColor = OfficeColor.Navy;

        OdpDocument odp = source.ConvertToOdpWithEvidence().Value;

        Assert.Equal(odp.Slides[0].MasterPageName, odp.Slides[2].MasterPageName);
        Assert.Equal(new OfficeColor?[] { OfficeColor.White, null }, odp.Slides.Take(2).Select(slide =>
            new OdpSlide(odp, odp.MasterPages.Single(page => page.Name == slide.MasterPageName).Element).Shapes.OfType<OdpTextBox>().Single().Paragraphs[0].Runs[0].Color is { } color ? (OfficeColor?)color : null));
    }

    [Fact]
    public void StaticOutputReportsWhatDoesNotPlay() {
        OdpDocument source = OdpDocument.Create();
        OdpSlide slide = source.AddSlide("Animated");
        slide.AddFadeInAnimation(slide.AddRectangle(OdfTestGeometry.Cm(1, 1, 2, 2)), TimeSpan.FromSeconds(1));

        Assert.DoesNotContain(source.ConvertToPowerPointWithEvidence().Report.Mappings, static mapping => mapping.Feature.Contains("animation") && mapping.Status != OdfConversionMappingStatus.Converted);
        // The refusal also names what an accepted conversion would say about the animation.
        OdfConversionLossException refused = Assert.Throws<OdfConversionLossException>(() => source.ConvertToStaticPowerPointWithEvidence(new OdpPowerPointExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
        Assert.Contains(refused.Report.Mappings, static mapping => mapping.Feature == "source-presentation-animations");
    }

    [Fact]
    public void TimingThatOdpCannotStateIsReportedAndRepetitionIsKept() {
        using PowerPointDocument source = PowerPointDocument.Create();
        PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
        PowerPointTextBox box = slide.AddTextBox("Turn", Box(10D, 10D));
        slide.AddEmphasisAnimation(box, PowerPointEmphasisEffect.Spin);
        slide.AddEmphasisAnimation(box, PowerPointEmphasisEffect.GrowShrink);
        XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";

        using PowerPointDocument repeated = Edit(source, root => Sequence(root).SetAttributeValue("repeatCount", "2000"));
        OdfConversionResult<OdpDocument> conversion = repeated.ConvertToOdpWithEvidence();
        Assert.DoesNotContain(conversion.Report.Mappings, static mapping => mapping.Feature == "animation-timing");
        using PowerPointDocument back = conversion.Value.ConvertToPowerPointWithEvidence().Value;
        using PowerPointDocument read = Edit(back, root => Assert.Equal("2000", Sequence(root).Attribute("repeatCount")?.Value));

        // The second click starts with an effect of the first one instead.
        using PowerPointDocument chained = Edit(source, root => {
            XElement[] clicks = Sequence(root).Element(p + "childTnLst")!.Elements(p + "par").Select(click => click.Element(p + "cTn")!).ToArray();
            string other = clicks[0].Descendants(p + "cTn").First(static node => node.Attribute("presetClass") != null).Attribute("id")!.Value;
            clicks[1].Element(p + "stCondLst")!.ReplaceNodes(new XElement(p + "cond", new XAttribute("evt", "onBegin"), new XAttribute("delay", "0"), new XElement(p + "tn", new XAttribute("val", other))));
        });
        Assert.Contains(chained.ConvertToOdpWithEvidence().Report.Mappings, static mapping => mapping.Feature == "animation-timing" && mapping.Status == OdfConversionMappingStatus.Approximated);

        XElement Sequence(XElement root) => root.Descendants(p + "cTn").Single(static node => node.Attribute("nodeType")?.Value == "mainSeq");
    }

    /// <summary>Puts a space into the name of each picture and sound, and refers to them as <c>./my%20name</c>.</summary>
    private static byte[] Rename(byte[] odp) {
        using var result = new MemoryStream();
        using (var source = new System.IO.Compression.ZipArchive(new MemoryStream(odp)))
        using (var target = new System.IO.Compression.ZipArchive(result, System.IO.Compression.ZipArchiveMode.Create, leaveOpen: true)) {
            string[] names = source.Entries.Select(static entry => entry.FullName).Where(static name => name.StartsWith("Media/", StringComparison.Ordinal) || name.StartsWith("Pictures/", StringComparison.Ordinal)).ToArray();
            Assert.Equal(2, names.Length);
            foreach (System.IO.Compression.ZipArchiveEntry entry in source.Entries) {
                using var bytes = new MemoryStream();
                using (Stream part = entry.Open()) part.CopyTo(bytes);
                byte[] content = bytes.ToArray();
                if (entry.FullName is "content.xml" or "META-INF/manifest.xml") {
                    string text = System.Text.Encoding.UTF8.GetString(content);
                    foreach (string name in names) text = text.Replace("\"" + name + "\"", entry.FullName == "content.xml" ? "\"./" + name.Replace("/", "/my%20") + "\"" : "\"" + name.Replace("/", "/my ") + "\"");
                    content = System.Text.Encoding.UTF8.GetBytes(text);
                }
                using Stream written = target.CreateEntry(names.Contains(entry.FullName) ? entry.FullName.Replace("/", "/my ") : entry.FullName, entry.FullName == "mimetype" ? System.IO.Compression.CompressionLevel.NoCompression : System.IO.Compression.CompressionLevel.Fastest).Open();
                written.Write(content, 0, content.Length);
            }
        }
        return result.ToArray();
    }

    private static string[] MediaParts(PowerPointDocument document) {
        using var package = new System.IO.Compression.ZipArchive(new MemoryStream(document.ToBytes()));
        return package.Entries.Where(static entry => entry.FullName.StartsWith("ppt/media/", StringComparison.Ordinal)).Select(static entry => {
            using var bytes = new MemoryStream();
            using Stream part = entry.Open();
            part.CopyTo(bytes);
            return System.Convert.ToBase64String(bytes.ToArray());
        }).OrderBy(static content => content, StringComparer.Ordinal).ToArray();
    }

    internal static PowerPointDocument Edit(PowerPointDocument source, Action<XElement> change) {
        using var bytes = new MemoryStream();
        byte[] saved = source.ToBytes();
        bytes.Write(saved, 0, saved.Length);
        using (var package = new System.IO.Compression.ZipArchive(bytes, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true)) {
            using Stream part = package.GetEntry("ppt/slides/slide1.xml")!.Open();
            XDocument slide = XDocument.Load(part);
            change(slide.Root!);
            part.Position = 0;
            part.SetLength(0);
            slide.Save(part);
        }
        return PowerPointDocument.Load(new MemoryStream(bytes.ToArray()));
    }
}

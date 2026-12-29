using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.TestSupport;
using Xunit;

namespace OfficeIMO.Tests {
    /// <summary>Entrance effects, motion paths and rotations as PowerPoint expects them in a slide's timing.</summary>
    public class PowerPointEntranceAnimationTests {
        private static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";

        // The timing two effects had in a file saved by OfficeIMO.PowerPoint 4.1.0.
        private const string ReleasedTiming = """
            <p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:par><p:cTn id="4" dur="indefinite" fill="hold" nodeType="clickEffect"><p:stCondLst><p:cond delay="0" evt="onClick"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:stCondLst><p:childTnLst>
              <p:animEffect transition="in" filter="fly(3)"><p:cBhvr><p:cTn id="2" dur="500" fill="hold" presetClass="entr" presetID="12" presetSubtype="3" autoRev="0" afterEffect="1"/><p:tgtEl><p:spTgt spid="2"/></p:tgtEl></p:cBhvr></p:animEffect>
              <p:set><p:cBhvr><p:cTn id="3" dur="1" fill="hold"><p:stCondLst><p:cond delay="0" evt="onClick"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="2"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="hidden"/></p:to></p:set></p:childTnLst></p:cTn></p:par>
            <p:par><p:cTn id="6" dur="indefinite" fill="hold" nodeType="afterEffect"><p:stCondLst><p:cond delay="250"/></p:stCondLst><p:childTnLst>
              <p:animEffect transition="in" filter="wipe(u)"><p:cBhvr><p:cTn id="5" dur="500" fill="hold" presetClass="entr" presetID="10" presetSubtype="1" autoRev="0" afterEffect="0"/><p:tgtEl><p:spTgt spid="3"/></p:tgtEl></p:cBhvr></p:animEffect></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:tnLst>
            <p:bldLst><p:bldP spid="2" grpId="0" build="whole" animBg="0"/><p:bldP spid="3" grpId="0" build="p" animBg="0" bldLvl="1" rev="0" advAuto="250"/></p:bldLst></p:timing>
            <p:extLst><p:ext uri="{5BA743F1-2B69-4BB9-B2E0-4A418B7E7435}"><oimo:classicAnimations xmlns:oimo="https://schemas.officeimo.net/powerpoint/2026/classic-animations">
            <oimo:animation shapeId="2" effect="12" direction="3" build="1" automatic="False" delay="0" order="0" reverse="False" animateBackground="False" after="2" textBuild="0" dimColor="0" playsSound="False" stopsSound="False"/>
            <oimo:animation shapeId="3" effect="10" direction="1" build="2" automatic="True" delay="250" order="1" reverse="False" animateBackground="False" after="0" textBuild="0" dimColor="0" playsSound="False" stopsSound="False"/></oimo:classicAnimations></p:ext></p:extLst>
            """;

        // PowerPoint lists only effects that carry a preset inside the click sequence of the slide.
        [Fact]
        public void EveryEffectIsAPresetInTheMainSequence() {
            using var deck = PowerPointDocument.Create();
            var expected = new List<(string Class, int Id, int Subtype)>();
            void Add(int id, int subtype, Action<PowerPointSlide, PowerPointShape> add, string type = "entr") {
                PowerPointSlide slide = deck.AddSlide(PowerPointSlideLayoutType.Blank);
                add(slide, slide.AddRectangle(Points(100), Points(100), Points(200), Points(100)));
                expected.Add((type, id, subtype));
            }
            foreach ((PowerPointClassicAnimationEffect effect, int direction, int id, int subtype) in new[] {
                         (PowerPointClassicAnimationEffect.Cut, 0, 1, 0), (PowerPointClassicAnimationEffect.Random, 0, 24, 0),
                         (PowerPointClassicAnimationEffect.Blinds, 0, 3, 5), (PowerPointClassicAnimationEffect.Checker, 0, 5, 10),
                         (PowerPointClassicAnimationEffect.Cover, 0, 12, 2), (PowerPointClassicAnimationEffect.Cover, 4, 2, 6),
                         (PowerPointClassicAnimationEffect.Dissolve, 0, 9, 0), (PowerPointClassicAnimationEffect.Fade, 0, 10, 0),
                         (PowerPointClassicAnimationEffect.Pull, 0, 22, 2), (PowerPointClassicAnimationEffect.RandomBars, 0, 14, 10),
                         (PowerPointClassicAnimationEffect.Strips, 4, 18, 9), (PowerPointClassicAnimationEffect.Wipe, 1, 22, 4),
                         (PowerPointClassicAnimationEffect.Zoom, 0, 4, 32), (PowerPointClassicAnimationEffect.Fly, 3, 2, 4),
                         (PowerPointClassicAnimationEffect.Fly, 0x1C, 15, 0), (PowerPointClassicAnimationEffect.Split, 1, 16, 26),
                         (PowerPointClassicAnimationEffect.Flash, 0, 11, 0), (PowerPointClassicAnimationEffect.Diamond, 0, 8, 32),
                         (PowerPointClassicAnimationEffect.Plus, 0, 13, 32), (PowerPointClassicAnimationEffect.Wedge, 0, 20, 0),
                         (PowerPointClassicAnimationEffect.Wheel, 4, 21, 4), (PowerPointClassicAnimationEffect.Circle, 0, 6, 32)
                     }) {
                Add(id, subtype, (slide, shape) => slide.AddClassicAnimation(shape, effect,
                    new PowerPointClassicAnimationOptions { Direction = (byte)direction }));
            }
            Add(0, 0, (slide, shape) => slide.AddMotionAnimation(shape, "M 0 0 L 0.25 0 E"), "path");
            Add(8, 0, (slide, shape) => slide.AddRotationAnimation(shape, 180), "emph");
            Add(1, 0, (slide, shape) => slide.AddCommandAnimation(shape, "playFrom(0.0)", PowerPointAnimationCommand.Call), "mediacall");

            Assert.Empty(deck.ValidateWithSchema());
            byte[] bytes = deck.ToBytes();
            for (int index = 0; index < expected.Count; index++) {
                XElement effect = Assert.Single(Effects(Timing(bytes, index)));
                Assert.Equal(expected[index], ((string)effect.Attribute("presetClass")!, (int)effect.Attribute("presetID")!, (int)effect.Attribute("presetSubtype")!));
                Assert.Equal("mainSeq", (string?)effect.Ancestors(P + "seq").Single().Element(P + "cTn")!.Attribute("nodeType"));
                // An entrance hides its shape until it starts.
                Assert.Equal(expected[index].Class == "entr", effect.Descendants(P + "strVal").Any(value => (string?)value.Attribute("val") == "visible"));
                Assert.Equal(expected[index].Class == "entr", deck.Slides[index].HasOnlyClassicAnimationTiming());
            }
        }

        [Fact]
        public void TextComesInParagraphByParagraph() {
            using var deck = PowerPointDocument.Create();
            PowerPointSlide slide = deck.AddSlide(PowerPointSlideLayoutType.Blank);
            PowerPointTextBox box = slide.AddTextBox("", Points(10), Points(10), Points(300), Points(200));
            box.SetParagraphs(new[] { "One", "Detail", "", "Two" });
            box.Paragraphs[1].Level = 1;
            slide.AddClassicAnimation(box, PowerPointClassicAnimationEffect.Fade,
                new PowerPointClassicAnimationOptions { BuildType = PowerPointClassicAnimationBuildType.ByLevel1Paragraph });

            Assert.Empty(deck.ValidateWithSchema());
            Assert.True(slide.HasOnlyClassicAnimationTiming());
            XElement timing = Timing(deck.ToBytes(), 0);
            Assert.Equal(new[] { ("clickEffect", 0), ("withEffect", 1), ("clickEffect", 3) }, Effects(timing).Select(effect =>
                ((string)effect.Attribute("nodeType")!, (int)effect.Descendants(P + "pRg").First().Attribute("st")!)));
            Assert.Equal("p", (string?)Assert.Single(timing.Descendants(P + "bldP")).Attribute("build"));
        }

        [Fact]
        public void EntrancesKeepTheirPlaceBetweenOtherEffects() {
            using var deck = PowerPointDocument.Create();
            PowerPointSlide slide = deck.AddSlide(PowerPointSlideLayoutType.Blank);
            PowerPointAutoShape first = slide.AddRectangle(Points(10), Points(10), Points(100), Points(50));
            PowerPointAutoShape second = slide.AddRectangle(Points(10), Points(90), Points(100), Points(50));
            slide.AddClassicAnimation(first, PowerPointClassicAnimationEffect.Fade);
            slide.AddExitAnimation(first, PowerPointExitEffect.Fade);
            slide.AddClassicAnimation(second, PowerPointClassicAnimationEffect.Wipe);
            slide.ClassicAnimationStopsSound(first, true);

            Assert.Empty(deck.ValidateWithSchema());
            Assert.Equal(new[] { ("entr", first.Id), ("exit", first.Id), ("entr", second.Id) }, Targets(Timing(deck.ToBytes(), 0)));

            slide.RemoveClassicAnimation(first);

            Assert.Equal(new[] { ("exit", first.Id), ("entr", second.Id) }, Targets(Timing(deck.ToBytes(), 0)));

            slide.AddClassicAnimation(second, PowerPointClassicAnimationEffect.Fade);

            XElement entrance = Assert.Single(Effects(Timing(deck.ToBytes(), 0)), effect => (string?)effect.Attribute("presetClass") == "entr");
            Assert.Equal("10", (string?)entrance.Attribute("presetID"));
        }

        [Fact]
        public void EffectsOfReleasedVersionsAreRecognisedAndRewrittenOnAnEdit() {
            using var source = PowerPointDocument.Create();
            PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
            slide.AddRectangle(Points(10), Points(10), Points(100), Points(50));
            slide.AddTextBox("Text", Points(10), Points(90), Points(100), Points(50));
            byte[] released = PackageEntries.Rewrite(source.ToBytes(), "ppt/slides/slide1.xml", xml => {
                XElement root = XElement.Parse(xml);
                root.Element(P + "extLst")?.Remove();
                root.Add(XElement.Parse($"<p:sld xmlns:p=\"{P}\">{ReleasedTiming}</p:sld>").Elements());
                return root.ToString(SaveOptions.DisableFormatting);
            });

            using var deck = PowerPointDocument.Load(new MemoryStream(released));
            slide = deck.Slides[0];
            Assert.True(slide.HasOnlyClassicAnimationTiming());
            Assert.Equal(new[] { PowerPointClassicAnimationEffect.Fly, PowerPointClassicAnimationEffect.Wipe }, slide.ClassicAnimations.Select(animation => animation.Effect));

            slide.ClassicAnimationStopsSound(slide.Shapes[0], true);

            Assert.Empty(deck.ValidateWithSchema());
            Assert.Equal(new[] { ("entr", (uint?)2U), ("entr", 3U) }, Targets(Timing(deck.ToBytes(), 0)));
        }

        private static IEnumerable<XElement> Effects(XElement timing) =>
            timing.Descendants(P + "cTn").Where(node => node.Attribute("presetClass") != null);

        private static (string, uint?)[] Targets(XElement timing) => Effects(timing).Select(effect =>
            ((string)effect.Attribute("presetClass")!, (uint?)effect.Descendants(P + "spTgt").First().Attribute("spid"))).ToArray();

        private static XElement Timing(byte[] deck, int slide) => PackageEntries.ReadXml(deck, $"ppt/slides/slide{slide + 1}.xml").Root!.Element(P + "timing")!;

        private static OfficeLength Points(double value) => OfficeLength.Points(value);
    }
}

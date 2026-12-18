using System.Xml.Linq;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class PowerPointTransitionCompatibilitySaveTests {
    private const int TransitionSlideIndex = 10;
    private const string TransitionSlidePart = "ppt/slides/slide11.xml";
    private const string PresentationPropertiesPart = "ppt/presProps.xml";
    private static readonly XNamespace Presentation = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private static readonly XNamespace Compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    private static readonly XNamespace PowerPoint2010 = "http://schemas.microsoft.com/office/powerpoint/2010/main";
    private static readonly XNamespace Producer = "urn:officeimo:producer-transition";

    [Theory]
    [InlineData(OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts)]
    [InlineData(OfficeOpenXmlMarkupCompatibilityMode.ProcessLoadedPartsOnly)]
    public void ReadOnlySlideExportPreservesTheSelectedTransition(OfficeOpenXmlMarkupCompatibilityMode mode) {
        byte[] fixture = LoadFixture();
        using var deck = OpenForTarget(fixture, OfficeOpenXmlFileFormatVersion.Office2007, mode);
        Assert.Equal(PowerPointSlideTransition.Fade, deck.Slides[TransitionSlideIndex].Transition);

        using var exported = new MemoryStream();
        deck.ExportSlide(TransitionSlideIndex, exported);

        using var reopened = PowerPointDocument.Load(new MemoryStream(exported.ToArray(), writable: false));
        Assert.Equal(PowerPointSlideTransition.Fade, Assert.Single(reopened.Slides).Transition);
        Assert.Equal(PackageEntries.ReadBytes(fixture, TransitionSlidePart), PackageEntries.ReadBytes(deck.ToBytes(), TransitionSlidePart));
    }

    [Theory]
    [InlineData(OfficeOpenXmlFileFormatVersion.Office2007, PowerPointSlideTransition.Fade)]
    [InlineData(OfficeOpenXmlFileFormatVersion.Office2010, PowerPointSlideTransition.WarpIn)]
    public void EditingAnotherSlidePreservesBothBranchesOfTheReadTransition(OfficeOpenXmlFileFormatVersion target,
        PowerPointSlideTransition expected) {
        byte[] fixture = LoadFixture();
        using var deck = OpenForTarget(fixture, target);
        Assert.Equal(expected, deck.Slides[TransitionSlideIndex].Transition);

        deck.Slides[0].Transition = PowerPointSlideTransition.PushLeft;
        byte[] saved = deck.ToBytes();

        Assert.Equal(PackageEntries.ReadBytes(fixture, TransitionSlidePart), PackageEntries.ReadBytes(saved, TransitionSlidePart));
        AssertSavedTransitions(saved, PowerPointSlideTransition.Fade, PowerPointSlideTransition.WarpIn);
        using var reopened = OpenForTarget(saved, target);
        Assert.Equal(PowerPointSlideTransition.PushLeft, reopened.Slides[0].Transition);
    }

    [Theory]
    [InlineData(OfficeOpenXmlFileFormatVersion.Office2007, PowerPointSlideTransition.Fade)]
    [InlineData(OfficeOpenXmlFileFormatVersion.Office2010, PowerPointSlideTransition.WarpIn)]
    public void ReplacingWarpUpdatesTheRecognisedFadeFallback(OfficeOpenXmlFileFormatVersion target, PowerPointSlideTransition expected) {
        using var deck = OpenForTarget(LoadFixture(), target);
        Assert.Equal(expected, deck.Slides[TransitionSlideIndex].Transition);
        deck.Slides[TransitionSlideIndex].Transition = PowerPointSlideTransition.PushLeft;
        byte[] saved = deck.ToBytes();

        AssertPushInBothBranches(saved);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReplacingWrappedFlipLeavesOneEffectAndPreservesTheOpaqueChoice(bool compoundChoice) {
        var opaque = new XElement(Compatibility + "Choice",
            new XAttribute("Requires", "vendor"), new XAttribute(XNamespace.Xmlns + "vendor", Producer.NamespaceName),
            new XElement(Presentation + "transition", new XElement(Producer + "effect", new XAttribute("kind", "retained"))));
        byte[] fixture = PackageEntries.RewriteXml(LoadFixture(), TransitionSlidePart, slide => {
            XElement alternate = slide.Element(Compatibility + "AlternateContent")!;
            XElement choice = alternate.Element(Compatibility + "Choice")!;
            XElement warp = choice.Element(Presentation + "transition")!.Element(PowerPoint2010 + "warp")!;
            warp.Name = PowerPoint2010 + "flip";
            warp.SetAttributeValue("dir", "l");
            if (compoundChoice) {
                choice.SetAttributeValue("Requires", "p14 p188");
                choice.SetAttributeValue(XNamespace.Xmlns + "p188", "http://schemas.microsoft.com/office/powerpoint/2018/8/main");
            }
            alternate.AddFirst(opaque);
        }, LoadOptions.PreserveWhitespace);
        using var deck = PowerPointDocument.Load(new MemoryStream(fixture, writable: false));
        deck.Slides[TransitionSlideIndex].Transition = PowerPointSlideTransition.PushLeft;
        byte[] saved = deck.ToBytes();

        AssertPushInBothBranches(saved, compoundChoice ? "p14 p188" : "p14");
        if (compoundChoice) {
            using var reopened = OpenForTarget(saved, OfficeOpenXmlFileFormatVersion.Office2021);
            Assert.Equal(PowerPointSlideTransition.PushLeft, reopened.Slides[TransitionSlideIndex].Transition);
        }
        XElement savedOpaque = PackageEntries.ReadXml(saved, TransitionSlidePart, LoadOptions.PreserveWhitespace).Root!
            .Element(Compatibility + "AlternateContent")!.Elements(Compatibility + "Choice")
            .Single(choice => (string?)choice.Attribute("Requires") == "vendor");
        Assert.True(XNode.DeepEquals(opaque, savedOpaque));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReplacingTheNewestEffectAlsoUpdatesAnOlderRecognisedChoice(bool nested) {
        XNamespace morph = "http://schemas.microsoft.com/office/powerpoint/2015/09/main";
        byte[] fixture = PackageEntries.RewriteXml(LoadFixture(), TransitionSlidePart, slide => {
            XElement alternate = slide.Element(Compatibility + "AlternateContent")!;
            var newest = new XElement(Compatibility + "Choice", new XAttribute("Requires", "p159"),
                new XAttribute(XNamespace.Xmlns + "p159", morph.NamespaceName),
                new XElement(Presentation + "transition", new XElement(morph + "morph", new XAttribute("option", "byObject"))));
            if (nested) {
                alternate.ReplaceWith(new XElement(Compatibility + "AlternateContent", newest,
                    new XElement(Compatibility + "Fallback", alternate)));
            } else {
                alternate.AddFirst(newest);
            }
        }, LoadOptions.PreserveWhitespace);
        using var deck = OpenForTarget(fixture, OfficeOpenXmlFileFormatVersion.Office2016);
        Assert.Equal(PowerPointSlideTransition.Morph, deck.Slides[TransitionSlideIndex].Transition);
        deck.Slides[TransitionSlideIndex].Transition = PowerPointSlideTransition.PushLeft;
        byte[] saved = deck.ToBytes();

        XElement root = PackageEntries.ReadXml(saved, TransitionSlidePart, LoadOptions.PreserveWhitespace).Root!;
        XElement[] transitions = root.Descendants(Presentation + "transition").ToArray();
        Assert.Equal(3, transitions.Length);
        foreach (XElement transition in transitions) {
            XElement effect = Assert.Single(transition.Elements(),
                node => node.Name != Presentation + "sndAc" && node.Name != Presentation + "extLst");
            Assert.Equal(Presentation + "push", effect.Name);
        }
        AssertSavedTransitions(saved, PowerPointSlideTransition.PushLeft, PowerPointSlideTransition.PushLeft);
        using var reopened = OpenForTarget(saved, OfficeOpenXmlFileFormatVersion.Office2016);
        Assert.Equal(PowerPointSlideTransition.PushLeft, reopened.Slides[TransitionSlideIndex].Transition);
    }

    [Theory]
    [InlineData(OfficeOpenXmlFileFormatVersion.Office2007, PowerPointSlideTransition.Fade)]
    [InlineData(OfficeOpenXmlFileFormatVersion.Office2010, PowerPointSlideTransition.WarpIn)]
    public void DuplicatingAReadSlideKeepsBothTransitionBranches(OfficeOpenXmlFileFormatVersion target,
        PowerPointSlideTransition expected) {
        using var deck = OpenForTarget(LoadFixture(), target, access: OfficeDocumentAccessMode.ReadWrite);
        Assert.Equal(expected, deck.Slides[TransitionSlideIndex].Transition);
        deck.DuplicateSlide(TransitionSlideIndex);
        byte[] saved = deck.ToBytes();

        using var oldReader = OpenForTarget(saved, OfficeOpenXmlFileFormatVersion.Office2007);
        using var newReader = OpenForTarget(saved, OfficeOpenXmlFileFormatVersion.Office2010);
        Assert.Equal(PowerPointSlideTransition.Fade, oldReader.Slides[TransitionSlideIndex + 1].Transition);
        Assert.Equal(PowerPointSlideTransition.WarpIn, newReader.Slides[TransitionSlideIndex + 1].Transition);
    }

    [Theory]
    [InlineData(OfficeOpenXmlFileFormatVersion.Office2007)]
    [InlineData(OfficeOpenXmlFileFormatVersion.Office2010)]
    public void EditingASlideKeepsOriginalPresentationPropertiesAfterCompatibilityProcessing(OfficeOpenXmlFileFormatVersion target) {
        byte[] fixture = PackageEntries.RewriteXml(LoadFixture(), PresentationPropertiesPart, properties => {
            XElement show = new(Presentation + "showPr");
            properties.AddFirst(new XElement(Compatibility + "AlternateContent",
                new XElement(Compatibility + "Choice", new XAttribute("Requires", "p14"),
                    new XAttribute(XNamespace.Xmlns + "p14", PowerPoint2010.NamespaceName),
                    new XElement(Presentation + "showPr", new XAttribute("loop", "1"))),
                new XElement(Compatibility + "Fallback", show)));
        }, LoadOptions.PreserveWhitespace);
        using var deck = OpenForTarget(fixture, target, OfficeOpenXmlMarkupCompatibilityMode.ProcessAllParts);
        deck.Slides[0].Transition = PowerPointSlideTransition.PushLeft;

        Assert.Equal(PackageEntries.ReadBytes(fixture, PresentationPropertiesPart), PackageEntries.ReadBytes(deck.ToBytes(), PresentationPropertiesPart));
    }

    [Theory]
    [InlineData(OfficeOpenXmlFileFormatVersion.Office2007, PowerPointSlideTransition.Fade)]
    [InlineData(OfficeOpenXmlFileFormatVersion.Office2010, PowerPointSlideTransition.WarpIn)]
    public void StrictSaveTranslatesTheOriginalUntouchedTransitionBranches(OfficeOpenXmlFileFormatVersion target,
        PowerPointSlideTransition expected) {
        byte[] fixture = PowerPointUnchangedSaveTests.CreateStrictDeck(LoadFixture());
        using var deck = OpenForTarget(fixture, target, access: OfficeDocumentAccessMode.ReadWrite);
        Assert.Equal(expected, deck.Slides[TransitionSlideIndex].Transition);
        deck.Slides[0].Transition = PowerPointSlideTransition.PushLeft;
        byte[] saved = deck.ToBytes();

        XElement slide = PackageEntries.ReadXml(saved, TransitionSlidePart, LoadOptions.PreserveWhitespace).Root!;
        Assert.Single(slide.Descendants(PowerPoint2010 + "warp"));
        Assert.Single(slide.Descendants(Presentation + "fade"));
        AssertSavedTransitions(saved, PowerPointSlideTransition.Fade, PowerPointSlideTransition.WarpIn);
    }

    private static void AssertPushInBothBranches(byte[] saved, string requires = "p14") {
        XElement alternate = PackageEntries.ReadXml(saved, TransitionSlidePart, LoadOptions.PreserveWhitespace).Root!
            .Element(Compatibility + "AlternateContent")!;
        XElement choice = alternate.Elements(Compatibility + "Choice")
            .Single(branch => (string?)branch.Attribute("Requires") == requires);
        XElement fallback = alternate.Element(Compatibility + "Fallback")!;
        foreach (XElement branch in new[] { choice, fallback }) {
            XElement effect = Assert.Single(branch.Element(Presentation + "transition")!.Elements(),
                node => node.Name != Presentation + "sndAc" && node.Name != Presentation + "extLst");
            Assert.Equal(Presentation + "push", effect.Name);
        }
        AssertSavedTransitions(saved, PowerPointSlideTransition.PushLeft, PowerPointSlideTransition.PushLeft);
    }

    private static void AssertSavedTransitions(byte[] bytes, PowerPointSlideTransition office2007,
        PowerPointSlideTransition office2010) {
        using var oldReader = OpenForTarget(bytes, OfficeOpenXmlFileFormatVersion.Office2007);
        using var newReader = OpenForTarget(bytes, OfficeOpenXmlFileFormatVersion.Office2010);
        Assert.Equal(office2007, oldReader.Slides[TransitionSlideIndex].Transition);
        Assert.Equal(office2010, newReader.Slides[TransitionSlideIndex].Transition);
    }

    private static PowerPointDocument OpenForTarget(byte[] bytes, OfficeOpenXmlFileFormatVersion target,
        OfficeOpenXmlMarkupCompatibilityMode mode = OfficeOpenXmlMarkupCompatibilityMode.ProcessLoadedPartsOnly,
        OfficeDocumentAccessMode access = OfficeDocumentAccessMode.ReadOnly) =>
        PowerPointDocument.Load(new MemoryStream(bytes, writable: false), new PowerPointLoadOptions {
            AccessMode = access,
            PackageOptions = new OfficeOpenXmlPackageOptions { MarkupCompatibilityMode = mode, MarkupCompatibilityTargetVersion = target }
        });

    private static byte[] LoadFixture() => File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(),
        "Assets", "PowerPointTemplates", "TransitionsThemes.pptx"));
}

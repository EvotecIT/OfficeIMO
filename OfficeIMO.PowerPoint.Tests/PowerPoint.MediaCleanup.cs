using System.Text;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests {
    public sealed class PowerPointMediaCleanupTests {
        [Fact]
        public void RemovingSoundedSlideReleasesPackageMediaData() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            presentation.AddSlide().AddTitle("Retained");
            PowerPointSlide removed = presentation.AddSlide();
            PowerPointAutoShape shape = removed.AddRectangle(
                OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
            using (var actionSound = new MemoryStream(CreateWave(),
                       writable: false)) {
                shape.SetClickSound(actionSound, "Action");
            }
            removed.Transition = PowerPointSlideTransition.Fade;
            using (var transitionSound = new MemoryStream(CreateWave(),
                       writable: false)) {
                removed.SetTransitionSound(transitionSound, "Transition");
            }
            removed.AddClassicAnimation(shape,
                PowerPointClassicAnimationEffect.Fade);
            using (var animationSound = new MemoryStream(CreateWave(),
                       writable: false)) {
                removed.SetClassicAnimationSound(shape, animationSound,
                    "Animation");
            }
            using (PresentationDocument before = PresentationDocument.Open(new MemoryStream(presentation.ToBytes()), false)) {
                Assert.Equal(3, before.DataParts.Count());
            }

            presentation.RemoveSlide(1);

            Assert.Single(presentation.Slides);
            Assert.False(presentation.IsSdkLoaded);
            using var stream = new MemoryStream(presentation.ToBytes(),
                writable: false);
            using PresentationDocument package =
                PresentationDocument.Open(stream, false);
            Assert.Empty(package.DataParts);
            Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator().Validate(package));
        }

        [Fact]
        public void ClearingTransitionSoundKeepsAudioSharedThroughAnotherPartSpelling() {
            byte[] sharedWave = CreateWave();
            byte[] otherWave = CreateWave().Concat(new byte[] { 42 }).ToArray();
            using PowerPointDocument original = PowerPointDocument.Create();
            PowerPointSlide first = original.AddSlide();
            PowerPointSlide second = original.AddSlide();
            using var firstSound = new MemoryStream(sharedWave, writable: false);
            using var secondSound = new MemoryStream(otherWave, writable: false);
            first.SetTransitionSound(firstSound, "Shared");
            second.SetTransitionSound(secondSound, "Other");
            Assert.Equal(otherWave, second.GetTransitionSoundBytes());

            using var source = new MemoryStream(original.ToBytes(), writable: false);
            using OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Open(source, leaveOpen: true);
            const int none = OfficeXmlNamespaces.None;
            OfficeXmlTree firstRelationships = package.GetRelationships(first.PartRef.Name);
            OfficeXmlTree secondRelationships = package.GetRelationships(second.PartRef.Name);
            string sharedTarget = firstRelationships.GetAttribute(AudioRelationship(firstRelationships), none, "Target")!;
            int rewritten = AudioRelationship(secondRelationships);
            string otherTarget = secondRelationships.GetAttribute(rewritten, none, "Target")!;
            Assert.NotEqual(sharedTarget, otherTarget);
            string alias = sharedTarget.ToUpperInvariant();
            Assert.NotEqual(sharedTarget, alias);
            secondRelationships.SetAttribute(rewritten, none, "Target", alias);

            using var edited = new MemoryStream();
            package.Save(edited);
            edited.Position = 0;
            using PowerPointDocument presentation = PowerPointDocument.Load(edited);
            Assert.Equal(sharedWave, presentation.Slides[1].GetTransitionSoundBytes());

            presentation.Slides[0].ClearTransitionSound();

            Assert.Null(presentation.Slides[0].GetTransitionSoundBytes());
            Assert.Equal(sharedWave, presentation.Slides[1].GetTransitionSoundBytes());
            Assert.False(presentation.IsSdkLoaded);
        }

        private static int AudioRelationship(OfficeXmlTree relationships) {
            const int ns = OfficeXmlNamespaces.PackageRelationships;
            const string audio = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "audio";
            var audioRelationships = new List<int>();
            for (int node = relationships.FindChild(relationships.Root, ns, "Relationship"); node != OfficeXmlTree.NoNode;
                node = relationships.FindNextSibling(node, ns, "Relationship")) {
                string? type = relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Type");
                if (type != null && OfficeXmlNamespaces.NormalizeRelationshipType(type) == audio) audioRelationships.Add(node);
            }
            return Assert.Single(audioRelationships);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void ClearingAnIndentedTransitionKeepsOnlyActualEffects(bool hasEffect) {
            using PowerPointDocument original = PowerPointDocument.Create();
            PowerPointSlide slide = original.AddSlide();
            if (hasEffect) slide.Transition = PowerPointSlideTransition.Fade;
            using var sound = new MemoryStream(CreateWave(), writable: false);
            slide.SetTransitionSound(sound, "Chime");
            string slideName = slide.PartRef.Name;

            using var input = new MemoryStream(original.ToBytes(), writable: false);
            using OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Open(input, leaveOpen: true);
            XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
            XDocument markup = XDocument.Parse(Encoding.UTF8.GetString(package.ReadPartBytes(slideName)));
            XElement transition = markup.Root!.Element(p + "transition")!;
            transition.Element(p + "sndAc")!.AddBeforeSelf(new XText("\n    "));
            transition.Add(new XText("\n  "));
            byte[] formatted = Encoding.UTF8.GetBytes(markup.ToString(SaveOptions.DisableFormatting));
            package.ReplacePart(slideName, formatted, formatted.Length);
            using var edited = new MemoryStream();
            package.Save(edited);
            edited.Position = 0;

            using PowerPointDocument reopened = PowerPointDocument.Load(edited);
            reopened.Slides[0].ClearTransitionSound();
            Assert.False(reopened.IsSdkLoaded);
            using OfficeOpcEditablePackage saved = OfficeOpcEditablePackage.Open(new MemoryStream(reopened.ToBytes(), writable: false));
            XElement? result = XDocument.Parse(Encoding.UTF8.GetString(saved.ReadPartBytes(slideName)))
                .Root!.Element(p + "transition");
            if (hasEffect) {
                Assert.NotNull(result!.Element(p + "fade"));
                Assert.Null(result.Element(p + "sndAc"));
            } else {
                Assert.Null(result);
            }
        }

        [Fact]
        public void TransitionSoundDoesNotEditAnUnselectedChoiceOrExtension() {
            using var source = PowerPointDocument.Create();
            PowerPointSlide slide = source.AddSlide();
            slide.Transition = PowerPointSlideTransition.Morph;
            string name = slide.PartRef.Name;
            using var package = OfficeOpcEditablePackage.Open(new MemoryStream(source.ToBytes()));
            XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
            XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
            XElement root = XElement.Parse(Encoding.UTF8.GetString(package.ReadPartBytes(name)));
            XElement alternate = root.Element(mc + "AlternateContent")!;
            var decoy = new XElement(p + "transition", new XElement(p + "push"),
                new XElement(p + "sndAc", new XElement(p + "endSnd")));
            alternate.AddFirst(new XComment("alternate transition comment"),
                new XElement(mc + "Choice", new XAttribute(XNamespace.Xmlns + "future", "urn:officeimo:future"),
                    new XAttribute("Requires", "future"), new XElement(decoy)));
            root.Add(new XElement(p + "extLst", new XElement(p + "ext",
                new XAttribute("uri", "urn:officeimo:transition-extension"), new XElement(decoy))));
            byte[] markup = Encoding.UTF8.GetBytes(root.ToString(SaveOptions.DisableFormatting));
            package.ReplacePart(name, markup, markup.Length);
            using var input = new MemoryStream();
            package.Save(input);

            using var document = PowerPointDocument.Load(new MemoryStream(input.ToArray()));
            PowerPointSlide actual = Assert.Single(document.Slides);
            Assert.Equal(PowerPointSlideTransition.Morph, actual.Transition);
            using (var audio = new MemoryStream(CreateWave())) actual.SetTransitionSound(audio, "Morph sound");
            Assert.False(document.IsSdkLoaded);

            using var saved = OfficeOpcEditablePackage.Open(new MemoryStream(document.ToBytes()));
            XElement savedRoot = XElement.Parse(Encoding.UTF8.GetString(saved.ReadPartBytes(name)));
            XElement savedAlternate = savedRoot.Element(mc + "AlternateContent")!;
            Assert.Equal("alternate transition comment", Assert.Single(savedAlternate.Nodes().OfType<XComment>()).Value);
            XElement unsupported = savedAlternate.Elements(mc + "Choice").Single(choice => (string?)choice.Attribute("Requires") == "future");
            Assert.True(XNode.DeepEquals(decoy, unsupported.Element(p + "transition")));
            Assert.True(XNode.DeepEquals(decoy, savedRoot.Element(p + "extLst")!.Element(p + "ext")!.Element(p + "transition")));
            foreach (XElement branch in savedAlternate.Elements().Where(branch => branch != unsupported)) {
                XElement sound = branch.Element(p + "transition")!.Element(p + "sndAc")!.Element(p + "stSnd")!.Element(p + "snd")!;
                Assert.Equal("Morph sound", (string?)sound.Attribute("name"));
            }
        }

        [Fact]
        public void TransitionSoundReadsAForwardOnlyStreamFromItsCurrentPosition() {
            byte[] wave = CreateWave();
            using var input = new ForwardOnlySoundStream(new byte[] { 42 }.Concat(wave).ToArray());
            Assert.Equal(42, input.ReadByte());
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();

            slide.SetTransitionSound(input, "Forward only");
            input.Dispose();

            using var reopened = PowerPointDocument.Load(new MemoryStream(presentation.ToBytes()));
            Assert.False(presentation.IsSdkLoaded);
            Assert.Equal(wave, reopened.Slides[0].GetTransitionSoundBytes());
        }

        [Theory]
        [InlineData(PowerPointSlideTransition.None)]
        [InlineData(PowerPointSlideTransition.PushRight)]
        [InlineData(PowerPointSlideTransition.Morph)]
        public void TransitionEditsOnlyTheSelectedBranchAndKeepsTerminalExtensions(PowerPointSlideTransition value) {
            using var source = PowerPointDocument.Create();
            PowerPointSlide slide = source.AddSlide();
            slide.Transition = PowerPointSlideTransition.Fade;
            slide.TransitionAdvanceOnClick = false;
            string part = slide.PartRef.Name;
            using var package = OfficeOpcEditablePackage.Open(new MemoryStream(source.ToBytes()));
            XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
            XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
            XNamespace p159 = "http://schemas.microsoft.com/office/powerpoint/2015/09/main";
            XElement root = XElement.Parse(Encoding.UTF8.GetString(package.ReadPartBytes(part)));
            XElement previous = root.Element(p + "transition")!;
            var decoy = new XElement(p + "transition", new XElement(p + "wipe"));
            var choice = new XElement(mc + "Choice", new XAttribute("Requires", "future"),
                new XAttribute(XNamespace.Xmlns + "future", "urn:officeimo:transition-producer"), new XElement(decoy));
            previous.ReplaceWith(new XElement(mc + "AlternateContent", choice, new XElement(mc + "Fallback",
                new XAttribute(XNamespace.Xmlns + "p159", "urn:officeimo:producer-prefix"),
                new XComment("before the selected transition"), previous)));
            var terminal = new XElement(mc + "AlternateContent", new XElement(mc + "Choice",
                new XAttribute("Requires", "future"), new XAttribute(XNamespace.Xmlns + "future", "urn:officeimo:transition-producer")),
                new XElement(mc + "Fallback", new XElement(p + "extLst", new XElement(p + "ext",
                    new XAttribute("uri", "urn:officeimo:extension-decoy"), new XElement(decoy)))));
            root.Add(terminal);
            byte[] markup = Encoding.UTF8.GetBytes(root.ToString(SaveOptions.DisableFormatting));
            XElement originalTerminal = XElement.Parse(Encoding.UTF8.GetString(markup)).Elements(mc + "AlternateContent").Last();
            package.ReplacePart(part, markup, markup.Length);
            using var input = new MemoryStream();
            package.Save(input);
            input.Position = 0;

            using var document = PowerPointDocument.Load(input);
            PowerPointSlide actual = Assert.Single(document.Slides);
            Assert.Equal(PowerPointSlideTransition.Fade, actual.Transition);
            actual.Transition = value;
            Assert.Equal(value, actual.Transition);
            Assert.False(document.IsSdkLoaded);

            using var saved = OfficeOpcEditablePackage.Open(new MemoryStream(document.ToBytes()));
            XElement persisted = XElement.Parse(Encoding.UTF8.GetString(saved.ReadPartBytes(part)));
            XElement[] alternates = persisted.Elements(mc + "AlternateContent").ToArray();
            Assert.Equal(2, alternates.Length);
            Assert.True(XNode.DeepEquals(choice, alternates[0].Element(mc + "Choice")));
            XElement selected = alternates[0].Element(mc + "Fallback")!;
            Assert.Equal("before the selected transition", Assert.Single(selected.Nodes().OfType<XComment>()).Value);
            XElement? transition = selected.Element(p + "transition");
            if (value == PowerPointSlideTransition.None) {
                Assert.Null(transition);
            } else {
                Assert.Equal("0", (string?)transition!.Attribute("advClick"));
                if (value == PowerPointSlideTransition.Morph) Assert.Single(transition.Descendants(p159 + "morph"));
                else Assert.NotNull(transition.Element(p + "push"));
            }
            Assert.Same(alternates[1], persisted.Elements().Last());
            Assert.True(XNode.DeepEquals(originalTerminal, alternates[1]),
                $"The terminal extension changed from {originalTerminal} to {alternates[1]}.");
        }

        [Fact]
        public void TransitionSoundStreamsInputsOverTheOwnedBufferLimit() {
            const int length = (int)PowerPointMedia.MaximumBufferedPayloadBytes + 1;
            byte[] wave = new byte[length];
            wave[0] = 21;
            wave[length - 1] = 42;
            using var input = new MemoryStream(wave, writable: false) { Position = 1 };
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();

            slide.SetTransitionSound(input, "Large sound");
            input.Dispose();

            using var reopened = PowerPointDocument.Load(new MemoryStream(presentation.ToBytes()));
            Assert.False(presentation.IsSdkLoaded);
            byte[] saved = Assert.IsType<byte[]>(reopened.Slides[0].GetTransitionSoundBytes());
            Assert.Equal(length, saved.Length);
            Assert.Equal(21, saved[0]);
            Assert.Equal(42, saved[saved.Length - 1]);
        }

        private sealed class ForwardOnlySoundStream(byte[] bytes) : MemoryStream(bytes, writable: false) {
            public override bool CanSeek => false;
            public override long Length => throw new NotSupportedException();
            public override long Position {
                get => throw new NotSupportedException();
                set => throw new NotSupportedException();
            }

            public override long Seek(long offset, SeekOrigin loc) => throw new NotSupportedException();
        }

        [Fact]
        public void SettingTransitionSoundOnAnInvalidSlideLeavesTheAudioUnread() {
            using PowerPointDocument original = PowerPointDocument.Create();
            PowerPointSlide slide = original.AddSlide();
            using var source = new MemoryStream(original.ToBytes(), writable: false);
            using OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Open(source, leaveOpen: true);
            byte[] invalid = Encoding.UTF8.GetBytes(
                "<p:unrelated xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\"/>");
            package.ReplacePart(slide.PartRef.Name, invalid, invalid.Length);

            using var edited = new MemoryStream();
            package.Save(edited);
            edited.Position = 0;
            using PowerPointDocument presentation = PowerPointDocument.Load(edited);
            using var sound = new MemoryStream(CreateWave(), writable: false) { Position = 4 };

            Assert.Throws<InvalidDataException>(() => presentation.Slides[0].SetTransitionSound(sound, "Rejected"));

            Assert.Equal(4L, sound.Position);
            Assert.False(presentation.Slides[0].HasTransitionSound);
        }

        [Fact]
        public void RemovingTableRowWrappersAndColumnsReleasesDiscardedRunSounds() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointTable table = slide.AddTable(2,2);
            PowerPointTextRun removedRowRun = table.GetCell(0, 0)
                .Paragraphs.Single().Runs.Single();
            using (var rowSound = new MemoryStream(CreateWave(),
                       writable: false)) {
                removedRowRun.SetClickSound(rowSound, "Row");
            }
            PowerPointTextRun removedColumnRun = table.GetCell(1, 1)
                .Paragraphs.Single().Runs.Single();
            using (var columnSound = new MemoryStream(CreateWave(),
                       writable: false)) {
                removedColumnRun.SetMouseOverSound(columnSound, "Column");
            }
            Assert.Equal(2, presentation.OpenXmlDocument.DataParts.Count());

            table.GetRow(0).Remove();

            Assert.Single(presentation.OpenXmlDocument.DataParts);
            Assert.Single(slide.SlidePart.DataPartReferenceRelationships);

            table.RemoveColumn(1);

            Assert.Empty(presentation.OpenXmlDocument.DataParts);
            Assert.Empty(slide.SlidePart.DataPartReferenceRelationships);
            Assert.Equal(1, table.RowCount);
            Assert.Equal(1, table.ColumnCount);
            Assert.Empty(presentation.ValidateDocument());
        }

        private static byte[] CreateWave() => new byte[] {
            0x52, 0x49, 0x46, 0x46, 0x24, 0x00, 0x00, 0x00,
            0x57, 0x41, 0x56, 0x45, 0x66, 0x6D, 0x74, 0x20,
            0x10, 0x00, 0x00, 0x00, 0x01, 0x00, 0x01, 0x00,
            0x40, 0x1F, 0x00, 0x00, 0x40, 0x1F, 0x00, 0x00,
            0x01, 0x00, 0x08, 0x00, 0x64, 0x61, 0x74, 0x61,
            0x00, 0x00, 0x00, 0x00
        };
    }
}

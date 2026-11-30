using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Drawing.Charts;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint;
using Shape = DocumentFormat.OpenXml.Presentation.Shape;
using Xunit;

namespace OfficeIMO.Tests {
    public class PowerPointShapeArrangeTests {
        [Fact]
        public void DuplicateShape_OffsetsAndKeepsSize() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            try {
                using PowerPointDocument presentation = PowerPointDocument.Create(filePath);
                PowerPointSlide slide = presentation.AddSlide();
                PowerPointAutoShape original = slide.AddRectangle(OfficeIMO.OfficeLength.Emus(1000), OfficeIMO.OfficeLength.Emus(2000), OfficeIMO.OfficeLength.Emus(3000), OfficeIMO.OfficeLength.Emus(4000));

                OfficeXmlTree tree = slide.PartRef.Root.Tree!;
                int version = tree.Version;
                Assert.Throws<OverflowException>(() => slide.DuplicateShape(original, offsetY: OfficeLength.Emus(long.MaxValue)));
                Assert.Equal(version, tree.Version);

                PowerPointShape duplicate = slide.DuplicateShape(original, OfficeIMO.OfficeLength.Emus(500), OfficeIMO.OfficeLength.Emus(600));

                Assert.Equal(2, slide.Shapes.Count);
                Assert.Equal(original.Width.ToEmus(), duplicate.Width.ToEmus());
                Assert.Equal(original.Height.ToEmus(), duplicate.Height.ToEmus());
                Assert.Equal(original.Left.ToEmus() + 500, duplicate.Left.ToEmus());
                Assert.Equal(original.Top.ToEmus() + 600, duplicate.Top.ToEmus());
                Assert.NotEqual(original.Name, duplicate.Name);
                Assert.False(presentation.IsSdkLoaded);
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void BringForwardAndSendBackward_ReordersShapes() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            try {
                using PowerPointDocument presentation = PowerPointDocument.Create(filePath);
                PowerPointSlide slide = presentation.AddSlide();
                PowerPointAutoShape a = slide.AddRectangle(OfficeIMO.OfficeLength.Emus(0), OfficeIMO.OfficeLength.Emus(0), OfficeIMO.OfficeLength.Emus(1000), OfficeIMO.OfficeLength.Emus(1000));
                PowerPointAutoShape b = slide.AddRectangle(OfficeIMO.OfficeLength.Emus(0), OfficeIMO.OfficeLength.Emus(0), OfficeIMO.OfficeLength.Emus(1000), OfficeIMO.OfficeLength.Emus(1000));
                PowerPointAutoShape c = slide.AddRectangle(OfficeIMO.OfficeLength.Emus(0), OfficeIMO.OfficeLength.Emus(0), OfficeIMO.OfficeLength.Emus(1000), OfficeIMO.OfficeLength.Emus(1000));

                slide.BringForward(a);

                Assert.Equal(new PowerPointShape[] { b, a, c }, slide.Shapes.ToArray());

                slide.SendBackward(c);

                Assert.Equal(new PowerPointShape[] { b, c, a }, slide.Shapes.ToArray());
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Theory]
        [InlineData("forward", "#A,#B,B,A,#C,C,tail")]
        [InlineData("backward", "#A,B,A,#B,#C,C,tail")]
        [InlineData("back", "#A,C,A,#B,B,#C,tail")]
        [InlineData("front", "#A,#B,B,#C,C,tail,A")]
        [InlineData("sequence", "#A,#B,A,B,#C,C,tail")]
        public void DrawingReorderPreservesAdjacentCommentsAndInstructions(string operation, string expected) {
            byte[] authored;
            using (var presentation = PowerPointDocument.Create()) {
                PowerPointSlide slide = presentation.AddSlide();
                foreach (string name in new[] { "A", "B", "C" }) {
                    slide.AddRectangle(OfficeLength.Points(0), OfficeLength.Points(0),
                        OfficeLength.Points(10), OfficeLength.Points(10), name);
                }

                ShapeTree tree = presentation.OpenXmlDocument.PresentationPart!.SlideParts.Single()
                    .Slide.CommonSlideData!.ShapeTree!;
                foreach (Shape shape in tree.Elements<Shape>().ToArray()) {
                    string name = shape.NonVisualShapeProperties!.NonVisualDrawingProperties!.Name!.Value!;
                    tree.InsertBefore(new OpenXmlMiscNode(XmlNodeType.Comment, "<!--" + name + "-->"), shape);
                }
                tree.AppendChild(new OpenXmlMiscNode(XmlNodeType.ProcessingInstruction, "<?tail check?>"));
                authored = presentation.ToBytes();
            }

            using var loaded = PowerPointDocument.Load(new MemoryStream(authored, writable: false));
            PowerPointSlide reopened = Assert.Single(loaded.Slides);
            switch (operation) {
                case "forward": reopened.BringForward(reopened.Shapes[0]); break;
                case "backward": reopened.SendBackward(reopened.Shapes[1]); break;
                case "back": reopened.SendToBack(reopened.Shapes[2]); break;
                case "front": reopened.BringToFront(reopened.Shapes[0]); break;
                case "sequence":
                    reopened.BringForward(reopened.Shapes[0]);
                    reopened.BringForward(reopened.Shapes[0]);
                    break;
            }
            byte[] output = loaded.ToBytes();
            Assert.False(loaded.IsSdkLoaded);

            using var package = new ZipArchive(new MemoryStream(output, writable: false));
            using Stream xml = package.GetEntry("ppt/slides/slide1.xml")!.Open();
            XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
            XElement saved = XDocument.Load(xml).Descendants(p + "spTree").Single();
            Assert.Equal(expected.Split(','), saved.Nodes().Skip(2).Select(node => node switch {
                XComment comment => "#" + comment.Value,
                XProcessingInstruction instruction => instruction.Target,
                XElement shape => (string?)shape.Descendants(p + "cNvPr").Single().Attribute("name"),
                _ => null
            }));
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void BringToFrontKeepsTheSlideExtensionListLast(bool openSdk) {
            byte[] authored;
            using (var presentation = PowerPointDocument.Create()) {
                PowerPointSlide slide = presentation.AddSlide();
                slide.AddRectangle(OfficeLength.Points(0), OfficeLength.Points(0),
                    OfficeLength.Points(10), OfficeLength.Points(10), "First");
                slide.AddRectangle(OfficeLength.Points(10), OfficeLength.Points(0),
                    OfficeLength.Points(10), OfficeLength.Points(10), "Second");
                var sdkSlide = presentation.OpenXmlDocument.PresentationPart!.SlideParts.Single().Slide;
                sdkSlide.CommonSlideData!.ShapeTree!.AppendChild(new ExtensionListWithModification());
                Assert.Empty(new OpenXmlValidator().Validate(sdkSlide));
                authored = presentation.ToBytes();
            }

            using var loaded = PowerPointDocument.Load(new MemoryStream(authored, writable: false));
            PowerPointSlide reopened = Assert.Single(loaded.Slides);
            if (openSdk) _ = loaded.OpenXmlDocument;
            reopened.BringToFront(reopened.Shapes[0]);
            Assert.Equal(openSdk, loaded.IsSdkLoaded);

            using var saved = PresentationDocument.Open(new MemoryStream(loaded.ToBytes(), writable: false), false);
            var savedSlide = saved.PresentationPart!.SlideParts.Single().Slide;
            ShapeTree tree = savedSlide.CommonSlideData!.ShapeTree!;
            Assert.Equal(new[] { "Second", "First" }, tree.Elements<Shape>()
                .Select(shape => shape.NonVisualShapeProperties!.NonVisualDrawingProperties!.Name!.Value));
            Assert.IsType<ExtensionListWithModification>(tree.LastChild);
            Assert.Empty(new OpenXmlValidator().Validate(savedSlide));
        }

        [Fact]
        public void DuplicatingADrawingRetainsItsInternalMarkupWithoutMovingAdjacentMarkup() {
            byte[] authored;
            using (var presentation = PowerPointDocument.Create()) {
                PowerPointSlide slide = presentation.AddSlide();
                slide.AddRectangle(OfficeLength.Points(0), OfficeLength.Points(0),
                    OfficeLength.Points(10), OfficeLength.Points(10), "Drawing");
                ShapeTree tree = presentation.OpenXmlDocument.PresentationPart!.SlideParts.Single()
                    .Slide.CommonSlideData!.ShapeTree!;
                Shape shape = tree.Elements<Shape>().Single();
                tree.InsertBefore(new OpenXmlMiscNode(XmlNodeType.Comment, "<!--outside-->"), shape);
                shape.InsertBefore(new OpenXmlMiscNode(XmlNodeType.Comment, "<!--inside-->"), shape.ShapeProperties);
                authored = presentation.ToBytes();
            }

            using var loaded = PowerPointDocument.Load(new MemoryStream(authored, writable: false));
            PowerPointSlide reopened = Assert.Single(loaded.Slides);
            reopened.DuplicateShape(Assert.Single(reopened.Shapes));
            byte[] output = loaded.ToBytes();
            Assert.False(loaded.IsSdkLoaded);

            using var package = new ZipArchive(new MemoryStream(output, writable: false));
            using Stream xml = package.GetEntry("ppt/slides/slide1.xml")!.Open();
            XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
            XElement saved = XDocument.Load(xml).Descendants(p + "spTree").Single();
            Assert.Equal("outside", Assert.Single(saved.Nodes().OfType<XComment>()).Value);
            XElement[] drawings = saved.Elements(p + "sp").ToArray();
            Assert.Equal(2, drawings.Length);
            Assert.All(drawings, drawing => Assert.Equal("inside", Assert.Single(drawing.Nodes().OfType<XComment>()).Value));
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void ShapeAuthoringAndDuplicationPreserveTheTerminalExtensionAndItsOpaqueShape(bool wrapExtension) {
            byte[] authored;
            using (var presentation = PowerPointDocument.Create()) {
                PowerPointSlide slide = presentation.AddSlide();
                slide.AddRectangle(OfficeLength.Points(0), OfficeLength.Points(0),
                    OfficeLength.Points(10), OfficeLength.Points(10), "Real shape");
                ShapeTree tree = presentation.OpenXmlDocument.PresentationPart!.SlideParts.Single()
                    .Slide.CommonSlideData!.ShapeTree!;
                var opaque = (Shape)tree.Elements<Shape>().Single().CloneNode(true);
                opaque.NonVisualShapeProperties!.NonVisualDrawingProperties!.Name = "Not a drawing child";
                var extension = new ExtensionListWithModification(new DocumentFormat.OpenXml.Presentation.Extension(opaque) {
                    Uri = "{FA23B9B3-9482-4D05-A265-D23ED5F02EEE}"
                });
                if (wrapExtension) {
                    var choice = new AlternateContentChoice(extension.CloneNode(true)) { Requires = "p14" };
                    var unselected = (Shape)opaque.CloneNode(true);
                    unselected.NonVisualShapeProperties!.NonVisualDrawingProperties!.Id = uint.MaxValue;
                    choice.PrependChild(unselected);
                    var wrapper = new AlternateContent(choice, new AlternateContentFallback(extension));
                    wrapper.AddNamespaceDeclaration("p14", "http://schemas.microsoft.com/office/powerpoint/2010/main");
                    tree.AppendChild(wrapper);
                } else {
                    tree.AppendChild(extension);
                }
                authored = presentation.ToBytes();
            }

            using var loaded = PowerPointDocument.Load(new MemoryStream(authored, writable: false));
            PowerPointSlide reopened = Assert.Single(loaded.Slides);
            PowerPointShape original = Assert.Single(reopened.Shapes);
            PowerPointShape duplicate = reopened.DuplicateShape(original);
            reopened.AddRectangle(OfficeLength.Points(20), OfficeLength.Points(0),
                OfficeLength.Points(10), OfficeLength.Points(10), "Added shape");
            PowerPointTextBox text = reopened.AddTextBox("Added text");
            reopened.AddConnector(OfficeLength.Points(0), OfficeLength.Points(0),
                OfficeLength.Points(50), OfficeLength.Points(50), PowerPointConnectorKind.Straight);
            reopened.AddImage(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Images", "BackgroundImage.png"));
            reopened.AddTable(1, 1, new PowerPointLayoutBox(OfficeLength.Points(40), OfficeLength.Points(20),
                OfficeLength.Points(90), OfficeLength.Points(40)));
            reopened.AddChart();
            PowerPointSmartArt diagram = reopened.AddSmartArt(PowerPointSmartArtType.BasicProcess, new[] { "Original" });
            diagram.SetNodeText(0, "Edited");
            Assert.Equal("Edited", diagram.GetNodeText(0));
            Assert.False(loaded.IsSdkLoaded);

            using var saved = PresentationDocument.Open(new MemoryStream(loaded.ToBytes(), writable: false), false);
            ShapeTree treeAfter = saved.PresentationPart!.SlideParts.Single().Slide.CommonSlideData!.ShapeTree!;
            Assert.Equal(new[] { original.Name, duplicate.Name, "Added shape", text.Name }, treeAfter.Elements<Shape>()
                .Select(shape => shape.NonVisualShapeProperties!.NonVisualDrawingProperties!.Name!.Value));
            Assert.Single(treeAfter.Elements<ConnectionShape>());
            Assert.Single(treeAfter.Elements<Picture>());
            Assert.Equal(3, treeAfter.Elements<GraphicFrame>().Count());
            OpenXmlElement tail = treeAfter.LastChild!;
            Assert.Equal(wrapExtension ? "AlternateContent" : "extLst", tail.LocalName);
            Assert.Contains("Not a drawing child", tail.OuterXml, StringComparison.Ordinal);
        }

        [Fact]
        public void MediaAuthoringAndShapeRemovalKeepTheSlideExtensionListLast() {
            byte[] authored;
            using (var presentation = PowerPointDocument.Create()) {
                PowerPointSlide slide = presentation.AddSlide();
                slide.AddRectangle(OfficeLength.Points(0), OfficeLength.Points(0),
                    OfficeLength.Points(10), OfficeLength.Points(10), "Remove this");
                slide.AddRectangle(OfficeLength.Points(20), OfficeLength.Points(0),
                    OfficeLength.Points(10), OfficeLength.Points(10), "Keep this");
                var sdkSlide = presentation.OpenXmlDocument.PresentationPart!.SlideParts.Single().Slide;
                sdkSlide.CommonSlideData!.ShapeTree!.AppendChild(new ExtensionListWithModification());
                sdkSlide.Timing = new Timing(new ExtensionListWithModification());
                authored = presentation.ToBytes();
            }

            using var loaded = PowerPointDocument.Load(new MemoryStream(authored, writable: false));
            PowerPointSlide reopened = Assert.Single(loaded.Slides);
            reopened.AddLinkedAudio(new Uri("https://example.org/extension-boundary.mp3"));
            reopened.RemoveShape(reopened.Shapes[0]);
            Assert.False(loaded.IsSdkLoaded);

            using var saved = PresentationDocument.Open(new MemoryStream(loaded.ToBytes(), writable: false), false);
            var savedSlide = saved.PresentationPart!.SlideParts.Single().Slide;
            ShapeTree tree = savedSlide.CommonSlideData!.ShapeTree!;
            Assert.Equal("Keep this", Assert.Single(tree.Elements<Shape>()).NonVisualShapeProperties!.NonVisualDrawingProperties!.Name!.Value);
            Assert.Single(tree.Elements<Picture>());
            Assert.IsType<ExtensionListWithModification>(tree.LastChild);
            Assert.IsType<ExtensionListWithModification>(savedSlide.Timing!.LastChild);
            Assert.NotNull(savedSlide.Timing.GetFirstChild<TimeNodeList>());
        }

        [Fact]
        public void DuplicateGroupShape_AssignsUniqueNonVisualMetadata() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            try {
                using PowerPointDocument presentation = PowerPointDocument.Create(filePath);
                PowerPointSlide slide = presentation.AddSlide();
                slide.AddRectangle(OfficeIMO.OfficeLength.Emus(0), OfficeIMO.OfficeLength.Emus(0), OfficeIMO.OfficeLength.Emus(1000), OfficeIMO.OfficeLength.Emus(1000));
                slide.AddRectangle(OfficeIMO.OfficeLength.Emus(1500), OfficeIMO.OfficeLength.Emus(0), OfficeIMO.OfficeLength.Emus(1000), OfficeIMO.OfficeLength.Emus(1000));

                PowerPointGroupShape group = slide.GroupShapes(slide.Shapes);
                PowerPointGroupShape duplicate = Assert.IsType<PowerPointGroupShape>(slide.DuplicateShape(group, OfficeIMO.OfficeLength.Emus(500), OfficeIMO.OfficeLength.Emus(500)));

                Assert.NotEqual(group.Name, duplicate.Name);
                presentation.Save();
            } finally {
                if (File.Exists(filePath)) {
                    using PresentationDocument document = PresentationDocument.Open(filePath, false);
                    var nonVisualProps = document.PresentationPart!.SlideParts.First().Slide
                        .Descendants<NonVisualDrawingProperties>()
                        .ToList();

                    Assert.Equal(nonVisualProps.Count, nonVisualProps.Select(property => property.Id?.Value).Distinct().Count());
                    Assert.Equal(nonVisualProps.Count, nonVisualProps.Select(property => property.Name?.Value).Distinct().Count());
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void DuplicatingAnIncompleteGroupKeepsTheNextDrawingIdUnique() {
            using var source = PowerPointDocument.Create();
            PowerPointSlide original = source.AddSlide();
            original.AddShape(OfficePresetShapeType.Rectangle);
            original.AddShape(OfficePresetShapeType.Rectangle);
            original.GroupShapes(original.Shapes);
            string name = original.PartRef.Name;
            using var input = new MemoryStream(source.ToBytes(), writable: false);
            using OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Open(input, leaveOpen: true);
            XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
            XDocument markup = XDocument.Parse(Encoding.UTF8.GetString(package.ReadPartBytes(name)));
            markup.Descendants(p + "grpSp").Single().Element(p + "nvGrpSpPr")!.Remove();
            byte[] slideBytes = Encoding.UTF8.GetBytes(markup.ToString(SaveOptions.DisableFormatting));
            package.ReplacePart(name, slideBytes, slideBytes.Length);
            using var edited = new MemoryStream();
            package.Save(edited);
            edited.Position = 0;
            using PowerPointDocument reopened = PowerPointDocument.Load(edited);
            PowerPointSlide slide = Assert.Single(reopened.Slides);

            var copy = Assert.IsType<PowerPointGroupShape>(slide.DuplicateShape(Assert.Single(slide.Shapes)));
            PowerPointAutoShape next = slide.AddShape(OfficePresetShapeType.Rectangle);

            Assert.DoesNotContain(slide.GetGroupChildren(copy), member => member.Id == next.Id);
            Assert.False(reopened.IsSdkLoaded);
            using OfficeOpcEditablePackage saved = OfficeOpcEditablePackage.Open(new MemoryStream(reopened.ToBytes(), writable: false));
            var ids = XDocument.Parse(Encoding.UTF8.GetString(saved.ReadPartBytes(name)))
                .Descendants(p + "cNvPr").Select(node => (string?)node.Attribute("id")).ToArray();
            Assert.Equal(ids.Length, ids.Distinct(StringComparer.Ordinal).Count());
        }

        [Fact]
        public void DuplicateGroupKeepsMatchingShapeMarkupInsideExtensions() {
            using var source = PowerPointDocument.Create();
            PowerPointSlide slide = source.AddSlide();
            slide.AddShape(OfficePresetShapeType.Rectangle);
            slide.AddShape(OfficePresetShapeType.Ellipse);
            slide.GroupShapes(slide.Shapes);
            XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
            XNamespace ignored = "urn:officeimo:test:shape-copy";
            using var input = new MemoryStream(source.ToBytes());
            using OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Open(input, leaveOpen: true);
            const string slidePart = "/ppt/slides/slide1.xml";
            XDocument slideMarkup = XDocument.Parse(Encoding.UTF8.GetString(package.ReadPartBytes(slidePart)));
            slideMarkup.Descendants(p + "grpSp").Single().Add(new XElement(p + "extLst",
                new XElement(p + "ext", new XAttribute("uri", "{543D527F-FF81-4FD8-AC94-5833C766C5B9}"),
                    new XElement(ignored + "value", new XElement(p + "sp", new XElement(p + "nvSpPr",
                        new XElement(p + "cNvPr", new XAttribute("id", 2), new XAttribute("name", "Preserved extension"))))))));
            byte[] xml = Encoding.UTF8.GetBytes(slideMarkup.ToString(SaveOptions.DisableFormatting));
            package.ReplacePart(slidePart, xml, xml.Length);
            using var edited = new MemoryStream();
            package.Save(edited);
            edited.Position = 0;

            using var document = PowerPointDocument.Load(edited);
            PowerPointSlide loaded = document.Slides.Single();
            PowerPointGroupShape original = Assert.IsType<PowerPointGroupShape>(Assert.Single(loaded.Shapes));
            var duplicate = Assert.IsType<PowerPointGroupShape>(loaded.DuplicateShape(original, OfficeLength.Emus(10)));
            byte[] saved = document.ToBytes();

            Assert.NotEqual(original.Id, duplicate.Id);
            Assert.False(document.IsSdkLoaded);
            using OfficeOpcEditablePackage result = OfficeOpcEditablePackage.Open(new MemoryStream(saved));
            XDocument savedSlide = XDocument.Parse(Encoding.UTF8.GetString(result.ReadPartBytes(slidePart)));
            XElement[] preserved = savedSlide.Descendants(ignored + "value").Select(element => element.Descendants(p + "cNvPr").Single()).ToArray();
            Assert.Equal(2, preserved.Length);
            Assert.All(preserved, element => {
                Assert.Equal("2", (string?)element.Attribute("id"));
                Assert.Equal("Preserved extension", (string?)element.Attribute("name"));
            });
        }

        [Fact]
        public void DuplicateAfterUngroupKeepsCompatibilityBindingsWhenSaved() {
            using var source = PowerPointDocument.Create();
            PowerPointSlide slide = source.AddSlide();
            slide.AddShape(OfficePresetShapeType.Rectangle, name: "Carried");
            slide.AddShape(OfficePresetShapeType.Ellipse);
            slide.GroupShapes(slide.Shapes);

            XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
            XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
            XNamespace feature = "urn:officeimo:test:carried-copy";
            using var input = new MemoryStream(source.ToBytes());
            using OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Open(input, leaveOpen: true);
            const string slidePart = "/ppt/slides/slide1.xml";
            XDocument markup = XDocument.Parse(Encoding.UTF8.GetString(package.ReadPartBytes(slidePart)));
            XElement group = markup.Descendants(p + "grpSp").Single();
            group.SetAttributeValue(XNamespace.Xmlns + "feature", feature.NamespaceName);
            group.Elements(p + "sp").First().Add(new XElement(mc + "AlternateContent",
                new XElement(mc + "Choice", new XAttribute("Requires", "feature"), new XElement(p + "extLst")),
                new XElement(mc + "Fallback")));
            byte[] xml = Encoding.UTF8.GetBytes(markup.ToString(SaveOptions.DisableFormatting));
            package.ReplacePart(slidePart, xml, xml.Length);
            using var edited = new MemoryStream();
            package.Save(edited);
            edited.Position = 0;

            using var document = PowerPointDocument.Load(edited);
            PowerPointSlide loaded = document.Slides.Single();
            loaded.UngroupShape(Assert.IsType<PowerPointGroupShape>(Assert.Single(loaded.Shapes)));
            loaded.DuplicateShape(loaded.GetShapeByName("Carried")!);
            byte[] saved = document.ToBytes();

            Assert.False(document.IsSdkLoaded);
            using OfficeOpcEditablePackage result = OfficeOpcEditablePackage.Open(new MemoryStream(saved));
            XDocument after = XDocument.Parse(Encoding.UTF8.GetString(result.ReadPartBytes(slidePart)));
            XElement[] choices = after.Descendants(mc + "Choice").ToArray();
            Assert.Equal(2, choices.Length);
            Assert.All(choices, choice => Assert.Equal(feature, choice.GetNamespaceOfPrefix("feature")));
        }

        [Fact]
        public void DuplicatesReadOnlyShapeMarkupWithoutEditingTheSource() {
            using var source = PowerPointDocument.Create();
            source.AddSlide().AddTextBox("Copy me");
            byte[] bytes = source.ToBytes();
            using var input = new MemoryStream(bytes, writable: false);
            using var presentation = PowerPointDocument.Load(input, new PowerPointLoadOptions { AccessMode = DocumentAccessMode.ReadOnly });
            PowerPointSlide slide = Assert.Single(presentation.Slides);
            PowerPointShape original = Assert.Single(slide.Shapes);

            PowerPointShape duplicate = slide.DuplicateShape(original, OfficeLength.Points(10));

            Assert.NotEqual(original.Id, duplicate.Id);
            Assert.False(presentation.IsSdkLoaded);
            using var output = PresentationDocument.Open(new MemoryStream(presentation.ToBytes(), writable: false), false);
            Assert.Equal(2, output.PresentationPart!.SlideParts.Single().Slide.CommonSlideData!.ShapeTree!.Elements<Shape>().Count());
            Assert.Equal(bytes, input.ToArray());
        }

        [Fact]
        public void RejectsOverlyDeepDrawingCopiesBeforeChangingTheSlide() {
            using var source = PowerPointDocument.Create();
            source.AddSlide().AddTextBox("Deep extension");
            const string name = "/ppt/slides/slide1.xml";
            XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
            XNamespace vendor = "urn:officeimo:fixture:depth";
            using var package = OfficeOpcEditablePackage.Open(new MemoryStream(source.ToBytes(), writable: false));
            XDocument sourceXml = XDocument.Parse(Encoding.UTF8.GetString(package.ReadPartBytes(name)));
            var root = new XElement(vendor + "data");
            XElement content = root;
            for (int depth = 0; depth < 130; depth++) {
                var child = new XElement(vendor + "level");
                content.Add(child);
                content = child;
            }
            sourceXml.Descendants(p + "sp").Single().Add(
                new XElement(p + "extLst", new XElement(p + "ext", new XAttribute("uri", vendor.NamespaceName), root)));
            byte[] markup = Encoding.UTF8.GetBytes(sourceXml.ToString(SaveOptions.DisableFormatting));
            package.ReplacePart(name, markup, markup.Length);
            using var fixture = new MemoryStream();
            package.Save(fixture);
            fixture.Position = 0;
            using var presentation = PowerPointDocument.Load(fixture);
            PowerPointSlide slide = Assert.Single(presentation.Slides);
            PowerPointShape original = Assert.Single(slide.Shapes);

            Assert.Throws<InvalidDataException>(() => slide.DuplicateShape(original));

            Assert.Same(original, Assert.Single(slide.Shapes));
            Assert.False(presentation.IsSdkLoaded);
        }

        [Fact]
        public void DuplicatingAChartCopiesOpaquePayloadsWithoutOpeningTheSdk() {
            const string vendor = "urn:officeimo:fixture:chart-binary";
            const string reference = "rIdVendor";
            const string payload = "/vendor/chart-attachment.dat";
            byte[] originalPayload = { 17, 37, 71 };
            using var source = PowerPointDocument.Create();
            PowerPointSlide authored = source.AddSlide();
            authored.AddChart();
            const string chartType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "chart";
            string originalChart = authored.PartRef.RelatedPart(chartType).Name;
            using var package = OfficeOpcEditablePackage.Open(new MemoryStream(source.ToBytes(), writable: false));
            package.CreateBinaryPart(payload, "application/octet-stream", originalPayload);
            package.AddRelationship(originalChart, vendor, payload, id: reference);
            using var fixture = new MemoryStream();
            package.Save(fixture);
            fixture.Position = 0;

            using var presentation = PowerPointDocument.Load(fixture);
            PowerPointSlide slide = Assert.Single(presentation.Slides);
            slide.DuplicateShape(Assert.Single(slide.Charts));
            using var output = OfficeOpcPackage.Open(new MemoryStream(presentation.ToBytes(), writable: false));

            var charts = output.GetRelationships(slide.PackagePartName).Where(link => link.Type == chartType).ToArray();
            Assert.Equal(2, charts.Length);
            Assert.Equal(payload, Assert.Single(output.GetRelationships(originalChart), link => link.Type == vendor).TargetPartName);
            var duplicate = Assert.Single(charts, link => link.TargetPartName != originalChart);
            var attachment = Assert.Single(output.GetRelationships(duplicate.TargetPartName), link => link.Type == vendor);
            Assert.Equal(reference, attachment.Id);
            Assert.NotEqual(payload, attachment.TargetPartName);
            using OfficePooledBytes copied = output.ReadPart(attachment.TargetPartName!);
            Assert.Equal(originalPayload, copied.Array.AsSpan(0, copied.Length).ToArray());
            Assert.False(presentation.IsSdkLoaded);
        }

        [Fact]
        public void DuplicateChart_CreatesIndependentChartPart() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointChart original = slide.AddChart();
                    PowerPointChart duplicate = Assert.IsType<PowerPointChart>(slide.DuplicateShape(original, OfficeIMO.OfficeLength.Emus(250000), OfficeIMO.OfficeLength.Emus(0)));

                    duplicate.UpdateData(new PowerPointChartData(
                        new[] { "Jan", "Feb" },
                        new[] { new PowerPointChartSeries("Duplicate", new[] { 10d, 20d }) }));

                    Assert.False(presentation.IsSdkLoaded);
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    SlidePart slidePart = document.PresentationPart!.SlideParts.First();
                    GraphicFrame[] chartFrames = slidePart.Slide.CommonSlideData!.ShapeTree!
                        .Elements<GraphicFrame>()
                        .Where(frame => frame.Graphic?.GraphicData?.GetFirstChild<ChartReference>() != null)
                        .ToArray();

                    Assert.Equal(2, chartFrames.Length);

                    string[] relationshipIds = chartFrames
                        .Select(frame => frame.Graphic!.GraphicData!.GetFirstChild<ChartReference>()!.Id!.Value!)
                        .ToArray();
                    Assert.Equal(2, relationshipIds.Distinct(StringComparer.Ordinal).Count());

                    ChartPart originalChartPart = (ChartPart)slidePart.GetPartById(relationshipIds[0]);
                    ChartPart duplicateChartPart = (ChartPart)slidePart.GetPartById(relationshipIds[1]);

                    List<string> originalSeries = GetSeriesNames(originalChartPart);
                    List<string> duplicateSeries = GetSeriesNames(duplicateChartPart);

                    Assert.Equal(new[] { "Series 1", "Series 2", "Series 3" }, originalSeries);
                    Assert.Equal(new[] { "Duplicate" }, duplicateSeries);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        private static List<string> GetSeriesNames(ChartPart chartPart) {
            return chartPart.ChartSpace!.Descendants<SeriesText>()
                .Select(series => series.StringReference?.StringCache?.Elements<StringPoint>()
                    .Select(point => point.NumericValue?.Text)
                    .LastOrDefault(text => !string.IsNullOrWhiteSpace(text))
                    ?? series.InnerText)
                .Where(text => !string.IsNullOrWhiteSpace(text))
                .ToList();
        }
    }
}

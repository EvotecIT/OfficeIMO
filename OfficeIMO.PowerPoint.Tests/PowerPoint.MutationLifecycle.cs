using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenXml;
using System.Buffers;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests {
    public sealed class PowerPointMutationLifecycleTests {
        [Fact]
        public void RemovingShapeKeepsSharedLinkAndDetachedTextThroughLateSdkBinding() {
            using var source = PowerPointDocument.Create();
            PowerPointSlide initial = source.AddSlide();
            string expected = new('Q', 32781);
            PowerPointTextBox first = initial.AddTextBox(expected);
            var target = new Uri("https://example.test/shared");
            first.Hyperlink = target;
            initial.DuplicateShape(first);
            byte[] saved = source.ToBytes();
            using var storage = OfficeOpcEditablePackage.Open(new MemoryStream(saved, writable: false));
            Assert.True(storage.TryGetStoredLength("/ppt/slides/slide1.xml", out long sourceBufferLength));
            using var document = PowerPointDocument.Load(new MemoryStream(saved, writable: false));
            PowerPointSlide slide = Assert.Single(document.Slides);
            PowerPointTextBox removed = slide.TextBoxes.First();
            PowerPointTextBox retained = slide.TextBoxes.Last();
            PowerPointParagraph paragraph = Assert.Single(removed.Paragraphs);
            PowerPointTextRun run = Assert.Single(paragraph.Runs);

            slide.RemoveShape(removed);

            Assert.Same(retained, Assert.Single(slide.Shapes));
            Assert.Equal(target, retained.Hyperlink);
            Assert.False(document.IsSdkLoaded);
            _ = document.OpenXmlDocument;
            var borrowed = new List<byte[]>();
            try {
                // Reuse cleared buffers from the bucket that held the loaded slide's XML.
                for (int i = 0; i < 12; i++) {
                    byte[] buffer = ArrayPool<byte>.Shared.Rent(checked((int)sourceBufferLength));
                    borrowed.Add(buffer);
                    Array.Clear(buffer, 0, buffer.Length);
                }
                Assert.Equal(expected, removed.Text);
                Assert.Equal(expected, paragraph.Text);
                Assert.Equal(expected, run.Text);
                run.Text = "Detached edit";
                Assert.Equal("Detached edit", removed.Text);
                Assert.Equal(expected, retained.Text);
            } finally {
                foreach (byte[] buffer in borrowed) ArrayPool<byte>.Shared.Return(buffer);
            }
        }

        [Fact]
        public void RemovingTableShapeKeepsAnAlreadyHeldCellThroughLateSdkBinding() {
            using var presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointTable table = slide.AddTable(1, 1);
            PowerPointTableCell cell = table.GetCell(0, 0);
            cell.Text = "Detached cell";

            slide.RemoveShape(table);
            Assert.False(presentation.IsSdkLoaded);
            _ = presentation.OpenXmlDocument;
            Assert.Equal("Detached cell", cell.Text);
            Assert.Empty(slide.Shapes);
        }

        [Fact]
        public void RemovedLinkedOleShapeKeepsItsSdkMetadata() {
            using var source = PowerPointDocument.Create();
            source.AddSlide().AddLinkedOleObject(new Uri("https://example.test/ole.xlsx"), "Excel.Sheet.12");
            using var document = PowerPointDocument.Load(new MemoryStream(source.ToBytes()));
            PowerPointSlide slide = Assert.Single(document.Slides);
            PowerPointOleObject shape = Assert.Single(slide.OleObjects);

            slide.RemoveShape(shape);

            Assert.Empty(slide.Shapes);
            Assert.Equal("Excel.Sheet.12", shape.ProgId);
        }

        [Fact]
        public void RemovingPictureWithDependentPartRetainsExistingCascadeBehavior() {
            using var source = PowerPointDocument.Create();
            PowerPointSlide slide = source.AddSlide();
            using var png = new MemoryStream(Convert.FromBase64String(
                "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg=="));
            slide.AddImage(png, OfficeIMO.Drawing.OfficeImageFormat.Png);
            using var bytes = new MemoryStream(source.ToBytes());
            using OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Open(bytes, leaveOpen: true);
            string picturePart = package.PartNames.Single(name => name.StartsWith("/ppt/media/image", StringComparison.Ordinal));
            const string dependency = "/ppt/media/picture-data.bin";
            package.CreateBinaryPart(dependency, "application/octet-stream", new byte[] { 1, 2, 3 });
            package.AddRelationship(picturePart, "urn:test:picture-dependency", "picture-data.bin");
            using var input = new MemoryStream();
            package.Save(input);
            input.Position = 0;

            using var document = PowerPointDocument.Load(input);
            PowerPointSlide restored = Assert.Single(document.Slides);
            restored.RemoveShape(Assert.Single(restored.Images));

            using var saved = new MemoryStream(document.ToBytes());
            using OfficeOpcEditablePackage result = OfficeOpcEditablePackage.Open(saved);
            Assert.False(result.PartExists(picturePart));
            Assert.False(result.PartExists(OfficeOpcPartNames.GetRelationshipsPartName(picturePart)));
            Assert.False(result.PartExists(dependency));
        }

        [Fact]
        public void ShapeRemovalIgnoresDrawingIdsInsideExtensionsAndKeepsTheirRelationshipReferences() {
            using var source = PowerPointDocument.Create();
            PowerPointSlide slide = source.AddSlide();
            PowerPointTextBox removed = slide.AddTextBox("Remove");
            removed.Hyperlink = new Uri("https://example.test/extension-target");
            PowerPointTextBox retained = slide.AddTextBox("Keep");
            slide.AddClassicAnimation(retained, PowerPointClassicAnimationEffect.Fade);
            using var bytes = new MemoryStream(source.ToBytes());
            using OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Open(bytes, leaveOpen: true);
            const string part = "/ppt/slides/slide1.xml";
            XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            XNamespace fixture = "urn:test:shape-removal";
            XDocument xml = XDocument.Parse(Encoding.UTF8.GetString(package.ReadPartBytes(part)));
            XElement first = xml.Root!.Element(p + "cSld")!.Element(p + "spTree")!.Elements(p + "sp").First();
            XElement drawing = first.Element(p + "nvSpPr")!.Element(p + "cNvPr")!;
            string relationshipId = drawing.Element(a + "hlinkClick")!.Attribute(r + "id")!.Value;
            first.Add(new XElement(p + "extLst", new XElement(p + "ext", new XAttribute("uri", "{85B2D381-E619-4EC5-BB3C-6920645AFC71}"),
                new XElement(p + "cNvPr", new XAttribute("id", retained.Id!.Value), new XAttribute("name", "Producer drawing")))));
            xml.Root.Element(p + "extLst")!.Add(new XElement(p + "ext", new XAttribute("uri", "{97A1D84F-8286-4318-A98E-FA248367555C}"),
                new XElement(fixture + "reference", new XAttribute(r + "id", relationshipId))));
            byte[] modified = Encoding.UTF8.GetBytes(xml.ToString(SaveOptions.DisableFormatting));
            package.ReplacePart(part, modified, modified.Length);
            using var input = new MemoryStream();
            package.Save(input);
            input.Position = 0;

            using var restored = PowerPointDocument.Load(input);
            PowerPointSlide restoredSlide = Assert.Single(restored.Slides);
            restoredSlide.RemoveShape(restoredSlide.TextBoxes.First());
            Assert.Equal(retained.Id, Assert.Single(restoredSlide.ClassicAnimations).ShapeId);
            using var output = new MemoryStream(restored.ToBytes());
            Assert.False(restored.IsSdkLoaded);
            using OfficeOpcEditablePackage result = OfficeOpcEditablePackage.Open(output);
            string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(part);
            Assert.Equal("https://example.test/extension-target",
                XDocument.Parse(Encoding.UTF8.GetString(result.ReadPartBytes(relationshipsPart))).Root!.Elements()
                    .Single(edge => (string?)edge.Attribute("Id") == relationshipId).Attribute("Target")!.Value);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void RemovingOnlyCustomShowSlideRemovesShowAndActions(bool soundSharedWithRemovedSlide) {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide source = presentation.AddSlide();
            PowerPointAutoShape actionShape = source.AddRectangle(
                OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
            PowerPointSlide target = presentation.AddSlide();
            using (var sound = new MemoryStream(CreateWave(), writable: false)) {
                actionShape.SetClickSound(sound, "Removed show sound");
            }
            if (soundSharedWithRemovedSlide) {
                const string audioType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "audio";
                string audioPart = source.PartRef.RelatedPart(audioType).Name;
                presentation.EditablePackage!.AddRelationship(target.PartRef.Name, audioType, audioPart, id: "rIdSharedSoundFixture");
                presentation.InvalidatePackageRelationships();
            }
            PowerPointCustomShow show = presentation.AddCustomShow("Removed show", new[] { target });
            const int p = OfficeXmlNamespaces.PresentationML, a = OfficeXmlNamespaces.DrawingML;
            OfficeXmlNode action = actionShape.XmlElement.Child(p, "nvSpPr").Child(p, "cNvPr").Child(a, "hlinkClick");
            action.SetAttribute("action", "PPAction://CustomShow?id=" + show.Id + "&return=true");
            source.PartRef.MarkEdited();

            presentation.RemoveSlide(1);

            Assert.Empty(presentation.CustomShows);
            Assert.False(presentation.IsSdkLoaded);
            using var package = PresentationDocument.Open(new MemoryStream(presentation.ToBytes(), writable: false), false);
            SlidePart slidePart = Assert.Single(package.PresentationPart!.SlideParts);
            Assert.Empty(slidePart.Slide!.Descendants<A.HyperlinkOnClick>());
            Assert.Empty(slidePart.DataPartReferenceRelationships);
            Assert.Empty(package.DataParts);
            Assert.Empty(presentation.ValidateDocument());
        }

        [Fact]
        public void SlideRemovalPrunesAnInboundLinkSoundSharedWithTheRemovedSlide() {
            using var presentation = PowerPointDocument.Create();
            PowerPointSlide source = presentation.AddSlide();
            PowerPointSlide target = presentation.AddSlide();
            PowerPointTextBox linked = source.AddTextBox("Go to the removed slide");
            linked.SetHyperlink(target);
            using var sound = new MemoryStream(CreateWave(), writable: false);
            linked.SetClickSound(sound, "Link sound");
            const string type = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "audio";
            string audio = source.PartRef.RelatedPart(type).Name;
            OfficeOpcEditablePackage package = presentation.EditablePackage!;
            package.AddRelationship(target.PartRef.Name, type, audio, id: "rIdSharedSoundFixture");
            presentation.InvalidatePackageRelationships();

            presentation.RemoveSlide(1);

            Assert.False(presentation.IsSdkLoaded);
            Assert.False(package.PartExists(audio));
            Assert.Null(linked.GetClickSoundBytes());
        }

        [Fact]
        public void DuplicatingMutuallyLinkedSlideSharesExistingTargets() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide first = presentation.AddSlide();
            PowerPointTextRun firstRun = first.AddTextBox("Second")
                .Paragraphs.Single().Runs.Single();
            PowerPointSlide second = presentation.AddSlide();
            PowerPointTextRun secondRun = second.AddTextBox("First")
                .Paragraphs.Single().Runs.Single();
            firstRun.SetHyperlink(second);
            secondRun.SetHyperlink(first);

            PowerPointSlide duplicate = presentation.DuplicateSlide(0);

            Assert.Equal(3, presentation.Slides.Count);
            Assert.Equal(3, presentation.OpenXmlDocument.PresentationPart!
                .SlideParts.Count());
            A.HyperlinkOnClick duplicateLink = duplicate.SlidePart.Slide!
                .Descendants<A.HyperlinkOnClick>().Single();
            Assert.True(duplicate.SlidePart.TryGetPartById(
                duplicateLink.Id!.Value!, out OpenXmlPart? duplicateTarget));
            Assert.Same(second.SlidePart, duplicateTarget);
            A.HyperlinkOnClick secondLink = second.SlidePart.Slide!
                .Descendants<A.HyperlinkOnClick>().Single();
            Assert.True(second.SlidePart.TryGetPartById(
                secondLink.Id!.Value!, out OpenXmlPart? secondTarget));
            Assert.Same(first.SlidePart, secondTarget);
            Assert.Empty(presentation.ValidateDocument());
        }

        [Theory]
        [InlineData(false, false)]
        [InlineData(true, false)]
        [InlineData(true, true)]
        public void ImportingMutuallyLinkedSlidesImportsListedTargetsOnce(bool batch, bool sameDocument) {
            using PowerPointDocument source =
                PowerPointDocument.Create();
            PowerPointSlide first = source.AddSlide();
            PowerPointTextRun firstRun = first.AddTextBox("Second")
                .Paragraphs.Single().Runs.Single();
            PowerPointSlide second = source.AddSlide();
            PowerPointTextRun secondRun = second.AddTextBox("First")
                .Paragraphs.Single().Runs.Single();
            firstRun.SetHyperlink(second);
            secondRun.SetHyperlink(first);
            using PowerPointDocument target =
                PowerPointDocument.Create();

            PowerPointDocument destination = sameDocument ? source : target;
            int offset = destination.Slides.Count;
            PowerPointSlide importedFirst;
            if (batch) {
                var imported = destination.ImportSlides(source, new[] { 0, 1, 0 });
                Assert.Equal(2, imported.Count);
                importedFirst = imported[0];
                Assert.Same(destination.Slides[offset + 1], imported[1]);
            } else importedFirst = destination.ImportSlide(source, 0);

            Assert.False(source.IsSdkLoaded);
            Assert.False(destination.IsSdkLoaded);
            Assert.Equal(offset + 2, destination.Slides.Count);
            PowerPointSlide importedSecond = destination.Slides[offset + 1];
            A.HyperlinkOnClick firstLink = importedFirst.SlidePart.Slide!
                .Descendants<A.HyperlinkOnClick>().Single();
            A.HyperlinkOnClick secondLink = importedSecond.SlidePart.Slide!
                .Descendants<A.HyperlinkOnClick>().Single();
            Assert.True(importedFirst.SlidePart.TryGetPartById(
                firstLink.Id!.Value!, out OpenXmlPart? firstTarget));
            Assert.Same(importedSecond.SlidePart, firstTarget);
            Assert.True(importedSecond.SlidePart.TryGetPartById(
                secondLink.Id!.Value!, out OpenXmlPart? secondTarget));
            Assert.Same(importedFirst.SlidePart, secondTarget);
            Assert.Empty(destination.ValidateDocument());
            using var reopened = PowerPointDocument.Load(new MemoryStream(destination.ToBytes()));
            Assert.Empty(reopened.ValidateDocument());
            Assert.Equal(offset + 2, reopened.Slides.Count);
        }

        [Fact]
        public void ImportAndExportPreserveNotesAlongsideAudioRelationships() {
            using PowerPointDocument source =
                PowerPointDocument.Create();
            PowerPointSlide sourceSlide = source.AddSlide();
            using (var audio = new MemoryStream(CreateWave(),
                       writable: false)) {
                sourceSlide.AddAudio(audio, "audio/wav", ".wav");
            }
            sourceSlide.Notes.Text = "Media notes";
            using PowerPointDocument target =
                PowerPointDocument.Create();

            PowerPointSlide imported = target.ImportSlide(source, 0);

            Assert.Equal("Media notes", imported.Notes.Text);
            Assert.Single(imported.Media);
            Assert.Empty(target.ValidateDocument());

            using var exportedStream = new MemoryStream();
            source.ExportSlide(0, exportedStream);
            exportedStream.Position = 0;
            using PowerPointDocument exported =
                PowerPointDocument.Load(exportedStream);
            PowerPointSlide exportedSlide = Assert.Single(exported.Slides);
            Assert.Equal("Media notes", exportedSlide.Notes.Text);
            Assert.Single(exportedSlide.Media);
            Assert.Empty(exported.ValidateDocument());
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void RemovingSlideCleansLayoutAndSoundedInboundLinks(bool opaqueActions) {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide source = presentation.AddSlide(
                PowerPointSlideLayoutType.Title);
            PowerPointSlide target = presentation.AddSlide();
            PowerPointTextRun run = source.AddTextBox("Target")
                .Paragraphs.Single().Runs.Single();
            run.SetHyperlink(target);
            using (var sound = new MemoryStream(CreateWave(),
                       writable: false)) {
                run.SetClickSound(sound, "Removed target sound");
            }
            SlideLayoutPart layoutPart = source.SlidePart.SlideLayoutPart!;
            const string LayoutRelationshipId = "rIdSlideTarget";
            layoutPart.AddPart(target.SlidePart, LayoutRelationshipId);
            ShapeTree layoutShapes = layoutPart.SlideLayout!.CommonSlideData!.ShapeTree!;
            NonVisualDrawingProperties layoutProperties = opaqueActions
                ? layoutShapes.Elements<Shape>().First().NonVisualShapeProperties!.NonVisualDrawingProperties!
                : layoutShapes.GetFirstChild<NonVisualGroupShapeProperties>()!.GetFirstChild<NonVisualDrawingProperties>()!;
            layoutProperties.Append(new A.HyperlinkOnClick {
                Id = LayoutRelationshipId
            });
            string slideName = source.SlidePart.Uri.OriginalString;
            string layoutName = layoutPart.Uri.OriginalString;
            string targetName = target.SlidePart.Uri.OriginalString;
            byte[] fixture = presentation.ToBytes();
            if (opaqueActions) fixture = AddOpaqueInboundActions(fixture, layoutName);

            using var edited = PowerPointDocument.Load(new MemoryStream(fixture, writable: false));
            edited.RemoveSlide(1);
            Assert.False(edited.IsSdkLoaded);
            using var package = OfficeOpcEditablePackage.Open(new MemoryStream(edited.ToBytes(), writable: false));
            Assert.False(package.PartExists(targetName));
            Assert.DoesNotContain(package.PartNames, part => package.GetContentType(part)?.StartsWith("audio/", StringComparison.Ordinal) == true);
            OfficeXmlTree slide = package.GetXml(slideName);
            const int a = OfficeXmlNamespaces.DrawingML, p = OfficeXmlNamespaces.PresentationML;
            const int r = OfficeXmlNamespaces.Relationships, mc = OfficeXmlNamespaces.MarkupCompatibility;
            Assert.Empty(new OfficeXmlNode(slide, slide.Root).Descendants(a, "hlinkClick"));
            OfficeXmlTree layout = package.GetXml(layoutName);
            var root = new OfficeXmlNode(layout, layout.Root);
            Assert.Empty(root.ContentDescendants(a, "hlinkClick"));
            if (opaqueActions) {
                OfficeXmlNode extension = root.Child(p, "extLst").Child(p, "ext");
                Assert.Equal(LayoutRelationshipId, extension.Child(a, "hlinkClick").Attribute(r, "id"));
                OfficeXmlNode choice = root.Child(p, "cSld").Child(p, "spTree").Child(mc, "AlternateContent").Child(mc, "Choice");
                Assert.Equal(LayoutRelationshipId, Assert.Single(choice.Descendants(a, "hlinkClick")).Attribute(r, "id"));
                Assert.Empty(choice.Parent.Child(mc, "Fallback").Descendants(a, "hlinkClick"));
            }
            OfficeXmlTree relationships = package.GetRelationships(layoutName);
            Assert.DoesNotContain(new OfficeXmlNode(relationships, relationships.Root).Children(
                OfficeXmlNamespaces.PackageRelationships, "Relationship").ToList(), edge => edge.Attribute("Id") == LayoutRelationshipId);
            if (!opaqueActions) Assert.Empty(edited.ValidateDocument());

            static byte[] AddOpaqueInboundActions(byte[] bytes, string name) {
                using var input = OfficeOpcEditablePackage.Open(new MemoryStream(bytes, writable: false));
                OfficeXmlTree tree = input.GetXml(name);
                var layoutRoot = new OfficeXmlNode(tree, tree.Root);
                OfficeXmlNode shapeTree = layoutRoot.Child(p, "cSld").Child(p, "spTree");
                OfficeXmlNode action = Assert.Single(shapeTree.Descendants(a, "hlinkClick"));
                OfficeXmlNode shape = action.Parent.Parent.Parent;
                OfficeXmlNode alternate = shapeTree.CreateElement(mc, "AlternateContent");
                OfficeXmlNode choice = alternate.Append(alternate.CreateElement(mc, "Choice"));
                choice.SetAttribute(OfficeXmlNamespaces.Xmlns, "future", "urn:fixture:unsupported");
                choice.SetAttribute("Requires", "future");
                choice.Append(shape.Clone());
                alternate.Append(alternate.CreateElement(mc, "Fallback")).Append(shape.Clone());
                shapeTree.InsertBefore(alternate, shape);
                shape.Remove();
                OfficeXmlNode extensions = layoutRoot.Child(p, "extLst");
                if (extensions.IsNone) extensions = layoutRoot.Append(layoutRoot.CreateElement(p, "extLst"));
                OfficeXmlNode extension = extensions.Append(extensions.CreateElement(p, "ext"));
                extension.SetAttribute("uri", "urn:fixture:opaque-action");
                extension.Append(action.Clone());
                using var result = new MemoryStream();
                input.Save(result);
                return result.ToArray();
            }
        }

        [Fact]
        public void DuplicatedNotesBacklinkTargetsDuplicateSlide() {
            using var presentation = PowerPointDocument.Create();
            PowerPointSlide source = presentation.AddSlide();
            source.Notes.Text = "Duplicated notes";
            PowerPointPartRef sourceNotes = source.PartRef.RelatedPart(PowerPointPartRef.NotesSlideRelationshipType);
            const int p = OfficeXmlNamespaces.PresentationML;
            const int rel = OfficeXmlNamespaces.PackageRelationships;
            string oldId = sourceNotes.RelationshipIdOf(source.PartRef, PowerPointPartRef.SlideRelationshipType)!;
            OfficeXmlTree relationshipTree = presentation.EditablePackage!.GetRelationships(sourceNotes.Name);
            var relationships = new OfficeXmlNode(relationshipTree, relationshipTree.Root);
            OfficeXmlNode backlink = Assert.Single(relationships.Children(rel, "Relationship").ToList(),
                edge => edge.Attribute("Id") == oldId);
            const string backlinkId = "rIdCustomBacklink";
            backlink.SetAttribute("Id", backlinkId);
            sourceNotes.Root.Child(p, "cSld").Child(p, "spTree").Child(p, "nvGrpSpPr").Child(p, "cNvPr")
                .SetAttribute("name", backlinkId);
            sourceNotes.MarkEdited();

            PowerPointSlide duplicate = presentation.DuplicateSlide(0);

            PowerPointPartRef duplicateNotes = duplicate.PartRef.RelatedPart(PowerPointPartRef.NotesSlideRelationshipType);
            Assert.Equal(backlinkId, sourceNotes.RelationshipIdOf(source.PartRef, PowerPointPartRef.SlideRelationshipType));
            Assert.Equal(backlinkId, duplicateNotes.RelationshipIdOf(duplicate.PartRef, PowerPointPartRef.SlideRelationshipType));
            presentation.RemoveSlide(0);

            Assert.False(presentation.IsSdkLoaded);
            using var oracle = PresentationDocument.Open(new MemoryStream(presentation.ToBytes(), writable: false), false);
            SlidePart slide = Assert.Single(oracle.PresentationPart!.SlideParts);
            Assert.Same(slide, slide.NotesSlidePart!.SlidePart);
            Assert.Contains("Duplicated notes", slide.NotesSlidePart.NotesSlide!.InnerText);
            Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator().Validate(oracle));
        }

        [Fact]
        public void DuplicateSlideKeepsSharedSoundAndItsOwnComments() {
            using var presentation = PowerPointDocument.Create();
            PowerPointSlide original = presentation.AddSlide();
            byte[] wave = CreateWave();
            using (var sound = new MemoryStream(wave, writable: false)) {
                original.SetTransitionSound(sound, "Review signal", loop: true);
            }
            var author = new PowerPointCommentAuthor("Reviewer", "R");
            presentation.AddClassicComment(original, author, "Classic review");
            presentation.AddModernComment(original, author, "Modern review");

            PowerPointSlide duplicate = presentation.DuplicateSlide(0);
            presentation.RemoveSlide(0);
            byte[] saved = presentation.ToBytes();

            Assert.False(presentation.IsSdkLoaded);
            Assert.Same(duplicate, Assert.Single(presentation.Slides));
            using var reopened = PowerPointDocument.Load(new MemoryStream(saved, writable: false));
            PowerPointSlide copy = Assert.Single(reopened.Slides);
            Assert.Equal(wave, copy.GetTransitionSoundBytes());
            Assert.Equal("Review signal", copy.TransitionSoundName);
            Assert.True(copy.TransitionSoundLoops);
            Assert.Equal("Classic review", Assert.Single(reopened.GetClassicComments(copy)).Text);
            Assert.Equal("Modern review", Assert.Single(reopened.GetModernComments(copy)).Text);
        }

        [Fact]
        public void DuplicateSlideCopiesASharedChartWorkbookOnce() {
            using var presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointChart first = slide.AddChart();
            PowerPointChart second = slide.AddChart();
            const string type = PowerPointChartPart.PackageRelationshipType;
            string original = first.ChartPartRef.RelatedPart(type).Name;
            OfficeXmlTree rels = presentation.EditablePackage!.GetRelationships(second.ChartPartRef.Name);
            var root = new OfficeXmlNode(rels, rels.Root);
            OfficeXmlNode secondWorkbook = Assert.Single(root.Children(OfficeXmlNamespaces.PackageRelationships, "Relationship").ToList(),
                edge => edge.Attribute("Type") == type);
            secondWorkbook.SetAttribute("Target", original);
            second.ChartPartRef.MarkEdited();

            presentation.DuplicateSlide(0);
            byte[] saved = presentation.ToBytes();

            Assert.False(presentation.IsSdkLoaded);
            using var reopened = PowerPointDocument.Load(new MemoryStream(saved, writable: false));
            PowerPointPartRef[] workbooks = reopened.Slides[1].Charts.Select(chart => chart.ChartPartRef.RelatedPart(type)).ToArray();
            Assert.Equal(2, workbooks.Length);
            Assert.Equal(workbooks[0].Name, workbooks[1].Name);
            Assert.NotEqual(original, workbooks[0].Name);
        }

        [Fact]
        public void ShapeRemovalCleansClassicAnimationAndSound() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape shape = slide.AddRectangle(
                OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
            slide.AddClassicAnimation(shape,
                PowerPointClassicAnimationEffect.Fade);
            using (var sound = new MemoryStream(CreateWave(),
                       writable: false)) {
                slide.SetClassicAnimationSound(shape, sound,
                    "Removed animation");
            }

            shape.Remove();

            Assert.Empty(slide.Shapes);
            Assert.Empty(slide.ClassicAnimations);
            Assert.Null(slide.SlidePart.Slide!.Timing);
            Assert.Empty(slide.SlidePart.DataPartReferenceRelationships
                .OfType<AudioReferenceRelationship>());
            Assert.Empty(presentation.OpenXmlDocument.DataParts);
            Assert.Empty(presentation.ValidateDocument());
        }

        [Fact]
        public void ShapeRemovalCleansActionSoundMedia() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape shape = slide.AddRectangle(
                OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
            using (var sound = new MemoryStream(CreateWave(),
                       writable: false)) {
                shape.SetClickSound(sound, "Removed action sound");
            }

            shape.Remove();

            Assert.Empty(slide.SlidePart.DataPartReferenceRelationships);
            Assert.Empty(presentation.OpenXmlDocument.DataParts);
            Assert.Empty(presentation.ValidateDocument());
        }

        [Fact]
        public void ShapeRemovalIgnoresOrdinaryAttributesMatchingLayoutId() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            SlideLayoutPart layout = slide.SlidePart.SlideLayoutPart!;
            string layoutRelationshipId = slide.SlidePart.GetIdOfPart(layout);
            PowerPointAutoShape shape = slide.AddRectangle(
                OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
            shape.Name = layoutRelationshipId;

            shape.Remove();

            Assert.Same(layout, slide.SlidePart.SlideLayoutPart);
            Assert.Contains(slide.SlidePart.Parts, pair =>
                pair.RelationshipId == layoutRelationshipId
                && ReferenceEquals(pair.OpenXmlPart, layout));
            Assert.Empty(presentation.ValidateDocument());
        }

        [Fact]
        public void SharedMediaUpdateDetachesOnlyTheSelectedFrame() {
            byte[] original = CreateWave();
            byte[] replacement = (byte[])original.Clone();
            replacement[replacement.Length - 1] ^= 0x11;
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            using var input = new MemoryStream(original, writable: false);
            PowerPointMedia first = slide.AddAudio(input, "audio/wav",
                ".wav");
            first.Name = first.MediaReferenceId!;
            string originalName = first.Name!;
            PowerPointMedia second = Assert.IsType<PowerPointMedia>(
                first.Duplicate(offsetX: OfficeIMO.OfficeLength.Emus(1000000)));
            Assert.Equal(first.MediaReferenceId,
                second.MediaReferenceId);

            using var updated = new MemoryStream(replacement,
                writable: false);
            first.UpdateData(updated);

            Assert.False(presentation.IsSdkLoaded);
            Assert.Equal(replacement, first.GetData());
            Assert.Equal(original, second.GetData());
            Assert.NotEqual(first.MediaReferenceId,
                second.MediaReferenceId);
            Assert.Equal(originalName, first.Name);
            Assert.Equal(2, presentation.OpenXmlDocument.DataParts.Count());
            Assert.Empty(presentation.ValidateDocument());
        }

        [Fact]
        public void MediaUpdateDetachesFromMasterConsumer() {
            byte[] original = CreateWave();
            byte[] replacement = (byte[])original.Clone();
            replacement[replacement.Length - 1] ^= 0x22;
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            using var input = new MemoryStream(original, writable: false);
            PowerPointMedia frame = slide.AddAudio(input, "audio/wav", ".wav");
            string mediaId = frame.MediaReferenceId!;
            using var fixture = new MemoryStream();
            fixture.Write(presentation.ToBytes());
            fixture.Position = 0;
            const string MasterRelationshipId = "rIdMasterMedia";
            using (var package = PresentationDocument.Open(fixture, true)) {
                SlidePart source = Assert.Single(package.PresentationPart!.SlideParts);
                MediaDataPart shared = Assert.IsType<MediaDataPart>(source.DataPartReferenceRelationships.Single(
                    relationship => relationship.Id == mediaId).DataPart);
                SlideMasterPart master = source.SlideLayoutPart!.SlideMasterPart!;
                master.AddAudioReferenceRelationship(shared, MasterRelationshipId);
                master.SlideMaster!.CommonSlideData!.ShapeTree!.Append(CreateSoundedShape(
                    202U, "Master media consumer", MasterRelationshipId, "Shared master media"));
            }

            fixture.Position = 0;
            using var loaded = PowerPointDocument.Load(fixture);
            PowerPointMedia media = Assert.Single(loaded.Slides[0].Media);
            using var updated = new MemoryStream(replacement, writable: false);
            media.UpdateData(updated);

            Assert.Equal(replacement, media.GetData());
            byte[] saved = loaded.ToBytes();
            Assert.False(loaded.IsSdkLoaded);
            using var result = PresentationDocument.Open(new MemoryStream(saved, writable: false), false);
            SlideMasterPart checkedMaster = Assert.Single(result.PresentationPart!.SlideMasterParts);
            using Stream masterData = checkedMaster.DataPartReferenceRelationships.Single(
                relationship => relationship.Id == MasterRelationshipId).DataPart.GetStream(FileMode.Open, FileAccess.Read);
            using var copied = new MemoryStream();
            masterData.CopyTo(copied);
            Assert.Equal(original, copied.ToArray());
            Assert.Equal(2, result.DataParts.Count());
            Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator().Validate(result));
        }

        [Fact]
        public void ImportSlideClonesSharedMasterAndLayoutActionSound() {
            byte[] wave = CreateWave();
            using PowerPointDocument source =
                PowerPointDocument.Create();
            PowerPointSlide sourceSlide = source.AddSlide();
            SlideLayoutPart sourceLayout = sourceSlide.SlidePart
                .SlideLayoutPart!;
            sourceLayout.SlideLayout!.CommonSlideData!.Name =
                "Sounded import layout";
            SlideMasterPart sourceMaster = sourceLayout.SlideMasterPart!;
            MediaDataPart media = source.OpenXmlDocument
                .CreateMediaDataPart("audio/wav", ".wav");
            using (var input = new MemoryStream(wave, writable: false)) {
                media.FeedData(input);
            }
            AudioReferenceRelationship masterRelationship = sourceMaster
                .AddAudioReferenceRelationship(media, "rIdMasterSound");
            AudioReferenceRelationship layoutRelationship = sourceLayout
                .AddAudioReferenceRelationship(media, "rIdLayoutSound");
            sourceMaster.SlideMaster!.CommonSlideData!.ShapeTree!.Append(
                CreateSoundedShape(200U, "Master sound",
                    masterRelationship.Id, "Shared master sound"));
            sourceLayout.SlideLayout.CommonSlideData!.ShapeTree!.Append(
                CreateSoundedShape(201U, "Layout sound",
                    layoutRelationship.Id, "Shared layout sound"));
            sourceMaster.SlideMaster.Save();
            sourceLayout.SlideLayout.Save();
            using PowerPointDocument target =
                PowerPointDocument.Create();

            using var inputSource = PowerPointDocument.Load(new MemoryStream(source.ToBytes(), writable: false));
            target.ImportSlide(inputSource, 0);
            using var saved = PresentationDocument.Open(new MemoryStream(target.ToBytes(), writable: false), false);

            SlideLayoutPart importedLayout = Assert.Single(saved.PresentationPart!.SlideParts).SlideLayoutPart!;
            SlideMasterPart importedMaster = importedLayout
                .SlideMasterPart!;
            AudioReferenceRelationship importedMasterRelationship =
                Assert.Single(importedMaster.DataPartReferenceRelationships
                    .OfType<AudioReferenceRelationship>());
            AudioReferenceRelationship importedLayoutRelationship =
                Assert.Single(importedLayout.DataPartReferenceRelationships
                    .OfType<AudioReferenceRelationship>());
            Assert.Same(importedMasterRelationship.DataPart,
                importedLayoutRelationship.DataPart);
            Assert.Equal(importedMasterRelationship.Id, importedMaster
                .SlideMaster!.Descendants<A.HyperlinkSound>().Single()
                .Embed!.Value);
            Assert.Equal(importedLayoutRelationship.Id, importedLayout
                .SlideLayout!.Descendants<A.HyperlinkSound>().Single()
                .Embed!.Value);
            Assert.Single(saved.DataParts);
            using Stream importedData = importedMasterRelationship.DataPart
                .GetStream(FileMode.Open, FileAccess.Read);
            using var copied = new MemoryStream();
            importedData.CopyTo(copied);
            Assert.Equal(wave, copied.ToArray());
            Assert.Empty(target.ValidateDocument());
        }

        [Fact]
        public void FailedLinkedSlideImportLeavesDestinationUnchanged() {
            using PowerPointDocument source =
                PowerPointDocument.Create();
            PowerPointSlide first = source.AddSlide();
            PowerPointTextRun link = first.AddTextBox("Broken target")
                .Paragraphs.Single().Runs.Single();
            PowerPointSlide brokenTarget = source.AddSlide();
            link.SetHyperlink(brokenTarget);
            brokenTarget.SlidePart.DeletePart(
                brokenTarget.SlidePart.SlideLayoutPart!);
            using var targetSeed = PowerPointDocument.Create();
            using var target = PowerPointDocument.Load(new MemoryStream(targetSeed.ToBytes(), writable: false));
            byte[] original = target.ToBytes();
            using var input = PowerPointDocument.Load(new MemoryStream(source.ToBytes(), writable: false));

            Assert.Throws<InvalidOperationException>(() =>
                target.ImportSlide(input, 0));

            Assert.Empty(target.Slides);
            PowerPointUnchangedSaveTests.AssertSamePackage(original, original, target.ToBytes(), keptAsLoaded: false);
            Assert.Empty(target.ValidateDocument());
        }

        [Fact]
        public void RemovingClassicAnimationRejectsForeignShapeWithSameId() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide first = presentation.AddSlide();
            PowerPointAutoShape local = first.AddRectangle(
                OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
            first.AddClassicAnimation(local,
                PowerPointClassicAnimationEffect.Fade);
            PowerPointSlide second = presentation.AddSlide();
            PowerPointAutoShape foreign = second.AddRectangle(
                OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
            Assert.Equal(local.Id, foreign.Id);

            Assert.Throws<ArgumentException>(() =>
                first.RemoveClassicAnimation(foreign));

            Assert.Single(first.ClassicAnimations);
            Assert.Empty(second.ClassicAnimations);
        }

        [Fact]
        public void ClearingClassicAnimationsPreservesMediaTiming() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            using var audio = new MemoryStream(CreateWave(), writable: false);
            slide.AddAudio(audio, "audio/wav", ".wav");
            string originalTiming = slide.SlidePart.Slide!.Timing!.OuterXml;

            slide.ClearClassicAnimations();

            Assert.Equal(originalTiming,
                slide.SlidePart.Slide.Timing!.OuterXml);
            Assert.Single(slide.SlidePart.Slide.Timing.Descendants<Audio>());
            Assert.Empty(presentation.ValidateDocument());
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void ReadsClassicAnimationsIgnoringAdvancedEffectsInsideExtensions(bool keepAuthoredMetadata) {
            using var presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointTextBox target = slide.AddTextBox("Classic animation");
            slide.AddClassicAnimation(target, PowerPointClassicAnimationEffect.Fade, new PowerPointClassicAnimationOptions {
                Automatic = true, DelayMilliseconds = 400,
                BuildType = PowerPointClassicAnimationBuildType.ByLevel2Paragraph, Reverse = true, AnimateBackground = true
            });
            using var bytes = new MemoryStream(presentation.ToBytes());
            using OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Open(bytes, leaveOpen: true);
            XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
            XNamespace producer = "https://schemas.officeimo.net/powerpoint/2026/classic-animations";
            const string part = "/ppt/slides/slide1.xml";
            XDocument markup = XDocument.Parse(Encoding.UTF8.GetString(package.ReadPartBytes(part)));
            if (!keepAuthoredMetadata) markup.Root!.Element(p + "extLst")!.Elements(p + "ext")
                .Single(extension => extension.Element(producer + "classicAnimations") != null).Remove();
            markup.Root!.Element(p + "timing")!.Add(new XElement(p + "extLst",
                new XElement(p + "ext", new XAttribute("uri", "{436DBF58-C5C2-449F-93DA-8926A8FAB706}"),
                    new XElement(p + "animMotion", new XElement(p + "cBhvr",
                        new XElement(p + "tgtEl", new XElement(p + "spTgt", new XAttribute("spid", target.Id!.Value))))))));
            byte[] modified = Encoding.UTF8.GetBytes(markup.ToString(SaveOptions.DisableFormatting));
            package.ReplacePart(part, modified, modified.Length);
            using var input = new MemoryStream();
            package.Save(input);
            input.Position = 0;

            using var reloaded = PowerPointDocument.Load(input);
            PowerPointClassicAnimation animation = Assert.Single(reloaded.Slides.Single().ClassicAnimations);
            Assert.Equal(target.Id, animation.ShapeId);
            Assert.Equal(PowerPointClassicAnimationEffect.Fade, animation.Effect);
            Assert.Equal(PowerPointClassicAnimationBuildType.ByLevel2Paragraph, animation.BuildType);
            Assert.Equal(400, animation.DelayMilliseconds);
            Assert.True(animation.Automatic && animation.Reverse && animation.AnimateBackground);
            Assert.False(reloaded.IsSdkLoaded);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void NativeClassicBuildInferencePreservesSdkHandlingOfInvalidTokensAndComments(bool addComment) {
            using var source = PowerPointDocument.Create();
            PowerPointSlide slide = source.AddSlide();
            slide.AddClassicAnimation(slide.AddTextBox("Classic animation"), PowerPointClassicAnimationEffect.Fade);
            Slide root = slide.SlidePart.Slide!;
            root.SlideExtensionList!.Remove();
            BuildParagraph build = Assert.Single(root.Timing!.Descendants<BuildParagraph>());
            if (addComment) build.Parent!.Append(new OpenXmlMiscNode(XmlNodeType.Comment, "<!--producer notes-->"));
            else build.SetAttribute(new OpenXmlAttribute(string.Empty, "build", string.Empty, "unknown-build"));

            using var input = new MemoryStream(source.ToBytes());
            using var restored = PowerPointDocument.Load(input);
            PowerPointSlide restoredSlide = Assert.Single(restored.Slides);
            if (addComment) {
                Assert.Empty(restoredSlide.ClassicAnimations);
                Assert.False(restored.IsSdkLoaded);
            } else {
                Assert.Throws<FormatException>(() => _ = restoredSlide.ClassicAnimations);
                Assert.False(restored.IsSdkLoaded);
            }
        }

        [Fact]
        public void ClearingClassicAnimationsRemovesOnlyClassicMixedTiming() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape shape = slide.AddRectangle(
                OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
            slide.AddClassicAnimation(shape,
                PowerPointClassicAnimationEffect.Fade);
            using var audio = new MemoryStream(CreateWave(), writable: false);
            slide.AddAudio(audio, "audio/wav", ".wav");

            slide.ClearClassicAnimations();

            Assert.Empty(slide.ClassicAnimations);
            Assert.Empty(slide.SlidePart.Slide!.Timing!
                .Descendants<AnimateEffect>());
            Assert.Single(slide.SlidePart.Slide.Timing
                .Descendants<Audio>());
            Assert.Empty(presentation.ValidateDocument());
        }

        [Fact]
        public void ClearingClassicAnimationsKeepsOtherTypedActionsAttachedThroughSdkInterop() {
            using var presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            slide.AddClassicAnimation(slide.AddTextBox("Classic animation"), PowerPointClassicAnimationEffect.Fade);
            Timing timing = slide.SlidePart.Slide!.Timing!;
            CommonTimeNode root = timing.Descendants<CommonTimeNode>().First();
            AnimateColor otherAction = root.AppendChild(new AnimateColor());

            slide.ClearClassicAnimations();

            Assert.Same(otherAction, Assert.Single(slide.SlidePart.Slide.Timing!.Descendants<AnimateColor>()));
            Assert.Empty(slide.ClassicAnimations);
        }

        [Fact]
        public void AuthoringAndClearingClassicAnimationsAndSoundKeepsThePackageOwned() {
            using var presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointTextBox shape = slide.AddTextBox("Classic animation");
            slide.AddClassicAnimation(shape, PowerPointClassicAnimationEffect.Fade, new PowerPointClassicAnimationOptions {
                Automatic = true, DelayMilliseconds = 400, AfterEffect = PowerPointClassicAnimationAfterEffect.Dim,
                RawDimColor = 0xFF336699U
            });
            byte[] wave = CreateWave();
            using var audio = new MemoryStream(wave, writable: false);
            slide.SetClassicAnimationSound(shape, audio, "Narration", stopExistingSounds: true);
            using var bytes = new MemoryStream(presentation.ToBytes());
            Assert.False(presentation.IsSdkLoaded);

            using var restored = PowerPointDocument.Load(bytes);
            PowerPointSlide restoredSlide = Assert.Single(restored.Slides);
            PowerPointTextBox restoredShape = Assert.Single(restoredSlide.TextBoxes);
            PowerPointClassicAnimation animation = Assert.Single(restoredSlide.ClassicAnimations);
            Assert.True(animation.PlaysSound && animation.StopsSound);
            Assert.Equal(PowerPointClassicAnimationAfterEffect.Dim, animation.AfterEffect);
            Assert.Equal(wave, restoredSlide.GetClassicAnimationSoundBytes(restoredShape));
            restoredSlide.ClearClassicAnimations();
            Assert.Empty(restoredSlide.ClassicAnimations);
            using var cleared = new MemoryStream(restored.ToBytes());
            Assert.False(restored.IsSdkLoaded);
            using OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Open(cleared);
            Assert.DoesNotContain(package.PartNames, name => name.StartsWith("/media/", StringComparison.Ordinal));
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void ReplacingClassicTimingChecksForIdentifierExhaustionBeforeRemovingTheOldEffect(bool exhaustWithUnrelatedMedia) {
            using var document = PowerPointDocument.Create();
            PowerPointSlide slide = document.AddSlide();
            PowerPointTextBox shape = slide.AddTextBox("Classic animation");
            slide.AddClassicAnimation(shape, PowerPointClassicAnimationEffect.Fade);
            using var audio = new MemoryStream(CreateWave(), writable: false);
            slide.AddAudio(audio, "audio/wav", ".wav");
            Timing timing = slide.SlidePart.Slide!.Timing!;
            Audio retained = Assert.Single(timing.Descendants<Audio>());
            if (exhaustWithUnrelatedMedia) retained.CommonMediaNode!.CommonTimeNode!.Id = uint.MaxValue - 1;
            else Assert.Single(timing.Descendants<AnimateEffect>()).CommonBehavior!.CommonTimeNode!.Id = uint.MaxValue;
            string before = slide.SlidePart.Slide.OuterXml;

            if (exhaustWithUnrelatedMedia) {
                Assert.Throws<InvalidOperationException>(() => slide.SetClassicAnimationStopsSound(shape, true));
                Assert.Equal(before, slide.SlidePart.Slide.OuterXml);
            } else {
                slide.SetClassicAnimationStopsSound(shape, true);
                Assert.True(Assert.Single(slide.ClassicAnimations).StopsSound);
                Assert.Same(retained, Assert.Single(timing.Descendants<Audio>()));
            }
        }

        [Fact]
        public void RemovingOneClassicAnimationPreservesMixedMediaTiming() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape first = slide.AddRectangle(
                OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
            PowerPointAutoShape second = slide.AddRectangle(
                OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(700000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
            slide.AddClassicAnimation(first,
                PowerPointClassicAnimationEffect.Fade);
            slide.AddClassicAnimation(second,
                PowerPointClassicAnimationEffect.Wipe);
            using var audio = new MemoryStream(CreateWave(), writable: false);
            slide.AddAudio(audio, "audio/wav", ".wav");
            string mediaTiming = Assert.Single(slide.SlidePart.Slide!
                .Timing!.Descendants<Audio>()).OuterXml;

            Assert.True(slide.RemoveClassicAnimation(first));

            PowerPointClassicAnimation remaining = Assert.Single(
                slide.ClassicAnimations);
            Assert.Equal(second.Id, remaining.ShapeId);
            Assert.Single(slide.SlidePart.Slide.Timing!
                .Descendants<AnimateEffect>());
            Assert.Equal(mediaTiming, Assert.Single(slide.SlidePart.Slide
                .Timing.Descendants<Audio>()).OuterXml);
            Assert.Empty(presentation.ValidateDocument());
        }

        [Fact]
        public void RemovingClassicAnimationPreservesMatchingAdvancedEffect() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape shape = slide.AddRectangle(
                OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
            slide.AddClassicAnimation(shape,
                PowerPointClassicAnimationEffect.Fade);
            Timing timing = slide.SlidePart.Slide!.Timing!;
            AnimateEffect classicEffect = Assert.Single(
                timing.Descendants<AnimateEffect>());
            AnimateEffect advancedEffect = (AnimateEffect)
                classicEffect.CloneNode(true);
            foreach (CommonTimeNode timeNode in advancedEffect
                         .Descendants<CommonTimeNode>()) {
                if (timeNode.Id?.Value is uint id) timeNode.Id = id + 100U;
            }
            advancedEffect.CommonBehavior!.CommonTimeNode!.Duration = "777";
            var visibility = new SetBehavior(
                new CommonBehavior(
                    new CommonTimeNode {
                        Id = 250U,
                        Duration = "1",
                        Fill = TimeNodeFillValues.Hold
                    },
                    new TargetElement(new ShapeTarget {
                        ShapeId = shape.Id!.Value.ToString(
                            System.Globalization.CultureInfo.InvariantCulture)
                    }),
                    new AttributeNameList(new AttributeName(
                        "style.visibility"))),
                new ToVariantValue(new StringVariantValue {
                    Val = "visible"
                }));
            classicEffect.Parent!.InsertBefore(visibility, classicEffect);
            classicEffect.Parent.InsertBefore(
                (SetBehavior)visibility.CloneNode(true), classicEffect);
            classicEffect.Parent!.Append(advancedEffect);

            Assert.True(slide.RemoveClassicAnimation(shape));

            AnimateEffect remaining = Assert.Single(timing
                .Descendants<AnimateEffect>());
            Assert.Equal("777", remaining.CommonBehavior!
                .CommonTimeNode!.Duration!.Value);
            Assert.Empty(timing.Descendants<SetBehavior>());
            Assert.Empty(presentation.ValidateDocument());
        }

        [Fact]
        public void ReplacingRunHyperlinkPreservesSoundAndCleansOldTarget() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide source = presentation.AddSlide();
            PowerPointSlide target = presentation.AddSlide();
            PowerPointTextRun run = source.AddTextBox("Target")
                .Paragraphs.Single().Runs.Single();
            byte[] soundBytes = CreateWave();
            using (var sound = new MemoryStream(soundBytes,
                       writable: false)) {
                run.SetClickSound(sound, "Old link sound");
            }
            run.SetClickStopsSound(true);
            run.SetHyperlink("https://example.test/old");
            Assert.Single(source.SlidePart.HyperlinkRelationships);
            Assert.Single(presentation.OpenXmlDocument.DataParts);
            Assert.Equal("Old link sound", run.ClickSoundName);
            Assert.Equal(soundBytes, run.GetClickSoundBytes());

            run.SetHyperlink(target);

            Assert.Empty(source.SlidePart.HyperlinkRelationships);
            Assert.Single(source.SlidePart.DataPartReferenceRelationships);
            Assert.Single(presentation.OpenXmlDocument.DataParts);
            Assert.Equal("Old link sound", run.ClickSoundName);
            Assert.Equal(soundBytes, run.GetClickSoundBytes());
            Assert.True(run.ReadFixtureRunProperties()!
                .GetFirstChild<A.HyperlinkOnClick>()!.EndSound!.Value);
            Assert.Contains(source.SlidePart.Parts, pair => ReferenceEquals(
                pair.OpenXmlPart, target.SlidePart));

            run.ClearHyperlink();

            Assert.DoesNotContain(source.SlidePart.Parts, pair =>
                ReferenceEquals(pair.OpenXmlPart, target.SlidePart));
            Assert.Empty(source.SlidePart.DataPartReferenceRelationships);
            Assert.Empty(presentation.OpenXmlDocument.DataParts);
            Assert.Equal(2, presentation.Slides.Count);
            Assert.Empty(presentation.ValidateDocument());
        }

        [Fact]
        public void ClearingRunHyperlinkIgnoresShapeNameMatchingRelationshipId() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointTextRun run = slide.AddTextBox("Link")
                .Paragraphs.Single().Runs.Single();
            run.SetHyperlink("https://example.test/remove");
            string relationshipId = Assert.Single(slide.SlidePart
                .HyperlinkRelationships).Id;
            slide.AddRectangle(OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000))
                .Name = relationshipId;

            run.ClearHyperlink();

            Assert.Empty(slide.SlidePart.HyperlinkRelationships);
            Assert.Empty(presentation.ValidateDocument());
        }

        [Fact]
        public void ClearingShapeSoundIgnoresShapeNameMatchingRelationshipId() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape sounded = slide.AddRectangle(
                OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
            using (var sound = new MemoryStream(CreateWave(),
                       writable: false)) {
                sounded.SetClickSound(sound, "Remove sound");
            }
            string relationshipId = Assert.Single(slide.SlidePart
                .DataPartReferenceRelationships).Id;
            slide.AddRectangle(OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(700000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000))
                .Name = relationshipId;

            sounded.ClearClickSound();

            Assert.Empty(slide.SlidePart.DataPartReferenceRelationships);
            Assert.Empty(presentation.OpenXmlDocument.DataParts);
            Assert.Empty(presentation.ValidateDocument());
        }

        [Fact]
        public void FailedSoundIngestionDoesNotLeaveMediaParts() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape shape = slide.AddRectangle(
                OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
            PowerPointTextRun run = slide.AddTextBox("Sound")
                .Paragraphs.Single().Runs.Single();
            slide.AddClassicAnimation(shape,
                PowerPointClassicAnimationEffect.Fade);

            Assert.Throws<IOException>(() => slide.SetTransitionSound(
                new ThrowingReadStream(CreateWave(), 8), "Broken"));
            AssertNoAudioParts();
            Assert.Throws<IOException>(() => shape.SetClickSound(
                new ThrowingReadStream(CreateWave(), 8), "Broken"));
            AssertNoAudioParts();
            Assert.Throws<IOException>(() => run.SetClickSound(
                new ThrowingReadStream(CreateWave(), 8), "Broken"));
            AssertNoAudioParts();
            Assert.Throws<IOException>(() => slide.SetClassicAnimationSound(
                shape, new ThrowingReadStream(CreateWave(), 8), "Broken"));
            AssertNoAudioParts();

            void AssertNoAudioParts() {
                using var saved = PresentationDocument.Open(new MemoryStream(presentation.ToBytes()), false);
                Assert.Empty(saved.DataParts);
                Assert.Empty(Assert.Single(saved.PresentationPart!.SlideParts).DataPartReferenceRelationships
                    .OfType<AudioReferenceRelationship>());
            }
        }

        [Fact]
        public void InvalidClassicAnimationSoundTargetDoesNotCreateMediaPart() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape shape = slide.AddRectangle(
                OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
            using var sound = new MemoryStream(CreateWave(), writable: false);

            Assert.Throws<InvalidOperationException>(() =>
                slide.SetClassicAnimationSound(shape, sound, "No animation"));

            Assert.Empty(slide.SlidePart.DataPartReferenceRelationships);
            Assert.Empty(presentation.OpenXmlDocument.DataParts);
        }

        [Fact]
        public void FailedMediaReplacementPreservesExistingPayload() {
            byte[] original = CreateWave();
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            using var initial = new MemoryStream(original, writable: false);
            PowerPointMedia media = slide.AddAudio(initial, "audio/wav",
                ".wav");

            Assert.Throws<IOException>(() => media.UpdateData(
                new ThrowingReadStream(original.Concat(
                    new byte[] { 1, 2, 3 }).ToArray(), 9)));

            Assert.Equal(original, media.GetData());
            Assert.Single(presentation.OpenXmlDocument.DataParts);
            Assert.Empty(presentation.ValidateDocument());
        }

        private static Shape CreateSoundedShape(uint id, string name,
            string relationshipId, string soundName) {
            var properties = new NonVisualDrawingProperties {
                Id = id,
                Name = name
            };
            properties.Append(new A.HyperlinkOnClick(
                new A.HyperlinkSound {
                    Embed = relationshipId,
                    Name = soundName
                }) { Id = string.Empty });
            return new Shape(
                new NonVisualShapeProperties(properties,
                    new NonVisualShapeDrawingProperties(),
                    new ApplicationNonVisualDrawingProperties()),
                new ShapeProperties(
                    new A.Transform2D(
                        new A.Offset { X = 100000, Y = 100000 },
                        new A.Extents { Cx = 500000, Cy = 300000 }),
                    new A.PresetGeometry(new A.AdjustValueList()) {
                        Preset = A.ShapeTypeValues.Rectangle
                    }),
                new TextBody(new A.BodyProperties(), new A.ListStyle(),
                    new A.Paragraph(new A.EndParagraphRunProperties())));
        }

        private static byte[] CreateWave() => new byte[] {
            (byte)'R', (byte)'I', (byte)'F', (byte)'F',
            40, 0, 0, 0,
            (byte)'W', (byte)'A', (byte)'V', (byte)'E',
            (byte)'f', (byte)'m', (byte)'t', (byte)' ',
            16, 0, 0, 0,
            1, 0, 1, 0,
            0x40, 0x1F, 0, 0,
            0x40, 0x1F, 0, 0,
            1, 0, 8, 0,
            (byte)'d', (byte)'a', (byte)'t', (byte)'a',
            4, 0, 0, 0,
            0x80, 0x90, 0x70, 0x80
        };

        private sealed class ThrowingReadStream : Stream {
            private readonly byte[] _bytes;
            private readonly int _failAfter;
            private int _position;

            internal ThrowingReadStream(byte[] bytes, int failAfter) {
                _bytes = bytes;
                _failAfter = failAfter;
            }

            public override bool CanRead => true;
            public override bool CanSeek => false;
            public override bool CanWrite => false;
            public override long Length => throw new NotSupportedException();
            public override long Position {
                get => _position;
                set => throw new NotSupportedException();
            }

            public override int Read(byte[] buffer, int offset, int count) {
                if (_position >= _failAfter) {
                    throw new IOException("Injected read failure.");
                }
                int available = Math.Min(count,
                    Math.Min(_bytes.Length - _position,
                        _failAfter - _position));
                if (available <= 0) return 0;
                Buffer.BlockCopy(_bytes, _position, buffer, offset,
                    available);
                _position += available;
                return available;
            }

            public override void Flush() { }
            public override long Seek(long offset, SeekOrigin origin) =>
                throw new NotSupportedException();
            public override void SetLength(long value) =>
                throw new NotSupportedException();
            public override void Write(byte[] buffer, int offset,
                int count) => throw new NotSupportedException();
        }
    }
}

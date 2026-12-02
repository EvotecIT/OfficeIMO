using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Capabilities;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests {
    public partial class PowerPointLegacyPptInteractionTests {
        [Fact]
        public void NativeWriter_AuthorsAndProjectsShapeTextAndJumpInteractions() {
            var shapeUri = new Uri("https://example.com/shape");
            var textUri = new Uri("https://example.com/text?q=1");
            byte[] bytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
                PowerPointTextBox textBox = slide.AddTextBox("Visit OfficeIMO",                    global::OfficeIMO.OfficeLength.Emus(100000),global::OfficeIMO.OfficeLength.Emus(100000),global::OfficeIMO.OfficeLength.Emus(3000000),global::OfficeIMO.OfficeLength.Emus(500000));
                string textRelationship = slide.PartRef.AddExternalHyperlink(textUri);
                PowerPointPackageFixture.SetTextBody(textBox, new P.TextBody(
                    new A.BodyProperties(),
                    new A.ListStyle(),
                    new A.Paragraph(
                        new A.Run(new A.Text("Visit ")),
                        new A.Run(
                            new A.RunProperties(
                                new A.HyperlinkOnClick { Id = textRelationship }),
                            new A.Text("OfficeIMO")))));

                PowerPointAutoShape linkedShape = slide.AddRectangle(
                    OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(800000), OfficeIMO.OfficeLength.Emus(1200000), OfficeIMO.OfficeLength.Emus(500000));
                AddShapeHyperlink(slide, linkedShape, shapeUri,
                    mouseOver: true);
                PowerPointAutoShape actionShape = slide.AddEllipse(
                    OfficeIMO.OfficeLength.Emus(1600000), OfficeIMO.OfficeLength.Emus(800000), OfficeIMO.OfficeLength.Emus(1200000), OfficeIMO.OfficeLength.Emus(500000));
                AppendDrawingAction(actionShape, new A.HyperlinkOnClick {
                    Id = string.Empty,
                    Action = "ppaction://hlinkshowjump?jump=nextslide"
                });

                LegacyPptWritePreflightReport report = source.AnalyzeLegacyPptWrite();
                Assert.True(report.CanWrite, string.Join(Environment.NewLine, report.Findings));
                bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument legacy = LegacyPptDocument.Load(bytes);
            Assert.Equal(2, legacy.Hyperlinks.Count);
            Assert.Contains(legacy.Hyperlinks, hyperlink => hyperlink.Uri == textUri);
            Assert.Contains(legacy.Hyperlinks, hyperlink => hyperlink.Uri == shapeUri);
            LegacyPptSlide legacySlide = Assert.Single(legacy.Slides);
            LegacyPptShape legacyText = Assert.Single(legacySlide.Shapes,
                shape => shape.Text == "Visit OfficeIMO");
            LegacyPptTextInteraction textInteraction = Assert.Single(
                legacyText.TextBody.Interactions);
            Assert.Equal(6, textInteraction.Start);
            Assert.Equal(9, textInteraction.Length);
            Assert.Equal(LegacyPptInteractionTrigger.MouseClick,
                textInteraction.Interaction.Trigger);
            Assert.Equal(textUri, textInteraction.Interaction.Hyperlink!.Uri);
            LegacyPptInteraction hover = Assert.Single(legacySlide.Shapes
                .SelectMany(shape => shape.Interactions), interaction =>
                    interaction.Trigger == LegacyPptInteractionTrigger.MouseOver);
            Assert.Equal(shapeUri, hover.Hyperlink!.Uri);
            LegacyPptInteraction jump = Assert.Single(legacySlide.Shapes
                .SelectMany(shape => shape.Interactions), interaction =>
                    interaction.Action == LegacyPptInteractionAction.Jump);
            Assert.Equal(LegacyPptInteractionJump.NextSlide, jump.Jump);
            LegacyPptImportReport inventory = legacy.CreateImportReport();
            Assert.Equal(2, inventory.HyperlinkTargetCount);
            Assert.Equal(2, inventory.ShapeInteractionCount);
            Assert.Equal(1, inventory.TextInteractionCount);

            using var input = new MemoryStream(bytes, writable: false);
            using PowerPointDocument projected = PowerPointDocument.Load(input);
            PowerPointSlide projectedSlide = Assert.Single(projected.Slides);
            OpenXmlElement projectedHover = Assert.Single(PowerPointPackageFixture.ReadSlideMarkup(projectedSlide).Descendants(), element => element.LocalName == "hlinkHover");
            string hoverRelationshipId = projectedHover.GetAttribute("id",
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships").Value;
            PowerPointPackageFixture.InspectSlide(projectedSlide, savedPart =>
                Assert.Equal(shapeUri, savedPart.HyperlinkRelationships
                    .Single(relationship => relationship.Id == hoverRelationshipId).Uri));
            P.Shape projectedText = PowerPointPackageFixture.ReadSlideMarkup(projectedSlide).CommonSlideData!
                .ShapeTree!.Elements<P.Shape>().Single(shape =>
                    shape.TextBody?.InnerText == "Visit OfficeIMO");
            A.Run projectedRun = projectedText.TextBody!.Descendants<A.Run>()
                .Single(run => run.InnerText == "OfficeIMO");
            string textRelationshipId = projectedRun.RunProperties!
                .GetFirstChild<A.HyperlinkOnClick>()!.Id!.Value!;
            PowerPointPackageFixture.InspectSlide(projectedSlide, savedPart =>
                Assert.Equal(textUri, savedPart.HyperlinkRelationships
                    .Single(relationship => relationship.Id == textRelationshipId).Uri));
            PowerPointPackageFixture.InspectSlide(projectedSlide, savedPart =>
                Assert.Contains(savedPart.Slide.Descendants<A.HyperlinkOnClick>(),
                    action => action.Action?.Value
                        == "ppaction://hlinkshowjump?jump=nextslide"));
            Assert.Empty(projected.ValidateWithSchema());
        }

        [Fact]
        public void NativeWriter_BlocksTargetFrameWithoutBinaryBaseRepresentation() {
            using PowerPointDocument source = PowerPointDocument.Create();
            PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
            PowerPointTextBox textBox = slide.AddTextBox("Details");
            string relationship = slide.PartRef.AddExternalHyperlink(new Uri("https://example.com/details"));
            textBox.Paragraphs[0].Runs[0].EditFixtureRunProperties(properties =>
                properties.Append(new A.HyperlinkOnClick { Id = relationship, TargetFrame = "_blank" }));

            LegacyPptWritePreflightReport report = source.AnalyzeLegacyPptWrite();

            LegacyPptWriteFinding finding = Assert.Single(report.Findings,
                item => item.Code == "ppt-write-interaction");
            Assert.Equal(LegacyPptFeature.Hyperlinks, finding.Feature);
            Assert.Contains("target frames", finding.Description,
                StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void NativeWriter_AuthorsAndProjectsPpt9ScreenTip() {
            var target = new Uri("https://example.com/screen-tip");
            byte[] bytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
                PowerPointTextBox textBox = slide.AddTextBox("Details");
                textBox.Paragraphs.Single().Runs.Single().SetHyperlink(target,
                    "Open the detailed report");

                LegacyPptWritePreflightReport report = source.AnalyzeLegacyPptWrite();
                Assert.True(report.CanWrite, string.Join(Environment.NewLine, report.Findings));
                bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument legacy = LegacyPptDocument.Load(bytes);
            LegacyPptHyperlink hyperlink = Assert.Single(legacy.Hyperlinks);
            Assert.Equal(target, hyperlink.Uri);
            Assert.Equal("Open the detailed report", hyperlink.ScreenTip);
            Assert.Equal(0U, hyperlink.ExtensionFlags);
            LegacyPptImportReport inventory = legacy.CreateImportReport();
            Assert.Equal(1, inventory.HyperlinkScreenTipCount);
            Assert.Equal(0, inventory.HyperlinkExtensionFlagCount);

            using var input = new MemoryStream(bytes, writable: false);
            using PowerPointDocument projected = PowerPointDocument.Load(input);
            A.HyperlinkOnClick projectedLink = PowerPointPackageFixture.ReadSlideMarkup(projected.Slides[0])
                .Descendants<A.HyperlinkOnClick>().Single();
            Assert.Equal("Open the detailed report", projectedLink.Tooltip?.Value);
            Assert.Empty(projected.ValidateWithSchema());
        }

        [Fact]
        public void NativeWriter_KeepsDistinctScreenTipsForTheSameTarget() {
            var target = new Uri("https://example.com/shared-target");
            byte[] bytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
                AddShapeHyperlink(slide, slide.AddRectangle(
                    OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000)), target,
                    mouseOver: false, screenTip: "First tip");
                AddShapeHyperlink(slide, slide.AddRectangle(
                    OfficeIMO.OfficeLength.Emus(1200000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000)), target,
                    mouseOver: false, screenTip: "Second tip");
                Assert.True(source.AnalyzeLegacyPptWrite().CanWrite);
                bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument legacy = LegacyPptDocument.Load(bytes);
            Assert.Equal(2, legacy.Hyperlinks.Count);
            Assert.Equal(new[] { "First tip", "Second tip" }, legacy.Hyperlinks
                .Select(link => link.ScreenTip).OrderBy(value => value).ToArray());
        }

        [Fact]
        public void NativeWriter_BlocksDuplicateShapeInteractionTriggers() {
            using PowerPointDocument source = PowerPointDocument.Create();
            PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
            PowerPointAutoShape shape = slide.AddRectangle(
                OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
            var properties = GetDrawingProperties(shape);
            properties.Append(PowerPointPackageFixture.ReadNode(new A.HyperlinkOnClick {
                Id = slide.PartRef.AddExternalHyperlink(new Uri("https://example.com/first"))
            }));
            properties.Append(PowerPointPackageFixture.ReadNode(new A.HyperlinkOnClick {
                Id = slide.PartRef.AddExternalHyperlink(new Uri("https://example.com/second"))
            }));

            LegacyPptWriteFinding finding = Assert.Single(
                source.AnalyzeLegacyPptWrite().Findings,
                item => item.Code == "ppt-write-interaction");
            Assert.Contains("multiple", finding.Description,
                StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void NativeWriter_BlocksDuplicateTextInteractionTriggers() {
            using PowerPointDocument source = PowerPointDocument.Create();
            PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
            var run = Assert.Single(Assert.Single(slide.AddTextBox("Duplicate").Paragraphs).Runs);
            run.SetFixtureRunProperties(new A.RunProperties(
                new A.HyperlinkOnClick {
                    Id = slide.PartRef.AddExternalHyperlink(new Uri("https://example.com/first"))
                },
                new A.HyperlinkOnClick {
                    Id = slide.PartRef.AddExternalHyperlink(new Uri("https://example.com/second"))
                }));

            LegacyPptWriteFinding finding = Assert.Single(
                source.AnalyzeLegacyPptWrite().Findings,
                item => item.Code == "ppt-write-interaction");
            Assert.Contains("multiple", finding.Description,
                StringComparison.OrdinalIgnoreCase);
        }

        [Theory]
        [InlineData("nextslide", LegacyPptInteractionJump.NextSlide)]
        [InlineData("previousslide", LegacyPptInteractionJump.PreviousSlide)]
        [InlineData("firstslide", LegacyPptInteractionJump.FirstSlide)]
        [InlineData("lastslide", LegacyPptInteractionJump.LastSlide)]
        [InlineData("lastslideviewed", LegacyPptInteractionJump.LastViewedSlide)]
        [InlineData("endshow", LegacyPptInteractionJump.EndShow)]
        public void NativeWriter_AuthorsEveryBuiltInSlideShowJump(string actionName,
            object expected) {
            byte[] bytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                PowerPointAutoShape shape = source.AddSlide(PowerPointSlideLayoutType.Blank).AddRectangle(
                    OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
                AppendDrawingAction(shape, new A.HyperlinkOnClick {
                    Id = string.Empty,
                    Action = "ppaction://hlinkshowjump?jump=" + actionName
                });
                Assert.True(source.AnalyzeLegacyPptWrite().CanWrite);
                bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptInteraction interaction = Assert.Single(
                LegacyPptDocument.Load(bytes).Slides[0].Shapes[0].Interactions);
            Assert.Equal(LegacyPptInteractionAction.Jump, interaction.Action);
            Assert.Equal((LegacyPptInteractionJump)expected, interaction.Jump);
        }

        [Fact]
        public void NativeWriter_AuthorsTextMouseOverHyperlink() {
            var target = new Uri("https://example.com/text-hover");
            byte[] bytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
                PowerPointTextBox textBox = slide.AddTextBox("Hover");
                string relationship = slide.PartRef.AddExternalHyperlink(target);
                Assert.Single(Assert.Single(textBox.Paragraphs).Runs).EditFixtureRunProperties(properties =>
                    properties.Append(new A.HyperlinkOnMouseOver { Id = relationship }));
                Assert.True(source.AnalyzeLegacyPptWrite().CanWrite);
                bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptTextInteraction interaction = Assert.Single(
                LegacyPptDocument.Load(bytes).Slides[0].Shapes[0]
                    .TextBody.Interactions);
            Assert.Equal(LegacyPptInteractionTrigger.MouseOver,
                interaction.Interaction.Trigger);
            Assert.Equal(target, interaction.Interaction.Hyperlink!.Uri);
        }

        [Fact]
        public void ImportedHyperlink_UnrelatedGeometryEditPreservesRecordGraph() {
            byte[] sourceBytes;
            var target = new Uri("https://example.com/preserved");
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
                PowerPointAutoShape rectangle = slide.AddRectangle(
                    OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
                AddShapeHyperlink(slide, rectangle, target, mouseOver: false);
                sourceBytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument original = LegacyPptDocument.Load(sourceBytes);

            byte[] savedBytes;
            using (var input = new MemoryStream(sourceBytes, writable: false))
            using (PowerPointDocument imported = PowerPointDocument.Load(input)) {
                PowerPointShape linked = Assert.Single(imported.Slides[0].Shapes,
                    shape => shape.Hyperlink == target);
                linked.Left+= OfficeIMO.OfficeLength.Emus(250000);

                LegacyPptWritePreflightReport report = imported.AnalyzeLegacyPptWrite();
                Assert.Contains(report.Findings, finding =>
                    finding.Code == "ppt-write-preserved-external-link");
                Assert.False(report.CanWrite);
                Assert.Throws<NotSupportedException>(() =>
                    imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
                savedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt,
                        LossPolicy = OfficeConversionLossPolicy.Allow
                    });
            }

            LegacyPptDocument saved = LegacyPptDocument.Load(savedBytes);
            LegacyPptInteraction interaction = Assert.Single(
                Assert.Single(saved.Slides).Shapes.SelectMany(shape => shape.Interactions));
            Assert.Equal(target, interaction.Hyperlink!.Uri);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));
        }

        [Fact]
        public void ImportedHyperlink_NoOpSaveIsByteExact() {
            byte[] sourceBytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
                PowerPointAutoShape shape = slide.AddRectangle(
                    OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
                AddShapeHyperlink(slide, shape,
                    new Uri("https://example.com/no-op"), mouseOver: true);
                sourceBytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            byte[] savedBytes;
            using (var input = new MemoryStream(sourceBytes, writable: false))
            using (PowerPointDocument imported = PowerPointDocument.Load(input)) {
                LegacyPptWritePreflightReport report = imported
                    .AnalyzeLegacyPptWrite();
                Assert.False(report.CanWrite);
                Assert.Contains(report.Findings, finding =>
                    finding.Code == "ppt-write-preserved-external-link");
                Assert.Throws<NotSupportedException>(() =>
                    imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
                savedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt,
                        LossPolicy = OfficeConversionLossPolicy.Allow
                    });
            }

            Assert.Equal(sourceBytes, savedBytes);
        }

        [Fact]
        public void ImportedHyperlink_EditAndRemoveScreenTipAppendsPreservingRecords() {
            byte[] sourceBytes;
            var target = new Uri("https://example.com/edit-screen-tip");
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
                AddShapeHyperlink(slide, slide.AddRectangle(
                    OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000)), target,
                    mouseOver: false, screenTip: "Original tip");
                sourceBytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument original = LegacyPptDocument.Load(sourceBytes);

            byte[] editedBytes;
            using (var input = new MemoryStream(sourceBytes, writable: false))
            using (PowerPointDocument imported = PowerPointDocument.Load(input)) {
                PowerPointSlide importedSlide = imported.Slides[0];
                GetDrawingProperties(Assert.Single(importedSlide.Shapes))
                    .Child(OfficeXmlNamespaces.DrawingML, "hlinkClick").SetAttribute("tooltip", "Updated tip");
                importedSlide.PartRef.MarkEdited();
                LegacyPptWritePreflightReport report = imported.AnalyzeLegacyPptWrite();
                Assert.Contains(report.Findings, finding =>
                    finding.Code == "ppt-write-preserved-external-link");
                Assert.False(report.CanWrite);
                editedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt,
                        LossPolicy = OfficeConversionLossPolicy.Allow
                    });
            }
            LegacyPptDocument edited = LegacyPptDocument.Load(editedBytes);
            Assert.Equal("Updated tip", Assert.Single(edited.Slides[0].Shapes
                .SelectMany(shape => shape.Interactions)).Hyperlink!.ScreenTip);
            Assert.True(edited.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));

            byte[] removedBytes;
            using (var input = new MemoryStream(editedBytes, writable: false))
            using (PowerPointDocument imported = PowerPointDocument.Load(input)) {
                PowerPointSlide importedSlide = imported.Slides[0];
                GetDrawingProperties(Assert.Single(importedSlide.Shapes))
                    .Child(OfficeXmlNamespaces.DrawingML, "hlinkClick").SetAttribute("tooltip", null);
                importedSlide.PartRef.MarkEdited();
                Assert.False(imported.AnalyzeLegacyPptWrite().CanWrite);
                removedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt,
                        LossPolicy = OfficeConversionLossPolicy.Allow
                    });
            }
            LegacyPptDocument removed = LegacyPptDocument.Load(removedBytes);
            Assert.Null(Assert.Single(removed.Slides[0].Shapes
                .SelectMany(shape => shape.Interactions)).Hyperlink!.ScreenTip);
            Assert.True(removed.Package.DocumentStream.AsSpan(0,
                    edited.Package.DocumentStream.Length)
                .SequenceEqual(edited.Package.DocumentStream));
        }

        [Fact]
        public void ImportedShapeHyperlink_AddEditAndRemoveAppendPreservingRecords() {
            byte[] sourceBytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                source.AddSlide(PowerPointSlideLayoutType.Blank)
                    .AddRectangle(OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
                sourceBytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument original = LegacyPptDocument.Load(sourceBytes);
            var firstTarget = new Uri("https://example.com/first");

            byte[] addedBytes;
            using (var input = new MemoryStream(sourceBytes, writable: false))
            using (PowerPointDocument imported = PowerPointDocument.Load(input)) {
                PowerPointSlide slide = imported.Slides[0];
                AddShapeHyperlink(slide, Assert.Single(slide.Shapes), firstTarget,
                    mouseOver: false);
                LegacyPptWritePreflightReport report = imported.AnalyzeLegacyPptWrite();
                Assert.True(report.CanWrite, string.Join(Environment.NewLine, report.Findings));
                addedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument added = LegacyPptDocument.Load(addedBytes);
            Assert.Equal(firstTarget, Assert.Single(added.Slides[0].Shapes
                .SelectMany(shape => shape.Interactions)).Hyperlink!.Uri);
            Assert.True(added.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));

            var secondTarget = new Uri("https://example.com/second");
            byte[] editedBytes;
            using (var input = new MemoryStream(addedBytes, writable: false))
            using (PowerPointDocument imported = PowerPointDocument.Load(input)) {
                PowerPointSlide slide = imported.Slides[0];
                PowerPointShape shape = Assert.Single(slide.Shapes);
                var properties = GetDrawingProperties(shape);
                properties.RemoveChildren(OfficeXmlNamespaces.DrawingML, "hlinkClick");
                AddShapeHyperlink(slide, shape, secondTarget, mouseOver: false);
                Assert.False(imported.AnalyzeLegacyPptWrite().CanWrite);
                editedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt,
                        LossPolicy = OfficeConversionLossPolicy.Allow
                    });
            }
            LegacyPptDocument edited = LegacyPptDocument.Load(editedBytes);
            Assert.Equal(secondTarget, Assert.Single(edited.Slides[0].Shapes
                .SelectMany(shape => shape.Interactions)).Hyperlink!.Uri);
            Assert.True(edited.Package.DocumentStream.AsSpan(0,
                    added.Package.DocumentStream.Length)
                .SequenceEqual(added.Package.DocumentStream));

            byte[] removedBytes;
            using (var input = new MemoryStream(editedBytes, writable: false))
            using (PowerPointDocument imported = PowerPointDocument.Load(input)) {
                RemoveDrawingAction(Assert.Single(imported.Slides[0].Shapes));
                Assert.True(imported.AnalyzeLegacyPptWrite().CanWrite);
                removedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument removed = LegacyPptDocument.Load(removedBytes);
            Assert.Empty(removed.Slides[0].Shapes.SelectMany(shape => shape.Interactions));
            Assert.True(removed.Package.DocumentStream.AsSpan(0,
                    edited.Package.DocumentStream.Length)
                .SequenceEqual(edited.Package.DocumentStream));
        }

        [Fact]
        public void ImportedTextHyperlink_AddMoveAndRemoveAppendPreservingRecords() {
            byte[] sourceBytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                source.AddSlide(PowerPointSlideLayoutType.Blank)
                    .AddTextBox("Visit OfficeIMO");
                sourceBytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument original = LegacyPptDocument.Load(sourceBytes);

            byte[] addedBytes;
            using (var input = new MemoryStream(sourceBytes, writable: false))
            using (PowerPointDocument imported = PowerPointDocument.Load(input)) {
                PowerPointSlide slide = imported.Slides[0];
                PowerPointTextBox shape = GetOnlyTextShape(slide);
                string relationship = slide.PartRef.AddExternalHyperlink(new Uri("https://example.com/text-range"));
                SetLinkedText(shape, relationship, linkFirstRun: false);
                LegacyPptWritePreflightReport report = imported.AnalyzeLegacyPptWrite();
                Assert.True(report.CanWrite, string.Join(Environment.NewLine, report.Findings));
                addedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument added = LegacyPptDocument.Load(addedBytes);
            LegacyPptTextInteraction addedRange = Assert.Single(
                added.Slides[0].Shapes[0].TextBody.Interactions);
            Assert.Equal(6, addedRange.Start);
            Assert.Equal(9, addedRange.Length);
            Assert.True(added.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));

            byte[] movedBytes;
            using (var input = new MemoryStream(addedBytes, writable: false))
            using (PowerPointDocument imported = PowerPointDocument.Load(input)) {
                PowerPointTextBox shape = GetOnlyTextShape(imported.Slides[0]);
                string relationshipId = shape.BodyElement.ContentDescendants(OfficeXmlNamespaces.DrawingML, "hlinkClick")
                    .Single().Attribute(OfficeXmlNamespaces.Relationships, "id")!;
                SetLinkedText(shape, relationshipId, linkFirstRun: true);
                Assert.False(imported.AnalyzeLegacyPptWrite().CanWrite);
                movedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt,
                        LossPolicy = OfficeConversionLossPolicy.Allow
                    });
            }
            LegacyPptDocument moved = LegacyPptDocument.Load(movedBytes);
            LegacyPptTextInteraction movedRange = Assert.Single(
                moved.Slides[0].Shapes[0].TextBody.Interactions);
            Assert.Equal(0, movedRange.Start);
            Assert.Equal(6, movedRange.Length);
            Assert.True(moved.Package.DocumentStream.AsSpan(0,
                    added.Package.DocumentStream.Length)
                .SequenceEqual(added.Package.DocumentStream));

            byte[] removedBytes;
            using (var input = new MemoryStream(movedBytes, writable: false))
            using (PowerPointDocument imported = PowerPointDocument.Load(input)) {
                PowerPointTextBox textBox = GetOnlyTextShape(imported.Slides[0]);
                foreach (PowerPointTextRun run in textBox.Paragraphs.SelectMany(paragraph => paragraph.Runs)) {
                    run.EditFixtureRunProperties(properties => properties.RemoveAllChildren<A.HyperlinkOnClick>());
                }
                Assert.True(imported.AnalyzeLegacyPptWrite().CanWrite);
                removedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument removed = LegacyPptDocument.Load(removedBytes);
            Assert.Empty(removed.Slides[0].Shapes[0].TextBody.Interactions);
            Assert.True(removed.Package.DocumentStream.AsSpan(0,
                    moved.Package.DocumentStream.Length)
                .SequenceEqual(moved.Package.DocumentStream));
        }

        [Fact]
        public void ImportedPresentation_AppendedSlideCanCarryNativeHyperlink() {
            byte[] sourceBytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                source.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox("Existing");
                sourceBytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument original = LegacyPptDocument.Load(sourceBytes);
            var target = new Uri("https://example.com/appended-slide");

            byte[] savedBytes;
            using (var input = new MemoryStream(sourceBytes, writable: false))
            using (PowerPointDocument imported = PowerPointDocument.Load(input)) {
                PowerPointSlide added = imported.AddSlide(PowerPointSlideLayoutType.Blank);
                PowerPointAutoShape rectangle = added.AddRectangle(
                    OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
                AddShapeHyperlink(added, rectangle, target, mouseOver: false);
                LegacyPptWritePreflightReport report = imported.AnalyzeLegacyPptWrite();
                Assert.False(report.CanWrite);
                Assert.Contains(report.Findings, finding =>
                    finding.Code == "ppt-write-import-loss");
                Assert.Throws<NotSupportedException>(() =>
                    imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
                savedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt,
                        LossPolicy = OfficeConversionLossPolicy.Allow
                    });
            }

            LegacyPptDocument saved = LegacyPptDocument.Load(savedBytes);
            Assert.Equal(2, saved.Slides.Count);
            LegacyPptInteraction interaction = Assert.Single(saved.Slides[1].Shapes
                .SelectMany(shape => shape.Interactions));
            Assert.Equal(target, interaction.Hyperlink!.Uri);
            Assert.False(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));
        }

        private static void AddShapeHyperlink(PowerPointSlide slide,
            PowerPointShape shape, Uri uri, bool mouseOver,
            string? screenTip = null) {
            string relationship = slide.PartRef.AddExternalHyperlink(uri);
            AppendDrawingAction(shape, mouseOver
                ? new A.HyperlinkOnHover {
                    Id = relationship,
                    Tooltip = screenTip
                }
                : new A.HyperlinkOnClick {
                    Id = relationship,
                    Tooltip = screenTip
                });
        }

        private static OfficeXmlNode GetDrawingProperties(PowerPointShape shape) =>
            shape.NonVisualDrawingElement(create: false);

        private static void AppendDrawingAction(PowerPointShape shape, OpenXmlElement action) {
            GetDrawingProperties(shape).Append(PowerPointPackageFixture.ReadNode(action));
            shape.OwnerPartRef.MarkEdited();
        }

        private static void RemoveDrawingAction(PowerPointShape shape) {
            GetDrawingProperties(shape).RemoveChildren(OfficeXmlNamespaces.DrawingML, "hlinkClick");
            shape.OwnerPartRef.MarkEdited();
        }

        private static PowerPointTextBox GetOnlyTextShape(PowerPointSlide slide) =>
            slide.TextBoxes.Single(shape => shape.Text == "Visit OfficeIMO");

        private static void SetLinkedText(PowerPointTextBox box, string relationshipId,
            bool linkFirstRun) {
            A.Run first = new(new A.Text("Visit "));
            A.Run second = new(new A.Text("OfficeIMO"));
            (linkFirstRun ? first : second).RunProperties = new A.RunProperties(
                new A.HyperlinkOnClick { Id = relationshipId });
            box.BodyElement.RemoveChildren(OfficeXmlNamespaces.DrawingML, "p");
            box.BodyElement.Append(PowerPointPackageFixture.ReadNode(new A.Paragraph(first, second)));
            box.OwnerPartRef.MarkEdited();
        }
    }
}

using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Capabilities;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests {
    public partial class PowerPointLegacyPptInteractionTests {
        [Fact]
        public void NativeWriter_AuthorsAndProjectsInternalSlideHyperlink() {
            byte[] bytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                PowerPointSlide first = source.AddSlide(PowerPointSlideLayoutType.Blank);
                PowerPointSlide destination = source.AddSlide(PowerPointSlideLayoutType.Blank);
                destination.AddTextBox("Destination");
                AddInternalSlideHyperlink(first, destination, first.AddRectangle(
                    OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000)), mouseOver: false,
                    screenTip: "Go to destination");

                LegacyPptWritePreflightReport report = source.AnalyzeLegacyPptWrite();
                Assert.True(report.CanWrite,
                    string.Join(Environment.NewLine, report.Findings));
                bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument legacy = LegacyPptDocument.Load(bytes);
            LegacyPptInteraction interaction = Assert.Single(legacy.Slides[0].Shapes
                .SelectMany(shape => shape.Interactions));
            Assert.Equal(LegacyPptInteractionAction.Hyperlink, interaction.Action);
            Assert.Equal(LegacyPptHyperlinkType.SlideNumber,
                interaction.HyperlinkType);
            LegacyPptHyperlink hyperlink = Assert.IsType<LegacyPptHyperlink>(
                interaction.Hyperlink);
            Assert.True(hyperlink.IsInternalSlideTarget);
            Assert.Equal(legacy.Slides[1].SlideId, hyperlink.TargetSlideId);
            Assert.Equal(2, hyperlink.TargetSlideNumber);
            Assert.Null(hyperlink.TargetSlideName);
            Assert.Null(hyperlink.Uri);
            Assert.Equal("Go to destination", hyperlink.ScreenTip);

            var security = OfficePackageSecurityOptions.SecureDefaults;
            security.ExternalRelationships =
                OfficePackageContentPolicy.Reject;
            using (var secureInput = new MemoryStream(bytes,
                       writable: false))
            using (PowerPointDocument secure =
                   PowerPointDocument.Load(secureInput,
                       new PowerPointLoadOptions {
                           PackageSecurity = security
                       })) {
                Assert.Equal(2, secure.Slides.Count);
            }

            using var input = new MemoryStream(bytes, writable: false);
            using PowerPointDocument projected = PowerPointDocument.Load(input);
            A.HyperlinkOnClick projectedLink = PowerPointPackageFixture.ReadSlideMarkup(projected.Slides[0])
                .Descendants<A.HyperlinkOnClick>().Single();
            Assert.Equal("ppaction://hlinksldjump", projectedLink.Action?.Value);
            Assert.Equal("Go to destination", projectedLink.Tooltip?.Value);
            Assert.True(projected.Slides[0].PartRef.TryGetRelationship(projectedLink.Id!.Value!, out var relationship));
            Assert.Equal(projected.Slides[1].PartRef, relationship.TargetPart);
            Assert.Empty(projected.ValidateWithSchema());
            Assert.Equal(bytes, projected.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Fact]
        public void NativeWriter_AuthorsTextInternalSlideHyperlink() {
            byte[] bytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                PowerPointSlide first = source.AddSlide(PowerPointSlideLayoutType.Blank);
                PowerPointTextBox textBox = first.AddTextBox("Jump");
                PowerPointSlide destination = source.AddSlide(PowerPointSlideLayoutType.Blank);
                destination.AddTextBox("Destination");
                string relationshipId = first.PartRef.GetOrAddSlideRelationship(destination.PartRef);
                var run = Assert.Single(Assert.Single(textBox.Paragraphs).Runs);
                run.EditFixtureRunProperties(properties => properties.Append(new A.HyperlinkOnClick {
                    Id = relationshipId,
                    Action = "ppaction://hlinksldjump",
                    Tooltip = "Jump to the destination"
                }));
                Assert.True(source.AnalyzeLegacyPptWrite().CanWrite);
                bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument legacy = LegacyPptDocument.Load(bytes);
            LegacyPptTextInteraction interaction = Assert.Single(
                legacy.Slides[0].Shapes[0].TextBody.Interactions);
            Assert.Equal(legacy.Slides[1].SlideId,
                interaction.Interaction.Hyperlink!.TargetSlideId);
            Assert.Equal("Jump to the destination",
                interaction.Interaction.Hyperlink.ScreenTip);

            using var input = new MemoryStream(bytes, writable: false);
            using PowerPointDocument projected = PowerPointDocument.Load(input);
            A.HyperlinkOnClick projectedLink = PowerPointPackageFixture.ReadSlideMarkup(projected.Slides[0])
                .Descendants<A.HyperlinkOnClick>().Single();
            Assert.Equal("ppaction://hlinksldjump", projectedLink.Action?.Value);
            Assert.True(projected.Slides[0].PartRef.TryGetRelationship(projectedLink.Id!.Value!, out var relationship));
            Assert.Equal(projected.Slides[1].PartRef, relationship.TargetPart);
        }

        [Fact]
        public void BinaryImport_ProjectsMasterInternalSlideHyperlinkAfterSlides() {
            byte[] bytes;
            using (PowerPointDocument source =
                   PowerPointDocument.Create()) {
                source.ClearThemeTextDefaults();
                source.AddSlide(
                    PowerPointSlideLayoutType.Blank);
                using var fixture = PowerPointPackageFixture.LoadEdited(source, package => {
                    SlideMasterPart masterPart = package.PresentationPart!.SlideMasterParts.Single();
                    // This fixture supplies the complete master shape set.
                    masterPart.SlideMaster!.CommonSlideData!.ShapeTree!.RemoveAllChildren<P.Shape>();
                    masterPart.SlideMaster!.CommonSlideData!.ShapeTree!.Append(
                        new P.Shape(
                            new P.NonVisualShapeProperties(
                                new P.NonVisualDrawingProperties {
                                    Id = 2U,
                                    Name = "Master internal link"
                                },
                                new P.NonVisualShapeDrawingProperties(),
                                new P.ApplicationNonVisualDrawingProperties()),
                            new P.ShapeProperties(
                                new A.Transform2D(
                                    new A.Offset { X = 100000, Y = 100000 },
                                    new A.Extents {
                                        Cx = 1000000,
                                        Cy = 500000
                                    }),
                                new A.PresetGeometry(
                                    new A.AdjustValueList()) {
                                    Preset = A.ShapeTypeValues.Rectangle
                                }),
                            new P.TextBody(
                                new A.BodyProperties(),
                                new A.ListStyle(),
                                new A.Paragraph(
                                    new A.Run(new A.Text("Master link"))))));
                    masterPart.SlideMaster.Save();
                });
                bytes = fixture.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument legacy = LegacyPptDocument.Load(bytes);
            LegacyPptMaster master = Assert.Single(legacy.Masters);
            LegacyPptShape sourceShape = Assert.Single(master.Shapes);
            LegacyPptSlide target = Assert.Single(legacy.Slides);
            var hyperlink = new LegacyPptHyperlink(1U, null, null,
                target.SlideId.ToString(
                    System.Globalization.CultureInfo.InvariantCulture)
                + ",1,Master target");
            hyperlink.ApplyExtension("Open target", 0U);
            var interaction = new LegacyPptInteraction(
                LegacyPptInteractionTrigger.MouseClick,
                LegacyPptInteractionAction.Hyperlink,
                LegacyPptInteractionJump.None,
                LegacyPptHyperlinkType.SlideNumber,
                soundIdReference: 0U, hyperlinkIdReference: 1U,
                oleVerb: 0, flags: 0, name: null, hyperlink,
                customShow: null);
            var linkedShape = new LegacyPptShape(sourceShape.Kind,
                sourceShape.OfficeArtShapeType, sourceShape.ShapeId,
                sourceShape.RecordOffset, sourceShape.Bounds,
                sourceShape.Text, sourceShape.Placeholder,
                sourceShape.Style, sourceShape.FillColor,
                sourceShape.LineColor, transform: sourceShape.Transform,
                textBody: sourceShape.TextBody.WithInteractions(new[] {
                    new LegacyPptTextInteraction(0,
                        sourceShape.Text.Length, interaction)
                }), interactions: new[] { interaction });
            List<LegacyPptShape> masterShapes = Assert.IsType<
                List<LegacyPptShape>>(master.Shapes);
            masterShapes[0] = linkedShape;

            using PowerPointDocument projected =
                PowerPointDocument.ProjectLoadedLegacyPpt(legacy,
                    sourcePath: null, PowerPointFileFormat.Ppt,
                    new PowerPointLoadOptions());
            PowerPointPartRef projectedMaster = Assert.Single(projected.PresentationPartRef.RelatedParts(PowerPointPartRef.SlideMasterRelationshipType));
            const int a = OfficeXmlNamespaces.DrawingML, r = OfficeXmlNamespaces.Relationships;
            var links = projectedMaster.Root.ContentDescendants(a, "hlinkClick");
            Assert.Equal(2, links.Count);
            Assert.All(links, link => {
                Assert.Equal("Open target", link.Attribute("tooltip"));
                Assert.True(projectedMaster.TryGetRelationship(link.Attribute(r, "id")!, out var linkedSlide));
                Assert.Equal(projected.Slides[0].PartRef, linkedSlide.TargetPart);
            });
            Assert.Empty(projected.ValidateWithSchema());

            LegacyPptProjectionFingerprint fingerprint;
            using (LegacyPptPackageView view = LegacyPptPackageView.Capture(projected)) {
                fingerprint = LegacyPptProjectionFingerprint.Create(
                    view, projected.LegacyPptProjectionMap!);
            }
            using (LegacyPptPackageView view = LegacyPptPackageView.Capture(projected)) {
                Assert.True(fingerprint.Matches(view,
                    projected.LegacyPptProjectionMap!));
            }
            foreach (var link in links) link.Remove();
            projectedMaster.MarkEdited();
            using (LegacyPptPackageView view = LegacyPptPackageView.Capture(projected)) {
                Assert.False(fingerprint.Matches(view,
                    projected.LegacyPptProjectionMap!));
            }
        }

        [Fact]
        public void ImportedInternalSlideHyperlink_RetargetsAndRemovesIncrementally() {
            byte[] sourceBytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                PowerPointSlide first = source.AddSlide(PowerPointSlideLayoutType.Blank);
                PowerPointSlide second = source.AddSlide(PowerPointSlideLayoutType.Blank);
                PowerPointSlide third = source.AddSlide(PowerPointSlideLayoutType.Blank);
                second.AddTextBox("Second destination");
                third.AddTextBox("Third destination");
                AddInternalSlideHyperlink(first, second, first.AddRectangle(
                    OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000)), mouseOver: false);
                sourceBytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument original = LegacyPptDocument.Load(sourceBytes);

            byte[] retargetedBytes;
            using (var input = new MemoryStream(sourceBytes, writable: false))
            using (PowerPointDocument imported = PowerPointDocument.Load(input)) {
                PowerPointSlide first = imported.Slides[0];
                var link = first.PartRef.Root.ContentDescendants(OfficeXmlNamespaces.DrawingML, "hlinkClick").Single();
                link.SetAttribute(OfficeXmlNamespaces.Relationships, "id", first.PartRef.GetOrAddSlideRelationship(imported.Slides[2].PartRef));
                first.PartRef.MarkEdited();
                LegacyPptWritePreflightReport report = imported.AnalyzeLegacyPptWrite();
                Assert.True(report.CanWrite,
                    string.Join(Environment.NewLine, report.Findings));
                retargetedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument retargeted = LegacyPptDocument.Load(retargetedBytes);
            LegacyPptHyperlink retargetedLink = Assert.Single(retargeted.Slides[0].Shapes
                .SelectMany(shape => shape.Interactions)).Hyperlink!;
            Assert.Equal(retargeted.Slides[2].SlideId,
                retargetedLink.TargetSlideId);
            Assert.True(retargeted.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));

            byte[] removedBytes;
            using (var input = new MemoryStream(retargetedBytes, writable: false))
            using (PowerPointDocument imported = PowerPointDocument.Load(input)) {
                RemoveDrawingAction(Assert.Single(imported.Slides[0].Shapes));
                Assert.True(imported.AnalyzeLegacyPptWrite().CanWrite);
                removedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument removed = LegacyPptDocument.Load(removedBytes);
            Assert.Empty(removed.Slides[0].Shapes
                .SelectMany(shape => shape.Interactions));
            Assert.True(removed.Package.DocumentStream.AsSpan(0,
                    retargeted.Package.DocumentStream.Length)
                .SequenceEqual(retargeted.Package.DocumentStream));
        }

        [Fact]
        public void ImportedPresentation_AppendedSlideLinksWorkInBothDirections() {
            byte[] sourceBytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                source.AddSlide(PowerPointSlideLayoutType.Blank).AddRectangle(
                    OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
                sourceBytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument original = LegacyPptDocument.Load(sourceBytes);

            byte[] savedBytes;
            using (var input = new MemoryStream(sourceBytes, writable: false))
            using (PowerPointDocument imported = PowerPointDocument.Load(input)) {
                PowerPointSlide existing = imported.Slides[0];
                PowerPointSlide appended = imported.AddSlide(PowerPointSlideLayoutType.Blank);
                PowerPointAutoShape appendedShape = appended.AddRectangle(
                    OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
                AddInternalSlideHyperlink(existing, appended,
                    Assert.Single(existing.Shapes), mouseOver: false,
                    screenTip: "Forward");
                AddInternalSlideHyperlink(appended, existing, appendedShape,
                    mouseOver: true, screenTip: "Back");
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
            LegacyPptHyperlink forward = Assert.Single(saved.Slides[0].Shapes
                .SelectMany(shape => shape.Interactions)).Hyperlink!;
            LegacyPptInteraction backInteraction = Assert.Single(saved.Slides[1].Shapes
                .SelectMany(shape => shape.Interactions));
            Assert.Equal(LegacyPptInteractionTrigger.MouseOver,
                backInteraction.Trigger);
            Assert.Equal(saved.Slides[1].SlideId, forward.TargetSlideId);
            Assert.Equal(saved.Slides[0].SlideId,
                backInteraction.Hyperlink!.TargetSlideId);
            Assert.Equal("Forward", forward.ScreenTip);
            Assert.Equal("Back", backInteraction.Hyperlink.ScreenTip);
            Assert.False(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));
        }

        [Fact]
        public void ImportedInternalSlideHyperlink_FollowsTargetAcrossSlideReorder() {
            byte[] sourceBytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                PowerPointSlide first = source.AddSlide(PowerPointSlideLayoutType.Blank);
                source.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox("Middle");
                PowerPointSlide destination = source.AddSlide(PowerPointSlideLayoutType.Blank);
                destination.AddTextBox("Destination");
                AddInternalSlideHyperlink(first, destination, first.AddRectangle(
                    OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000)), mouseOver: false);
                sourceBytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            byte[] savedBytes;
            using (var input = new MemoryStream(sourceBytes, writable: false))
            using (PowerPointDocument imported = PowerPointDocument.Load(input)) {
                imported.MoveSlide(2, 1);
                LegacyPptWritePreflightReport report = imported
                    .AnalyzeLegacyPptWrite();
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
            LegacyPptHyperlink link = Assert.Single(saved.Slides[0].Shapes
                .SelectMany(shape => shape.Interactions)).Hyperlink!;
            Assert.Equal("Destination", saved.Slides[1].Shapes.Single().Text);
            Assert.Equal(saved.Slides[1].SlideId, link.TargetSlideId);

            using var roundTripStream = new MemoryStream(savedBytes, writable: false);
            using PowerPointDocument roundTrip = PowerPointDocument.Load(
                roundTripStream);
            A.HyperlinkOnClick projectedLink = PowerPointPackageFixture.ReadSlideMarkup(roundTrip.Slides[0])
                .Descendants<A.HyperlinkOnClick>().Single();
            Assert.True(roundTrip.Slides[0].PartRef.TryGetRelationship(projectedLink.Id!.Value!, out var relationship));
            Assert.Equal(roundTrip.Slides[1].PartRef, relationship.TargetPart);
        }

        private static void AddInternalSlideHyperlink(PowerPointSlide source,
            PowerPointSlide target, PowerPointShape shape, bool mouseOver,
            string? screenTip = null) {
            string relationshipId = source.PartRef.GetOrAddSlideRelationship(target.PartRef);
            AppendDrawingAction(shape, mouseOver
                ? new A.HyperlinkOnHover {
                    Id = relationshipId,
                    Action = "ppaction://hlinksldjump",
                    Tooltip = screenTip
                }
                : new A.HyperlinkOnClick {
                    Id = relationshipId,
                    Action = "ppaction://hlinksldjump",
                    Tooltip = screenTip
                });
        }
    }
}

using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.Legacy;
using OfficeIMO.PowerPoint.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests {
    public partial class PowerPointLegacyPptInteractionTests {
        [Fact]
        public void NativeWriter_AuthorsAndProjectsCustomShowAndAction() {
            byte[] bytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                PowerPointSlide first = source.AddSlide(PowerPointSlideLayoutType.Blank);
                PowerPointSlide actionSlide = source.AddSlide(PowerPointSlideLayoutType.Blank);
                PowerPointSlide third = source.AddSlide(PowerPointSlideLayoutType.Blank);
                first.AddTextBox("First");
                third.AddTextBox("Third");
                AddCustomShow(source, 42, "Executive path", third, first);
                PowerPointAutoShape actionShape = actionSlide.AddRectangle(
                    OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
                AppendDrawingAction(actionShape, new A.HyperlinkOnClick {
                    Id = string.Empty,
                    Action = "ppaction://customshow?id=42&return=true",
                    HighlightClick = true,
                    EndSound = true
                });

                PptWritePreflightReport report = source.AnalyzeLegacyPptWrite();
                Assert.True(report.CanWrite,
                    string.Join(Environment.NewLine, report.Findings));
                bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument legacy = LegacyPptDocument.Load(bytes);
            LegacyPptCustomShow show = Assert.Single(legacy.CustomShows);
            Assert.Equal("Executive path", show.Name);
            Assert.Equal(new[] { legacy.Slides[2].SlideId,
                legacy.Slides[0].SlideId }, show.SlideIds);
            Assert.False(show.HasUnresolvedSlides);
            LegacyPptInteraction action = Assert.Single(legacy.Slides[1].Shapes
                .SelectMany(shape => shape.Interactions));
            Assert.Equal(LegacyPptInteractionAction.CustomShow, action.Action);
            Assert.Equal("Executive path", action.Name);
            Assert.Same(show, action.CustomShow);
            Assert.True(action.IsAnimated);
            Assert.True(action.StopsSound);
            Assert.True(action.ReturnsFromCustomShow);
            LegacyPptImportReport inventory = legacy.CreateImportReport();
            Assert.Equal(1, inventory.CustomShowCount);
            Assert.Equal(2, inventory.CustomShowSlideEntryCount);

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
                Assert.Equal(3, secure.Slides.Count);
            }

            using var input = new MemoryStream(bytes, writable: false);
            using PowerPointDocument projected = PowerPointDocument.Load(input);
            PowerPointCustomShow projectedShow = Assert.Single(projected.CustomShows);
            Assert.Equal("Executive path", projectedShow.Name);
            Assert.Equal(new[] { projected.Slides[2], projected.Slides[0] }, projectedShow.Slides);
            A.HyperlinkOnClick projectedAction = PowerPointPackageFixture.ReadSlideMarkup(projected.Slides[1])
                .Descendants<A.HyperlinkOnClick>().Single();
            Assert.Equal("ppaction://customshow?id=" + projectedShow.Id
                + "&return=true", projectedAction.Action?.Value);
            Assert.True(projectedAction.HighlightClick?.Value);
            Assert.True(projectedAction.EndSound?.Value);
            Assert.Empty(projected.ValidateWithSchema());
            Assert.Equal(bytes, projected.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Fact]
        public void ImportedCustomShow_AddEditAndRemoveAppendsPreservingRecords() {
            byte[] sourceBytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                source.AddSlide(PowerPointSlideLayoutType.Blank).AddRectangle(
                    OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
                source.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox("Destination");
                sourceBytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument original = LegacyPptDocument.Load(sourceBytes);

            byte[] addedBytes;
            using (var input = new MemoryStream(sourceBytes, writable: false))
            using (PowerPointDocument imported = PowerPointDocument.Load(input)) {
                AddCustomShow(imported, 99, "Short path", imported.Slides[1]);
                AppendDrawingAction(Assert.Single(imported.Slides[0].Shapes), new A.HyperlinkOnClick {
                    Id = string.Empty,
                    Action = "ppaction://customshow?id=99"
                });
                PptWritePreflightReport report = imported.AnalyzeLegacyPptWrite();
                Assert.True(report.CanWrite,
                    string.Join(Environment.NewLine, report.Findings));
                addedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument added = LegacyPptDocument.Load(addedBytes);
            LegacyPptCustomShow addedShow = Assert.Single(added.CustomShows);
            Assert.Equal("Short path", addedShow.Name);
            Assert.Equal(new[] { added.Slides[1].SlideId }, addedShow.SlideIds);
            Assert.Equal("Short path", Assert.Single(added.Slides[0].Shapes
                .SelectMany(shape => shape.Interactions)).Name);
            Assert.True(added.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));

            byte[] editedBytes;
            using (var input = new MemoryStream(addedBytes, writable: false))
            using (PowerPointDocument imported = PowerPointDocument.Load(input)) {
                PowerPointCustomShow show = Assert.Single(imported.CustomShows);
                imported.RenameCustomShow(show, "Full path");
                imported.SetCustomShowSlides(show, imported.Slides);
                PowerPointSlide slide = imported.Slides[0];
                var action = GetDrawingProperties(Assert.Single(slide.Shapes)).Child(OfficeXmlNamespaces.DrawingML, "hlinkClick");
                action.SetAttribute("action", "ppaction://customshow?id=" + show.Id + "&return=true");
                slide.PartRef.MarkEdited();
                Assert.Equal(string.Empty, action.Attribute(OfficeXmlNamespaces.Relationships, "id"));
                Assert.True(string.IsNullOrEmpty(action.Attribute("tooltip")));
                PowerPointPackageFixture.Inspect(imported, savedPackage =>
                    Assert.Single(savedPackage.PresentationPart!
                        .Presentation!.CustomShowList!.Elements<P.CustomShow>(),
                        candidate => candidate.Id?.Value == show.Id));
                PptWritePreflightReport report = imported
                    .AnalyzeLegacyPptWrite();
                Assert.True(report.CanWrite,
                    string.Join(Environment.NewLine, report.Findings));
                editedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument edited = LegacyPptDocument.Load(editedBytes);
            LegacyPptCustomShow editedShow = Assert.Single(edited.CustomShows);
            Assert.Equal("Full path", editedShow.Name);
            Assert.Equal(new[] { edited.Slides[0].SlideId,
                edited.Slides[1].SlideId }, editedShow.SlideIds);
            LegacyPptInteraction editedAction = Assert.Single(edited.Slides[0]
                .Shapes.SelectMany(shape => shape.Interactions));
            Assert.Equal("Full path", editedAction.Name);
            Assert.True(editedAction.ReturnsFromCustomShow);
            Assert.True(edited.Package.DocumentStream.AsSpan(0,
                    added.Package.DocumentStream.Length)
                .SequenceEqual(added.Package.DocumentStream));

            byte[] removedBytes;
            using (var input = new MemoryStream(editedBytes, writable: false))
            using (PowerPointDocument imported = PowerPointDocument.Load(input)) {
                imported.PresentationPartRef.Root.Child(OfficeXmlNamespaces.PresentationML, "custShowLst").Remove();
                imported.PresentationPartRef.MarkEdited();
                RemoveDrawingAction(Assert.Single(imported.Slides[0].Shapes));
                Assert.True(imported.AnalyzeLegacyPptWrite().CanWrite);
                removedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument removed = LegacyPptDocument.Load(removedBytes);
            Assert.Empty(removed.CustomShows);
            Assert.Empty(removed.Slides[0].Shapes
                .SelectMany(shape => shape.Interactions));
            Assert.True(removed.Package.DocumentStream.AsSpan(0,
                    edited.Package.DocumentStream.Length)
                .SequenceEqual(edited.Package.DocumentStream));
        }

        [Fact]
        public void NativeWriter_BlocksAmbiguousCustomShowNames() {
            using PowerPointDocument source = PowerPointDocument.Create();
            PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
            AddCustomShow(source, 1, "Duplicate", slide);
            P.CustomShow duplicate = new(new P.SlideList(
                new P.SlideListEntry {
                    Id = SlideRelationship(source, slide)
                })) {
                Id = 2,
                Name = "Duplicate"
            };
            Assert.Single(source.CustomShows).Node.Parent.Append(PowerPointPackageFixture.ReadNode(duplicate));
            source.PresentationPartRef.MarkEdited();

            PptWriteFinding finding = Assert.Single(
                source.AnalyzeLegacyPptWrite().Findings,
                item => item.Code == "ppt-write-custom-show");
            Assert.Contains("unique", finding.Description,
                StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void NativeWriter_BlocksMultipleSlideListsInCustomShow() {
            using PowerPointDocument source =
                PowerPointDocument.Create();
            PowerPointSlide slide = source.AddSlide(
                PowerPointSlideLayoutType.Blank);
            AddCustomShow(source, 1, "Duplicated list", slide);
            PowerPointCustomShow show = Assert.Single(source.CustomShows);
            show.Node.Append(PowerPointPackageFixture.ReadNode(new P.SlideList(new P.SlideListEntry {
                Id = SlideRelationship(source, slide)
            })));
            source.PresentationPartRef.MarkEdited();

            PptWriteFinding finding = Assert.Single(
                source.AnalyzeLegacyPptWrite().Findings,
                item => item.Code == "ppt-write-custom-show");

            Assert.Contains("extension data", finding.Description,
                StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void ImportedCustomShow_TracksAppendedAndRemovedSlides() {
            byte[] sourceBytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                PowerPointSlide first = source.AddSlide(PowerPointSlideLayoutType.Blank);
                first.AddTextBox("First");
                AddCustomShow(source, 7, "Mutable path", first);
                sourceBytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument original = LegacyPptDocument.Load(sourceBytes);

            byte[] appendedBytes;
            using (var input = new MemoryStream(sourceBytes, writable: false))
            using (PowerPointDocument imported = PowerPointDocument.Load(input)) {
                PowerPointSlide appended = imported.AddSlide(PowerPointSlideLayoutType.Blank);
                appended.AddTextBox("Appended");
                PowerPointCustomShow show = Assert.Single(imported.CustomShows);
                imported.SetCustomShowSlides(show, new[] { imported.Slides[0], appended });
                PptWritePreflightReport report = imported
                    .AnalyzeLegacyPptWrite();
                Assert.False(report.CanWrite);
                Assert.Contains(report.Findings, finding =>
                    finding.Code == "ppt-write-import-loss");
                Assert.Throws<OfficeConversionException>(() =>
                    imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
                appendedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt,
                        LossPolicy = OfficeLossPolicy.Report
                    });
            }
            LegacyPptDocument withAppended = LegacyPptDocument.Load(
                appendedBytes);
            Assert.Equal(new[] { withAppended.Slides[0].SlideId,
                withAppended.Slides[1].SlideId },
                Assert.Single(withAppended.CustomShows).SlideIds);
            Assert.False(withAppended.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));

            byte[] removedBytes;
            using (var input = new MemoryStream(appendedBytes, writable: false))
            using (PowerPointDocument imported = PowerPointDocument.Load(input)) {
                imported.RemoveSlide(1);
                PptWritePreflightReport report = imported
                    .AnalyzeLegacyPptWrite();
                Assert.False(report.CanWrite);
                Assert.Contains(report.Findings, finding =>
                    finding.Code == "ppt-write-import-loss");
                Assert.Throws<OfficeConversionException>(() =>
                    imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
                removedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt,
                        LossPolicy = OfficeLossPolicy.Report
                    });
            }
            LegacyPptDocument removed = LegacyPptDocument.Load(removedBytes);
            Assert.Single(removed.Slides);
            Assert.Equal(new[] { removed.Slides[0].SlideId },
                Assert.Single(removed.CustomShows).SlideIds);
            Assert.False(removed.Package.DocumentStream.AsSpan()
                .StartsWith(withAppended.Package.DocumentStream));
        }

        [Fact]
        public void ALoadedCustomShowLinkCanTakeTheColorOfItsText() {
            byte[] bytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
                AddCustomShow(source, 42, "Tour", slide);
                PowerPointTextBox box = slide.AddTextBox("Start the tour");
                P.Shape shape = PowerPointPackageFixture.ReadShapeMarkup(box);
                A.Run run = shape.TextBody!.Descendants<A.Run>().Single();
                run.RunProperties ??= new A.RunProperties();
                run.RunProperties.Append(new A.HyperlinkOnClick { Id = string.Empty, Action = "ppaction://customshow?id=42&return=true" });
                PowerPointPackageFixture.WriteShapeMarkup(box, shape);
                bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            using PowerPointDocument loaded = PowerPointDocument.Load(new MemoryStream(bytes, writable: false));
            PowerPointTextRun link = loaded.Slides[0].TextBoxes.Single().Paragraphs[0].Runs.First(item => item.Text.Length > 0);
            link.Color = OfficeColor.FromRgb(192, 0, 0);
            link.HyperlinkUsesTextColor = true;

            LegacyPptDocument saved = LegacyPptDocument.Load(loaded.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            LegacyPptTextInteraction action = Assert.Single(saved.Slides[0].Shapes.Single().TextBody.Interactions);
            Assert.Equal(LegacyPptInteractionAction.CustomShow, action.Interaction.Action);
            Assert.Equal("Tour", action.Interaction.Name);
        }

        private static void AddCustomShow(PowerPointDocument presentation,
            uint id, string name, params PowerPointSlide[] slides) {
            PowerPointPartRef main = presentation.PresentationPartRef;
            var slideList = new P.SlideList(slides.Select(slide =>
                new P.SlideListEntry { Id = SlideRelationship(presentation, slide) }));
            var show = new P.CustomShow(slideList) { Id = id, Name = name };
            main.Root.GetOrAddChild(OfficeXmlNamespaces.PresentationML, "custShowLst", PPresentationView.Order)
                .Append(PowerPointPackageFixture.ReadNode(show));
            main.MarkEdited();
        }

        private static string SlideRelationship(PowerPointDocument document, PowerPointSlide slide) =>
            document.PresentationPartRef.RelationshipIdOf(slide.PartRef, PowerPointPartRef.SlideRelationshipType)!;
    }
}

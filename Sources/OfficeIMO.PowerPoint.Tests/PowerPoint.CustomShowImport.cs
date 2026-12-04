using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests {
    public sealed class PowerPointCustomShowImportTests {
        [Fact]
        public void ImportsCustomShowMembersAndRemapsTheirActionInTheSavedPackage() {
            using var seed = PowerPointDocument.Create();
            PowerPointSlide origin = seed.AddSlide();
            origin.AddRectangle(OfficeLength.Points(25), OfficeLength.Points(25), OfficeLength.Points(300), OfficeLength.Points(150));
            PowerPointSlide first = seed.AddSlide();
            PowerPointSlide second = seed.AddSlide();
            first.AddTitle("First show slide");
            second.AddTitle("Second show slide");
            PowerPointCustomShow sourceShow = seed.AddCustomShow("tour", new[] { first, second });
            using var input = new MemoryStream();
            byte[] authored = seed.ToBytes();
            input.Write(authored, 0, authored.Length);
            input.Position = 0;
            using (PresentationDocument fixture = PresentationDocument.Open(input, true)) {
                Slide trigger = fixture.PresentationPart!.SlideParts.First().Slide!;
                trigger.Descendants<Shape>().Single().NonVisualShapeProperties!.NonVisualDrawingProperties!
                    .Append(new A.HyperlinkOnClick { Id = string.Empty, Action = $"ppaction://customshow?id={sourceShow.Id}&return=true" });
                trigger.Save();
            }
            input.Position = 0;

            using var source = PowerPointDocument.Load(input);
            using var target = PowerPointDocument.Create();
            PowerPointSlide existing = target.AddSlide();
            PowerPointCustomShow existingShow = target.AddCustomShow("Tour", new[] { existing });
            PowerPointSlide imported = target.ImportSlide(source, 0);
            PowerPointCustomShow show = Assert.Single(target.CustomShows, value => value.Name == "tour (2)");
            Assert.NotEqual(existingShow.Id, show.Id);
            Assert.Equal(new[] { target.Slides[2], target.Slides[3] }, show.Slides);
            byte[] saved = target.ToBytes();

            using var output = PresentationDocument.Open(new MemoryStream(saved, writable: false), false);
            SlidePart savedSlide = output.PresentationPart!.SlideParts.Single(part => part.Uri.OriginalString == imported.PartRef.Name);
            A.HyperlinkOnClick action = Assert.Single(savedSlide.Slide!.Descendants<A.HyperlinkOnClick>());
            Assert.Equal($"ppaction://customshow?id={show.Id}&return=true", action.Action?.Value);
            Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(output));
        }

        [Fact]
        public void ImportRemapsReferencedCustomShowAndExportRemovesIt() {
            using PowerPointDocument source =
                PowerPointDocument.Create();
            PowerPointSlide requested = source.AddSlide();
            PowerPointAutoShape actionShape = requested.AddRectangle(
                OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
            PowerPointSlide firstShowSlide = source.AddSlide();
            firstShowSlide.AddTitle("First show slide");
            PowerPointSlide secondShowSlide = source.AddSlide();
            secondShowSlide.AddTitle("Second show slide");
            var sourceShow = new CustomShow(new SlideList(
                    new SlideListEntry {
                        Id = SlideRelationship(source, firstShowSlide)
                    },
                    new SlideListEntry {
                        Id = SlideRelationship(source, secondShowSlide)
                    })) {
                    Id = 17U,
                    Name = "tour"
                };
            var extension = new Extension {
                Uri = "{40A09A7A-19E1-4D9D-A417-7F2234A3D10B}"
            };
            extension.Append(new OpenXmlUnknownElement("p15",
                "customShowMarker",
                "http://schemas.microsoft.com/office/powerpoint/2012/main"));
            sourceShow.Append(new ExtensionList(extension));
            SetCustomShowList(source, new CustomShowList(sourceShow));
            AddAction(actionShape, new A.HyperlinkOnClick {
                Id = string.Empty,
                Action = "ppaction://customshow?id=17&return=true"
            });

            using var targetSeed = PowerPointDocument.Create();
            PowerPointSlide existingTarget = targetSeed.AddSlide();
            SetCustomShowList(targetSeed, new CustomShowList(
                new CustomShow(new SlideList(new SlideListEntry {
                    Id = SlideRelationship(targetSeed, existingTarget)
                })) {
                    Id = 17U,
                    Name = "Tour"
                }));

            using var target = Reload(targetSeed);
            using var input = Reload(source);
            PowerPointSlide imported = target.ImportSlide(input, 0);
            using var saved = OpenSaved(target);
            PresentationPart targetPart = saved.PresentationPart!;
            SlidePart importedPart = FindSlidePart(targetPart, imported);

            Assert.Equal(4, target.Slides.Count);
            CustomShow[] shows = targetPart.Presentation!.CustomShowList!
                .Elements<CustomShow>().ToArray();
            Assert.Equal(2, shows.Length);
            CustomShow importedShow = Assert.Single(shows,
                show => show.Id?.Value != 17U);
            Assert.Equal("tour (2)", importedShow.Name?.Value);
            Assert.Equal(extension.OuterXml,
                importedShow.ExtensionList!.Elements<Extension>()
                    .Single().OuterXml);
            SlidePart[] importedShowSlides = importedShow.SlideList!
                .Elements<SlideListEntry>()
                .Select(entry => (SlidePart)targetPart.GetPartById(
                    entry.Id!.Value!))
                .ToArray();
            Assert.Equal(new[] {
                FindSlidePart(targetPart, target.Slides[2]),
                FindSlidePart(targetPart, target.Slides[3])
            }, importedShowSlides);
            string action = importedPart.Slide!
                .Descendants<A.HyperlinkOnClick>().Single()
                .Action!.Value!;
            Assert.Equal("ppaction://customshow?id=" +
                importedShow.Id!.Value + "&return=true", action);
            Assert.Empty(target.ValidateWithSchema());

            using var exportedBytes = new MemoryStream();
            input.ExportSlide(0, exportedBytes);
            exportedBytes.Position = 0;
            using PowerPointDocument exported =
                PowerPointDocument.Load(exportedBytes);
            Assert.Single(exported.Slides);
            PowerPointPackageFixture.Inspect(exported, savedPackage =>
                Assert.Null(savedPackage.PresentationPart!
                    .Presentation!.CustomShowList));
            Assert.Empty(PowerPointPackageFixture.ReadSlideMarkup(exported.Slides[0])
                .Descendants<A.HyperlinkOnClick>());
            Assert.Empty(exported.ValidateWithSchema());
        }

        [Fact]
        public void ImportPreservesCustomShowSlideListProducerMetadata() {
            const string ProducerNamespace = "urn:officeimo:test";
            using PowerPointDocument source =
                PowerPointDocument.Create();
            PowerPointSlide requested = source.AddSlide();
            PowerPointAutoShape actionShape = requested.AddRectangle(
                OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
            PowerPointSlide showSlide = source.AddSlide();
            var entry = new SlideListEntry {
                Id = SlideRelationship(source, showSlide)
            };
            entry.SetAttribute(new OpenXmlAttribute("producer", "metadata",
                ProducerNamespace, "entry"));
            var slideList = new SlideList(entry);
            slideList.SetAttribute(new OpenXmlAttribute("producer",
                "metadata", ProducerNamespace, "list"));
            slideList.Append(new OpenXmlUnknownElement("producer",
                "listExtension", ProducerNamespace));
            SetCustomShowList(source, new CustomShowList(
                new CustomShow(slideList) {
                    Id = 41U,
                    Name = "Producer tour"
                }));
            AddAction(actionShape, new A.HyperlinkOnClick {
                Id = string.Empty,
                Action = "ppaction://customshow?id=41&return=true"
            });

            using var target = PowerPointDocument.Create();

            using var input = Reload(source);
            target.ImportSlide(input, 0);
            using var saved = OpenSaved(target);

            CustomShow importedShow = Assert.Single(saved.PresentationPart!.Presentation!.CustomShowList!
                .Elements<CustomShow>());
            SlideList importedList = importedShow.SlideList!;
            SlideListEntry importedEntry = Assert.Single(importedList
                .Elements<SlideListEntry>());
            Assert.Equal("list", importedList.GetAttribute("metadata",
                ProducerNamespace).Value);
            Assert.Equal("entry", importedEntry.GetAttribute("metadata",
                ProducerNamespace).Value);
            Assert.Contains(importedList.ChildElements, child =>
                child.LocalName == "listExtension"
                && child.NamespaceUri == ProducerNamespace);
            SlidePart importedShowSlide = (SlidePart)saved.PresentationPart.GetPartById(importedEntry.Id!.Value!);
            Assert.Same(FindSlidePart(saved.PresentationPart, target.Slides[1]), importedShowSlide);
        }

        [Fact]
        public void ImportRemapsCustomShowActionsInClonedLayoutsAndExportCleansThem() {
            using PowerPointDocument source =
                PowerPointDocument.Create();
            PowerPointSlide requested = source.AddSlide();
            PowerPointSlide showSlide = source.AddSlide();
            showSlide.AddTitle("Layout show target");
            SetCustomShowList(source, new CustomShowList(
                new CustomShow(new SlideList(new SlideListEntry {
                    Id = SlideRelationship(source, showSlide)
                })) {
                    Id = 23U,
                    Name = "Layout tour"
                }));
            using var input = PowerPointPackageFixture.LoadEdited(source, package => {
                SlideLayoutPart sourceLayout = PowerPointPackageFixture.FindSlidePart(package, requested).SlideLayoutPart!;
                sourceLayout.SlideLayout!.CommonSlideData!.Name =
                    "Custom show import layout";
                NonVisualDrawingProperties layoutProperties = sourceLayout
                    .SlideLayout.Descendants<NonVisualDrawingProperties>()
                    .First();
                layoutProperties.Append(new A.HyperlinkOnClick {
                    Id = string.Empty,
                    Action = "ppaction://customshow?id=23&return=true"
                });
                SlideMasterPart sourceMaster = sourceLayout.SlideMasterPart!;
                NonVisualDrawingProperties masterProperties = sourceMaster
                    .SlideMaster!.Descendants<NonVisualDrawingProperties>()
                    .First();
                masterProperties.Append(new A.HyperlinkOnClick {
                    Id = string.Empty,
                    Action = "ppaction://customshow?id=23&return=true"
                });
                sourceLayout.SlideLayout.Save();
                sourceMaster.SlideMaster.Save();

            });

            using var targetSeed = PowerPointDocument.Create();
            PowerPointSlide existing = targetSeed.AddSlide();
            SetCustomShowList(targetSeed, new CustomShowList(
                new CustomShow(new SlideList(new SlideListEntry {
                    Id = SlideRelationship(targetSeed, existing)
                })) {
                    Id = 23U,
                    Name = "Layout tour"
                }));

            using var target = Reload(targetSeed);
            PowerPointSlide imported = target.ImportSlide(input, 0);
            using var saved = OpenSaved(target);
            PresentationPart targetPart = saved.PresentationPart!;
            SlidePart importedPart = FindSlidePart(targetPart, imported);

            Assert.Equal(3, target.Slides.Count);
            CustomShow importedShow = Assert.Single(targetPart.Presentation!
                .CustomShowList!.Elements<CustomShow>(),
                show => show.Id?.Value != 23U);
            A.HyperlinkOnClick importedLayoutAction = Assert.Single(importedPart.SlideLayoutPart!.SlideLayout!
                .Descendants<A.HyperlinkOnClick>());
            Assert.Equal("ppaction://customshow?id="
                + importedShow.Id!.Value + "&return=true",
                importedLayoutAction.Action?.Value);
            A.HyperlinkOnClick importedMasterAction = Assert.Single(importedPart.SlideLayoutPart.SlideMasterPart!.SlideMaster!
                .Descendants<A.HyperlinkOnClick>());
            Assert.Equal(importedLayoutAction.Action?.Value,
                importedMasterAction.Action?.Value);
            Assert.Empty(target.ValidateWithSchema());

            using var exportedBytes = new MemoryStream();
            input.ExportSlide(0, exportedBytes);
            exportedBytes.Position = 0;
            using PowerPointDocument exported =
                PowerPointDocument.Load(exportedBytes);
            PowerPointSlide exportedSlide = Assert.Single(exported.Slides);
            PowerPointPackageFixture.Inspect(exported, savedPackage =>
                Assert.Null(savedPackage.PresentationPart!
                    .Presentation!.CustomShowList));
            PowerPointPackageFixture.InspectSlide(exportedSlide, savedPart =>
                Assert.Empty(savedPart.SlideLayoutPart!
                    .SlideLayout!.Descendants<A.HyperlinkOnClick>()));
            PowerPointPackageFixture.InspectSlide(exportedSlide, savedPart =>
                Assert.Empty(savedPart.SlideLayoutPart
                    .SlideMasterPart!.SlideMaster!
                    .Descendants<A.HyperlinkOnClick>()));
            Assert.Empty(exported.ValidateWithSchema());
        }

        [Fact]
        public void ImportRemovesMalformedCustomShowRelationshipsWithoutExtraSlides() {
            using PowerPointDocument source =
                PowerPointDocument.Create();
            PowerPointSlide requested = source.AddSlide();
            PowerPointSlide unwantedTarget = source.AddSlide();
            PowerPointAutoShape externalShape = requested.AddRectangle(
                OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
            string externalRelationship = source.EditablePackage!.AddRelationship(requested.PartRef.Name,
                PowerPointPartRef.HyperlinkRelationshipType, "https://example.test/discarded", external: true);
            AddAction(externalShape, new A.HyperlinkOnClick {
                    Id = externalRelationship,
                    Action = "ppaction://customshow?id=not-a-number"
                });
            const string InternalRelationshipId = "rIdMalformedTarget";
            source.EditablePackage!.AddRelationship(requested.PartRef.Name, PowerPointPartRef.SlideRelationshipType,
                unwantedTarget.PartRef.Name, id: InternalRelationshipId);
            PowerPointAutoShape internalShape = requested.AddRectangle(
                OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(700000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
            AddAction(internalShape, new A.HyperlinkOnClick {
                    Id = InternalRelationshipId,
                    Action = "ppaction://customshow?id=999"
                });

            using var target = PowerPointDocument.Create();

            using var input = Reload(source);
            PowerPointSlide imported = target.ImportSlide(input, 0);
            using var saved = OpenSaved(target);
            SlidePart importedPart = FindSlidePart(saved.PresentationPart!, imported);

            Assert.Single(target.Slides);
            Assert.Empty(importedPart.Slide!
                .Descendants<A.HyperlinkOnClick>());
            Assert.Empty(importedPart.HyperlinkRelationships);
            Assert.DoesNotContain(importedPart.Parts,
                pair => pair.RelationshipId == InternalRelationshipId);
            Assert.Empty(target.ValidateWithSchema());
        }

        [Fact]
        public void ImportDiscardsActionsTargetingEmptyCustomShows() {
            using PowerPointDocument source =
                PowerPointDocument.Create();
            PowerPointSlide requested = source.AddSlide();
            PowerPointAutoShape actionShape = requested.AddRectangle(
                OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(1000000), OfficeIMO.OfficeLength.Emus(500000));
            SetCustomShowList(source, new CustomShowList(new CustomShow(new SlideList()) {
                Id = 17U,
                Name = "Empty tour"
            }));
            AddAction(actionShape, new A.HyperlinkOnClick {
                    Id = string.Empty,
                    Action = "ppaction://customshow?id=17&return=true"
                });

            using var target = PowerPointDocument.Create();

            using var input = Reload(source);
            PowerPointSlide imported = target.ImportSlide(input, 0);
            using var saved = OpenSaved(target);
            SlidePart importedPart = FindSlidePart(saved.PresentationPart!, imported);

            Assert.Empty(importedPart.Slide!
                .Descendants<A.HyperlinkOnClick>());
            Assert.Null(saved.PresentationPart!
                .Presentation!.CustomShowList);
            Assert.Empty(target.ValidateWithSchema());
        }

        [Fact]
        public void ImportPreservesStructuralRelationshipsThatShareMalformedActionIds() {
            using PowerPointDocument source =
                PowerPointDocument.Create();
            PowerPointSlide requested = source.AddSlide();
            requested.Notes.Text = "Preserved notes";
            string backlinkRelationshipId = requested.PartRef.RelatedPart(PowerPointPartRef.NotesSlideRelationshipType)
                .RelationshipIdOf(requested.PartRef, PowerPointPartRef.SlideRelationshipType)!;
            using var input = PowerPointPackageFixture.LoadEdited(source, package => {
                SlidePart requestedPart = PowerPointPackageFixture.FindSlidePart(package, requested);
                SlideLayoutPart sourceLayout = requestedPart.SlideLayoutPart!;
                sourceLayout.SlideLayout!.CommonSlideData!.Name =
                    "Structural relationship import layout";
                SlideMasterPart sourceMaster = sourceLayout.SlideMasterPart!;
                ThemePart sourceTheme = sourceMaster.ThemePart!;
                string themeRelationshipId = sourceMaster.GetIdOfPart(
                    sourceTheme);
                sourceMaster.SlideMaster!.Descendants<
                        NonVisualDrawingProperties>().First()
                    .Append(new A.HyperlinkOnClick {
                        Id = themeRelationshipId,
                        Action = "ppaction://customshow?id=invalid"
                    });
                sourceMaster.SlideMaster.Save();

                NotesSlidePart sourceNotes = requestedPart.NotesSlidePart!;
                sourceNotes.NotesSlide!.Descendants<
                        NonVisualDrawingProperties>().First()
                    .Append(new A.HyperlinkOnClick {
                        Id = backlinkRelationshipId,
                        Action = "ppaction://customshow?id=invalid"
                    });
                sourceNotes.NotesSlide.Save();
            });

            using var target = PowerPointDocument.Create();

            PowerPointSlide imported = target.ImportSlide(input, 0);
            using var saved = OpenSaved(target);
            SlidePart importedPart = FindSlidePart(saved.PresentationPart!, imported);

            SlideMasterPart importedMaster = importedPart
                .SlideLayoutPart!.SlideMasterPart!;
            Assert.NotNull(importedMaster.ThemePart);
            Assert.Empty(importedMaster.SlideMaster!
                .Descendants<A.HyperlinkOnClick>());
            NotesSlidePart importedNotes = importedPart
                .NotesSlidePart!;
            Assert.Contains(importedNotes.Parts, pair =>
                pair.RelationshipId == backlinkRelationshipId
                && ReferenceEquals(pair.OpenXmlPart,
                    importedPart));
            Assert.Empty(importedNotes.NotesSlide!
                .Descendants<A.HyperlinkOnClick>());
            Assert.True(imported.Notes.TryGetText(out string notesText));
            Assert.Equal("Preserved notes", notesText);
            Assert.Empty(target.ValidateWithSchema());
        }

        private static PowerPointDocument Reload(PowerPointDocument document) =>
            PowerPointDocument.Load(new MemoryStream(document.ToBytes(), writable: false));

        private static PresentationDocument OpenSaved(PowerPointDocument document) =>
            PresentationDocument.Open(new MemoryStream(document.ToBytes(), writable: false), false);

        private static SlidePart FindSlidePart(PresentationPart presentation, PowerPointSlide slide) =>
            presentation.SlideParts.Single(part => part.Uri.OriginalString == slide.PartRef.Name);

        private static void AddAction(PowerPointAutoShape shape, A.HyperlinkOnClick action) {
            const int p = OfficeXmlNamespaces.PresentationML;
            shape.XmlElement.Child(p, "nvSpPr").Child(p, "cNvPr").Append(PowerPointPackageFixture.ReadNode(action));
            shape.OwnerPartRef.MarkEdited();
        }

        private static string SlideRelationship(PowerPointDocument document, PowerPointSlide slide) =>
            document.PresentationPartRef.RelationshipIdOf(slide.PartRef, PowerPointPartRef.SlideRelationshipType)!;

        private static void SetCustomShowList(PowerPointDocument document, CustomShowList list) {
            PowerPointPartRef main = document.PresentationPartRef;
            main.Root.InsertOrdered(PowerPointPackageFixture.ReadNode(list), PPresentationView.Order);
            main.MarkEdited();
        }
    }
}

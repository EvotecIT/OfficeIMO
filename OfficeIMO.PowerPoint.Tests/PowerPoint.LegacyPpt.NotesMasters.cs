using DocumentFormat.OpenXml;

using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using OfficeIMO.Tests.Pdf;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class PowerPointLegacyPptMasterTests {
        [Fact]
        public void NativeWriter_WritesNotesMasterDrawingsAndPlaceholders() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            presentation.AddSlide(PowerPointSlideLayoutType.Blank);
            NotesMasterPart notesMasterPart = presentation.OpenXmlDocument
                .PresentationPart!.NotesMasterPart!;
            P.ShapeTree tree = notesMasterPart.NotesMaster!.CommonSlideData!
                .ShapeTree!;
            foreach (var child in tree.ChildElements.Where(child =>
                         child is not P.NonVisualGroupShapeProperties
                             and not P.GroupShapeProperties).ToArray()) {
                child.Remove();
            }
            var slideBounds = new PowerPointLayoutBox(OfficeIMO.OfficeLength.Emus(400000),OfficeIMO.OfficeLength.Emus(300000),                OfficeIMO.OfficeLength.Emus(4200000),OfficeIMO.OfficeLength.Emus(2500000));
            var bodyBounds = new PowerPointLayoutBox(OfficeIMO.OfficeLength.Emus(500000),OfficeIMO.OfficeLength.Emus(3300000),                OfficeIMO.OfficeLength.Emus(8100000),OfficeIMO.OfficeLength.Emus(2800000));
            tree.Append(
                CreateNotesMasterShape(2U, "Notes slide image", slideBounds,
                    P.PlaceholderValues.SlideImage),
                CreateNotesMasterShape(3U, "Notes body", bodyBounds,
                    P.PlaceholderValues.Body, "Notes body default"),
                CreateNotesMasterShape(4U, "Notes decoration",
                    new PowerPointLayoutBox(OfficeIMO.OfficeLength.Emus(8200000),OfficeIMO.OfficeLength.Emus(400000),OfficeIMO.OfficeLength.Emus(400000),OfficeIMO.OfficeLength.Emus(400000)),
                    placeholder: null, text: null,
                    shapeType: A.ShapeTypeValues.Ellipse));

            LegacyPptWritePreflightReport preflight = presentation
                .AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            byte[] bytes = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            LegacyPptSpecialMaster notesMaster = Assert.IsType<
                LegacyPptSpecialMaster>(LegacyPptDocument.Load(bytes)
                .NotesMaster);

            Assert.NotNull(notesMaster.RoundTripTheme?.ThemeXml);
            Assert.Equal(3, notesMaster.Shapes.Count);
            LegacyPptShape slideImage = Assert.Single(notesMaster.Shapes,
                shape => shape.Placeholder?.Kind
                    == LegacyPptPlaceholderKind.MasterNotesSlideImage);
            Assert.Equal(LegacyPptShapeKind.Rectangle, slideImage.Kind);
            Assert.Equal(ToEmus(ToMasterUnits(slideBounds.Left.ToEmus())),
                ToEmus(slideImage.Bounds.Left));
            LegacyPptShape body = Assert.Single(notesMaster.Shapes,
                shape => shape.Placeholder?.Kind
                    == LegacyPptPlaceholderKind.MasterNotesBody);
            Assert.Equal("Notes body default", body.Text);
            Assert.Equal(LegacyPptTextType.Notes, body.TextBody.TextType);
            LegacyPptShape decoration = Assert.Single(notesMaster.Shapes,
                shape => shape.Placeholder == null);
            Assert.Equal(LegacyPptShapeKind.Ellipse, decoration.Kind);
            Assert.All(notesMaster.Shapes, shape => Assert.Equal(
                slideImage.ShapeId >> 10, shape.ShapeId >> 10));

            using var stream = new MemoryStream(bytes);
            using PowerPointDocument reopened = PowerPointDocument.Load(
                stream);
            P.Shape[] projected = reopened.OpenXmlDocument.PresentationPart!
                .NotesMasterPart!.NotesMaster!.CommonSlideData!.ShapeTree!
                .Elements<P.Shape>().ToArray();
            Assert.Equal(3, projected.Length);
            Assert.Contains(projected, shape => shape.NonVisualShapeProperties?
                .ApplicationNonVisualDrawingProperties?.PlaceholderShape?
                .Type?.Value == P.PlaceholderValues.SlideImage);
            Assert.Contains(projected, shape => shape.TextBody?.InnerText
                == "Notes body default");
            Assert.Empty(reopened.ValidateDocument());
        }

        [Fact]
        public void NativeWriter_RejectsUnsupportedNotesMasterDrawing() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            presentation.AddSlide(PowerPointSlideLayoutType.Blank);
            presentation.OpenXmlDocument.PresentationPart!.NotesMasterPart!
                .NotesMaster!.CommonSlideData!.ShapeTree!
                .Append(new P.GraphicFrame());

            LegacyPptWritePreflightReport preflight = presentation
                .AnalyzeLegacyPptWrite();

            Assert.False(preflight.CanWrite);
            Assert.Contains(preflight.Findings, finding =>
                finding.Code == "ppt-write-notes-master-shape");
        }

        [Fact]
        public void NativeWriter_WritesHandoutMasterTopologyDrawingsAndBackground() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide(
                PowerPointSlideLayoutType.Blank);
            slide.Notes.Text = "Handout topology note";
            HandoutMasterPart handoutMasterPart = CreateHandoutMaster(presentation);
            P.CommonSlideData commonSlideData = handoutMasterPart.HandoutMaster!
                .CommonSlideData!;
            P.ShapeTree tree = commonSlideData.ShapeTree!;
            var dateBounds = new PowerPointLayoutBox(OfficeIMO.OfficeLength.Emus(350000),OfficeIMO.OfficeLength.Emus(300000),                OfficeIMO.OfficeLength.Emus(2600000),OfficeIMO.OfficeLength.Emus(450000));
            var headerBounds = new PowerPointLayoutBox(OfficeIMO.OfficeLength.Emus(3200000),OfficeIMO.OfficeLength.Emus(300000),                OfficeIMO.OfficeLength.Emus(5700000),OfficeIMO.OfficeLength.Emus(450000));
            tree.Append(
                CreateNotesMasterShape(2U, "Handout date", dateBounds,
                    P.PlaceholderValues.DateAndTime, "July 2026"),
                CreateNotesMasterShape(3U, "Handout header", headerBounds,
                    P.PlaceholderValues.Header, "Quarterly review"),
                CreateNotesMasterShape(4U, "Handout footer",
                    new PowerPointLayoutBox(OfficeIMO.OfficeLength.Emus(350000),OfficeIMO.OfficeLength.Emus(6200000),OfficeIMO.OfficeLength.Emus(6000000),OfficeIMO.OfficeLength.Emus(450000)),
                    P.PlaceholderValues.Footer, "Confidential"),
                CreateNotesMasterShape(5U, "Handout slide number",
                    new PowerPointLayoutBox(OfficeIMO.OfficeLength.Emus(8300000),OfficeIMO.OfficeLength.Emus(6200000),OfficeIMO.OfficeLength.Emus(600000),OfficeIMO.OfficeLength.Emus(450000)),
                    P.PlaceholderValues.SlideNumber, "1"),
                CreateNotesMasterShape(6U, "Handout decoration",
                    new PowerPointLayoutBox(OfficeIMO.OfficeLength.Emus(8450000),OfficeIMO.OfficeLength.Emus(950000),OfficeIMO.OfficeLength.Emus(400000),OfficeIMO.OfficeLength.Emus(400000)),
                    placeholder: null, text: null,
                    shapeType: A.ShapeTypeValues.Ellipse));
            commonSlideData.Background = new P.Background(
                new P.BackgroundProperties(
                    new A.SolidFill(
                        new A.RgbColorModelHex { Val = "334455" })));

            LegacyPptWritePreflightReport preflight = presentation
                .AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            byte[] bytes = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            LegacyPptDocument binary = LegacyPptDocument.Load(bytes);
            Assert.Equal(16U, binary.DocumentSettings!.HandoutMasterPersistId);
            LegacyPptSpecialMaster handoutMaster = Assert.IsType<
                LegacyPptSpecialMaster>(binary.HandoutMaster);

            Assert.Equal(LegacyPptSpecialMasterKind.Handout,
                handoutMaster.Kind);
            Assert.Equal(16U, handoutMaster.PersistId);
            Assert.NotNull(handoutMaster.RoundTripTheme?.ThemeXml);
            Assert.Equal(5, handoutMaster.Shapes.Count);
            Assert.Equal("334455", Assert.IsType<LegacyPptBackground>(
                handoutMaster.Background).ForegroundColor);
            LegacyPptShape date = Assert.Single(handoutMaster.Shapes,
                shape => shape.Placeholder?.Kind
                    == LegacyPptPlaceholderKind.MasterDate);
            Assert.Equal("July 2026", date.Text);
            Assert.Equal(ToEmus(ToMasterUnits(dateBounds.Left.ToEmus())),
                ToEmus(date.Bounds.Left));
            Assert.Equal("Quarterly review", Assert.Single(
                handoutMaster.Shapes, shape => shape.Placeholder?.Kind
                    == LegacyPptPlaceholderKind.MasterHeader).Text);
            Assert.Equal("Confidential", Assert.Single(
                handoutMaster.Shapes, shape => shape.Placeholder?.Kind
                    == LegacyPptPlaceholderKind.MasterFooter).Text);
            Assert.Equal("1", Assert.Single(handoutMaster.Shapes,
                shape => shape.Placeholder?.Kind
                    == LegacyPptPlaceholderKind.MasterSlideNumber).Text);
            Assert.Equal(LegacyPptShapeKind.Ellipse, Assert.Single(
                handoutMaster.Shapes, shape => shape.Placeholder == null).Kind);
            Assert.All(handoutMaster.Shapes, shape => Assert.Equal(
                date.ShapeId >> 10, shape.ShapeId >> 10));

            using var stream = new MemoryStream(bytes);
            using PowerPointDocument reopened = PowerPointDocument.Load(
                stream);
            HandoutMasterPart projectedPart = Assert.IsType<HandoutMasterPart>(
                reopened.OpenXmlDocument.PresentationPart!.HandoutMasterPart);
            P.Shape[] projected = projectedPart.HandoutMaster!.CommonSlideData!
                .ShapeTree!.Elements<P.Shape>().ToArray();
            Assert.Equal(5, projected.Length);
            Assert.Contains(projected, shape => shape.NonVisualShapeProperties?
                .ApplicationNonVisualDrawingProperties?.PlaceholderShape?
                .Type?.Value == P.PlaceholderValues.Header);
            Assert.Contains(projected, shape => shape.TextBody?.InnerText
                == "Quarterly review");
            A.SolidFill projectedBackground = Assert.IsType<A.SolidFill>(
                projectedPart.HandoutMaster.CommonSlideData.Background!
                    .BackgroundProperties!.GetFirstChild<A.SolidFill>());
            Assert.Equal("334455",
                projectedBackground.RgbColorModelHex!.Val!.Value);
            Assert.Empty(reopened.ValidateDocument());
        }

        [Fact]
        public void NativeWriter_WritesSpecialMasterAndNotesPagePictureBackgrounds() {
            byte[] imageBytes = PdfPngTestImages.CreateRgbPng(25, 135, 84);
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide(
                PowerPointSlideLayoutType.Blank);
            slide.Notes.Text = string.Empty;
            PresentationPart presentationPart = presentation.OpenXmlDocument
                .PresentationPart!;
            NotesMasterPart notesMasterPart = presentationPart
                .NotesMasterPart!;
            SetPictureBackground(notesMasterPart,
                notesMasterPart.NotesMaster!.CommonSlideData!, imageBytes);
            HandoutMasterPart handoutMasterPart = CreateHandoutMaster(
                presentation);
            SetPictureBackground(handoutMasterPart,
                handoutMasterPart.HandoutMaster!.CommonSlideData!, imageBytes);
            NotesSlidePart notesPart = slide.SlidePart.NotesSlidePart!;
            SetPictureBackground(notesPart,
                notesPart.NotesSlide!.CommonSlideData!, imageBytes);

            LegacyPptWritePreflightReport preflight = presentation
                .AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            byte[] bytes = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            LegacyPptDocument binary = LegacyPptDocument.Load(bytes);

            LegacyPptBackground notesMasterBackground = Assert.IsType<
                LegacyPptBackground>(Assert.IsType<LegacyPptSpecialMaster>(
                    binary.NotesMaster).Background);
            LegacyPptBackground handoutBackground = Assert.IsType<
                LegacyPptBackground>(Assert.IsType<LegacyPptSpecialMaster>(
                    binary.HandoutMaster).Background);
            LegacyPptBackground notesPageBackground = Assert.IsType<
                LegacyPptBackground>(Assert.IsType<LegacyPptNotesPage>(
                    Assert.Single(binary.Slides).NotesPage).Background);
            Assert.Equal(string.Empty, Assert.IsType<LegacyPptNotesPage>(
                Assert.Single(binary.Slides).NotesPage).Text);
            Assert.All(new[] { notesMasterBackground, handoutBackground,
                    notesPageBackground }, background => {
                Assert.Equal(LegacyPptBackgroundKind.Picture,
                    background.Kind);
                Assert.Equal(imageBytes, background.Picture!.ImageBytes);
            });
            Assert.Equal(3U, Assert.Single(binary.BlipStoreEntries)
                .ReferenceCount);

            using var stream = new MemoryStream(bytes, writable: false);
            using PowerPointDocument reopened =
                PowerPointDocument.Load(stream);
            Assert.NotNull(reopened.OpenXmlDocument.PresentationPart!
                .NotesMasterPart!.NotesMaster!.CommonSlideData!.Background!
                .BackgroundProperties!.GetFirstChild<A.BlipFill>());
            Assert.NotNull(reopened.OpenXmlDocument.PresentationPart!
                .HandoutMasterPart!.HandoutMaster!.CommonSlideData!.Background!
                .BackgroundProperties!.GetFirstChild<A.BlipFill>());
            Assert.NotNull(reopened.Slides[0].SlidePart.NotesSlidePart!
                .NotesSlide!.CommonSlideData!.Background!
                .BackgroundProperties!.GetFirstChild<A.BlipFill>());
            Assert.Empty(reopened.ValidateDocument());
        }

        [Fact]
        public void ImportedMasterPictureBackgroundEdits_AppendOneDeduplicatedBlip() {
            byte[] imageBytes = PdfPngTestImages.CreateRgbPng(74, 34, 194);
            byte[] sourceBytes;
            using (PowerPointDocument created =
                   PowerPointDocument.Create()) {
                PowerPointSlide slide = created.AddSlide(
                    PowerPointSlideLayoutType.Blank);
                slide.Notes.Text = "Preserved picture background note";
                PresentationPart presentationPart = created.OpenXmlDocument
                    .PresentationPart!;
                SlideMasterPart mainMaster = presentationPart.SlideMasterParts
                    .First();
                mainMaster.SlideMaster!.CommonSlideData!.Background =
                    CreateSolidBackground("112233");
                NotesMasterPart notesMaster = presentationPart.NotesMasterPart!;
                notesMaster.NotesMaster!.CommonSlideData!.Background =
                    CreateSolidBackground("223344");
                HandoutMasterPart handoutMaster = CreateHandoutMaster(created);
                handoutMaster.HandoutMaster!.CommonSlideData!.Background =
                    CreateSolidBackground("334455");
                slide.SlidePart.NotesSlidePart!.NotesSlide!.CommonSlideData!
                    .Background = CreateSolidBackground("445566");
                sourceBytes = created.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument original = LegacyPptDocument.Load(
                sourceBytes);

            using var input = new MemoryStream(sourceBytes, writable: false);
            using PowerPointDocument imported = PowerPointDocument.Load(
                input);
            PresentationPart importedPart = imported.OpenXmlDocument
                .PresentationPart!;
            SlideMasterPart importedMain = importedPart.SlideMasterParts.First();
            SetPictureBackground(importedMain,
                importedMain.SlideMaster!.CommonSlideData!, imageBytes);
            NotesMasterPart importedNotesMaster = importedPart.NotesMasterPart!;
            SetPictureBackground(importedNotesMaster,
                importedNotesMaster.NotesMaster!.CommonSlideData!, imageBytes);
            HandoutMasterPart importedHandout = importedPart.HandoutMasterPart!;
            SetPictureBackground(importedHandout,
                importedHandout.HandoutMaster!.CommonSlideData!, imageBytes);

            LegacyPptWritePreflightReport preflight = imported
                .AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            byte[] savedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            LegacyPptDocument saved = LegacyPptDocument.Load(savedBytes);

            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));
            Assert.Equal(original.Package.UserEdits.Count + 1,
                saved.Package.UserEdits.Count);
            Assert.Equal(3U, Assert.Single(saved.BlipStoreEntries)
                .ReferenceCount);
            Assert.Equal(imageBytes, Assert.IsType<LegacyPptBackground>(
                Assert.Single(saved.Masters).Background).Picture!.ImageBytes);
            Assert.Equal(imageBytes, Assert.IsType<LegacyPptBackground>(
                Assert.IsType<LegacyPptSpecialMaster>(saved.NotesMaster)
                    .Background).Picture!.ImageBytes);
            Assert.Equal(imageBytes, Assert.IsType<LegacyPptBackground>(
                Assert.IsType<LegacyPptSpecialMaster>(saved.HandoutMaster)
                    .Background).Picture!.ImageBytes);
            using var reopenedInput = new MemoryStream(savedBytes,
                writable: false);
            using PowerPointDocument reopened = PowerPointDocument.Load(
                reopenedInput);
            Assert.Empty(reopened.ValidateDocument());
            Assert.Equal(savedBytes,
                reopened.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Fact]
        public void ImportedNotesPagePictureBackgroundEdit_AppendsPreservingBlip() {
            byte[] imageBytes = PdfPngTestImages.CreateRgbPng(91, 61, 31);
            byte[] sourceBytes;
            using (PowerPointDocument created =
                   PowerPointDocument.Create()) {
                PowerPointSlide slide = created.AddSlide(
                    PowerPointSlideLayoutType.Blank);
                slide.Notes.Text = "Notes page picture";
                slide.SlidePart.NotesSlidePart!.NotesSlide!.CommonSlideData!
                    .Background = CreateSolidBackground("123456");
                sourceBytes = created.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument original = LegacyPptDocument.Load(
                sourceBytes);

            using var input = new MemoryStream(sourceBytes, writable: false);
            using PowerPointDocument imported = PowerPointDocument.Load(
                input);
            NotesSlidePart notesPart = imported.Slides[0].SlidePart
                .NotesSlidePart!;
            SetPictureBackground(notesPart,
                notesPart.NotesSlide!.CommonSlideData!, imageBytes);

            Assert.True(imported.HasOnlyLegacyPptPreservableChanges);
            LegacyPptWritePreflightReport preflight = imported
                .AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            byte[] savedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            LegacyPptDocument saved = LegacyPptDocument.Load(savedBytes);

            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));
            Assert.Equal(1U, Assert.Single(saved.BlipStoreEntries)
                .ReferenceCount);
            Assert.Equal(imageBytes, Assert.IsType<LegacyPptBackground>(
                Assert.IsType<LegacyPptNotesPage>(Assert.Single(saved.Slides)
                    .NotesPage).Background).Picture!.ImageBytes);
        }

        [Fact]
        public void NativeWriter_RejectsUnsupportedHandoutMasterDrawing() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            presentation.AddSlide(PowerPointSlideLayoutType.Blank);
            HandoutMasterPart handoutMasterPart = CreateHandoutMaster(presentation);
            handoutMasterPart.HandoutMaster!.CommonSlideData!.ShapeTree!
                .Append(new P.GraphicFrame());

            LegacyPptWritePreflightReport preflight = presentation
                .AnalyzeLegacyPptWrite();

            Assert.False(preflight.CanWrite);
            Assert.Contains(preflight.Findings, finding =>
                finding.Code == "ppt-write-handout-master-shape");
        }

        private static HandoutMasterPart CreateHandoutMaster(
            PowerPointDocument presentation) {
            PresentationPart presentationPart = presentation.OpenXmlDocument
                .PresentationPart!;
            HandoutMasterPart handoutMasterPart = presentationPart
                .AddNewPart<HandoutMasterPart>();
            P.ShapeTree notesTree = presentationPart.NotesMasterPart!
                .NotesMaster!.CommonSlideData!.ShapeTree!;
            var tree = new P.ShapeTree(
                notesTree.GetFirstChild<P.NonVisualGroupShapeProperties>()!
                    .CloneNode(true),
                notesTree.GetFirstChild<P.GroupShapeProperties>()!
                    .CloneNode(true));
            P.ColorMap colorMap = (P.ColorMap)presentationPart
                .SlideMasterParts.First().SlideMaster!.ColorMap!
                .CloneNode(true);
            handoutMasterPart.HandoutMaster = new P.HandoutMaster(
                new P.CommonSlideData(tree), colorMap);
            ThemePart themePart = handoutMasterPart.AddNewPart<ThemePart>();
            themePart.Theme = (A.Theme)presentationPart.SlideMasterParts.First()
                .ThemePart!.Theme!.CloneNode(true);

            P.Presentation root = presentationPart.Presentation!;
            P.HandoutMasterIdList list = root.HandoutMasterIdList
                ??= new P.HandoutMasterIdList();
            var id = new P.HandoutMasterId();
            id.SetAttribute(new OpenXmlAttribute("r", "id", PowerPointUtils.RelationshipIdNamespace,
                presentationPart.GetIdOfPart(handoutMasterPart)));
            list.Append(id);
            return handoutMasterPart;
        }

        private static P.Shape CreateNotesMasterShape(uint id, string name,
            PowerPointLayoutBox bounds, P.PlaceholderValues? placeholder,
            string? text = null,
            A.ShapeTypeValues? shapeType = null) {
            var applicationProperties =
                new P.ApplicationNonVisualDrawingProperties();
            if (placeholder.HasValue) {
                applicationProperties.Append(new P.PlaceholderShape {
                    Type = placeholder.Value,
                    Index = id - 2U
                });
            }
            var shape = new P.Shape(
                new P.NonVisualShapeProperties(
                    new P.NonVisualDrawingProperties { Id = id, Name = name },
                    new P.NonVisualShapeDrawingProperties(),
                    applicationProperties),
                new P.ShapeProperties(
                    new A.Transform2D(
                        new A.Offset { X = bounds.Left.ToEmus(), Y = bounds.Top.ToEmus() },
                        new A.Extents {
                            Cx = bounds.Width.ToEmus(),
                            Cy = bounds.Height.ToEmus()
                        }),
                    new A.PresetGeometry(new A.AdjustValueList()) {
                        Preset = shapeType ?? A.ShapeTypeValues.Rectangle
                    }));
            if (text != null) {
                shape.Append(new P.TextBody(
                    new A.BodyProperties(),
                    new A.ListStyle(),
                    new A.Paragraph(
                        new A.Run(new A.Text(text)),
                        new A.EndParagraphRunProperties())));
            }
            return shape;
        }
    }
}

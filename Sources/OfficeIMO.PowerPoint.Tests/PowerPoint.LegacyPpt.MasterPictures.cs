using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing.Binary;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Capabilities;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using OfficeIMO.PowerPoint.LegacyPpt.Write;
using OfficeIMO.Tests.Pdf;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class PowerPointLegacyPptMasterTests {
        [Fact]
        public void NativeWriter_WritesDeduplicatedPicturesOnAllMasterTypes() {
            byte[] imageBytes = PdfPngTestImages.CreateRgbPng(62, 122, 202);
            using PowerPointDocument seed =
                PowerPointDocument.Create();
            seed.AddSlide(PowerPointSlideLayoutType.Blank);
            using var presentation = PowerPointPackageFixture.LoadEdited(seed, package => {
                PresentationPart presentationPart = package.PresentationPart!;
                SlideMasterPart mainPart = presentationPart.SlideMasterParts
                    .Single();
                NotesMasterPart notesPart = presentationPart.NotesMasterPart!;
                HandoutMasterPart handoutPart = CreateHandoutMaster(package);
                P.Picture hiddenMainPicture = AddPictureShape(mainPart,
                    mainPart.SlideMaster!.CommonSlideData!.ShapeTree!, imageBytes,
                    100U, 200000L);
                hiddenMainPicture.NonVisualPictureProperties!
                    .NonVisualDrawingProperties!.Hidden = true;
                AddPictureShape(notesPart,
                    notesPart.NotesMaster!.CommonSlideData!.ShapeTree!, imageBytes,
                    101U, 400000L);
                AddPictureShape(handoutPart,
                    handoutPart.HandoutMaster!.CommonSlideData!.ShapeTree!,
                    imageBytes, 102U, 600000L);
            });

            LegacyPptWritePreflightReport preflight = presentation
                .AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            byte[] bytes = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            LegacyPptDocument binary = LegacyPptDocument.Load(bytes);

            AssertMasterPicture(Assert.Single(binary.Masters).Shapes,
                imageBytes, expectedHidden: true);
            AssertMasterPicture(Assert.IsType<LegacyPptSpecialMaster>(
                binary.NotesMaster).Shapes, imageBytes);
            AssertMasterPicture(Assert.IsType<LegacyPptSpecialMaster>(
                binary.HandoutMaster).Shapes, imageBytes);
            Assert.Equal(3U, Assert.Single(binary.BlipStoreEntries)
                .ReferenceCount);

            using var input = new MemoryStream(bytes, writable: false);
            using PowerPointDocument reopened =
                PowerPointDocument.Load(input);
            AssertProjectedMasterPicture(ReadMasterShapesThroughView(MainMaster(reopened), out _),
                imageBytes, expectedHidden: true);
            AssertProjectedMasterPicture(ReadMasterShapesThroughView(NotesMaster(reopened), out _), imageBytes);
            AssertProjectedMasterPicture(ReadMasterShapesThroughView(HandoutMaster(reopened), out _), imageBytes);
            Assert.Empty(reopened.ValidateWithSchema());
            Assert.Equal(bytes,
                reopened.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Fact]
        public void NativeWriter_RasterizesUnsupportedTablesOnMastersWhenAllowed() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide(
                PowerPointSlideLayoutType.Blank);
            PowerPointTable sourceTable = slide.AddTable(2,2);
            sourceTable.GetCell(0, 0).Text = "Merged master";
            sourceTable.MergeCells(0, 0, 0, 1);
            const int p = OfficeXmlNamespaces.PresentationML;
            OfficeXmlNode masterTable = sourceTable.XmlElement.Clone(preserveMarkup: true);
            OfficeXmlNode drawing = PowerPointShape.NonVisualDrawingElement(masterTable, create: false);
            drawing.SetAttribute("id", "100");
            drawing.SetAttribute("name", "Merged master table");
            slide.RemoveShape(sourceTable);
            var masterPart = MainMaster(presentation);
            masterPart.Root.Child(p, "cSld").Child(p, "spTree").Append(masterTable);
            masterPart.MarkEdited();

            LegacyPptWriteFinding finding = Assert.Single(presentation
                .AnalyzeLegacyPptWrite().Findings, item =>
                    item.Code == "ppt-write-master-table");
            Assert.Equal(LegacyPptFeature.Tables, finding.Feature);
            Assert.Throws<NotSupportedException>(() => presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));

            byte[] bytes = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt,
                    LossPolicy = OfficeConversionLossPolicy.Allow
                });
            LegacyPptDocument binary = LegacyPptDocument.Load(bytes);
            Assert.Contains(Assert.Single(binary.Masters).Shapes,
                shape => shape.Kind == LegacyPptShapeKind.Picture);

            using var input = new MemoryStream(bytes, writable: false);
            using PowerPointDocument reopened =
                PowerPointDocument.Load(input);
            Assert.Contains(ReadMasterShapesThroughView(
                MainMaster(reopened), out _),
                shape => shape is PowerPointImage);
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void NativeWriter_MaterializesLayoutPicturesIntoAffectedSlides() {
            byte[] imageBytes = PdfPngTestImages.CreateRgbPng(142, 82, 42);
            using PowerPointDocument seed =
                PowerPointDocument.Create();
            int layoutIndex = seed.GetLayoutIndex(
                PowerPointSlideLayoutType.Blank);
            seed.AddSlide(0, layoutIndex);
            seed.AddSlide(0, layoutIndex);
            using var presentation = PowerPointPackageFixture.LoadEdited(seed, package => {
                SlideMasterPart masterPart = package.PresentationPart!.SlideMasterParts.Single();
                SlideLayoutPart layoutPart = masterPart.SlideLayoutParts
                    .ElementAt(layoutIndex);
                AddPictureShape(layoutPart,
                    layoutPart.SlideLayout!.CommonSlideData!.ShapeTree!,
                    imageBytes, 100U, 350000L);
            });

            LegacyPptWritePreflightReport preflight = presentation
                .AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            byte[] bytes = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            LegacyPptDocument binary = LegacyPptDocument.Load(bytes);

            Assert.All(binary.Slides, slide => AssertMasterPicture(
                slide.Shapes, imageBytes));
            Assert.Equal(2U, Assert.Single(binary.BlipStoreEntries)
                .ReferenceCount);

            using var input = new MemoryStream(bytes, writable: false);
            using PowerPointDocument reopened =
                PowerPointDocument.Load(input);
            Assert.All(reopened.Slides, slide => Assert.Equal(imageBytes,
                Assert.Single(slide.Images).GetImageBytes()));
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void ImportedMasterPictureVisibilityEdit_IsIncremental() {
            byte[] imageBytes = PdfPngTestImages.CreateRgbPng(82, 42, 122);
            byte[] sourceBytes;
            using (PowerPointDocument source =
                   PowerPointDocument.Create()) {
                source.AddSlide(PowerPointSlideLayoutType.Blank);
                using var authored = PowerPointPackageFixture.LoadEdited(source, package => {
                    SlideMasterPart masterPart = package.PresentationPart!.SlideMasterParts.Single();
                    P.Picture picture = AddPictureShape(masterPart,
                        masterPart.SlideMaster!.CommonSlideData!.ShapeTree!,
                        imageBytes, 100U, 250000L);
                    picture.NonVisualPictureProperties!
                        .NonVisualDrawingProperties!.Hidden = true;
                });
                sourceBytes = authored.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument original = LegacyPptDocument.Load(
                sourceBytes);

            byte[] editedBytes;
            using (var input = new MemoryStream(sourceBytes,
                       writable: false))
            using (PowerPointDocument imported = PowerPointDocument
                       .Load(input)) {
                PowerPointImage picture = Assert.IsType<PowerPointImage>(
                    Assert.Single(ReadMasterShapesThroughView(
                        MainMaster(imported), out _), shape =>
                        shape is PowerPointImage));
                Assert.True(picture.Hidden);
                picture.Hidden = false;

                LegacyPptWritePreflightReport preflight = imported
                    .AnalyzeLegacyPptWrite();
                Assert.True(preflight.CanWrite,
                    string.Join(Environment.NewLine, preflight.Findings));
                editedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument edited = LegacyPptDocument.Load(
                editedBytes);
            Assert.False(Assert.Single(Assert.Single(edited.Masters).Shapes,
                shape => shape.Kind == LegacyPptShapeKind.Picture)
                .Style.Hidden ?? false);
            Assert.Equal(original.Package.UserEdits.Count + 1,
                edited.Package.UserEdits.Count);
            Assert.True(edited.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));

            using var editedInput = new MemoryStream(editedBytes,
                writable: false);
            using PowerPointDocument reopened = PowerPointDocument
                .Load(editedInput);
            PowerPointImage reopenedPicture = Assert.IsType<
                PowerPointImage>(Assert.Single(ReadMasterShapesThroughView(MainMaster(reopened), out _),
                shape => shape is PowerPointImage));
            Assert.False(reopenedPicture.Hidden);
            Assert.Equal(editedBytes,
                reopened.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Fact]
        public void NativeWriter_RejectsPicturesOnUnusedOrdinaryLayouts() {
            byte[] imageBytes = PdfPngTestImages.CreateRgbPng(52, 92, 132);
            using PowerPointDocument seed =
                PowerPointDocument.Create();
            seed.AddSlide(PowerPointSlideLayoutType.Blank);
            using var presentation = PowerPointPackageFixture.LoadEdited(seed, package => {
                SlideMasterPart masterPart = package.PresentationPart!.SlideMasterParts.Single();
                int unusedLayoutIndex = seed.GetLayoutIndex(
                    PowerPointSlideLayoutType.Title);
                SlideLayoutPart unusedLayout = masterPart.SlideLayoutParts
                    .ElementAt(unusedLayoutIndex);
                AddPictureShape(unusedLayout,
                    unusedLayout.SlideLayout!.CommonSlideData!.ShapeTree!,
                    imageBytes, 100U, 350000L);
            });

            LegacyPptWritePreflightReport preflight = presentation
                .AnalyzeLegacyPptWrite();

            Assert.False(preflight.CanWrite);
            LegacyPptWriteFinding finding = Assert.Single(
                preflight.Findings, item =>
                    item.Code == "ppt-write-layout-picture");
            Assert.Equal(LegacyPptFeature.Layouts, finding.Feature);
            Assert.Contains("does not materialize into any owning slide",
                finding.Description);
        }

        [Fact]
        public void NativeWriter_RejectsLayoutPicturesHiddenByOwningSlides() {
            byte[] imageBytes = PdfPngTestImages.CreateRgbPng(72, 112, 152);
            using PowerPointDocument seed =
                PowerPointDocument.Create();
            int layoutIndex = seed.GetLayoutIndex(
                PowerPointSlideLayoutType.Blank);
            seed.AddSlide(0, layoutIndex);
            using var presentation = PowerPointPackageFixture.LoadEdited(seed, package => {
                SlideMasterPart masterPart = package.PresentationPart!.SlideMasterParts.Single();
                SlideLayoutPart layout = masterPart.SlideLayoutParts
                    .ElementAt(layoutIndex);
                AddPictureShape(layout,
                    layout.SlideLayout!.CommonSlideData!.ShapeTree!, imageBytes,
                    100U, 350000L);
                package.PresentationPart!.SlideParts.Single().Slide.ShowMasterShapes = false;
            });

            LegacyPptWritePreflightReport preflight = presentation
                .AnalyzeLegacyPptWrite();

            Assert.False(preflight.CanWrite);
            Assert.Contains(preflight.Findings, finding =>
                finding.Code == "ppt-write-layout-picture"
                && finding.Description.Contains("does not materialize",
                    StringComparison.Ordinal));
        }

        [Fact]
        public void NativeWriter_RejectsLayoutPicturesOverriddenOnAllSlides() {
            byte[] imageBytes = PdfPngTestImages.CreateRgbPng(92, 132, 172);
            using PowerPointDocument seed =
                PowerPointDocument.Create();
            int layoutIndex = seed.GetLayoutIndex(PowerPointSlideLayoutType.Blank);
            PowerPointSlide slide = seed.AddSlide(0, layoutIndex);
            using var image = new MemoryStream(imageBytes, writable: false);
            slide.AddImage(image, OfficeIMO.Drawing.OfficeImageFormat.Png,
                OfficeLength.Emus(450000L), OfficeLength.Emus(300000L), OfficeLength.Emus(800000L), OfficeLength.Emus(600000L));

            using var presentation = PowerPointPackageFixture.LoadEdited(seed, package => {
                SlideMasterPart masterPart = package.PresentationPart!.SlideMasterParts.Single();
                SlideLayoutPart layout = masterPart.SlideLayoutParts.ElementAt(layoutIndex);
                P.Picture layoutPicture = AddPictureShape(layout, layout.SlideLayout!.CommonSlideData!.ShapeTree!, imageBytes,
                    100U, 350000L);
                AddPicturePlaceholder(layoutPicture, 7U);
                P.Picture slidePicture = package.PresentationPart!.SlideParts.Single().Slide.CommonSlideData!.ShapeTree!.Elements<P.Picture>().Single();
                AddPicturePlaceholder(slidePicture, 7U);
            });

            LegacyPptWritePreflightReport preflight = presentation
                .AnalyzeLegacyPptWrite();

            Assert.False(preflight.CanWrite);
            Assert.Contains(preflight.Findings, finding =>
                finding.Code == "ppt-write-layout-picture");
        }

        [Fact]
        public void NativeWriter_RejectsMediaPicturesOnMasters() {
            byte[] imageBytes = PdfPngTestImages.CreateRgbPng(22, 42, 62);
            using PowerPointDocument seed =
                PowerPointDocument.Create();
            seed.AddSlide(PowerPointSlideLayoutType.Blank);
            using var presentation = PowerPointPackageFixture.LoadEdited(seed, package => {
                SlideMasterPart masterPart = package.PresentationPart!.SlideMasterParts.Single();
                P.Picture picture = AddPictureShape(masterPart,
                    masterPart.SlideMaster!.CommonSlideData!.ShapeTree!,
                    imageBytes, 100U, 350000L);
                picture.NonVisualPictureProperties!
                    .ApplicationNonVisualDrawingProperties!
                    .Append(new A.AudioFromFile { Link = "rIdMissingAudio" });
            });

            LegacyPptWritePreflightReport preflight = presentation
                .AnalyzeLegacyPptWrite();

            Assert.False(preflight.CanWrite);
            Assert.Contains(preflight.Findings, finding =>
                finding.Code == "ppt-write-master-shape");
        }

        [Fact]
        public void NativeWriter_RejectsPictureLocksWithoutExactMapping() {
            byte[] imageBytes = PdfPngTestImages.CreateRgbPng(32, 72, 112);
            using PowerPointDocument seed =
                PowerPointDocument.Create();
            seed.AddSlide(PowerPointSlideLayoutType.Blank);
            using var presentation = PowerPointPackageFixture.LoadEdited(seed, package => {
                SlideMasterPart masterPart = package.PresentationPart!.SlideMasterParts.Single();
                P.Picture picture = AddPictureShape(masterPart,
                    masterPart.SlideMaster!.CommonSlideData!.ShapeTree!,
                    imageBytes, 100U, 350000L);
                picture.NonVisualPictureProperties!
                    .NonVisualPictureDrawingProperties!
                    .GetFirstChild<A.PictureLocks>()!.NoResize = true;
            });

            LegacyPptWritePreflightReport preflight = presentation
                .AnalyzeLegacyPptWrite();

            Assert.False(preflight.CanWrite);
            Assert.Contains(preflight.Findings, finding =>
                finding.Code == "ppt-write-picture"
                && finding.Description.Contains("no-resize",
                    StringComparison.Ordinal));
        }

        private static P.Picture AddPictureShape(OpenXmlPart ownerPart,
            P.ShapeTree tree, byte[] imageBytes, uint id, long left) {
            ImagePart imagePart = ownerPart.AddNewPart<ImagePart>("image/png");
            using (var image = new MemoryStream(imageBytes, writable: false)) {
                imagePart.FeedData(image);
            }
            var picture = new P.Picture(
                new P.NonVisualPictureProperties(
                    new P.NonVisualDrawingProperties {
                        Id = id,
                        Name = $"Master picture {id}"
                    },
                    new P.NonVisualPictureDrawingProperties(
                        new A.PictureLocks {
                            NoGrouping = true,
                            NoSelection = true,
                            NoRotation = true,
                            NoChangeAspect = true,
                            NoMove = true,
                            NoEditPoints = true,
                            NoAdjustHandles = true,
                            NoCrop = true,
                            NoChangeShapeType = true
                        }) {
                        PreferRelativeResize = true
                    },
                    new P.ApplicationNonVisualDrawingProperties()),
                new P.BlipFill(
                    new A.Blip { Embed = ownerPart.GetIdOfPart(imagePart) },
                    new A.Stretch(new A.FillRectangle())),
                new P.ShapeProperties(
                    new A.Transform2D(
                        new A.Offset { X = left, Y = 300000L },
                        new A.Extents { Cx = 800000L, Cy = 600000L }),
                    new A.PresetGeometry(new A.AdjustValueList()) {
                        Preset = A.ShapeTypeValues.Rectangle
                    }));
            tree.Append(picture);
            return picture;
        }

        private static void AddPicturePlaceholder(P.Picture picture,
            uint index) {
            picture.NonVisualPictureProperties!
                .ApplicationNonVisualDrawingProperties!
                .Append(new P.PlaceholderShape {
                    Type = P.PlaceholderValues.Picture,
                    Index = index
                });
        }

        private static void AssertMasterPicture(
            IReadOnlyList<LegacyPptShape> shapes, byte[] imageBytes,
            bool expectedHidden = false) {
            LegacyPptShape picture = Assert.Single(shapes,
                shape => shape.Kind == LegacyPptShapeKind.Picture);
            Assert.Equal(imageBytes, picture.Picture!.ImageBytes);
            Assert.Equal(expectedHidden, picture.Style.Hidden ?? false);
            OfficeArtShapeProtection protection =
                OfficeArtShapeProtection.Decode(picture.Style.Properties);
            Assert.True(protection.LockAgainstGrouping);
            Assert.True(protection.LockAgainstSelect);
            Assert.True(protection.LockRotation);
            Assert.True(protection.LockAspectRatio);
            Assert.True(protection.LockPosition);
            Assert.True(protection.LockCropping);
            Assert.True(protection.LockVertices);
            Assert.True(protection.LockAdjustHandles);
            Assert.Null(protection.LockAgainstUngrouping);
            Assert.Null(protection.LockText);
            string propertyDump = string.Join(", ", picture.Style.Properties
                .Select(property => $"0x{property.PropertyId:X4}=0x{property.Value:X8}"));
            Assert.True(picture.Style.PreferRelativeResize, propertyDump);
            Assert.True(picture.Style.LockShapeType, propertyDump);
        }

        private static void AssertProjectedMasterPicture(
            IReadOnlyList<PowerPointShape> shapes, byte[] imageBytes,
            bool expectedHidden = false) {
            PowerPointImage picture = Assert.IsType<PowerPointImage>(
                Assert.Single(shapes, shape => shape is PowerPointImage));
            Assert.Equal(imageBytes, picture.GetImageBytes());
            Assert.Equal(expectedHidden, picture.Hidden);
            var markup = new P.Picture(System.Text.Encoding.UTF8.GetString(picture.XmlElement.OuterXml()));
            A.PictureLocks locks = Assert.IsType<A.PictureLocks>(
                markup.NonVisualPictureProperties?
                    .NonVisualPictureDrawingProperties?.FirstChild);
            Assert.True(locks.NoGrouping);
            Assert.True(locks.NoSelection);
            Assert.True(locks.NoRotation);
            Assert.True(locks.NoChangeAspect);
            Assert.True(locks.NoMove);
            Assert.True(locks.NoEditPoints);
            Assert.True(locks.NoAdjustHandles);
            Assert.True(locks.NoCrop);
            Assert.True(locks.NoChangeShapeType);
            Assert.True(markup
                .NonVisualPictureProperties?
                .NonVisualPictureDrawingProperties?
                .PreferRelativeResize);
        }
    }
}

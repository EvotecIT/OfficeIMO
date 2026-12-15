using OfficeIMO.PowerPoint.Legacy;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using System.Buffers.Binary;
using System.Text;
using OfficeIMO.OpenXml.Internal;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using OfficeIMO.PowerPoint.LegacyPpt.Write;
using OfficeIMO.Tests.Pdf;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class PowerPointLegacyPptMasterTests {
        // Reads a master's shapes as the binary writer does: through a view of the package captured now.
        internal static IReadOnlyList<PowerPointShape> ReadMasterShapesThroughView(
            PowerPointPartRef part, out string? reason) {
            PowerPointDocument document = part.Document!;
            using LegacyPptPackageView view = LegacyPptPackageView.Capture(document);
            return LegacyPptWriter.ReadMasterShapesForWrite(document, view.Part(part.Name), out reason);
        }

        internal static PowerPointPartRef MainMaster(PowerPointDocument document, int index = 0) =>
            document.PresentationPartRef.RelatedParts(PowerPointPartRef.SlideMasterRelationshipType).ElementAt(index);

        private static PowerPointPartRef NotesMaster(PowerPointDocument document) =>
            document.PresentationPartRef.RelatedPart(OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "notesMaster");

        private static PowerPointPartRef HandoutMaster(PowerPointDocument document) =>
            document.PresentationPartRef.RelatedPart(OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "handoutMaster");

        [Fact]
        public void ImportedMainMasterShapeMove_AppendsPreservingIncrementalRecord() {
            LegacyPptDocument original = LegacyPptDocument.Load(FixturePath);
            LegacyPptMaster[] mainMasters = original.Masters
                .Where(master => master.IsMainMaster).ToArray();
            int masterIndex = Array.FindIndex(mainMasters,
                master => master.Shapes.Count > 0);
            Assert.True(masterIndex >= 0);
            LegacyPptMaster originalMaster = mainMasters[masterIndex];

            using PowerPointDocument imported = PowerPointDocument.Load(
                FixturePath);
            PowerPointPartRef masterPart = MainMaster(imported, masterIndex);
            IReadOnlyList<PowerPointShape> projectedShapes = ReadMasterShapesThroughView(masterPart, out string? reason);
            Assert.Null(reason);
            Assert.Equal(originalMaster.Shapes.Count, projectedShapes.Count);
            PowerPointShape projectedShape = projectedShapes[0];
            long expectedLeft = projectedShape.Left.ToEmus() + 15875L;
            projectedShape.Left= OfficeIMO.OfficeLength.Emus(expectedLeft);
            SetFixtureBackground(masterPart, CreateSolidBackground("0F1E2D"));

            PptWritePreflightReport preflight = imported
                .AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            LegacyPptDocument saved = LegacyPptDocument.Load(
                imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            LegacyPptMaster savedMaster = Assert.Single(saved.Masters,
                master => master.MasterId == originalMaster.MasterId);

            Assert.Equal(originalMaster.Shapes[0].Bounds.Left + 10,
                savedMaster.Shapes[0].Bounds.Left);
            Assert.Equal("0F1E2D", Assert.IsType<LegacyPptBackground>(
                savedMaster.Background).ForegroundColor);
            Assert.Equal(original.Package.UserEdits.Count + 1,
                saved.Package.UserEdits.Count);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));
            AssertUnrelatedMasterChildrenEqual(original, saved,
                originalMaster.PersistId);

            using var stream = new MemoryStream(saved.Package.CopyOriginalBytes());
            using PowerPointDocument reopened =
                PowerPointDocument.Load(stream);
            PowerPointPartRef reopenedMaster = MainMaster(reopened, masterIndex);
            PowerPointShape reopenedShape = ReadMasterShapesThroughView(reopenedMaster, out _)[0];
            Assert.Equal(expectedLeft, reopenedShape.Left.ToEmus());
            Assert.Equal("0F1E2D", ReadMasterBackground(reopenedMaster)
                .BackgroundProperties!.GetFirstChild<A.SolidFill>()!.RgbColorModelHex!.Val!.Value);
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void ImportedMainMasterTextAndPlaceholderEdits_AppendPreservingRecords() {
            byte[] sourceBytes = CreateBinaryWithEditableMasterText();
            LegacyPptDocument original = LegacyPptDocument.Load(sourceBytes);
            LegacyPptMaster originalMaster = Assert.Single(original.Masters);

            using var input = new MemoryStream(sourceBytes);
            using PowerPointDocument imported =
                PowerPointDocument.Load(input);
            PowerPointPartRef masterPart = MainMaster(imported);
            PowerPointTextBox textBox = Assert.IsType<PowerPointTextBox>(
                Assert.Single(ReadMasterShapesThroughView(
                    masterPart, out _)));
            textBox.Text = "Edited label";
            PowerPointParagraph paragraph = Assert.Single(textBox.Paragraphs);
            Assert.Single(paragraph.Runs).SetFixtureRunProperties(new A.RunProperties(
                new A.LatinFont { Typeface = "OfficeIMO Master" }) {
                Bold = true,
                FontSize = 2800
            });
            paragraph.SetFixtureParagraphProperties(new A.ParagraphProperties {
                Alignment = A.TextAlignmentTypeValues.Center
            });
            textBox.TextMargins(global::OfficeIMO.OfficeLength.Points(5), global::OfficeIMO.OfficeLength.Points(6), global::OfficeIMO.OfficeLength.Points(7), global::OfficeIMO.OfficeLength.Points(8));
            textBox.TextVerticalAlignment =
                OfficeTextVerticalAlignment.Bottom;
            textBox.TextDirection = OfficeDrawingTextDirection.Vertical;
            textBox.TextAutoFit = PowerPointTextAutoFit.None;
            textBox.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "txBody")
                .Child(OfficeXmlNamespaces.DrawingML, "bodyPr").SetAttribute("wrap", "none");
            masterPart.MarkEdited();
            textBox.PlaceholderType = PowerPointPlaceholderType.Title;
            textBox.PlaceholderIndex = 3;
            textBox.PlaceholderSize = PowerPointPlaceholderSize.Half;

            Assert.True(imported.AnalyzeLegacyPptWrite().CanWrite);
            byte[] savedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            LegacyPptDocument saved = LegacyPptDocument.Load(savedBytes);
            LegacyPptMaster savedMaster = Assert.Single(saved.Masters);

            Assert.Equal("Edited label", Assert.Single(savedMaster.Shapes).Text);
            LegacyPptShape savedShape = Assert.Single(savedMaster.Shapes);
            LegacyPptCharacterRun savedRun = Assert.Single(savedShape.TextBody
                .CharacterRuns, run => run.Text == "Edited label");
            Assert.True(savedRun.Bold);
            Assert.Equal((short)28, savedRun.FontSizePoints);
            Assert.Equal("OfficeIMO Master", savedRun.Typeface);
            Assert.Equal(LegacyPptTextAlignment.Center,
                Assert.Single(savedShape.TextBody.ParagraphRuns).Alignment);
            Assert.Equal(63500, savedShape.TextFrame.LeftInsetEmus);
            Assert.Equal(76200, savedShape.TextFrame.TopInsetEmus);
            Assert.Equal(88900, savedShape.TextFrame.RightInsetEmus);
            Assert.Equal(101600, savedShape.TextFrame.BottomInsetEmus);
            Assert.Equal(2U, savedShape.TextFrame.WrapMode);
            Assert.Equal(2U, savedShape.TextFrame.AnchorMode);
            Assert.Equal(1U, savedShape.TextFrame.TextFlow);
            Assert.Equal(false, savedShape.TextFrame.FitShapeToText);
            Assert.Contains(saved.Fonts,
                font => font.Typeface == "OfficeIMO Master");
            LegacyPptPlaceholder placeholder = Assert.IsType<
                LegacyPptPlaceholder>(Assert.Single(savedMaster.Shapes)
                    .Placeholder);
            Assert.Equal(3, placeholder.Position);
            Assert.Equal(LegacyPptPlaceholderKind.MasterTitle,
                placeholder.Kind);
            Assert.Equal(LegacyPptPlaceholderSize.Half, placeholder.Size);
            Assert.Equal(LegacyPptPlaceholderKind.MasterTitle,
                savedMaster.LayoutPlaceholderTypes[3]);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));
            AssertUnrelatedMasterChildrenEqual(original, saved,
                originalMaster.PersistId, 0x03EF);

            using var reopenedInput = new MemoryStream(savedBytes);
            using PowerPointDocument reopened =
                PowerPointDocument.Load(reopenedInput);
            PowerPointPartRef reopenedMaster = MainMaster(reopened);
            PowerPointTextBox reopenedText = Assert.IsType<PowerPointTextBox>(
                Assert.Single(ReadMasterShapesThroughView(
                    reopenedMaster, out _)));
            Assert.Equal("Edited label", reopenedText.Text);
            Assert.Equal(PowerPointPlaceholderType.Title,
                reopenedText.PlaceholderType);
            Assert.Equal(3U, reopenedText.PlaceholderIndex);
            Assert.Equal(PowerPointPlaceholderSize.Half,
                reopenedText.PlaceholderSize);
            Assert.Equal(5D, reopenedText.TextMarginLeft?.ToPoints());
            Assert.Equal(6D, reopenedText.TextMarginTop?.ToPoints());
            Assert.Equal(7D, reopenedText.TextMarginRight?.ToPoints());
            Assert.Equal(8D, reopenedText.TextMarginBottom?.ToPoints());
            Assert.Equal(OfficeTextVerticalAlignment.Bottom,
                reopenedText.TextVerticalAlignment);
            Assert.Equal(OfficeDrawingTextDirection.Vertical,
                reopenedText.TextDirection);
            Assert.Equal(PowerPointTextAutoFit.None,
                reopenedText.TextAutoFit);
            var reopenedShape = new P.Shape(Encoding.UTF8.GetString(reopenedText.XmlElement.OuterXml()));
            Assert.Equal(A.TextWrappingValues.None,
                reopenedShape.TextBody!.BodyProperties!.Wrap!.Value);
            A.Run reopenedRun = Assert.Single(reopenedShape.TextBody!
                .Descendants<A.Run>());
            Assert.True(reopenedRun.RunProperties!.Bold!.Value);
            Assert.Equal(2800, reopenedRun.RunProperties.FontSize!.Value);
            Assert.Equal("OfficeIMO Master", reopenedRun.RunProperties
                .GetFirstChild<A.LatinFont>()!.Typeface!.Value);
            Assert.Equal(A.TextAlignmentTypeValues.Center,
                reopenedShape.TextBody.Elements<A.Paragraph>().Single()
                    .ParagraphProperties!.Alignment!.Value);
            Assert.Empty(reopened.ValidateWithSchema());

            reopenedText.PlaceholderIndex = null;
            reopenedText.PlaceholderSize = null;
            reopenedText.PlaceholderType = null;
            Assert.False(reopenedText.IsPlaceholder);
            Assert.True(reopened.AnalyzeLegacyPptWrite().CanWrite);
            byte[] removedBytes = reopened.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            LegacyPptDocument removed = LegacyPptDocument.Load(
                removedBytes);
            LegacyPptMaster removedMaster = Assert.Single(removed.Masters);

            Assert.Null(Assert.Single(removedMaster.Shapes).Placeholder);
            Assert.DoesNotContain(removedMaster.LayoutPlaceholderTypes,
                value => value != LegacyPptPlaceholderKind.None);
            Assert.Equal(saved.Package.UserEdits.Count + 1,
                removed.Package.UserEdits.Count);
            Assert.True(removed.Package.DocumentStream.AsSpan(0,
                    saved.Package.DocumentStream.Length)
                .SequenceEqual(saved.Package.DocumentStream));

            using var removedInput = new MemoryStream(removedBytes);
            using PowerPointDocument removedProjection =
                PowerPointDocument.Load(removedInput);
            PowerPointTextBox removedText = Assert.IsType<PowerPointTextBox>(
                Assert.Single(ReadMasterShapesThroughView(
                    MainMaster(removedProjection), out _)));
            Assert.False(removedText.IsPlaceholder);
            Assert.Empty(removedProjection.ValidateWithSchema());
        }

        [Fact]
        public void ImportedMainMasterTransformEdit_PreservesRichStyle() {
            LegacyPptDocument original = LegacyPptDocument.Load(
                FixturePath);
            using PowerPointDocument imported = PowerPointDocument.Load(
                FixturePath);
            PowerPointShape shape = imported.PresentationPartRef
                .RelatedParts(PowerPointPartRef.SlideMasterRelationshipType)
                .SelectMany(master => ReadMasterShapesThroughView(master, out _)).First();
            shape.Rotation = 1D;

            PptWritePreflightReport preflight = imported
                .AnalyzeLegacyPptWrite();

            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            LegacyPptDocument saved = LegacyPptDocument.Load(
                imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            LegacyPptShape savedShape = saved.Masters
                .SelectMany(master => master.Shapes)
                .First();
            LegacyPptShape originalShape = original.Masters
                .SelectMany(master => master.Shapes)
                .First();
            Assert.Equal(1D, savedShape.Transform.RotationDegrees);
            Assert.Equal(originalShape.Style.FillType,
                savedShape.Style.FillType);
            Assert.Equal(originalShape.FillColor, savedShape.FillColor);
            Assert.Equal(original.Package.UserEdits.Count + 1,
                saved.Package.UserEdits.Count);
        }

        [Fact]
        public void ImportedNotesMasterShapeMove_AppendsPreservingIncrementalRecord() {
            LegacyPptDocument original = LegacyPptDocument.Load(FixturePath);
            LegacyPptSpecialMaster originalMaster = Assert.IsType<
                LegacyPptSpecialMaster>(original.NotesMaster);
            Assert.NotEmpty(originalMaster.Shapes);
            using PowerPointDocument imported = PowerPointDocument.Load(
                FixturePath);
            PowerPointPartRef notesPart = NotesMaster(imported);
            PowerPointShape shape = ReadMasterShapesThroughView(
                notesPart, out _)[0];
            long expectedLeft = shape.Left.ToEmus() + 15875L;
            shape.Left= OfficeIMO.OfficeLength.Emus(expectedLeft);
            SetFixtureMasterAccent(notesPart, "accent6", "2468AC");

            Assert.True(imported.AnalyzeLegacyPptWrite().CanWrite);
            byte[] savedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            LegacyPptDocument saved = LegacyPptDocument.Load(savedBytes);
            LegacyPptSpecialMaster savedMaster = Assert.IsType<
                LegacyPptSpecialMaster>(saved.NotesMaster);

            Assert.Equal(originalMaster.Shapes[0].Bounds.Left + 10,
                savedMaster.Shapes[0].Bounds.Left);
            Assert.Equal("2468AC", savedMaster.RoundTripTheme?
                .Colors[PowerPointThemeColor.Accent6]);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));
            AssertUnrelatedMasterChildrenEqual(original, saved,
                originalMaster.PersistId, 0x040E, 0x040F);

            using var reopenedInput = new MemoryStream(savedBytes);
            using PowerPointDocument reopened =
                PowerPointDocument.Load(reopenedInput);
            PowerPointShape reopenedShape = ReadMasterShapesThroughView(NotesMaster(reopened), out _)[0];
            Assert.Equal(expectedLeft, reopenedShape.Left.ToEmus());
            PowerPointPackageFixture.Inspect(reopened, savedPackage =>
                Assert.Equal("2468AC", savedPackage.PresentationPart!
                    .NotesMasterPart!.ThemePart!.Theme!.ThemeElements!
                    .ColorScheme!.GetFirstChild<A.Accent6Color>()!
                    .GetFirstChild<A.RgbColorModelHex>()!.Val!.Value));
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void ImportedHandoutMasterShapeAndThemeEdit_AppendsPreservingRecord() {
            byte[] sourceBytes;
            using (PowerPointDocument created =
                   PowerPointDocument.Create()) {
                created.AddSlide(PowerPointSlideLayoutType.Blank);
                using var authored = PowerPointPackageFixture.LoadEdited(created, package => {
                    HandoutMasterPart handoutPart = CreateHandoutMaster(package);
                    handoutPart.HandoutMaster!.CommonSlideData!.ShapeTree!.Append(
                        CreateNotesMasterShape(2U, "Handout marker",
                            new OfficeRect(OfficeIMO.OfficeLength.Emus(300000),OfficeIMO.OfficeLength.Emus(400000),OfficeIMO.OfficeLength.Emus(500000),OfficeIMO.OfficeLength.Emus(500000)),
                            placeholder: null, text: null,
                            shapeType: A.ShapeTypeValues.Ellipse));
                });
                sourceBytes = authored.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument original = LegacyPptDocument.Load(sourceBytes);
            LegacyPptSpecialMaster originalMaster = Assert.IsType<
                LegacyPptSpecialMaster>(original.HandoutMaster);

            using var input = new MemoryStream(sourceBytes);
            using PowerPointDocument imported =
                PowerPointDocument.Load(input);
            PowerPointPartRef handoutMasterPart = HandoutMaster(imported);
            PowerPointShape shape = Assert.Single(ReadMasterShapesThroughView(handoutMasterPart, out _));
            shape.Left+= OfficeIMO.OfficeLength.Emus(15875L);
            SetFixtureMasterAccent(handoutMasterPart, "accent5", "13579B");
            SetFixtureBackground(handoutMasterPart, CreateSolidBackground("ABCDEF"));

            Assert.True(imported.AnalyzeLegacyPptWrite().CanWrite);
            byte[] savedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            LegacyPptDocument saved = LegacyPptDocument.Load(savedBytes);
            LegacyPptSpecialMaster savedMaster = Assert.IsType<
                LegacyPptSpecialMaster>(saved.HandoutMaster);

            Assert.Equal(originalMaster.Shapes[0].Bounds.Left + 10,
                savedMaster.Shapes[0].Bounds.Left);
            Assert.Equal("13579B", savedMaster.RoundTripTheme?
                .Colors[PowerPointThemeColor.Accent5]);
            Assert.Equal("ABCDEF", Assert.IsType<LegacyPptBackground>(
                savedMaster.Background).ForegroundColor);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));

            using var reopenedInput = new MemoryStream(savedBytes);
            using PowerPointDocument reopened =
                PowerPointDocument.Load(reopenedInput);
            PowerPointPartRef reopenedPart = HandoutMaster(reopened);
            Assert.Equal(shape.Left.ToEmus(), Assert.Single(ReadMasterShapesThroughView(reopenedPart, out _)).Left.ToEmus());
            Assert.Equal("13579B", MasterAccent(reopenedPart, "accent5")
                .Child(OfficeXmlNamespaces.DrawingML, "srgbClr").Attribute("val"));
            Assert.Equal("ABCDEF", ReadMasterBackground(reopenedPart).BackgroundProperties!
                .GetFirstChild<A.SolidFill>()!.RgbColorModelHex!.Val!.Value);
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void ImportedTitleMasterShapeThemeAndBackgroundEdit_AppendsPreservingRecord() {
            byte[] imageBytes = PdfPngTestImages.CreateRgbPng(33, 99, 165);
            byte[] sourceBytes = CreateBinaryWithEditableTitleMaster();
            LegacyPptDocument original = LegacyPptDocument.Load(sourceBytes);
            LegacyPptMaster mainMaster = Assert.Single(original.Masters,
                master => master.IsMainMaster);
            LegacyPptMaster originalTitleMaster = Assert.Single(original.Masters,
                master => !master.IsMainMaster);
            Assert.Equal(mainMaster.MasterId, originalTitleMaster.ParentMasterId);
            Assert.NotEmpty(originalTitleMaster.Shapes);

            using var input = new MemoryStream(sourceBytes);
            using PowerPointDocument imported =
                PowerPointDocument.Load(input);
            string titleName =
                $"Binary Title Master {originalTitleMaster.MasterId:X8}";
            PowerPointPartRef titlePart = FindLayout(imported, titleName);
            Assert.Equal("0", titlePart.Root.Attribute("showMasterSp"));
            Assert.Null(titlePart.Root.Child(OfficeXmlNamespaces.PresentationML, "cSld").Attribute("showMasterSp"));
            Assert.Empty(imported.ValidateWithSchema());
            titlePart.Root.SetAttribute("showMasterSp", "1");
            titlePart.MarkEdited();
            PowerPointShape shape = Assert.Single(ReadMasterShapesThroughView(titlePart, out string? shapeReason));
            Assert.Null(shapeReason);
            long expectedLeft = shape.Left.ToEmus() + 15875L;
            shape.Left= OfficeIMO.OfficeLength.Emus(expectedLeft);
            PowerPointPartRef theme = titlePart.RelatedPart(PowerPointPartRef.ThemeOverrideRelationshipType);
            OfficeXmlNode accent = theme.Root.Child(OfficeXmlNamespaces.DrawingML, "clrScheme")
                .Child(OfficeXmlNamespaces.DrawingML, "accent5");
            Assert.True(accent.Exists);
            SetFixtureAccent(accent, "5A6B7C");
            theme.MarkEdited();
            SetFixturePictureBackground(titlePart, imageBytes);

            PptWritePreflightReport preflight = imported
                .AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            byte[] savedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            LegacyPptDocument saved = LegacyPptDocument.Load(savedBytes);
            LegacyPptMaster savedTitleMaster = Assert.Single(saved.Masters,
                master => master.MasterId == originalTitleMaster.MasterId);

            Assert.False(savedTitleMaster.IsMainMaster);
            Assert.True(savedTitleMaster.FollowsMasterObjects);
            Assert.Equal(originalTitleMaster.Shapes[0].Bounds.Left + 10,
                savedTitleMaster.Shapes[0].Bounds.Left);
            Assert.Equal("5A6B7C", savedTitleMaster.RoundTripTheme?
                .Colors[PowerPointThemeColor.Accent5]);
            LegacyPptBackground savedBackground = Assert.IsType<
                LegacyPptBackground>(savedTitleMaster.Background);
            Assert.Equal(LegacyPptBackgroundKind.Picture,
                savedBackground.Kind);
            Assert.Equal(imageBytes, savedBackground.Picture!.ImageBytes);
            Assert.Equal(1U, Assert.Single(saved.BlipStoreEntries)
                .ReferenceCount);
            LegacyPptSlide savedTitleSlide = Assert.Single(saved.Slides,
                slide => slide.MasterId == originalTitleMaster.MasterId);
            Assert.True(savedTitleSlide.FollowsMasterBackground);
            Assert.Equal(original.Package.UserEdits.Count + 1,
                saved.Package.UserEdits.Count);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));
            AssertUnrelatedMasterChildrenEqual(original, saved,
                originalTitleMaster.PersistId, 0x03EF, 0x040E, 0x040F);

            using var reopenedInput = new MemoryStream(savedBytes);
            using PowerPointDocument reopened =
                PowerPointDocument.Load(reopenedInput);
            PowerPointPartRef reopenedTitlePart = FindLayout(reopened, titleName);
            Assert.True(reopenedTitlePart.Root.Attribute("showMasterSp") is null or "1" or "true");
            Assert.Equal(expectedLeft, Assert.Single(ReadMasterShapesThroughView(reopenedTitlePart, out _)).Left.ToEmus());
            const int drawing = OfficeXmlNamespaces.DrawingML;
            Assert.Equal("5A6B7C", reopenedTitlePart.RelatedPart(PowerPointPartRef.ThemeOverrideRelationshipType)
                .Root.Child(drawing, "clrScheme").Child(drawing, "accent5").Child(drawing, "srgbClr").Attribute("val"));
            Assert.NotNull(ReadMasterBackground(reopenedTitlePart).BackgroundProperties!.GetFirstChild<A.BlipFill>());
            PowerPointSlide reopenedTitleSlide = Assert.Single(reopened.Slides,
                slide => slide.PartRef.RelatedPart(PowerPointPartRef.SlideLayoutRelationshipType).Equals(reopenedTitlePart));
            PowerPointPackageFixture.InspectSlide(reopenedTitleSlide, savedPart =>
                Assert.Null(savedPart.Slide!.CommonSlideData!
                    .Background));
            Assert.Equal(imageBytes,
                reopenedTitleSlide.GetBackground().ImageBytes);
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void ImportedTitleMasterSlidePictureBackgroundEdit_RemainsSlideSpecific() {
            byte[] imageBytes = PdfPngTestImages.CreateRgbPng(85, 145, 205);
            byte[] sourceBytes = CreateBinaryWithEditableTitleMaster();
            LegacyPptDocument original = LegacyPptDocument.Load(
                sourceBytes);
            LegacyPptMaster titleMaster = Assert.Single(original.Masters,
                master => !master.IsMainMaster);

            using var input = new MemoryStream(sourceBytes, writable: false);
            using PowerPointDocument imported =
                PowerPointDocument.Load(input);
            string titleName = $"Binary Title Master {titleMaster.MasterId:X8}";
            PowerPointSlide titleSlide = Assert.Single(imported.Slides, slide => slide.SlideLayoutName == titleName);
            const int p = OfficeXmlNamespaces.PresentationML;
            Assert.True(titleSlide.PartRef.Root.Child(p, "cSld").Child(p, "bg").IsNone);
            using (var image = new MemoryStream(imageBytes, writable: false)) {
                titleSlide.BackgroundImage(image,
                    OfficeIMO.OfficeImageFormat.Png);
            }

            PptWritePreflightReport preflight = imported
                .AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            byte[] savedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            LegacyPptDocument saved = LegacyPptDocument.Load(savedBytes);
            LegacyPptSlide savedTitleSlide = Assert.Single(saved.Slides,
                slide => slide.MasterId == titleMaster.MasterId);

            Assert.False(savedTitleSlide.FollowsMasterBackground);
            LegacyPptBackground savedBackground = Assert.IsType<
                LegacyPptBackground>(savedTitleSlide.Background);
            Assert.Equal(LegacyPptBackgroundKind.Picture,
                savedBackground.Kind);
            Assert.Equal(imageBytes, savedBackground.Picture!.ImageBytes);
            Assert.Equal(1U, Assert.Single(saved.BlipStoreEntries)
                .ReferenceCount);
            Assert.Equal(original.Package.UserEdits.Count + 1,
                saved.Package.UserEdits.Count);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));

            using var reopenedInput = new MemoryStream(savedBytes,
                writable: false);
            using PowerPointDocument reopened =
                PowerPointDocument.Load(reopenedInput);
            PowerPointSlide reopenedTitleSlide = Assert.Single(reopened.Slides,
                slide => slide.SlideLayoutName == titleName);
            PowerPointPackageFixture.InspectSlide(reopenedTitleSlide, savedPart =>
                Assert.NotNull(savedPart.Slide!
                    .CommonSlideData!.Background!.BackgroundProperties!
                    .GetFirstChild<A.BlipFill>()));
            Assert.Equal(imageBytes,
                reopenedTitleSlide.GetBackground().ImageBytes);
            Assert.Empty(reopened.ValidateWithSchema());
        }

        private static byte[] CreateBinaryWithEditableMasterText() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            presentation.ClearThemeTextDefaults();
            presentation.AddSlide(PowerPointSlideLayoutType.Blank);
            using var authored = PowerPointPackageFixture.LoadEdited(presentation, package => {
                SlideMasterPart masterPart = package.PresentationPart!.SlideMasterParts.Single();
                P.ShapeTree tree = masterPart.SlideMaster!.CommonSlideData!
                    .ShapeTree!;
                // This fixture supplies the complete master shape set.
                tree.RemoveAllChildren<P.Shape>();
                tree.Append(new P.Shape(
                    new P.NonVisualShapeProperties(
                        new P.NonVisualDrawingProperties {
                            Id = 2U,
                            Name = "Editable master label"
                        },
                        new P.NonVisualShapeDrawingProperties(),
                        new P.ApplicationNonVisualDrawingProperties()),
                    new P.ShapeProperties(
                        new A.Transform2D(
                            new A.Offset { X = 400000, Y = 500000 },
                            new A.Extents { Cx = 3000000, Cy = 600000 }),
                        new A.PresetGeometry(new A.AdjustValueList()) {
                            Preset = A.ShapeTypeValues.Rectangle
                        }),
                    new P.TextBody(
                        new A.BodyProperties(),
                        new A.ListStyle(),
                        new A.Paragraph(
                            new A.Run(new A.Text("Master label")),
                            new A.EndParagraphRunProperties()))));
            });
            return authored.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
        }

        private static byte[] CreateBinaryWithEditableTitleMaster() {
            using PowerPointDocument target = PowerPointDocument.Create();
            target.ClearThemeTextDefaults();
            target.ThemeColor(OfficeColorRole.Accent1, OfficeColor.Parse("102030"));
            target.AddSlide();

            using PowerPointDocument source = PowerPointDocument.Create();
            source.ClearThemeTextDefaults();
            source.ThemeColor(OfficeColorRole.Accent1, OfficeColor.Parse("A0B0C0"));
            source.AddSlide();
            using var input = PowerPointPackageFixture.LoadEdited(source, package => {
                SlideMasterPart sourceMaster = package.PresentationPart!.SlideMasterParts.Single();
                sourceMaster.ThemePart!.Theme!.Save();
                SlideLayoutPart sourceLayout = sourceMaster.SlideLayoutParts.First();
                sourceLayout.SlideLayout!.CommonSlideData!.Name =
                    "Imported editable title-master layout";
                sourceLayout.SlideLayout.Save();
                // This fixture supplies the complete master shape set.
                sourceMaster.SlideMaster!.CommonSlideData!.ShapeTree!.RemoveAllChildren<P.Shape>();
                sourceMaster.SlideMaster!.CommonSlideData!.ShapeTree!.Append(
                    new P.Shape(
                        new P.NonVisualShapeProperties(
                            new P.NonVisualDrawingProperties {
                                Id = 2U,
                                Name = "Editable title-master marker"
                            },
                            new P.NonVisualShapeDrawingProperties(),
                            new P.ApplicationNonVisualDrawingProperties()),
                        new P.ShapeProperties(
                            new A.Transform2D(
                                new A.Offset { X = 400000, Y = 500000 },
                                new A.Extents { Cx = 1000000, Cy = 700000 }),
                            new A.PresetGeometry(new A.AdjustValueList()) {
                                Preset = A.ShapeTypeValues.Ellipse
                            })));
                sourceMaster.SlideMaster.Save();
            });
            target.ImportSlide(input, 0);

            LegacyPptDocument generated = LegacyPptDocument.Load(
                target.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            LegacyPptMaster[] generatedMasters = generated.Masters.ToArray();
            Assert.Equal(2, generatedMasters.Length);
            LegacyPptMaster parent = generatedMasters[0];
            LegacyPptMaster title = generatedMasters[1];
            Assert.All(generatedMasters, master => Assert.True(master.IsMainMaster));
            Assert.NotEmpty(title.Shapes);

            LegacyPptPersistObject persistObject = generated.Package
                .PersistObjects[title.PersistId];
            LegacyPptRecord titleRecord = LegacyPptRecordReader.ReadSingle(
                persistObject.RecordBytes, 0, new LegacyPptImportOptions());
            LegacyPptRecord slideAtom = Assert.Single(titleRecord.Children,
                record => record.Type == 0x03EF);
            Assert.True(slideAtom.PayloadLength >= 24);
            byte[] documentStream = (byte[])generated.Package.DocumentStream.Clone();
            int recordOffset = checked((int)persistObject.StreamOffset);
            BinaryPrimitives.WriteUInt16LittleEndian(
                documentStream.AsSpan(recordOffset + 2, 2), 0x03EE);
            int slideAtomPayloadOffset = checked(recordOffset
                + slideAtom.PayloadOffset);
            BinaryPrimitives.WriteUInt32LittleEndian(
                documentStream.AsSpan(slideAtomPayloadOffset + 12, 4),
                parent.MasterId);
            BinaryPrimitives.WriteUInt16LittleEndian(
                documentStream.AsSpan(slideAtomPayloadOffset + 20, 2), 0x0000);
            return generated.Package.RewriteCompoundStreams(
                new Dictionary<string, byte[]> {
                    ["PowerPoint Document"] = documentStream
                });
        }

        private static PowerPointPartRef FindLayout(PowerPointDocument document, string name) =>
            document.PresentationPartRef.RelatedParts(PowerPointPartRef.SlideMasterRelationshipType)
                .SelectMany(master => master.RelatedParts(PowerPointPartRef.SlideLayoutRelationshipType))
                .Single(layout => layout.Root.Child(OfficeXmlNamespaces.PresentationML, "cSld").Attribute("name") == name);

        private static P.Background ReadMasterBackground(PowerPointPartRef master) {
            const int p = OfficeXmlNamespaces.PresentationML;
            return new P.Background(Encoding.UTF8.GetString(master.Root.Child(p, "cSld").Child(p, "bg").OuterXml()));
        }

        private static OfficeXmlNode MasterAccent(PowerPointPartRef master, string accent) {
            const int a = OfficeXmlNamespaces.DrawingML;
            return master.RelatedPart(PowerPointPartRef.ThemeRelationshipType).Root.Child(a, "themeElements")
                .Child(a, "clrScheme").Child(a, accent);
        }

        private static void SetFixtureMasterAccent(PowerPointPartRef master, string accent, string color) {
            SetFixtureAccent(MasterAccent(master, accent), color);
            master.RelatedPart(PowerPointPartRef.ThemeRelationshipType).MarkEdited();
        }

        private static void SetFixtureAccent(OfficeXmlNode accent, string color) {
            while (accent.FirstChild.Exists) accent.FirstChild.Remove();
            accent.Append(PowerPointPackageFixture.ReadNode(new A.RgbColorModelHex { Val = color }));
        }

        private static P.Background CreateSolidBackground(string color) => new(
            new P.BackgroundProperties(
                new A.SolidFill(new A.RgbColorModelHex { Val = color })));

        private static void AssertUnrelatedMasterChildrenEqual(
            LegacyPptDocument original, LegacyPptDocument saved,
            uint persistId, params ushort[] additionallyExcludedTypes) {
            IReadOnlyList<byte[]> originalChildren = ReadMasterChildrenExceptDrawing(
                original, persistId, additionallyExcludedTypes);
            IReadOnlyList<byte[]> savedChildren = ReadMasterChildrenExceptDrawing(
                saved, persistId, additionallyExcludedTypes);
            Assert.Equal(originalChildren.Count, savedChildren.Count);
            for (int index = 0; index < originalChildren.Count; index++) {
                Assert.True(originalChildren[index]
                    .SequenceEqual(savedChildren[index]));
            }
        }

        private static IReadOnlyList<byte[]> ReadMasterChildrenExceptDrawing(
            LegacyPptDocument presentation, uint persistId,
            IReadOnlyCollection<ushort> additionallyExcludedTypes) {
            LegacyPptPersistObject persistObject =
                presentation.Package.PersistObjects[persistId];
            LegacyPptRecord record = LegacyPptRecordReader.ReadSingle(
                persistObject.RecordBytes, 0, new LegacyPptImportOptions());
            return record.Children.Where(child => child.Type != 0x040C
                    && !additionallyExcludedTypes.Contains(child.Type))
                .Select(child => child.CopyRecordBytes()).ToArray();
        }
    }
}

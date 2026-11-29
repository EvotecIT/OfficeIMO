using OfficeIMO.Drawing.Binary;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using OfficeIMO.PowerPoint.LegacyPpt.Write;
using OfficeIMO.Tests.Pdf;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests {
    public partial class PowerPointLegacyPptTests {
        private static string AccessibilityFixturePath => Path.Combine(AppContext.BaseDirectory,
            "Documents", "LegacyPptCorpus", "AccessibilityPowerPoint.ppt");

        [Fact]
        public void CurrentUserAtomReader_AcceptsMicrosoftFourBytePayloadOverstatement() {
            byte[] stream = {
                0x00, 0x00, 0xF6, 0x0F, 0x1C, 0x00, 0x00, 0x00,
                0x14, 0x00, 0x00, 0x00, 0x5F, 0xC0, 0x91, 0xE3,
                0xDE, 0x9D, 0x00, 0x00, 0x00, 0x00, 0xF4, 0x03,
                0x03, 0x00, 0x00, 0x00, 0x08, 0x00, 0x00, 0x00
            };

            LegacyPptCurrentUserAtom currentUser = LegacyPptCurrentUserAtom.Read(stream);

            Assert.Equal(0xE391C05FU, currentUser.HeaderToken);
            Assert.Equal(0x00009DDEU, currentUser.CurrentEditOffset);
            Assert.True(currentUser.HasFourBytePayloadOverstatement);
        }

        [Fact]
        public void CurrentUserAtomReader_RejectsOtherTruncatedPayloads() {
            byte[] stream = {
                0x00, 0x00, 0xF6, 0x0F, 0x1D, 0x00, 0x00, 0x00,
                0x14, 0x00, 0x00, 0x00, 0x5F, 0xC0, 0x91, 0xE3,
                0xDE, 0x9D, 0x00, 0x00, 0x00, 0x00, 0xF4, 0x03,
                0x03, 0x00, 0x00, 0x00, 0x08, 0x00, 0x00, 0x00
            };

            Assert.Throws<InvalidDataException>(() => LegacyPptCurrentUserAtom.Read(stream));
        }

        [Fact]
        public void LegacyShapeFactory_ProjectsGroupAndChildAccessibilityMetadata() {
            OfficeArtShapeStyle groupStyle = OfficeArtShapeStyle.Decode(new[] {
                new OfficeArtProperty(0, 0x8380, 24U, complexText: "Named Group"),
                new OfficeArtProperty(1, 0x8381, 36U, complexText: "Group description")
            });
            OfficeArtShapeStyle childStyle = OfficeArtShapeStyle.Decode(new[] {
                new OfficeArtProperty(0, 0x8380, 24U, complexText: "Named Child"),
                new OfficeArtProperty(1, 0x8381, 36U, complexText: "Child description")
            });
            var child = new LegacyPptShape(LegacyPptShapeKind.Rectangle, 1, 20, 0,
                new LegacyPptBounds(0, 0, 100, 100), string.Empty,
                placeholder: null, childStyle, null, null);
            var source = new LegacyPptShape(LegacyPptShapeKind.Group, 0, 10, 0,
                new LegacyPptBounds(100, 200, 400, 300), string.Empty,
                placeholder: null, groupStyle, null, null,
                groupCoordinateBounds: new LegacyPptBounds(0, 0, 400, 300),
                children: new[] { child });
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            uint nextShapeId = 2;

            P.GroupShape group = Assert.IsType<P.GroupShape>(
                PowerPointDocument.CreateLegacyOpenXmlShape(
                    OfficeIMO.PowerPoint.OpenXml.PowerPointPartRef.FromSdk(slide.SlidePart),
                    OfficeIMO.OpenXml.Internal.OfficeXmlNode.FromSdk(slide.SlidePart.Slide!.CommonSlideData!.ShapeTree!),
                    source, ref nextShapeId).SdkElement);
            P.Shape projectedChild = Assert.Single(group.Elements<P.Shape>());

            Assert.Equal("Named Group", group.NonVisualGroupShapeProperties!
                .NonVisualDrawingProperties!.Name!.Value);
            Assert.Equal("Group description", group.NonVisualGroupShapeProperties
                .NonVisualDrawingProperties!.Description!.Value);
            Assert.Equal("Named Child", projectedChild.NonVisualShapeProperties!
                .NonVisualDrawingProperties!.Name!.Value);
            Assert.Equal("Child description", projectedChild.NonVisualShapeProperties
                .NonVisualDrawingProperties!.Description!.Value);
        }

        [Fact]
        public void NeutralReader_DecodesMicrosoftObjectNamesAndDescriptions() {
            LegacyPptDocument legacy = LegacyPptDocument.Load(AccessibilityFixturePath);
            LegacyPptSlide slide = Assert.Single(legacy.Slides);

            LegacyPptShape summary = Assert.Single(slide.Shapes, shape => shape.Text == "Summary");
            Assert.Equal("Quarter Summary", summary.Metadata.Name);
            Assert.Equal("Rounded summary of quarter performance", summary.Metadata.Description);
            Assert.True(summary.Metadata.CanRewrite);

            LegacyPptShape picture = Assert.Single(slide.Shapes,
                shape => shape.Kind == LegacyPptShapeKind.Picture);
            Assert.Equal("Four Colors", picture.Metadata.Name);
            Assert.Equal("Blue field with a yellow circle", picture.Metadata.Description);
            Assert.True(picture.Metadata.CanRewrite);

            LegacyPptShape connector = Assert.Single(slide.Shapes,
                shape => shape.Kind == LegacyPptShapeKind.Connector);
            Assert.Equal("Trend Link", connector.Metadata.Name);
            Assert.Equal("Connector from summary to picture", connector.Metadata.Description);
            Assert.True(connector.Metadata.CanRewrite);
            Assert.DoesNotContain(legacy.Diagnostics,
                diagnostic => diagnostic.Code.EndsWith("-TRUNCATED", StringComparison.Ordinal));
        }

        [Fact]
        public void NormalLoad_ProjectsAccessibilityMetadataAndPreservesBinaryExactly() {
            byte[] source = File.ReadAllBytes(AccessibilityFixturePath);
            using PowerPointDocument presentation = PowerPointDocument.Load(
                AccessibilityFixturePath);
            PowerPointSlide slide = Assert.Single(presentation.Slides);

            PowerPointTextBox summary = Assert.Single(slide.TextBoxes,
                shape => shape.Text == "Summary");
            Assert.Equal("Quarter Summary", summary.Name);
            Assert.Equal("Rounded summary of quarter performance", summary.AltText);

            PowerPointImage picture = Assert.Single(slide.Images);
            Assert.Equal("Four Colors", picture.Name);
            Assert.Equal("Blue field with a yellow circle", picture.AltText);

            PowerPointConnectionShape connector = Assert.Single(
                slide.Shapes.OfType<PowerPointConnectionShape>());
            Assert.Equal("Trend Link", connector.Name);
            Assert.Equal("Connector from summary to picture", connector.AltText);
            Assert.Empty(presentation.ValidateDocument());
            Assert.True(presentation.AnalyzeLegacyPptWrite().CanWrite);
            Assert.Equal(source, presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Fact]
        public void ImportedMicrosoftGeometryEdit_PreservesAccessibilityMetadata() {
            LegacyPptDocument original = LegacyPptDocument.Load(AccessibilityFixturePath);
            LegacyPptShape originalSummary = original.Slides[0].Shapes.Single(shape =>
                shape.Text == "Summary");
            using PowerPointDocument presentation = PowerPointDocument.Load(
                AccessibilityFixturePath);
            PowerPointTextBox summary = presentation.Slides[0].TextBoxes.Single(shape =>
                shape.Text == "Summary");

            summary.Left+= OfficeIMO.OfficeLength.Emus(15875);

            Assert.True(presentation.AnalyzeLegacyPptWrite().CanWrite);
            LegacyPptDocument saved = LegacyPptDocument.Load(
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            LegacyPptShape savedSummary = saved.Slides[0].Shapes.Single(shape =>
                shape.Text == "Summary");
            Assert.Equal(originalSummary.Bounds.Left + 10, savedSummary.Bounds.Left);
            Assert.Equal("Quarter Summary", savedSummary.Metadata.Name);
            Assert.Equal("Rounded summary of quarter performance",
                savedSummary.Metadata.Description);
            Assert.Equal(original.Package.UserEdits.Count + 1, saved.Package.UserEdits.Count);
        }

        [Theory]
        [InlineData("text")]
        [InlineData("picture")]
        [InlineData("connector")]
        public void ImportedAccessibilityMetadataEditsRoundTripIncrementally(
            string shapeKind) {
            using PowerPointDocument presentation = PowerPointDocument.Load(
                AccessibilityFixturePath);
            PowerPointShape target = shapeKind switch {
                "text" => Assert.Single(presentation.Slides[0].TextBoxes,
                    shape => shape.Text == "Summary"),
                "picture" => Assert.Single(presentation.Slides[0].Images),
                "connector" => Assert.Single(presentation.Slides[0].Shapes
                    .OfType<PowerPointConnectionShape>()),
                _ => throw new ArgumentOutOfRangeException(nameof(shapeKind))
            };
            string editedName = $"Edited {shapeKind} name";
            string editedDescription = $"Edited {shapeKind} alternative text";
            target.Name = editedName;
            target.AltText = editedDescription;

            LegacyPptWritePreflightReport preflight = presentation.AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            LegacyPptDocument reopened = LegacyPptDocument.Load(
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            AssertShapeMetadata(reopened.Slides[0].Shapes, editedName,
                editedDescription);
            Assert.Equal(2, reopened.Package.UserEdits.Count);
        }

        [Fact]
        public void ImportedAccessibilityDescriptionCanBeRemoved() {
            using PowerPointDocument presentation = PowerPointDocument.Load(
                AccessibilityFixturePath);
            PowerPointImage picture = Assert.Single(
                presentation.Slides[0].Images);

            picture.AltText = null;

            LegacyPptWritePreflightReport preflight =
                presentation.AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            LegacyPptShape reopened = Assert.Single(
                LegacyPptDocument.Load(presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt })).Slides[0].Shapes,
                shape => shape.Kind == LegacyPptShapeKind.Picture);
            Assert.Equal("Four Colors", reopened.Metadata.Name);
            Assert.Null(reopened.Metadata.Description);
        }

        [Fact]
        public void ImportedMainMasterAccessibilityMetadataEditIsPreserved() {
            LegacyPptDocument original = LegacyPptDocument.Load(
                AccessibilityFixturePath);
            LegacyPptMaster[] mainMasters = original.Masters
                .Where(master => master.IsMainMaster).ToArray();
            int masterIndex = Array.FindIndex(mainMasters,
                master => master.Shapes.Count > 0);
            Assert.True(masterIndex >= 0);
            LegacyPptMaster originalMaster = mainMasters[masterIndex];
            using PowerPointDocument presentation = PowerPointDocument.Load(
                AccessibilityFixturePath);
            DocumentFormat.OpenXml.Packaging.SlideMasterPart masterPart =
                presentation.OpenXmlDocument.PresentationPart!
                    .SlideMasterParts.ElementAt(masterIndex);
            PowerPointShape target = PowerPointLegacyPptMasterTests.ReadMasterShapesThroughView(masterPart, out string? reason)[0];
            Assert.Null(reason);

            target.Name = "Edited master object";
            target.AltText = "Edited master alternative text";

            LegacyPptWritePreflightReport preflight =
                presentation.AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            LegacyPptDocument reopened = LegacyPptDocument.Load(
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            LegacyPptMaster reopenedMaster = Assert.Single(reopened.Masters,
                master => master.MasterId == originalMaster.MasterId);
            AssertShapeMetadata(reopenedMaster.Shapes,
                "Edited master object", "Edited master alternative text");
            Assert.Equal(original.Package.UserEdits.Count + 1,
                reopened.Package.UserEdits.Count);
        }

        [Fact]
        public void NativeWriter_AuthorsShapeNamesAndAlternativeText() {
            byte[] image = PdfPngTestImages.CreateRgbPng(30, 90, 180);
            byte[] bytes;
            using (PowerPointDocument source =
                   PowerPointDocument.Create()) {
                PowerPointSlide slide = source.AddSlide(
                    PowerPointSlideLayoutType.Blank);
                PowerPointTextBox text = slide.AddTextBox(
                    "Accessible text",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(140),global::OfficeIMO.OfficeLength.Points(35));
                text.Name = "Summary object";
                text.AltText = "Summary alternative text";
                PowerPointImage picture = slide.AddImage(
                    new MemoryStream(image), OfficeIMO.Drawing.OfficeImageFormat.Png,
                    global::OfficeIMO.OfficeLength.Points(20),
                    global::OfficeIMO.OfficeLength.Points(70),
                    global::OfficeIMO.OfficeLength.Points(90),
                    global::OfficeIMO.OfficeLength.Points(60));
                picture.Name = "Chart preview";
                picture.AltText = "Blue chart preview";
                PowerPointConnectionShape connector = slide
                    .AddConnectionShape(OfficePresetShapeType.StraightConnector1,
                        global::OfficeIMO.OfficeLength.Points(25).ToEmus(),
                        global::OfficeIMO.OfficeLength.Points(145).ToEmus(),
                        global::OfficeIMO.OfficeLength.Points(170).ToEmus(),
                        global::OfficeIMO.OfficeLength.Points(145).ToEmus());
                connector.Name = "Trend connector";
                connector.AltText = "Connects the summary to detail";
                PowerPointAutoShape child = slide.AddShape(
                    OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(190), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(70), OfficeIMO.OfficeLength.Points(45));
                child.Name = "Grouped child";
                child.AltText = "Child description";
                PowerPointAutoShape secondChild = slide.AddShape(
                    OfficePresetShapeType.Ellipse, OfficeIMO.OfficeLength.Points(205), OfficeIMO.OfficeLength.Points(75), OfficeIMO.OfficeLength.Points(45), OfficeIMO.OfficeLength.Points(35));
                secondChild.Name = "Second grouped child";
                secondChild.AltText = "Second child description";
                PowerPointGroupShape group = slide.GroupShapes(
                    new PowerPointShape[] { child, secondChild },
                    "Accessible group");
                group.Name = "Accessible group";
                group.AltText = "Group description";

                LegacyPptWritePreflightReport preflight =
                    source.AnalyzeLegacyPptWrite();
                Assert.True(preflight.CanWrite,
                    string.Join(Environment.NewLine, preflight.Findings));
                bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptSlide binary = Assert.Single(
                LegacyPptDocument.Load(bytes).Slides);
            AssertShapeMetadata(binary.Shapes, "Summary object",
                "Summary alternative text");
            AssertShapeMetadata(binary.Shapes, "Chart preview",
                "Blue chart preview");
            AssertShapeMetadata(binary.Shapes, "Trend connector",
                "Connects the summary to detail");
            LegacyPptShape binaryGroup = Assert.Single(binary.Shapes,
                shape => shape.Kind == LegacyPptShapeKind.Group);
            Assert.Equal("Accessible group", binaryGroup.Metadata.Name);
            Assert.Equal("Group description",
                binaryGroup.Metadata.Description);
            AssertShapeMetadata(binaryGroup.Children, "Grouped child",
                "Child description");
            AssertShapeMetadata(binaryGroup.Children,
                "Second grouped child", "Second child description");

            using var input = new MemoryStream(bytes);
            using PowerPointDocument projected =
                PowerPointDocument.Load(input);
            Assert.Contains(projected.Slides[0].Shapes,
                shape => shape.Name == "Chart preview"
                    && shape.AltText == "Blue chart preview");
            Assert.Empty(projected.ValidateDocument());
        }

        [Fact]
        public void NativeWriter_BlocksModernOnlyAccessibilityFlags() {
            using PowerPointDocument source =
                PowerPointDocument.Create();
            PowerPointAutoShape shape = source.AddSlide(
                    PowerPointSlideLayoutType.Blank)
                .AddShape(OfficePresetShapeType.Rectangle,
                    OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(60));
            shape.Title = "Concise modern title";

            LegacyPptWritePreflightReport titlePreflight =
                source.AnalyzeLegacyPptWrite();
            Assert.Contains(titlePreflight.Findings, finding =>
                finding.Code == "ppt-write-accessibility-metadata"
                && finding.Description.Contains("titles",
                    StringComparison.OrdinalIgnoreCase));

            shape.Title = null;
            shape.Decorative = true;
            LegacyPptWritePreflightReport decorativePreflight =
                source.AnalyzeLegacyPptWrite();
            Assert.Contains(decorativePreflight.Findings, finding =>
                finding.Code == "ppt-write-accessibility-metadata"
                && finding.Description.Contains("decorative",
                    StringComparison.OrdinalIgnoreCase));
        }

        private static void AssertShapeMetadata(
            IEnumerable<LegacyPptShape> shapes, string name,
            string description) {
            LegacyPptShape shape = Assert.Single(shapes,
                item => item.Metadata.Name == name);
            Assert.Equal(description, shape.Metadata.Description);
        }
    }
}

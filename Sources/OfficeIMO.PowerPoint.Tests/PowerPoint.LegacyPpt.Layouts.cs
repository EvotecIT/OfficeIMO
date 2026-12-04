using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using OfficeIMO.PowerPoint.LegacyPpt.Write;
using DocumentFormat.OpenXml.Packaging;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests {
    public partial class PowerPointLegacyPptTests {
        [Fact]
        public void LayoutReader_RecognizesEveryDefinedBinaryLayoutType() {
            foreach (LegacyPptSlideLayoutType expected in Enum.GetValues(
                         typeof(LegacyPptSlideLayoutType))) {
                var payload = new byte[24];
                System.Buffers.Binary.BinaryPrimitives.WriteUInt32LittleEndian(
                    payload.AsSpan(0, 4), (uint)expected);
                var record = new LegacyPptRecord(payload, 0, 2, 0, 0x03EF,
                    0, payload.Length);

                Assert.True(LegacyPptLayoutReader.TryReadSlideAtom(record,
                    out LegacyPptSlideAtomData actual));
                Assert.Equal(expected, actual.Layout);
            }
        }

        [Fact]
        public void LayoutReader_DecodesLayoutSignatureAndPlaceholderIdentity() {
            var slidePayload = new byte[24];
            slidePayload[0] = (byte)LegacyPptSlideLayoutType.TwoColumns;
            slidePayload[4] = (byte)LegacyPptPlaceholderKind.Title;
            slidePayload[5] = (byte)LegacyPptPlaceholderKind.Body;
            slidePayload[6] = (byte)LegacyPptPlaceholderKind.Graph;
            System.Buffers.Binary.BinaryPrimitives.WriteUInt32LittleEndian(
                slidePayload.AsSpan(12, 4), 0x12345678U);
            System.Buffers.Binary.BinaryPrimitives.WriteUInt32LittleEndian(
                slidePayload.AsSpan(16, 4), 0x87654321U);
            slidePayload[20] = 0x07;
            var slideAtom = new LegacyPptRecord(slidePayload, 0, 2, 0, 0x03EF,
                0, slidePayload.Length);

            Assert.True(LegacyPptLayoutReader.TryReadSlideAtom(slideAtom,
                out LegacyPptSlideAtomData slide));
            Assert.Equal(LegacyPptSlideLayoutType.TwoColumns, slide.Layout);
            Assert.Equal(0x12345678U, slide.MasterId);
            Assert.Equal(0x87654321U, slide.NotesId);
            Assert.True(slide.FollowsMasterObjects);
            Assert.True(slide.FollowsMasterColorScheme);
            Assert.True(slide.FollowsMasterBackground);
            Assert.Equal(LegacyPptPlaceholderKind.Graph, slide.PlaceholderTypes[2]);

            var placeholderPayload = new byte[8];
            System.Buffers.Binary.BinaryPrimitives.WriteInt32LittleEndian(
                placeholderPayload.AsSpan(0, 4), 6);
            placeholderPayload[4] = (byte)LegacyPptPlaceholderKind.VerticalBody;
            placeholderPayload[5] = (byte)LegacyPptPlaceholderSize.Quarter;
            var placeholderAtom = new LegacyPptRecord(placeholderPayload, 0, 0, 0,
                0x0BC3, 0, placeholderPayload.Length);

            LegacyPptPlaceholder placeholder = Assert.IsType<LegacyPptPlaceholder>(
                LegacyPptLayoutReader.ReadPlaceholder(placeholderAtom,
                    out LegacyPptPlaceholderReadStatus status));
            Assert.Equal(LegacyPptPlaceholderReadStatus.Decoded, status);
            Assert.Equal(6, placeholder.Position);
            Assert.Equal(LegacyPptPlaceholderKind.VerticalBody, placeholder.Kind);
            Assert.Equal(LegacyPptPlaceholderSize.Quarter, placeholder.Size);
        }

        [Fact]
        public void LayoutReader_BoundsInvalidPlaceholderRecords() {
            var sentinelPayload = new byte[8];
            System.Buffers.Binary.BinaryPrimitives.WriteInt32LittleEndian(
                sentinelPayload.AsSpan(0, 4), -1);
            sentinelPayload[4] = (byte)LegacyPptPlaceholderKind.Title;
            var sentinel = new LegacyPptRecord(sentinelPayload, 0, 0, 0, 0x0BC3,
                0, sentinelPayload.Length);
            Assert.Null(LegacyPptLayoutReader.ReadPlaceholder(sentinel,
                out LegacyPptPlaceholderReadStatus sentinelStatus));
            Assert.Equal(LegacyPptPlaceholderReadStatus.NotPlaceholder, sentinelStatus);

            byte[] invalidPayload = { 0, 0, 0, 0, 0xFF, 0x03, 0, 0 };
            var invalid = new LegacyPptRecord(invalidPayload, 0, 0, 0, 0x0BC3,
                0, invalidPayload.Length);
            Assert.Null(LegacyPptLayoutReader.ReadPlaceholder(invalid,
                out LegacyPptPlaceholderReadStatus invalidStatus));
            Assert.Equal(LegacyPptPlaceholderReadStatus.Invalid, invalidStatus);

            var invalidSlidePayload = new byte[25];
            invalidSlidePayload[0] = 0x03;
            invalidSlidePayload[4] = 0xFF;
            invalidSlidePayload[20] = 0xF8;
            var invalidSlide = new LegacyPptRecord(invalidSlidePayload, 0, 2, 0,
                0x03EF, 0, invalidSlidePayload.Length);
            Assert.True(LegacyPptLayoutReader.TryReadSlideAtom(invalidSlide,
                out LegacyPptSlideAtomData invalidSlideData));
            Assert.Null(invalidSlideData.Layout);
            Assert.True(invalidSlideData.HasInvalidPlaceholderType);
            Assert.True(invalidSlideData.HasReservedFlags);
            Assert.True(invalidSlideData.HasInvalidLength);
        }

        [Fact]
        public void RealCorpus_LayoutAndPlaceholderRecordsDecodeWithoutStructuralWarnings() {
            string corpus = Path.Combine(AppContext.BaseDirectory, "Documents",
                "LegacyPptCorpus");
            foreach (string path in Directory.GetFiles(corpus, "*.ppt")) {
                LegacyPptDocument presentation = LegacyPptDocument.Load(path);
                Assert.All(presentation.Slides, slide =>
                    Assert.Equal(8, slide.LayoutPlaceholderTypes.Count));
                Assert.All(presentation.Slides.SelectMany(slide => slide.Shapes)
                    .Where(shape => shape.Placeholder != null), shape =>
                    Assert.True(shape.Placeholder!.Position >= 0));
                Assert.DoesNotContain(presentation.Diagnostics, diagnostic =>
                    diagnostic.Code == "ppt-slide-atom-truncated"
                    || diagnostic.Code == "ppt-master-slide-atom-truncated"
                    || diagnostic.Code == "ppt-slide-atom-length"
                    || diagnostic.Code == "ppt-slide-layout-type"
                    || diagnostic.Code == "ppt-slide-layout-placeholder"
                    || diagnostic.Code == "ppt-slide-flags-reserved"
                    || diagnostic.Code == "ppt-placeholder-invalid");
            }
        }

        [Fact]
        public void NativeWriter_RoundTripsLayoutAndPlaceholderIdentity() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide(PowerPointSlideLayoutType.Text);
            PowerPointTextBox title = slide.AddTitle("Layout title",global::OfficeIMO.OfficeLength.Emus(500000),global::OfficeIMO.OfficeLength.Emus(300000),                global::OfficeIMO.OfficeLength.Emus(7000000),global::OfficeIMO.OfficeLength.Emus(800000));
            title.PlaceholderIndex = 0;
            PowerPointTextBox body = slide.AddTextBox("Vertical body",global::OfficeIMO.OfficeLength.Emus(800000),global::OfficeIMO.OfficeLength.Emus(1500000),                global::OfficeIMO.OfficeLength.Emus(5000000),global::OfficeIMO.OfficeLength.Emus(3000000));
            body.PlaceholderType = PowerPointPlaceholderType.Body;
            body.PlaceholderIndex = 1;
            body.PlaceholderSize = PowerPointPlaceholderSize.Quarter;
            body.PlaceholderOrientation = PowerPointPlaceholderDirection.Vertical;

            Assert.True(presentation.AnalyzeLegacyPptWrite().CanWrite);
            byte[] bytes = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });

            LegacyPptSlide binary = Assert.Single(LegacyPptDocument.Load(bytes).Slides);
            Assert.Equal(LegacyPptSlideLayoutType.TitleBody, binary.Layout);
            Assert.Equal(LegacyPptPlaceholderKind.Title, binary.LayoutPlaceholderTypes[0]);
            Assert.Equal(LegacyPptPlaceholderKind.VerticalBody,
                binary.LayoutPlaceholderTypes[1]);
            LegacyPptPlaceholder binaryTitle = Assert.IsType<LegacyPptPlaceholder>(
                binary.Shapes.Single(shape => shape.Text == "Layout title").Placeholder);
            LegacyPptPlaceholder binaryBody = Assert.IsType<LegacyPptPlaceholder>(
                binary.Shapes.Single(shape => shape.Text == "Vertical body").Placeholder);
            Assert.Equal(0, binaryTitle.Position);
            Assert.Equal(LegacyPptPlaceholderSize.Full, binaryTitle.Size);
            Assert.Equal(1, binaryBody.Position);
            Assert.Equal(LegacyPptPlaceholderSize.Quarter, binaryBody.Size);

            using var stream = new MemoryStream(bytes);
            using PowerPointDocument reopened = PowerPointDocument.Load(stream);
            PowerPointTextBox reopenedBody = Assert.Single(reopened.Slides[0].TextBoxes,
                textBox => textBox.Text == "Vertical body");
            Assert.Equal(PowerPointPlaceholderType.Body, reopenedBody.ShapePlaceholderType);
            Assert.Equal(1U, reopenedBody.ShapePlaceholderIndex);
            Assert.Equal(PowerPointPlaceholderSize.Quarter,
                reopenedBody.ShapePlaceholderSize);
            Assert.Equal(PowerPointPlaceholderDirection.Vertical,
                reopenedBody.ShapePlaceholderOrientation);
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void NativeWriter_ProjectsDistinctBinaryLayoutsUnderSharedMaster() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide titleSlide = presentation.AddSlide(PowerPointSlideLayoutType.Title);
            PowerPointTextBox centeredTitle = titleSlide.AddTextBox("Centered",global::OfficeIMO.OfficeLength.Emus(500000),                global::OfficeIMO.OfficeLength.Emus(500000),global::OfficeIMO.OfficeLength.Emus(7000000),global::OfficeIMO.OfficeLength.Emus(900000));
            centeredTitle.PlaceholderType = PowerPointPlaceholderType.CenteredTitle;
            centeredTitle.PlaceholderIndex = 0;
            PowerPointTextBox subtitle = titleSlide.AddTextBox("Subtitle",global::OfficeIMO.OfficeLength.Emus(500000),                global::OfficeIMO.OfficeLength.Emus(1800000),global::OfficeIMO.OfficeLength.Emus(7000000),global::OfficeIMO.OfficeLength.Emus(900000));
            subtitle.PlaceholderType = PowerPointPlaceholderType.SubTitle;
            subtitle.PlaceholderIndex = 1;

            PowerPointSlide textSlide = presentation.AddSlide(PowerPointSlideLayoutType.Text);
            PowerPointTextBox title = textSlide.AddTitle("Title and body",global::OfficeIMO.OfficeLength.Emus(500000),                global::OfficeIMO.OfficeLength.Emus(300000),global::OfficeIMO.OfficeLength.Emus(7000000),global::OfficeIMO.OfficeLength.Emus(800000));
            title.PlaceholderIndex = 0;
            PowerPointTextBox body = textSlide.AddTextBox("Body",global::OfficeIMO.OfficeLength.Emus(700000),global::OfficeIMO.OfficeLength.Emus(1500000),                global::OfficeIMO.OfficeLength.Emus(6000000),global::OfficeIMO.OfficeLength.Emus(3000000));
            body.PlaceholderType = PowerPointPlaceholderType.Body;
            body.PlaceholderIndex = 1;

            byte[] bytes = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            LegacyPptDocument binary = LegacyPptDocument.Load(bytes);
            Assert.Equal(binary.Slides[0].MasterId, binary.Slides[1].MasterId);
            Assert.Equal(LegacyPptSlideLayoutType.TitleSlide, binary.Slides[0].Layout);
            Assert.Equal(LegacyPptSlideLayoutType.TitleBody, binary.Slides[1].Layout);

            using var stream = new MemoryStream(bytes);
            using PowerPointDocument projected = PowerPointDocument.Load(stream);
            PowerPointPartRef titleLayout = PowerPointPackageFixture.LayoutPart(projected.Slides[0]);
            PowerPointPartRef bodyLayout = PowerPointPackageFixture.LayoutPart(projected.Slides[1]);
            Assert.Equal("title", titleLayout.Root.Attribute("type"));
            Assert.Equal("tx", bodyLayout.Root.Attribute("type"));
            Assert.NotEqual(titleLayout.Name, bodyLayout.Name);
            Assert.Equal(PowerPointPackageFixture.MasterPart(titleLayout), PowerPointPackageFixture.MasterPart(bodyLayout));
            Assert.Empty(projected.ValidateWithSchema());
        }

        [Fact]
        public void NativeWriter_MaterializesLayoutPlaceholderGeometry() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            int layoutIndex = presentation.GetLayoutIndex(PowerPointSlideLayoutType.Text);
            var titleBounds = new PowerPointLayoutBox(OfficeIMO.OfficeLength.Emus(500000),OfficeIMO.OfficeLength.Emus(250000),                OfficeIMO.OfficeLength.Emus(7200000),OfficeIMO.OfficeLength.Emus(900000));
            var bodyBounds = new PowerPointLayoutBox(OfficeIMO.OfficeLength.Emus(850000),OfficeIMO.OfficeLength.Emus(1450000),                OfficeIMO.OfficeLength.Emus(6500000),OfficeIMO.OfficeLength.Emus(4100000));
            presentation.SetLayoutPlaceholderBounds(0, layoutIndex,
                PowerPointPlaceholderType.Title, titleBounds, index: 0);
            presentation.SetLayoutPlaceholderBounds(0, layoutIndex,
                PowerPointPlaceholderType.Body, bodyBounds, index: 1);
            PowerPointSlide slide = presentation.AddSlide(0, layoutIndex);
            Assert.Empty(slide.Shapes);

            byte[] bytes = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            LegacyPptSlide binary = Assert.Single(
                LegacyPptDocument.Load(bytes).Slides);
            Assert.Equal(2, binary.Shapes.Count);
            LegacyPptShape title = binary.Shapes.Single(shape =>
                shape.Placeholder?.Kind == LegacyPptPlaceholderKind.Title);
            LegacyPptShape body = binary.Shapes.Single(shape =>
                shape.Placeholder?.Kind == LegacyPptPlaceholderKind.Body);
            Assert.Equal(LayoutToMasterUnits(titleBounds.Left.ToEmus()), title.Bounds.Left);
            Assert.Equal(LayoutToMasterUnits(titleBounds.Top.ToEmus()), title.Bounds.Top);
            Assert.Equal(LayoutToMasterUnits(titleBounds.Width.ToEmus()), title.Bounds.Width);
            Assert.Equal(LayoutToMasterUnits(titleBounds.Height.ToEmus()), title.Bounds.Height);
            Assert.Equal(LayoutToMasterUnits(bodyBounds.Left.ToEmus()), body.Bounds.Left);
            Assert.Equal(LayoutToMasterUnits(bodyBounds.Top.ToEmus()), body.Bounds.Top);
            Assert.Equal(LayoutToMasterUnits(bodyBounds.Width.ToEmus()), body.Bounds.Width);
            Assert.Equal(LayoutToMasterUnits(bodyBounds.Height.ToEmus()), body.Bounds.Height);

            using var stream = new MemoryStream(bytes);
            using PowerPointDocument reopened = PowerPointDocument.Load(stream);
            PowerPointSlide projected = Assert.Single(reopened.Slides);
            Assert.Equal(2, projected.Shapes.Count);
            PowerPointTextBox projectedTitle = Assert.IsType<PowerPointTextBox>(
                projected.Shapes.Single(shape =>
                    shape.ShapePlaceholderType == PowerPointPlaceholderType.Title));
            PowerPointTextBox projectedBody = Assert.IsType<PowerPointTextBox>(
                projected.Shapes.Single(shape =>
                    shape.ShapePlaceholderType == PowerPointPlaceholderType.Body));
            Assert.Equal(LayoutToEmus(title.Bounds.Left), projectedTitle.Left.ToEmus());
            Assert.Equal(LayoutToEmus(title.Bounds.Top), projectedTitle.Top.ToEmus());
            Assert.Equal(LayoutToEmus(body.Bounds.Left), projectedBody.Left.ToEmus());
            Assert.Equal(LayoutToEmus(body.Bounds.Top), projectedBody.Top.ToEmus());
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void NativeWriter_PrefersSlidePlaceholderOverLayoutPlaceholder() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            int layoutIndex = presentation.GetLayoutIndex(PowerPointSlideLayoutType.Text);
            var layoutTitleBounds = new PowerPointLayoutBox(OfficeIMO.OfficeLength.Emus(500000),OfficeIMO.OfficeLength.Emus(250000),                OfficeIMO.OfficeLength.Emus(7200000),OfficeIMO.OfficeLength.Emus(900000));
            var slideTitleBounds = new PowerPointLayoutBox(OfficeIMO.OfficeLength.Emus(900000),OfficeIMO.OfficeLength.Emus(450000),                OfficeIMO.OfficeLength.Emus(6400000),OfficeIMO.OfficeLength.Emus(700000));
            presentation.SetLayoutPlaceholderBounds(0, layoutIndex,
                PowerPointPlaceholderType.Title, layoutTitleBounds, index: 0);
            PowerPointSlide slide = presentation.AddSlide(0, layoutIndex);
            PowerPointTextBox title = slide.AddTitle("Slide override",
                slideTitleBounds.Left, slideTitleBounds.Top,
                slideTitleBounds.Width, slideTitleBounds.Height);
            title.PlaceholderIndex = 0;

            LegacyPptSlide binary = Assert.Single(LegacyPptDocument.Load(
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt })).Slides);

            Assert.Equal(2, binary.Shapes.Count);
            LegacyPptShape binaryTitle = Assert.Single(binary.Shapes, shape =>
                shape.Placeholder?.Kind == LegacyPptPlaceholderKind.Title);
            Assert.Equal("Slide override", binaryTitle.Text);
            Assert.Equal(LayoutToMasterUnits(slideTitleBounds.Left.ToEmus()),
                binaryTitle.Bounds.Left);
            Assert.DoesNotContain(binary.Shapes, shape =>
                shape.Placeholder?.Kind == LegacyPptPlaceholderKind.Title
                && shape.Bounds.Left == LayoutToMasterUnits(layoutTitleBounds.Left.ToEmus()));
            Assert.Single(binary.Shapes, shape =>
                shape.Placeholder?.Kind == LegacyPptPlaceholderKind.Body);
        }

        [Fact]
        public void NativeWriter_MaterializesLayoutDecorationAndHonorsVisibility() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            int layoutIndex = presentation.GetLayoutIndex(PowerPointSlideLayoutType.Text);
            PowerPointSlide slide = presentation.AddSlide(0, layoutIndex);
            var decorationBounds = new PowerPointLayoutBox(OfficeIMO.OfficeLength.Emus(200000),OfficeIMO.OfficeLength.Emus(300000),                OfficeIMO.OfficeLength.Emus(1400000),OfficeIMO.OfficeLength.Emus(240000));
            PowerPointPackageFixture.AppendShape(PowerPointPackageFixture.LayoutPart(slide), new P.Shape(
                new P.NonVisualShapeProperties(
                    new P.NonVisualDrawingProperties {
                        Id = 701U,
                        Name = "Layout decoration"
                    },
                    new P.NonVisualShapeDrawingProperties(),
                    new P.ApplicationNonVisualDrawingProperties()),
                new P.ShapeProperties(
                    new A.Transform2D(
                        new A.Offset {
                            X = decorationBounds.Left.ToEmus(),
                            Y = decorationBounds.Top.ToEmus()
                        },
                        new A.Extents {
                            Cx = decorationBounds.Width.ToEmus(),
                            Cy = decorationBounds.Height.ToEmus()
                        }),
                    new A.PresetGeometry(new A.AdjustValueList()) {
                        Preset = A.ShapeTypeValues.Rectangle
                    })));

            LegacyPptSlide visible = Assert.Single(LegacyPptDocument.Load(
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt })).Slides);
            LegacyPptShape decoration = Assert.Single(visible.Shapes,
                shape => shape.Placeholder == null);
            Assert.Equal(LayoutToMasterUnits(decorationBounds.Left.ToEmus()),
                decoration.Bounds.Left);
            Assert.Equal(LayoutToMasterUnits(decorationBounds.Top.ToEmus()),
                decoration.Bounds.Top);

            slide.PartRef.Root.SetAttribute("showMasterSp", "0");
            slide.PartRef.MarkEdited();
            byte[] hiddenBytes = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            LegacyPptSlide hidden = Assert.Single(
                LegacyPptDocument.Load(hiddenBytes).Slides);
            Assert.Empty(hidden.Shapes);
            Assert.False(hidden.FollowsMasterObjects);

            using var hiddenStream = new MemoryStream(hiddenBytes);
            using PowerPointDocument reopened =
                PowerPointDocument.Load(hiddenStream);
            Assert.False(reopened.Slides[0].PartRef.Root.BooleanAttribute("showMasterSp"));
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void ImportedSlideMasterShapeVisibilityEdit_AppendsPreservingRecord() {
            byte[] sourceBytes;
            using (PowerPointDocument created =
                   PowerPointDocument.Create()) {
                created.AddSlide(PowerPointSlideLayoutType.Blank);
                sourceBytes = created.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument original =
                LegacyPptDocument.Load(sourceBytes);

            using var input = new MemoryStream(sourceBytes);
            using PowerPointDocument imported =
                PowerPointDocument.Load(input);
            imported.Slides[0].PartRef.Root.SetAttribute("showMasterSp", "0");
            imported.Slides[0].PartRef.MarkEdited();

            LegacyPptWritePreflightReport preflight = imported
                .AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            byte[] savedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            LegacyPptDocument saved =
                LegacyPptDocument.Load(savedBytes);

            Assert.False(Assert.Single(saved.Slides).FollowsMasterObjects);
            Assert.Equal(original.Package.UserEdits.Count + 1,
                saved.Package.UserEdits.Count);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));

            using var reopenedInput = new MemoryStream(savedBytes);
            using PowerPointDocument reopened =
                PowerPointDocument.Load(reopenedInput);
            Assert.False(reopened.Slides[0].PartRef.Root.BooleanAttribute("showMasterSp"));
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void ImportedLayoutTypeEdit_AppendsPreservingRecord() {
            LegacyPptDocument original = LegacyPptDocument.Load(
                FixturePath);
            using PowerPointDocument presentation = PowerPointDocument.Load(FixturePath);
            PowerPointSlide slide = Assert.Single(presentation.Slides);
            PowerPointPartRef layoutPart = PowerPointPackageFixture.LayoutPart(slide);
            layoutPart.Root.SetAttribute("type", "fourObj");
            layoutPart.MarkEdited();
            Assert.True(presentation.LegacyPptProjectionMap!
                .IsEditableProjectedOrdinaryLayoutPart(
                    layoutPart.Name));
            using (LegacyPptPackageView view = LegacyPptPackageView.Capture(presentation)) {
                Assert.False(presentation.LegacyPptProjectionMap
                    .OrdinaryLayoutTypeMatches(view.Part(layoutPart.Name)));
            }
            IReadOnlyList<PowerPointShape> writableShapes = LegacyPptWriter
                .ReadSlideShapesForWrite(slide, out string? reason);
            Assert.Null(reason);
            using (LegacyPptPackageView view = LegacyPptPackageView.Capture(presentation)) {
                Assert.Equal(LegacyPptSlideLayoutType.FourObjects,
                    LegacyPptWriter.MapSlideLayout(view.Part(slide.PartRef.Name), writableShapes));
            }

            LegacyPptWritePreflightReport preflight = presentation.AnalyzeLegacyPptWrite();

            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            LegacyPptDocument saved = LegacyPptDocument.Load(
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            Assert.Equal(LegacyPptSlideLayoutType.FourObjects,
                Assert.Single(saved.Slides).Layout);
            Assert.Equal(original.Package.UserEdits.Count + 1,
                saved.Package.UserEdits.Count);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));
        }

        [Fact]
        public void ImportedSlidePlaceholderContractEdit_AppendsPreservingRecord() {
            LegacyPptDocument original =
                LegacyPptDocument.Load(FixturePath);
            using PowerPointDocument imported =
                PowerPointDocument.Load(FixturePath);
            PowerPointTextBox title = Assert.Single(imported.Slides[0]
                .TextBoxes, textBox =>
                    textBox.Text == "OfficeIMO PowerPoint Basics");
            title.PlaceholderType = PowerPointPlaceholderType.Body;
            title.PlaceholderIndex = 7;
            title.PlaceholderSize = PowerPointPlaceholderSize.Quarter;
            title.PlaceholderOrientation = PowerPointPlaceholderDirection.Vertical;

            LegacyPptWritePreflightReport preflight = imported
                .AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            byte[] savedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            LegacyPptDocument saved =
                LegacyPptDocument.Load(savedBytes);
            LegacyPptSlide savedSlide = Assert.Single(saved.Slides);
            LegacyPptPlaceholder placeholder = Assert.IsType<
                LegacyPptPlaceholder>(Assert.Single(savedSlide.Shapes,
                    shape => shape.Text == "OfficeIMO PowerPoint Basics")
                    .Placeholder);

            Assert.Equal(7, placeholder.Position);
            Assert.Equal(LegacyPptPlaceholderKind.VerticalBody,
                placeholder.Kind);
            Assert.Equal(LegacyPptPlaceholderSize.Quarter,
                placeholder.Size);
            Assert.Equal(LegacyPptPlaceholderKind.VerticalBody,
                savedSlide.LayoutPlaceholderTypes[7]);
            Assert.Equal(original.Package.UserEdits.Count + 1,
                saved.Package.UserEdits.Count);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));

            using var reopenedInput = new MemoryStream(savedBytes);
            using PowerPointDocument reopened =
                PowerPointDocument.Load(reopenedInput);
            PowerPointTextBox reopenedTitle = Assert.Single(
                reopened.Slides[0].TextBoxes, textBox =>
                    textBox.Text == "OfficeIMO PowerPoint Basics");
            Assert.Equal(PowerPointPlaceholderType.Body,
                reopenedTitle.PlaceholderType);
            Assert.Equal(7U, reopenedTitle.PlaceholderIndex);
            Assert.Equal(PowerPointPlaceholderSize.Quarter,
                reopenedTitle.PlaceholderSize);
            Assert.Equal(PowerPointPlaceholderDirection.Vertical,
                reopenedTitle.PlaceholderOrientation);
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void ImportedOrdinaryLayoutEdits_MaterializeIntoAffectedSlides() {
            byte[] sourceBytes;
            using (PowerPointDocument source =
                   PowerPointDocument.Create()) {
                source.AddSlide(PowerPointSlideLayoutType.Blank);
                source.AddSlide(PowerPointSlideLayoutType.Blank);
                sourceBytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument original = LegacyPptDocument.Load(
                sourceBytes);

            byte[] savedBytes;
            using (var input = new MemoryStream(sourceBytes,
                       writable: false))
            using (PowerPointDocument imported =
                   PowerPointDocument.Load(input)) {
                PowerPointPartRef layout = PowerPointPackageFixture.LayoutPart(imported.Slides[0]);
                Assert.All(imported.Slides, slide => Assert.Equal(layout, PowerPointPackageFixture.LayoutPart(slide)));
                layout.Root.SetAttribute("type", "titleOnly");
                layout.MarkEdited();
                PowerPointPackageFixture.AppendShape(layout,
                    new P.Shape(
                        new P.NonVisualShapeProperties(
                            new P.NonVisualDrawingProperties {
                                Id = 700U,
                                Name = "Materialized layout decoration"
                            },
                            new P.NonVisualShapeDrawingProperties(),
                            new P.ApplicationNonVisualDrawingProperties()),
                        new P.ShapeProperties(
                            new A.Transform2D(
                                new A.Offset { X = 300000, Y = 400000 },
                                new A.Extents { Cx = 1200000, Cy = 250000 }),
                            new A.PresetGeometry(new A.AdjustValueList()) {
                                Preset = A.ShapeTypeValues.Rectangle
                            })));
                PowerPointPackageFixture.AppendShape(layout,
                    new P.Shape(
                        new P.NonVisualShapeProperties(
                            new P.NonVisualDrawingProperties {
                                Id = 701U,
                                Name = "Materialized layout placeholder"
                            },
                            new P.NonVisualShapeDrawingProperties(),
                            new P.ApplicationNonVisualDrawingProperties(
                                new P.PlaceholderShape {
                                    Type = P.PlaceholderValues.Body,
                                    Index = 2U
                                })),
                        new P.ShapeProperties(
                            new A.Transform2D(
                                new A.Offset { X = 800000, Y = 1300000 },
                                new A.Extents { Cx = 5000000, Cy = 2400000 }),
                            new A.PresetGeometry(new A.AdjustValueList()) {
                                Preset = A.ShapeTypeValues.Rectangle
                            }),
                        new P.TextBody(new A.BodyProperties(),
                            new A.ListStyle(),
                            new A.Paragraph(
                                CreateField(
                                    "{00000000-0000-0000-0000-000000000101}",
                                    "slidenum", "1"),
                                new A.Break(),
                                new A.Run(new A.Text(
                                    "Materialized layout text")),
                                new A.EndParagraphRunProperties()))));

                LegacyPptWritePreflightReport preflight = imported
                    .AnalyzeLegacyPptWrite();
                Assert.True(preflight.CanWrite,
                    string.Join(Environment.NewLine, preflight.Findings));
                savedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument saved = LegacyPptDocument.Load(
                savedBytes);
            Assert.Equal(original.Package.UserEdits.Count + 1,
                saved.Package.UserEdits.Count);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));
            Assert.All(saved.Slides, slide => {
                Assert.Equal(LegacyPptSlideLayoutType.TitleOnly,
                    slide.Layout);
                Assert.Equal(LegacyPptPlaceholderKind.Body,
                    slide.LayoutPlaceholderTypes[2]);
                Assert.Equal(2, slide.Shapes.Count);
                Assert.Contains(slide.Shapes, shape =>
                    shape.Placeholder == null
                    && shape.Kind == LegacyPptShapeKind.Rectangle);
                LegacyPptShape placeholder = Assert.Single(slide.Shapes,
                    shape => shape.Placeholder?.Position == 2);
                Assert.Equal(LegacyPptPlaceholderKind.Body,
                    placeholder.Placeholder!.Kind);
                Assert.Equal("*\vMaterialized layout text",
                    placeholder.TextBody.Text);
                Assert.Equal(LegacyPptTextFieldKind.SlideNumber,
                    Assert.Single(placeholder.TextBody.Fields).Kind);
            });

            using var reopenedInput = new MemoryStream(savedBytes,
                writable: false);
            using PowerPointDocument reopened = PowerPointDocument
                .Load(reopenedInput);
            Assert.All(reopened.Slides, slide =>
                Assert.Equal(2, slide.Shapes.Count));
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void ImportedOrdinaryLayoutUnsupportedPicture_IsLossBlocked() {
            byte[] sourceBytes;
            using (PowerPointDocument source =
                   PowerPointDocument.Create()) {
                source.AddSlide(PowerPointSlideLayoutType.Blank);
                sourceBytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            using var input = new MemoryStream(sourceBytes,
                writable: false);
            using PowerPointDocument imported = PowerPointDocument
                .Load(input);
            PowerPointPartRef layoutPart = PowerPointPackageFixture.LayoutPart(imported.Slides[0]);
            const string imageName = "/ppt/media/fixture-layout-picture.png";
            byte[] bytes = OfficeIMO.Tests.Pdf.PdfPngTestImages.CreateRgbPng(30, 60, 90);
            imported.EditablePackage!.CreateBinaryPart(imageName, "image/png", bytes);
            string imageId = imported.EditablePackage.AddRelationship(layoutPart.Name,
                OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "image", imageName);
            PowerPointPackageFixture.AppendShape(layoutPart,
                new P.Picture(
                    new P.NonVisualPictureProperties(
                        new P.NonVisualDrawingProperties {
                            Id = 700U,
                            Name = "Unsupported materialized picture"
                        },
                        new P.NonVisualPictureDrawingProperties(),
                        new P.ApplicationNonVisualDrawingProperties()),
                    new P.BlipFill(
                        new A.Blip {
                            Embed = imageId
                        },
                        new A.Stretch(new A.FillRectangle())),
                    new P.ShapeProperties(
                        new A.Transform2D(
                            new A.Offset { X = 300000L, Y = 400000L },
                            new A.Extents {
                                Cx = 1200000L,
                                Cy = 900000L
                            }),
                        new A.PresetGeometry(new A.AdjustValueList()) {
                            Preset = A.ShapeTypeValues.Rectangle
                        })));

            LegacyPptWritePreflightReport preflight = imported
                .AnalyzeLegacyPptWrite();

            Assert.False(preflight.CanWrite);
            Assert.Contains(preflight.Findings, finding =>
                finding.Code == "ppt-write-import-loss");
        }

        [Fact]
        public void ImportedOrdinaryLayoutBaselineShapeMutation_IsLossBlocked() {
            byte[] sourceBytes;
            using (PowerPointDocument source =
                   PowerPointDocument.Create()) {
                source.AddSlide(PowerPointSlideLayoutType.Text);
                sourceBytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            using var input = new MemoryStream(sourceBytes,
                writable: false);
            using PowerPointDocument imported = PowerPointDocument
                .Load(input);
            const int p = OfficeXmlNamespaces.PresentationML, a = OfficeXmlNamespaces.DrawingML;
            PowerPointPartRef layoutPart = PowerPointPackageFixture.LayoutPart(imported.Slides[0]);
            var shapeTree = PowerPointPackageFixture.ShapeTree(layoutPart);
            var placeholder = Assert.Single(shapeTree.Children(p, "sp").ToList(), shape =>
                shape.Child(p, "nvSpPr").Child(p, "nvPr").Child(p, "ph").Attribute("type") == "title");
            var offset = placeholder.Child(p, "spPr").Child(a, "xfrm").Child(a, "off");
            offset.SetInt64Attribute("x", offset.Int64Attribute("x")!.Value + 100000L);
            layoutPart.MarkEdited();

            LegacyPptWritePreflightReport preflight = imported
                .AnalyzeLegacyPptWrite();

            Assert.False(preflight.CanWrite);
            Assert.Contains(preflight.Findings, finding =>
                finding.Code == "ppt-write-import-loss");
        }

        private static int LayoutToMasterUnits(long emus) => checked((int)Math.Round(
            emus / 1587.5D, MidpointRounding.AwayFromZero));

        private static long LayoutToEmus(int masterUnits) => checked((long)Math.Round(
            masterUnits * 1587.5D, MidpointRounding.AwayFromZero));
    }
}

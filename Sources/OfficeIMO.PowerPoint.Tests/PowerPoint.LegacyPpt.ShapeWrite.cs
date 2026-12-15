using OfficeIMO.Core.Internal.OpenXml;
using System.Buffers.Binary;
using OfficeIMO.Drawing.Binary;
using OfficeIMO.PowerPoint.Legacy;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using OfficeIMO.PowerPoint.LegacyPpt.Write;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests {
    public partial class PowerPointLegacyPptTests {
        [Fact]
        public void NativeWriter_AuthorsAutoShapeStylesTransformsAndShadow() {
            byte[] bytes;
            using (PowerPointDocument source = PowerPointDocument
                       .Create()) {
                PowerPointSlide slide = source.AddSlide(
                    PowerPointSlideLayoutType.Blank);
                PowerPointAutoShape rectangle = slide.AddShape(
                    OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(24), OfficeIMO.OfficeLength.Points(24), OfficeIMO.OfficeLength.Points(120), OfficeIMO.OfficeLength.Points(70));
                rectangle.Fill(OfficeColor.Parse("C0504D")).Stroke(OfficeColor.Parse("4F81BD"), global::OfficeIMO.OfficeLength.Points(2.5D));
                rectangle.FillOpacity = 0.75D;
                rectangle.StrokeDashStyle = OfficeStrokeDashStyle.DashDot;
                rectangle.Rotation = 30D;
                rectangle.HorizontalFlip = true;
                rectangle.Shadow(OfficeColor.Parse("222222"), blur: OfficeIMO.OfficeLength.Points(4D),
                    distance: OfficeIMO.OfficeLength.Points(3D), angleDegrees: 45D,
                    transparencyPercent: 35);

                PowerPointAutoShape chevron = slide.AddShape(
                    OfficePresetShapeType.Chevron, OfficeIMO.OfficeLength.Points(180), OfficeIMO.OfficeLength.Points(24), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(70));
                chevron.Fill(OfficeColor.Parse("9BBB59")).Stroke(OfficeColor.Parse("8064A2"), global::OfficeIMO.OfficeLength.Points(1.25D));
                chevron.VerticalFlip = true;

                PowerPointAutoShape line = slide.AddShape(
                    OfficePresetShapeType.Line, OfficeIMO.OfficeLength.Points(24), OfficeIMO.OfficeLength.Points(130), OfficeIMO.OfficeLength.Points(180), OfficeIMO.OfficeLength.Points(40));
                line.Stroke(OfficeColor.Parse("00B050"), global::OfficeIMO.OfficeLength.Points(3D));
                line.StrokeDashStyle = OfficeStrokeDashStyle.LongDashDotDot;
                line.StartArrow = OfficeLineMarkerKind.Triangle;
                line.EndArrow = OfficeLineMarkerKind.Diamond;
                line.StartArrowWidth = OfficeLineMarkerSize.Large;
                line.EndArrowWidth = OfficeLineMarkerSize.Large;
                line.StartArrowLength = OfficeLineMarkerSize.Small;
                line.EndArrowLength = OfficeLineMarkerSize.Small;
                line.HorizontalFlip = true;
                line.VerticalFlip = true;

                PowerPointTextBox text = slide.AddTextBox(
                    "Styled text",global::OfficeIMO.OfficeLength.Points(24),global::OfficeIMO.OfficeLength.Points(200),global::OfficeIMO.OfficeLength.Points(160),global::OfficeIMO.OfficeLength.Points(45));
                text.FillColor = OfficeColor.Parse("F2F2F2");
                text.StrokeColor = OfficeColor.Parse("7F7F7F");
                text.StrokeWidth = global::OfficeIMO.OfficeLength.Points(1D);
                text.Rotation = -15D;

                PptWritePreflightReport preflight = source
                    .AnalyzeLegacyPptWrite();
                Assert.True(preflight.CanWrite,
                    string.Join(Environment.NewLine, preflight.Findings));
                bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument binary = LegacyPptDocument.Load(bytes);
            LegacyPptShape[] shapes = Assert.Single(binary.Slides).Shapes
                .OrderBy(shape => shape.Bounds.Top)
                .ThenBy(shape => shape.Bounds.Left)
                .ToArray();
            Assert.Equal(4, shapes.Length);
            LegacyPptShape rectangleShape = shapes.Single(shape =>
                shape.OfficeArtShapeType == 1);
            Assert.Equal(30D, rectangleShape.Transform.RotationDegrees);
            Assert.True(rectangleShape.Transform.FlipHorizontal);
            Assert.False(rectangleShape.Transform.FlipVertical);
            Assert.Equal("C0504D", rectangleShape.FillColor);
            Assert.Equal(0.75D, rectangleShape.Style.FillOpacity);
            Assert.Equal("4F81BD", rectangleShape.LineColor);
            Assert.Equal(31750, rectangleShape.Style.LineWidthEmus);
            Assert.Equal(8U, rectangleShape.Style.LineDashing);
            Assert.True(rectangleShape.Style.ShadowEnabled);
            Assert.Equal("222222", rectangleShape.ShadowColor);
            Assert.Equal(0.65D,
                rectangleShape.Style.ShadowOpacity!.Value, 4);
            Assert.Equal(26941,
                rectangleShape.Style.ShadowOffsetXEmus);
            Assert.Equal(26941,
                rectangleShape.Style.ShadowOffsetYEmus);
            Assert.Equal(50800,
                rectangleShape.Style.ShadowSoftnessEmus);

            LegacyPptShape chevronShape = shapes.Single(shape =>
                shape.OfficeArtShapeType == 55);
            Assert.True(chevronShape.Transform.FlipVertical);
            Assert.Equal("9BBB59", chevronShape.FillColor);
            LegacyPptShape lineShape = shapes.Single(shape =>
                shape.OfficeArtShapeType == 20);
            Assert.True(lineShape.Transform.FlipHorizontal);
            Assert.True(lineShape.Transform.FlipVertical);
            Assert.Equal(10U, lineShape.Style.LineDashing);
            Assert.Equal(1U, lineShape.Style.LineStartArrowhead);
            Assert.Equal(3U, lineShape.Style.LineEndArrowhead);
            Assert.Equal(2U, lineShape.Style.LineStartArrowWidth);
            Assert.Equal(0U, lineShape.Style.LineStartArrowLength);
            LegacyPptShape textShape = shapes.Single(shape =>
                shape.OfficeArtShapeType == 202);
            Assert.Equal(345D, textShape.Transform.RotationDegrees);
            Assert.Equal("Styled text", textShape.Text);

            using var input = new MemoryStream(bytes, writable: false);
            using PowerPointDocument projected = PowerPointDocument
                .Load(input);
            Assert.Equal(30D, projected.Slides[0].Shapes
                .Single(shape => shape.FillColor == OfficeColor.Parse("C0504DBF")).Rotation);
            Assert.Contains(projected.Slides[0].Shapes
                .OfType<PowerPointAutoShape>(), shape =>
                    shape.ShapeType == OfficePresetShapeType.Chevron);
            Assert.Empty(projected.ValidateWithSchema());
            Assert.Equal(bytes,
                projected.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Fact]
        public void NativeWriter_ReportsOversizedShadowOffsetsWithoutOverflowing() {
            using PowerPointDocument source = PowerPointDocument.Create();
            PowerPointAutoShape shape = source.AddSlide(PowerPointSlideLayoutType.Blank)
                .AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(24), OfficeIMO.OfficeLength.Points(24), OfficeIMO.OfficeLength.Points(120), OfficeIMO.OfficeLength.Points(70));
            shape.Shadow(OfficeColor.Parse("222222"), blur: OfficeIMO.OfficeLength.Points(1D), distance: OfficeIMO.OfficeLength.Points(1D),
                angleDegrees: 0D, transparencyPercent: 0);
            P.Shape element = PowerPointPackageFixture.ReadShapeMarkup(shape);
            A.OuterShadow shadow = element.ShapeProperties!
                .GetFirstChild<A.EffectList>()!
                .GetFirstChild<A.OuterShadow>()!;
            shadow.Distance = long.MaxValue;
            PowerPointPackageFixture.WriteShapeMarkup(shape, element);

            PptWritePreflightReport preflight = source.AnalyzeLegacyPptWrite();

            Assert.False(preflight.CanWrite);
            Assert.Contains(preflight.Findings, finding => finding.Code == "ppt-write-shape-style");
        }

        [Fact]
        public void NativeWriter_AuthorsUnattachedConnectorsWithLineFormatting() {
            byte[] bytes;
            using (PowerPointDocument source = PowerPointDocument
                       .Create()) {
                PowerPointSlide slide = source.AddSlide(
                    PowerPointSlideLayoutType.Blank);
                PowerPointConnector connector = slide
                    .AddConnectionShape(OfficePresetShapeType.BentConnector3,
                        global::OfficeIMO.OfficeLength.Points(24).ToEmus(),
                        global::OfficeIMO.OfficeLength.Points(32).ToEmus(),
                        global::OfficeIMO.OfficeLength.Points(180).ToEmus(),
                        global::OfficeIMO.OfficeLength.Points(90).ToEmus());
                connector.Stroke(OfficeColor.Parse("4472C4"), global::OfficeIMO.OfficeLength.Points(2.25D));
                connector.StrokeDashStyle = OfficeStrokeDashStyle.DashDot;
                connector.StartArrow = OfficeLineMarkerKind.Oval;
                connector.EndArrow = OfficeLineMarkerKind.Triangle;
                connector.StartArrowWidth = OfficeLineMarkerSize.Large;
                connector.EndArrowWidth = OfficeLineMarkerSize.Large;
                connector.StartArrowLength = OfficeLineMarkerSize.Small;
                connector.EndArrowLength = OfficeLineMarkerSize.Small;
                connector.Rotation = 15D;
                connector.HorizontalFlip = true;

                PptWritePreflightReport preflight = source
                    .AnalyzeLegacyPptWrite();
                Assert.True(preflight.CanWrite,
                    string.Join(Environment.NewLine, preflight.Findings));
                bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptShape connectorShape = Assert.Single(Assert.Single(
                LegacyPptDocument.Load(bytes).Slides).Shapes);
            Assert.Equal(LegacyPptShapeKind.Connector,
                connectorShape.Kind);
            Assert.Equal(34, connectorShape.OfficeArtShapeType);
            Assert.Equal("4472C4", connectorShape.LineColor);
            Assert.Equal(28575, connectorShape.Style.LineWidthEmus);
            Assert.Equal(8U, connectorShape.Style.LineDashing);
            Assert.Equal(4U, connectorShape.Style.LineStartArrowhead);
            Assert.Equal(1U, connectorShape.Style.LineEndArrowhead);
            Assert.Equal(2U, connectorShape.Style.LineStartArrowWidth);
            Assert.Equal(0U, connectorShape.Style.LineStartArrowLength);
            Assert.Equal(15D,
                connectorShape.Transform.RotationDegrees);
            Assert.True(connectorShape.Transform.FlipHorizontal);

            using var input = new MemoryStream(bytes, writable: false);
            using PowerPointDocument projected = PowerPointDocument
                .Load(input);
            PowerPointConnector projectedConnector = Assert.Single(
                projected.Slides[0].Shapes
                    .OfType<PowerPointConnector>());
            Assert.Equal(OfficePresetShapeType.BentConnector3,
                projectedConnector.ShapeType);
            Assert.Empty(projected.ValidateWithSchema());
            Assert.Equal(bytes,
                projected.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Fact]
        public void NativeWriter_BlocksFreshConnectorAttachmentsUntilSolverRulesCanBeWritten() {
            using PowerPointDocument source = PowerPointDocument
                .Create();
            PowerPointSlide slide = source.AddSlide(
                PowerPointSlideLayoutType.Blank);
            PowerPointConnector connector = slide
                .AddConnectionShape(OfficePresetShapeType.StraightConnector1,
                    100, 200, 300, 400);
            const int p = OfficeXmlNamespaces.PresentationML;
            var connectorProperties = connector.XmlElement.Child(p, "nvCxnSpPr").Child(p, "cNvCxnSpPr");
            connectorProperties.Append(PowerPointPackageFixture.ReadNode(new A.StartConnection { Id = 2U, Index = 0U }));
            connector.OwnerPartRef.MarkEdited();

            PptWritePreflightReport preflight = source
                .AnalyzeLegacyPptWrite();

            Assert.False(preflight.CanWrite);
            Assert.Contains(preflight.Findings, finding =>
                finding.Code == "ppt-write-shape");
        }

        [Fact]
        public void NativeWriter_AuthorsExactRoundRectangleAndDonutAdjustments() {
            byte[] bytes;
            using (PowerPointDocument source = PowerPointDocument
                       .Create()) {
                PowerPointSlide slide = source.AddSlide(
                    PowerPointSlideLayoutType.Blank);
                PowerPointAutoShape round = slide.AddShape(
                    OfficePresetShapeType.RoundRectangle, OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(120), OfficeIMO.OfficeLength.Points(70));
                SetAdjustment(round, "val 30000");
                PowerPointAutoShape donut = slide.AddShape(
                    OfficePresetShapeType.Donut, OfficeIMO.OfficeLength.Points(170), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(90), OfficeIMO.OfficeLength.Points(90));
                SetAdjustment(donut, "val 40000");

                PptWritePreflightReport preflight = source
                    .AnalyzeLegacyPptWrite();
                Assert.True(preflight.CanWrite,
                    string.Join(Environment.NewLine, preflight.Findings));
                bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptShape[] shapes = Assert.Single(
                LegacyPptDocument.Load(bytes).Slides).Shapes.ToArray();
            Assert.Equal(6480, shapes.Single(shape =>
                shape.OfficeArtShapeType == 2).Geometry.AdjustmentValues[0]);
            Assert.Equal(8640, shapes.Single(shape =>
                shape.OfficeArtShapeType == 23).Geometry.AdjustmentValues[0]);

            using var input = new MemoryStream(bytes, writable: false);
            using PowerPointDocument projected = PowerPointDocument
                .Load(input);
            Assert.Contains(projected.Slides[0].Shapes
                .OfType<PowerPointAutoShape>(), shape =>
                    GetAdjustment(shape) == "val 30000");
            Assert.Contains(projected.Slides[0].Shapes
                .OfType<PowerPointAutoShape>(), shape =>
                    GetAdjustment(shape) == "val 40000");
            Assert.Equal(bytes,
                projected.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Fact]
        public void NativeWriter_BlocksInexactOfficeArtAdjustmentConversion() {
            using PowerPointDocument source = PowerPointDocument
                .Create();
            PowerPointAutoShape round = source.AddSlide(
                    PowerPointSlideLayoutType.Blank)
                .AddShape(OfficePresetShapeType.RoundRectangle,
                    OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(120), OfficeIMO.OfficeLength.Points(70));
            SetAdjustment(round, "val 33334");

            PptWritePreflightReport preflight = source
                .AnalyzeLegacyPptWrite();

            Assert.False(preflight.CanWrite);
            Assert.Contains(preflight.Findings, finding =>
                finding.Code == "ppt-write-shape");
        }

        [Fact]
        public void NativeWriter_AuthorsNestedGroupsAndChildAnchors() {
            byte[] bytes;
            using (PowerPointDocument source = PowerPointDocument
                       .Create()) {
                PowerPointSlide slide = source.AddSlide(
                    PowerPointSlideLayoutType.Blank);
                PowerPointAutoShape rectangle = slide.AddShape(
                    OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(30), OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(80), OfficeIMO.OfficeLength.Points(50));
                rectangle.Fill(OfficeColor.Parse("4472C4"));
                PowerPointAutoShape ellipse = slide.AddShape(
                    OfficePresetShapeType.Ellipse, OfficeIMO.OfficeLength.Points(125), OfficeIMO.OfficeLength.Points(50), OfficeIMO.OfficeLength.Points(65), OfficeIMO.OfficeLength.Points(45));
                ellipse.Fill(OfficeColor.Parse("ED7D31"));
                PowerPointGroupShape inner = slide.GroupShapes(
                    new PowerPointShape[] { rectangle, ellipse },
                    "Inner group");
                PowerPointTextBox label = slide.AddTextBox(
                    "Grouped label",global::OfficeIMO.OfficeLength.Points(55),global::OfficeIMO.OfficeLength.Points(115),global::OfficeIMO.OfficeLength.Points(120),global::OfficeIMO.OfficeLength.Points(35));
                PowerPointGroupShape outer = slide.GroupShapes(
                    new PowerPointShape[] { inner, label },
                    "Outer group");
                outer.Rotation = 12D;
                outer.HorizontalFlip = true;

                PptWritePreflightReport preflight = source
                    .AnalyzeLegacyPptWrite();
                Assert.True(preflight.CanWrite,
                    string.Join(Environment.NewLine, preflight.Findings));
                bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptSlide binarySlide = Assert.Single(
                LegacyPptDocument.Load(bytes).Slides);
            LegacyPptShape outerGroup = Assert.Single(binarySlide.Shapes);
            Assert.Equal(LegacyPptShapeKind.Group, outerGroup.Kind);
            Assert.Equal(12D, outerGroup.Transform.RotationDegrees);
            Assert.True(outerGroup.Transform.FlipHorizontal);
            Assert.NotNull(outerGroup.GroupCoordinateBounds);
            Assert.Equal(2, outerGroup.Children.Count);
            LegacyPptShape innerGroup = Assert.Single(outerGroup.Children,
                child => child.Kind == LegacyPptShapeKind.Group);
            Assert.Equal(2, innerGroup.Children.Count);
            Assert.All(innerGroup.Children, child =>
                Assert.True(child.Bounds.Width > 0));
            Assert.Contains(outerGroup.Children,
                child => child.Text == "Grouped label");

            using var input = new MemoryStream(bytes, writable: false);
            using PowerPointDocument projected = PowerPointDocument
                .Load(input);
            PowerPointGroupShape projectedOuter = Assert.Single(
                projected.Slides[0].Shapes
                    .OfType<PowerPointGroupShape>());
            IReadOnlyList<PowerPointShape> projectedChildren = projected
                .Slides[0].GetGroupChildren(projectedOuter);
            Assert.Contains(projectedChildren,
                child => child is PowerPointGroupShape);
            Assert.Contains(projectedChildren,
                child => child is PowerPointTextBox text
                    && text.Text == "Grouped label");
            Assert.Empty(projected.ValidateWithSchema());
            Assert.Equal(bytes,
                projected.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Fact]
        public void NativeWriter_RejectsGroupNestingBeyondSafetyLimit() {
            using PowerPointDocument source = PowerPointDocument
                .Create();
            PowerPointSlide slide = source.AddSlide(
                PowerPointSlideLayoutType.Blank);
            PowerPointGroupShape group = slide.GroupShapes(new PowerPointShape[] {
                slide.AddRectangle(OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(500000), OfficeIMO.OfficeLength.Emus(500000)),
                slide.AddRectangle(OfficeIMO.OfficeLength.Emus(700000), OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(500000), OfficeIMO.OfficeLength.Emus(500000))
            }, "Group 0");
            for (int depth = 1;
                 depth <= LegacyPptWriter.MaximumGroupNestingDepth;
                 depth++) {
                group = slide.GroupShapes(new PowerPointShape[] {
                    group,
                    slide.AddRectangle(OfficeIMO.OfficeLength.Emus(100000), OfficeIMO.OfficeLength.Emus(700000 + depth * 10000L),
                        OfficeIMO.OfficeLength.Emus(200000), OfficeIMO.OfficeLength.Emus(200000))
                }, $"Group {depth}");
            }

            PptWritePreflightReport preflight = source
                .AnalyzeLegacyPptWrite();

            Assert.False(preflight.CanWrite);
            Assert.Contains(preflight.Findings, finding =>
                finding.Description.Contains("64 nested group levels",
                    StringComparison.Ordinal));
        }

        [Fact]
        public void NativeWriter_BlocksShapeEffectWithoutOfficeArtEquivalent() {
            using PowerPointDocument source = PowerPointDocument
                .Create();
            PowerPointAutoShape shape = source.AddSlide(
                    PowerPointSlideLayoutType.Blank)
                .AddShape(OfficePresetShapeType.Rectangle,
                    OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(60));
            shape.Glow(OfficeColor.Parse("4472C4"), radius: OfficeIMO.OfficeLength.Points(5D));

            PptWritePreflightReport preflight = source
                .AnalyzeLegacyPptWrite();

            Assert.False(preflight.CanWrite);
            Assert.Contains(preflight.Findings, finding =>
                finding.Code == "ppt-write-shape-style");
        }

        [Fact]
        public void ImportedShapeStyleAndTransformEdit_UsesIncrementalFoptRewrite() {
            byte[] sourceBytes;
            using (PowerPointDocument source = PowerPointDocument
                       .Create()) {
                PowerPointAutoShape shape = source.AddSlide(
                        PowerPointSlideLayoutType.Blank)
                    .AddShape(OfficePresetShapeType.Rectangle,
                        OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(120), OfficeIMO.OfficeLength.Points(70));
                shape.Fill(OfficeColor.Parse("4472C4")).Stroke(OfficeColor.Parse("203864"), global::OfficeIMO.OfficeLength.Points(2D));
                shape.Shadow(OfficeColor.Parse("222222"), blur: OfficeIMO.OfficeLength.Points(3D),
                    distance: OfficeIMO.OfficeLength.Points(2D), angleDegrees: 90D,
                    transparencyPercent: 40);
                sourceBytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument original = LegacyPptDocument.Load(
                sourceBytes);
            using var input = new MemoryStream(sourceBytes, writable: false);
            using PowerPointDocument imported = PowerPointDocument
                .Load(input);
            PowerPointAutoShape edited = Assert.Single(imported.Slides[0]
                .Shapes.OfType<PowerPointAutoShape>());
            edited.FillColor = OfficeColor.Parse("ED7D31");
            edited.FillOpacity = 0.9D;
            edited.StrokeColor = OfficeColor.Parse("A5A5A5");
            edited.StrokeWidth = global::OfficeIMO.OfficeLength.Points(3D);
            edited.StrokeDashStyle = OfficeStrokeDashStyle.LongDash;
            edited.Rotation = 42D;
            edited.HorizontalFlip = true;
            edited.VerticalFlip = true;
            edited.ClearShadow();

            PptWritePreflightReport preflight = imported
                .AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            LegacyPptDocument saved = LegacyPptDocument.Load(
                imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));

            LegacyPptShape savedShape = Assert.Single(Assert.Single(saved.Slides)
                .Shapes);
            Assert.Equal("ED7D31", savedShape.FillColor);
            Assert.Equal(0.9D,
                savedShape.Style.FillOpacity!.Value, 4);
            Assert.Equal("A5A5A5", savedShape.LineColor);
            Assert.Equal(38100, savedShape.Style.LineWidthEmus);
            Assert.Equal(7U, savedShape.Style.LineDashing);
            Assert.Equal(42D, savedShape.Transform.RotationDegrees);
            Assert.True(savedShape.Transform.FlipHorizontal);
            Assert.True(savedShape.Transform.FlipVertical);
            Assert.Null(savedShape.Style.ShadowEnabled);
            Assert.Equal(original.Package.UserEdits.Count + 1,
                saved.Package.UserEdits.Count);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));
        }

        [Fact]
        public void NativeWriter_AuthorsAndProjectsHiddenShapesAndGroups() {
            byte[] bytes;
            using (PowerPointDocument source = PowerPointDocument
                       .Create()) {
                PowerPointSlide slide = source.AddSlide(
                    PowerPointSlideLayoutType.Blank);
                PowerPointAutoShape hiddenChild = slide.AddShape(
                    OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(90), OfficeIMO.OfficeLength.Points(50));
                hiddenChild.Name = "Hidden child";
                hiddenChild.Hidden = true;
                PowerPointAutoShape visibleChild = slide.AddShape(
                    OfficePresetShapeType.Ellipse, OfficeIMO.OfficeLength.Points(130), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(70), OfficeIMO.OfficeLength.Points(50));
                visibleChild.Name = "Visible child";
                PowerPointGroupShape group = slide.GroupShapes(
                    new PowerPointShape[] { hiddenChild, visibleChild },
                    "Hidden group");
                group.Hidden = true;

                PptWritePreflightReport preflight = source
                    .AnalyzeLegacyPptWrite();
                Assert.True(preflight.CanWrite,
                    string.Join(Environment.NewLine, preflight.Findings));
                bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptShape binaryGroup = Assert.Single(Assert.Single(
                LegacyPptDocument.Load(bytes).Slides).Shapes);
            Assert.True(binaryGroup.Style.Hidden);
            Assert.True(Assert.Single(binaryGroup.Children,
                child => child.Metadata.Name == "Hidden child").Style.Hidden);
            Assert.False(Assert.Single(binaryGroup.Children,
                child => child.Metadata.Name == "Visible child").Style.Hidden
                ?? false);

            using var input = new MemoryStream(bytes, writable: false);
            using PowerPointDocument projected = PowerPointDocument
                .Load(input);
            PowerPointGroupShape projectedGroup = Assert.Single(projected
                .Slides[0].Shapes.OfType<PowerPointGroupShape>());
            Assert.True(projectedGroup.Hidden);
            Assert.True(Assert.Single(projected.Slides[0]
                .GetGroupChildren(projectedGroup), child =>
                    child.Name == "Hidden child").Hidden);
            Assert.False(Assert.Single(projected.Slides[0]
                .GetGroupChildren(projectedGroup), child =>
                    child.Name == "Visible child").Hidden);
            Assert.Empty(projected.ValidateWithSchema());
            Assert.Equal(bytes,
                projected.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Fact]
        public void ImportedShapeVisibilityEdit_UsesIncrementalFoptRewrite() {
            byte[] sourceBytes;
            using (PowerPointDocument source = PowerPointDocument
                       .Create()) {
                PowerPointSlide slide = source.AddSlide(
                    PowerPointSlideLayoutType.Blank);
                PowerPointTextBox visible = slide.AddTextBox(
                    "Visible",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(100),global::OfficeIMO.OfficeLength.Points(35));
                visible.Name = "Initially visible";
                PowerPointTextBox hidden = slide.AddTextBox(
                    "Hidden",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(70),global::OfficeIMO.OfficeLength.Points(100),global::OfficeIMO.OfficeLength.Points(35));
                hidden.Name = "Initially hidden";
                hidden.Hidden = true;
                sourceBytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument original = LegacyPptDocument.Load(
                sourceBytes);
            byte[] editedBytes;
            using (var input = new MemoryStream(sourceBytes,
                       writable: false))
            using (PowerPointDocument imported = PowerPointDocument
                       .Load(input)) {
                PowerPointTextBox visible = Assert.Single(imported.Slides[0]
                    .TextBoxes, shape => shape.Name == "Initially visible");
                PowerPointTextBox hidden = Assert.Single(imported.Slides[0]
                    .TextBoxes, shape => shape.Name == "Initially hidden");
                visible.Hidden = true;
                hidden.Hidden = false;

                PptWritePreflightReport preflight = imported
                    .AnalyzeLegacyPptWrite();
                Assert.True(preflight.CanWrite,
                    string.Join(Environment.NewLine, preflight.Findings));
                editedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument saved = LegacyPptDocument.Load(
                editedBytes);
            Assert.True(Assert.Single(saved.Slides[0].Shapes,
                shape => shape.Metadata.Name == "Initially visible")
                .Style.Hidden);
            Assert.False(Assert.Single(saved.Slides[0].Shapes,
                shape => shape.Metadata.Name == "Initially hidden")
                .Style.Hidden ?? false);
            Assert.Equal(original.Package.UserEdits.Count + 1,
                saved.Package.UserEdits.Count);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));

            using var editedInput = new MemoryStream(editedBytes,
                writable: false);
            using PowerPointDocument reopened = PowerPointDocument
                .Load(editedInput);
            Assert.True(Assert.Single(reopened.Slides[0].TextBoxes,
                shape => shape.Name == "Initially visible").Hidden);
            Assert.False(Assert.Single(reopened.Slides[0].TextBoxes,
                shape => shape.Name == "Initially hidden").Hidden);
            Assert.Equal(editedBytes,
                reopened.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Fact]
        public void ImportedShapeVisibilityEdit_RewritesAuthoritativeTertiaryFopt() {
            byte[] image = OfficePngWriter.Encode(new OfficeRasterImage(
                4, 3, OfficeColor.FromRgb(37, 99, 235)));
            byte[] generatedBytes;
            using (PowerPointDocument source = PowerPointDocument
                       .Create()) {
                PowerPointSlide slide = source.AddSlide(
                    PowerPointSlideLayoutType.Blank);
                using var stream = new MemoryStream(image, writable: false);
                PowerPointImage picture = slide.AddImage(stream,
                    OfficeIMO.OfficeImageFormat.Png, global::OfficeIMO.OfficeLength.Emus(158750), global::OfficeIMO.OfficeLength.Emus(317500), global::OfficeIMO.OfficeLength.Emus(635000), global::OfficeIMO.OfficeLength.Emus(476250));
                picture.Name = "Tertiary visibility picture";
                picture.Hidden = true;
                picture.RecolorColor = OfficeColor.Orange;
                generatedBytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument generated = LegacyPptDocument.Load(
                generatedBytes);
            LegacyPptSlide generatedSlide = Assert.Single(generated.Slides);
            LegacyPptShape generatedPicture = Assert.Single(
                generatedSlide.Shapes);
            Assert.True(generatedPicture.Style.Hidden);
            LegacyPptRecord shapeContainer = LegacyPptRecordReader.ReadSingle(
                generated.Package.DocumentStream,
                checked((int)generatedPicture.RecordOffset),
                new LegacyPptImportOptions());
            LegacyPptRecord tertiaryFopt = Assert.Single(
                shapeContainer.Children,
                child => child.Type == 0xF122);
            Assert.Equal(1, tertiaryFopt.Instance);

            byte[] documentStream = (byte[])generated.Package.DocumentStream
                .Clone();
            int propertyOffset = tertiaryFopt.PayloadOffset;
            BinaryPrimitives.WriteUInt16LittleEndian(
                documentStream.AsSpan(propertyOffset, 2), 0x03BF);
            BinaryPrimitives.WriteUInt32LittleEndian(
                documentStream.AsSpan(propertyOffset + 2, 4), 1U << 14);
            byte[] sourceBytes = generated.Package.RewriteCompoundStreams(
                new Dictionary<string, byte[]> {
                    ["PowerPoint Document"] = documentStream
                });

            LegacyPptDocument original = LegacyPptDocument.Load(
                sourceBytes);
            Assert.False(Assert.Single(Assert.Single(original.Slides).Shapes)
                .Style.Hidden ?? true);
            byte[] editedBytes;
            using (var input = new MemoryStream(sourceBytes,
                       writable: false))
            using (PowerPointDocument imported = PowerPointDocument
                       .Load(input)) {
                PowerPointImage picture = Assert.Single(imported.Slides[0]
                    .Images);
                Assert.False(picture.Hidden);
                picture.Hidden = true;

                PptWritePreflightReport preflight = imported
                    .AnalyzeLegacyPptWrite();
                Assert.True(preflight.CanWrite,
                    string.Join(Environment.NewLine, preflight.Findings));
                editedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument saved = LegacyPptDocument.Load(
                editedBytes);
            Assert.True(Assert.Single(Assert.Single(saved.Slides).Shapes)
                .Style.Hidden);
            Assert.Equal(original.Package.UserEdits.Count + 1,
                saved.Package.UserEdits.Count);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));

            using var editedInput = new MemoryStream(editedBytes,
                writable: false);
            using PowerPointDocument reopened = PowerPointDocument
                .Load(editedInput);
            Assert.True(Assert.Single(reopened.Slides[0].Images).Hidden);
            Assert.Equal(editedBytes,
                reopened.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        private static void SetAdjustment(PowerPointAutoShape shape,
            string formula) {
            P.Shape element = PowerPointPackageFixture.ReadShapeMarkup(shape);
            A.PresetGeometry geometry = element.ShapeProperties!
                .GetFirstChild<A.PresetGeometry>()!;
            A.AdjustValueList values = geometry.AdjustValueList ??=
                new A.AdjustValueList();
            values.RemoveAllChildren<A.ShapeGuide>();
            values.Append(new A.ShapeGuide {
                Name = "adj",
                Formula = formula
            });
            PowerPointPackageFixture.WriteShapeMarkup(shape, element);
        }

        private static string? GetAdjustment(PowerPointAutoShape shape) =>
            PowerPointPackageFixture.ReadShapeMarkup(shape).ShapeProperties?
                .GetFirstChild<A.PresetGeometry>()?.AdjustValueList?
                .GetFirstChild<A.ShapeGuide>()?.Formula?.Value;
    }
}

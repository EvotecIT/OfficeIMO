using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.Legacy;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using OfficeIMO.Drawing;
using OfficeIMO.Drawing.Binary;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests {
    public partial class PowerPointLegacyPptTests {
        private static string ShapeFixturePath => Path.Combine(AppContext.BaseDirectory,
            "Documents", "LegacyPptCorpus", "ShapePowerPoint.ppt");

        private static string TransformFixturePath => Path.Combine(AppContext.BaseDirectory,
            "Documents", "LegacyPptCorpus", "TransformPowerPoint.ppt");

        private static string ConnectedFixturePath => Path.Combine(AppContext.BaseDirectory,
            "Documents", "LegacyPptCorpus", "ConnectedPowerPoint.ppt");

        private static string AdjustedShapesFixturePath => Path.Combine(AppContext.BaseDirectory,
            "Documents", "LegacyPptCorpus", "AdjustedShapesPowerPoint.ppt");

        private static string ShadowFixturePath => Path.Combine(AppContext.BaseDirectory,
            "Documents", "LegacyPptCorpus", "ShadowPowerPoint.ppt");

        [Fact]
        public void LegacyPpt_SlidesThatRepeatOneStoredSlideAreReadOnce() {
            using var presentation = PowerPointDocument.Create();
            presentation.AddSlide().AddTextBox("First");
            presentation.AddSlide().AddTextBox("Second");
            byte[] file = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            // Slide persist atoms start with this header; the persist reference is their first field.
            byte[] header = { 0x00, 0x00, 0xF3, 0x03, 0x14, 0x00, 0x00, 0x00 };
            List<int> atoms = Enumerable.Range(0, file.Length - header.Length)
                .Where(offset => file.AsSpan(offset, header.Length).SequenceEqual(header)).ToList();
            Buffer.BlockCopy(file, atoms[atoms.Count - 2] + 8, file, atoms[atoms.Count - 1] + 8, 4);

            LegacyPptDocument loaded = LegacyPptDocument.Load(file);

            Assert.Single(loaded.Slides);
            Assert.Contains(loaded.Diagnostics, item => item.Code == "ppt-slide-persist-repeated");
        }

        public static IEnumerable<object[]> RepresentativeOfficeArtPresets => new[] {
            new object[] { (ushort)4, OfficePresetShapeType.Diamond },
            new object[] { (ushort)9, OfficePresetShapeType.Hexagon },
            new object[] { (ushort)12, OfficePresetShapeType.Star5 },
            new object[] { (ushort)55, OfficePresetShapeType.Chevron },
            new object[] { (ushort)110, OfficePresetShapeType.FlowChartDecision },
            new object[] { (ushort)32, OfficePresetShapeType.StraightConnector1 },
            new object[] { (ushort)34, OfficePresetShapeType.BentConnector3 },
            new object[] { (ushort)38, OfficePresetShapeType.CurvedConnector3 }
        };

        [Theory]
        [MemberData(nameof(RepresentativeOfficeArtPresets))]
        public void OfficeArtGeometryMapper_MapsRepresentativePresetFamilies(ushort officeArtType,
            OfficePresetShapeType expected) {
            Assert.True(OfficeArtPresetShapes.TryGetPreset(officeArtType,
                out OfficePresetShapeType actual));
            Assert.Equal(expected, actual);
            Assert.True(OfficeArtPresetShapes.TryGetShapeType(expected,
                out ushort roundTripType));
            Assert.Equal(officeArtType, roundTripType);
        }

        [Theory]
        [InlineData(24)]
        [InlineData(136)]
        [InlineData(201)]
        [InlineData(202)]
        public void OfficeArtGeometryMapper_DoesNotClaimUnsupportedGeometry(ushort officeArtType) {
            Assert.False(OfficeArtPresetShapes.TryGetPreset(officeArtType, out _));
        }

        [Theory]
        [InlineData(14)]
        [InlineData(17)]
        [InlineData(18)]
        [InlineData(100)]
        [InlineData(178)]
        [InlineData(181)]
        public void OfficeArtGeometryMapper_IdentifiesDocumentedApproximations(ushort officeArtType) {
            Assert.True(OfficeArtPresetShapes.IsApproximation(officeArtType));
        }

        [Fact]
        public void NeutralReader_DecodesPresetShapesConnectorsAndGroupHierarchy() {
            LegacyPptDocument legacy = LegacyPptDocument.Load(ShapeFixturePath);

            LegacyPptSlide slide = Assert.Single(legacy.Slides);
            Assert.Equal(9, slide.Shapes.Count);
            Assert.DoesNotContain(slide.Shapes, shape => shape.Kind == LegacyPptShapeKind.Unsupported);
            Assert.All(new ushort[] { 4, 9, 12, 55, 110 }, officeArtType =>
                Assert.Contains(slide.Shapes, shape => shape.OfficeArtShapeType == officeArtType));
            Assert.Equal(3, slide.Shapes.Count(shape => shape.Kind == LegacyPptShapeKind.Connector));

            LegacyPptShape group = Assert.Single(slide.Shapes,
                shape => shape.Kind == LegacyPptShapeKind.Group);
            Assert.Equal(new LegacyPptBounds(576, 2880, 2245, 575), group.Bounds);
            Assert.Equal(new LegacyPptBounds(576, 2880, 2245, 575), group.GroupCoordinateBounds);
            Assert.Equal(2, group.Children.Count);
            Assert.Contains(group.Children, child => child.OfficeArtShapeType == 2
                && child.Bounds.Equals(new LegacyPptBounds(576, 2880, 1151, 575)));
            Assert.Contains(group.Children, child => child.OfficeArtShapeType == 3
                && child.Bounds.Equals(new LegacyPptBounds(1958, 2880, 863, 575)));
            Assert.DoesNotContain(legacy.Diagnostics, diagnostic =>
                diagnostic.Code == "PPT-GROUP-UNSUPPORTED"
                || diagnostic.Code == "ppt-group-truncated");
        }

        [Fact]
        public void NormalLoad_ProjectsPresetShapesConnectorsAndGroupsIntoValidPptxModel() {
            using PowerPointDocument presentation = PowerPointDocument.Load(ShapeFixturePath);

            PowerPointSlide slide = Assert.Single(presentation.Slides);
            Assert.Equal(9, slide.Shapes.Count);
            PowerPointTextBox diamond = Assert.Single(slide.TextBoxes,
                shape => shape.Text == "Diamond");
            Assert.Equal(OfficePresetShapeType.Diamond, diamond.ShapeType);
            Assert.Contains(slide.Shapes.OfType<PowerPointAutoShape>(),
                shape => shape.ShapeType == OfficePresetShapeType.Hexagon);

            PowerPointConnector[] connectors = slide.Shapes
                .OfType<PowerPointConnector>()
                .ToArray();
            Assert.Equal(3, connectors.Length);
            Assert.Contains(connectors, shape => shape.ShapeType == OfficePresetShapeType.StraightConnector1);
            Assert.Contains(connectors, shape => shape.ShapeType == OfficePresetShapeType.BentConnector3);
            Assert.Contains(connectors, shape => shape.ShapeType == OfficePresetShapeType.CurvedConnector3);

            PowerPointGroupShape group = Assert.Single(slide.Shapes.OfType<PowerPointGroupShape>());
            IReadOnlyList<PowerPointShape> children = slide.GetGroupChildren(group);
            Assert.Equal(2, children.Count);
            Assert.Contains(children.OfType<PowerPointTextBox>(), child =>
                child.Text == "Grouped" && child.ShapeType == OfficePresetShapeType.RoundRectangle);
            Assert.Contains(children.OfType<PowerPointAutoShape>(), child =>
                child.ShapeType == OfficePresetShapeType.Ellipse);

            for (int index = 0; index < slide.Shapes.Count; index++) {
                Assert.Equal(index, slide.Shapes[index].DrawingOrder);
            }
            Assert.Empty(presentation.ValidateWithSchema());

            using MemoryStream pptx = new System.IO.MemoryStream(presentation.ToBytes());
            using PowerPointDocument reopened = PowerPointDocument.Load(pptx);
            Assert.Equal(9, reopened.Slides[0].Shapes.Count);
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void NormalLoad_ProjectsScaledShapeGradientsWithResolvedEndpointColors() {
            LegacyPptDocument legacy = LegacyPptDocument.Load(ShapeFixturePath);
            LegacyPptShape binaryDiamond = legacy.Slides[0].Shapes.Single(shape =>
                shape.Text == "Diamond");
            Assert.Equal(7U, binaryDiamond.Style.FillType);
            Assert.Equal(-180D, binaryDiamond.Style.FillAngleDegrees);
            Assert.Equal("3E7FCC", binaryDiamond.FillColor);
            Assert.Equal("A4C1FF", binaryDiamond.FillBackColor);

            using PowerPointDocument presentation = PowerPointDocument.Load(ShapeFixturePath);
            PowerPointTextBox diamond = presentation.Slides[0].TextBoxes.Single(shape =>
                shape.Text == "Diamond");
            P.Shape element = PowerPointPackageFixture.ReadShapeMarkup(diamond);
            A.GradientFill gradient = Assert.IsType<A.GradientFill>(element.ShapeProperties!
                .GetFirstChild<A.GradientFill>());
            A.GradientStop[] stops = gradient.GetFirstChild<A.GradientStopList>()!
                .Elements<A.GradientStop>()
                .ToArray();
            Assert.Collection(stops,
                stop => Assert.Equal("3E7FCC", stop.RgbColorModelHex!.Val!.Value),
                stop => Assert.Equal("A4C1FF", stop.RgbColorModelHex!.Val!.Value));
            A.LinearGradientFill linear = Assert.IsType<A.LinearGradientFill>(
                gradient.GetFirstChild<A.LinearGradientFill>());
            Assert.Equal(270 * 60000, linear.Angle!.Value);
            Assert.True(linear.Scaled!.Value);
            Assert.False(gradient.RotateWithShape!.Value);
        }

        [Theory]
        // What PowerPoint shows for the same values.
        [InlineData(0, 0, 270, "112233@0 445566@100000")]
        [InlineData(100, 180, 90, "445566@0 112233@100000")]
        [InlineData(25, 135, 135, "112233@0 445566@75000 112233@100000")]
        [InlineData(-25, -180, 270, "445566@0 112233@25000 445566@100000")]
        [InlineData(0, -45, 135, "112233@0 445566@100000")]
        public void ShapeGradientProjection_UsesCompleteCustomStopsWithoutEndpointProperties(int focus, int angle, int direction, string expected) {
            OfficeArtShapeStyle style = OfficeArtShapeStyle.Decode(new[] {
                new OfficeArtProperty(0, 0x0180, 4U),
                new OfficeArtProperty(1, 0x018C, unchecked((uint)focus)),
                new OfficeArtProperty(2, 0x018B, unchecked((uint)(angle * 65536)))
            });
            var source = new LegacyPptShape(LegacyPptShapeKind.Rectangle, 1, 1, 0,
                new LegacyPptBounds(0, 0, 100, 100), string.Empty,
                placeholder: null, style, fillColor: null, lineColor: null,
                fillGradientStops: new[] {
                    new LegacyPptGradientStop("112233", 0D),
                    new LegacyPptGradientStop("445566", 1D)
                });
            var properties = new P.ShapeProperties(
                new A.Transform2D(),
                new A.PresetGeometry(new A.AdjustValueList()) {
                    Preset = A.ShapeTypeValues.Rectangle
                });

            var node = PowerPointPackageFixture.ReadNode(properties);
            PowerPointDocument.ApplyLegacyShapeStyle(default, node, source);
            properties = new P.ShapeProperties(Encoding.UTF8.GetString(node.OuterXml()));

            A.GradientStop[] stops = properties.GetFirstChild<A.GradientFill>()!
                .GetFirstChild<A.GradientStopList>()!
                .Elements<A.GradientStop>()
                .ToArray();
            Assert.Equal(direction * 60000, properties.GetFirstChild<A.GradientFill>()!.GetFirstChild<A.LinearGradientFill>()!.Angle!.Value);
            Assert.Equal(expected, string.Join(" ", stops.Select(stop => $"{stop.RgbColorModelHex!.Val!.Value}@{stop.Position!.Value}")));
        }

        [Fact]
        public void ShapeGradientProjection_UsesOfficeArtWhiteDefaultsForOmittedEndpoints() {
            OfficeArtShapeStyle style = OfficeArtShapeStyle.Decode(new[] {
                new OfficeArtProperty(0, 0x0180, 4U)
            });
            var source = new LegacyPptShape(LegacyPptShapeKind.Rectangle, 1, 1, 0,
                new LegacyPptBounds(0, 0, 100, 100), string.Empty,
                placeholder: null, style, fillColor: null, lineColor: null);
            var properties = new P.ShapeProperties(
                new A.Transform2D(),
                new A.PresetGeometry(new A.AdjustValueList()) {
                    Preset = A.ShapeTypeValues.Rectangle
                });

            var node = PowerPointPackageFixture.ReadNode(properties);
            PowerPointDocument.ApplyLegacyShapeStyle(default, node, source);
            properties = new P.ShapeProperties(Encoding.UTF8.GetString(node.OuterXml()));

            A.GradientStop[] stops = properties.GetFirstChild<A.GradientFill>()!
                .GetFirstChild<A.GradientStopList>()!
                .Elements<A.GradientStop>()
                .ToArray();
            Assert.Collection(stops,
                stop => Assert.Equal("FFFFFF", stop.RgbColorModelHex!.Val!.Value),
                stop => Assert.Equal("FFFFFF", stop.RgbColorModelHex!.Val!.Value));
        }

        [Fact]
        public void UnmodifiedShapeBinarySave_PreservesOriginalPackageExactly() {
            byte[] source = File.ReadAllBytes(ShapeFixturePath);
            using PowerPointDocument presentation = PowerPointDocument.Load(ShapeFixturePath);

            Assert.True(presentation.AnalyzeLegacyPptWrite().CanWrite);
            Assert.Equal(source, presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Fact]
        public void ImportedConnectorAndGroupGeometryEdits_UseIncrementalAnchorRewrite() {
            LegacyPptDocument original = LegacyPptDocument.Load(ShapeFixturePath);
            LegacyPptShape originalConnector = original.Slides[0].Shapes.Single(shape =>
                shape.Kind == LegacyPptShapeKind.Connector && shape.OfficeArtShapeType == 32);
            LegacyPptShape originalGroup = original.Slides[0].Shapes.Single(shape =>
                shape.Kind == LegacyPptShapeKind.Group);

            using PowerPointDocument presentation = PowerPointDocument.Load(ShapeFixturePath);
            PowerPointSlide slide = presentation.Slides[0];
            PowerPointConnector connector = slide.Shapes.OfType<PowerPointConnector>()
                .Single(shape => shape.ShapeType == OfficePresetShapeType.StraightConnector1);
            PowerPointGroupShape group = Assert.Single(slide.Shapes.OfType<PowerPointGroupShape>());
            connector.Left+= OfficeIMO.OfficeLength.Emus(15875);
            group.Top+= OfficeIMO.OfficeLength.Emus(15875);
            const int p = OfficeXmlNamespaces.PresentationML, a = OfficeXmlNamespaces.DrawingML;
            var childOffset = group.XmlElement.Child(p, "grpSpPr").Child(a, "xfrm").Child(a, "chOff");
            childOffset.SetInt64Attribute("x", checked(childOffset.Int64Attribute("x")!.Value + 15875L));
            group.OwnerPartRef.MarkEdited();

            Assert.True(presentation.AnalyzeLegacyPptWrite().CanWrite);
            LegacyPptDocument saved = LegacyPptDocument.Load(
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            LegacyPptShape savedConnector = saved.Slides[0].Shapes.Single(shape =>
                shape.Kind == LegacyPptShapeKind.Connector && shape.OfficeArtShapeType == 32);
            LegacyPptShape savedGroup = saved.Slides[0].Shapes.Single(shape =>
                shape.Kind == LegacyPptShapeKind.Group);
            Assert.Equal(originalConnector.Bounds.Left + 10, savedConnector.Bounds.Left);
            Assert.Equal(originalGroup.Bounds.Top + 10, savedGroup.Bounds.Top);
            Assert.Equal(originalGroup.GroupCoordinateBounds!.Value.Left + 10,
                savedGroup.GroupCoordinateBounds!.Value.Left);
            Assert.Equal(originalGroup.Children.Select(child => child.Bounds),
                savedGroup.Children.Select(child => child.Bounds));
            Assert.Equal(original.Package.UserEdits.Count + 1, saved.Package.UserEdits.Count);
        }

        [Fact]
        public void ImportedGroupChildEdit_UsesIncrementalChildAnchorRewrite() {
            LegacyPptDocument original = LegacyPptDocument.Load(
                ShapeFixturePath);
            LegacyPptShape originalGroup = Assert.Single(original.Slides)
                .Shapes.Single(shape => shape.Kind
                    == LegacyPptShapeKind.Group);
            LegacyPptShape originalChild = originalGroup.Children[0];
            using PowerPointDocument presentation = PowerPointDocument.Load(ShapeFixturePath);
            PowerPointSlide slide = presentation.Slides[0];
            PowerPointGroupShape group = Assert.Single(slide.Shapes.OfType<PowerPointGroupShape>());
            PowerPointShape child = slide.GetGroupChildren(group)[0];

            child.Left+= OfficeIMO.OfficeLength.Emus(15875);
            child.Rotation = 18D;
            child.VerticalFlip = true;

            PptWritePreflightReport preflight = presentation.AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            LegacyPptDocument saved = LegacyPptDocument.Load(
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));

            LegacyPptShape savedGroup = Assert.Single(saved.Slides).Shapes
                .Single(shape => shape.Kind == LegacyPptShapeKind.Group);
            Assert.Equal(originalChild.Bounds.Left + 10,
                savedGroup.Children[0].Bounds.Left);
            // The stored turn of a shape with one flip runs the other way.
            Assert.Equal(342D,
                savedGroup.Children[0].Transform.RotationDegrees);
            Assert.True(savedGroup.Children[0].Transform.FlipVertical);
            Assert.Equal(original.Package.UserEdits.Count + 1,
                saved.Package.UserEdits.Count);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));
        }

        [Fact]
        public void NeutralReader_DecodesRotationAndFlips() {
            LegacyPptDocument legacy = LegacyPptDocument.Load(TransformFixturePath);

            LegacyPptSlide slide = Assert.Single(legacy.Slides);
            Assert.Equal(5, slide.Shapes.Count);
            Assert.Equal(30D, slide.Shapes.Single(shape => shape.Text == "Rotate 30")
                .Transform.RotationDegrees);
            Assert.Equal(315D, slide.Shapes.Single(shape => shape.Text == "Rotate -45")
                .Transform.RotationDegrees);
            Assert.True(slide.Shapes.Single(shape => shape.Text == "Flip H")
                .Transform.FlipHorizontal);
            Assert.True(slide.Shapes.Single(shape => shape.Text == "Flip V")
                .Transform.FlipVertical);
            Assert.Contains(slide.Shapes, shape => shape.Kind == LegacyPptShapeKind.Group);
        }

        [Fact]
        public void NormalLoad_ProjectsRotationAndFlipsIntoValidPptxModel() {
            using PowerPointDocument presentation = PowerPointDocument.Load(TransformFixturePath);

            PowerPointSlide slide = Assert.Single(presentation.Slides);
            PowerPointTextBox rotated = slide.TextBoxes.Single(shape => shape.Text == "Rotate 30");
            Assert.Equal(30D, rotated.Rotation);
            Assert.Equal(315D, slide.TextBoxes.Single(shape => shape.Text == "Rotate -45").Rotation);
            Assert.True(slide.TextBoxes.Single(shape => shape.Text == "Flip H").HorizontalFlip);
            Assert.True(slide.TextBoxes.Single(shape => shape.Text == "Flip V").VerticalFlip);
            Assert.Single(slide.Shapes.OfType<PowerPointGroupShape>());
            A.GradientFill gradient = Assert.IsType<A.GradientFill>(
                PowerPointPackageFixture.ReadShapeMarkup(rotated).ShapeProperties!
                    .GetFirstChild<A.GradientFill>());
            Assert.False(gradient.RotateWithShape!.Value);
            Assert.Equal(300 * 60000, gradient.GetFirstChild<A.LinearGradientFill>()!
                .Angle!.Value);
            Assert.Empty(presentation.ValidateWithSchema());

            Assert.True(presentation.AnalyzeLegacyPptWrite().CanWrite);
            Assert.Equal(File.ReadAllBytes(TransformFixturePath),
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Fact]
        public void LegacyGroupProjection_UsesNativeRotationAndFlipAttributes() {
            OfficeArtShapeStyle style = OfficeArtShapeStyle.Decode(Array.Empty<OfficeArtProperty>());
            var child = new LegacyPptShape(LegacyPptShapeKind.Rectangle, 1, 20, 0,
                new LegacyPptBounds(0, 0, 100, 100), string.Empty,
                placeholder: null, style, null, null);
            OfficeArtShapeTransform transform = OfficeArtShapeTransform.Decode(1U << 6,
                new[] { new OfficeArtProperty(0, 0x0004, 15U * 65536U) });
            var source = new LegacyPptShape(LegacyPptShapeKind.Group, 0, 10, 0,
                new LegacyPptBounds(100, 200, 400, 300), string.Empty,
                placeholder: null, style, null, null, transform: transform,
                groupCoordinateBounds: new LegacyPptBounds(0, 0, 400, 300),
                children: new[] { child });
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            uint nextShapeId = 2;

            const int p = OfficeXmlNamespaces.PresentationML, a = OfficeXmlNamespaces.DrawingML;
            PowerPointPartRef part = slide.PartRef;
            OfficeXmlNode group = PowerPointDocument.CreateLegacyOpenXmlShape(part,
                part.Root.Child(p, "cSld").Child(p, "spTree"), source, ref nextShapeId);
            Assert.True(group.Is(p, "grpSp"));
            OfficeXmlNode projected = group.Child(p, "grpSpPr").Child(a, "xfrm");

            Assert.Equal(345 * 60000, projected.Int32Attribute("rot"));
            Assert.True(projected.BooleanAttribute("flipH"));
            Assert.Null(projected.BooleanAttribute("flipV"));
            var wrapper = new PowerPointGroupShape(slide, group.Tree!, group.Node);
            Assert.Equal(345D, wrapper.Rotation);
            wrapper.Rotation = 20D;
            wrapper.VerticalFlip = true;
            Assert.Equal(20D, wrapper.Rotation);
            Assert.True(wrapper.VerticalFlip);
        }

        [Fact]
        public void ImportedTransformEdit_PreservesUnrelatedRichStyle() {
            LegacyPptDocument original = LegacyPptDocument.Load(
                TransformFixturePath);
            LegacyPptShape originalShape = Assert.Single(original.Slides)
                .Shapes.Single(item => item.Text == "Rotate 30");
            using PowerPointDocument presentation = PowerPointDocument.Load(TransformFixturePath);
            PowerPointTextBox shape = presentation.Slides[0].TextBoxes.Single(item =>
                item.Text == "Rotate 30");

            shape.Rotation = 42D;

            PptWritePreflightReport preflight = presentation.AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            LegacyPptDocument saved = LegacyPptDocument.Load(
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            LegacyPptShape savedShape = Assert.Single(saved.Slides).Shapes
                .Single(item => item.Text == "Rotate 30");
            Assert.Equal(42D, savedShape.Transform.RotationDegrees);
            Assert.Equal(originalShape.Style.FillType,
                savedShape.Style.FillType);
            Assert.Equal(originalShape.Style.FillGradientStops,
                savedShape.Style.FillGradientStops);
            Assert.Equal(originalShape.FillColor, savedShape.FillColor);
            Assert.Equal(originalShape.LineColor, savedShape.LineColor);
            Assert.Equal(original.Package.UserEdits.Count + 1,
                saved.Package.UserEdits.Count);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));
        }

        [Fact]
        public void NeutralReader_DecodesConnectorSolverRuleAndConnectionSites() {
            LegacyPptDocument legacy = LegacyPptDocument.Load(ConnectedFixturePath);

            LegacyPptSlide slide = Assert.Single(legacy.Slides);
            LegacyPptShape start = slide.Shapes.Single(shape => shape.Text == "Start");
            LegacyPptShape end = slide.Shapes.Single(shape => shape.Text == "End");
            LegacyPptShape connector = Assert.Single(slide.Shapes,
                shape => shape.Kind == LegacyPptShapeKind.Connector);
            LegacyPptConnectorRule rule = Assert.Single(slide.ConnectorRules);
            Assert.Equal(start.ShapeId, rule.StartShapeId);
            Assert.Equal(end.ShapeId, rule.EndShapeId);
            Assert.Equal(connector.ShapeId, rule.ConnectorShapeId);
            Assert.Equal(3U, rule.StartConnectionSiteIndex);
            Assert.Equal(1U, rule.EndConnectionSiteIndex);
        }

        [Fact]
        public void NormalLoad_ProjectsNativeConnectorAttachmentsAndPreservesBinaryExactly() {
            using PowerPointDocument presentation = PowerPointDocument.Load(ConnectedFixturePath);

            PowerPointSlide slide = Assert.Single(presentation.Slides);
            PowerPointTextBox start = slide.TextBoxes.Single(shape => shape.Text == "Start");
            PowerPointTextBox end = slide.TextBoxes.Single(shape => shape.Text == "End");
            PowerPointConnector connector = Assert.Single(
                slide.Shapes.OfType<PowerPointConnector>());
            P.ConnectionShape element = new P.ConnectionShape(Encoding.UTF8.GetString(connector.XmlElement.OuterXml()));
            A.StartConnection startConnection = Assert.IsType<A.StartConnection>(element
                .NonVisualConnectionShapeProperties!.NonVisualConnectorShapeDrawingProperties!
                .GetFirstChild<A.StartConnection>());
            A.EndConnection endConnection = Assert.IsType<A.EndConnection>(element
                .NonVisualConnectionShapeProperties.NonVisualConnectorShapeDrawingProperties!
                .GetFirstChild<A.EndConnection>());
            Assert.Equal(start.Id, startConnection.Id!.Value);
            Assert.Equal(end.Id, endConnection.Id!.Value);
            Assert.Equal(3U, startConnection.Index!.Value);
            Assert.Equal(1U, endConnection.Index!.Value);
            Assert.Empty(presentation.ValidateWithSchema());
            Assert.True(presentation.AnalyzeLegacyPptWrite().CanWrite);
            Assert.Equal(File.ReadAllBytes(ConnectedFixturePath),
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Fact]
        public void ImportedConnectorAttachmentEdit_RemainsLossBlocked() {
            using PowerPointDocument presentation = PowerPointDocument.Load(ConnectedFixturePath);
            PowerPointConnector connector = Assert.Single(presentation.Slides[0].Shapes
                .OfType<PowerPointConnector>());
            var start = connector.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "nvCxnSpPr")
                .Child(OfficeXmlNamespaces.PresentationML, "cNvCxnSpPr").Child(OfficeXmlNamespaces.DrawingML, "stCxn");
            Assert.True(start.Exists);
            start.SetUInt32Attribute("idx", 0U);
            connector.OwnerPartRef.MarkEdited();

            PptWritePreflightReport preflight = presentation.AnalyzeLegacyPptWrite();
            Assert.False(preflight.CanWrite);
            Assert.Contains(preflight.Findings, finding => finding.Code == "ppt-write-import-loss");
        }

        [Fact]
        public void NeutralReader_DecodesShapeSpecificAdjustmentSlots() {
            LegacyPptDocument legacy = LegacyPptDocument.Load(AdjustedShapesFixturePath);
            LegacyPptSlide slide = Assert.Single(legacy.Slides);

            Assert.Equal(6480, slide.Shapes.Single(shape => shape.Text == "Round")
                .Geometry.AdjustmentValues[0]);
            Assert.Equal(5400, slide.Shapes.Single(shape => shape.Text == "Chevron")
                .Geometry.AdjustmentValues[0]);
            LegacyPptShape arrow = slide.Shapes.Single(shape => shape.Text == "Arrow");
            Assert.Equal(7559, arrow.Geometry.AdjustmentValues[0]);
            Assert.Equal(12960, arrow.Geometry.AdjustmentValues[1]);
            Assert.Equal(8640, slide.Shapes.Single(shape => shape.Text == "Donut")
                .Geometry.AdjustmentValues[0]);
            Assert.Equal(6480, slide.Shapes.Single(shape => shape.Text == "Trapezoid")
                .Geometry.AdjustmentValues[0]);
            LegacyPptShape arc = slide.Shapes.Single(shape => shape.Text == "Arc");
            Assert.Equal(163074539, arc.Geometry.AdjustmentValues[0]);
            Assert.Equal(32614907, arc.Geometry.AdjustmentValues[1]);
        }

        [Fact]
        public void NeutralReader_DecodesOffsetShadowProperties() {
            LegacyPptDocument legacy = LegacyPptDocument.Load(ShadowFixturePath);
            LegacyPptShape[] shapes = Assert.Single(legacy.Slides).Shapes
                .OrderBy(shape => shape.Bounds.Left)
                .ToArray();

            Assert.Equal(2, shapes.Length);
            Assert.All(shapes, shape => Assert.True(shape.Style.HasProjectableShadow));
            Assert.Equal("445566", shapes[0].ShadowColor);
            Assert.Equal(39336D / 65536D, shapes[0].Style.ShadowOpacity);
            Assert.Equal(26640, shapes[0].Style.ShadowOffsetXEmus);
            Assert.Equal(26640, shapes[0].Style.ShadowOffsetYEmus);
            Assert.Equal("000000", shapes[1].ShadowColor);
            Assert.Equal(-18000, shapes[1].Style.ShadowOffsetXEmus);
            Assert.Equal(18000, shapes[1].Style.ShadowOffsetYEmus);
            Assert.DoesNotContain(legacy.Diagnostics, diagnostic =>
                diagnostic.Code == "ppt-shape-style-partial");
        }

        [Fact]
        public void NormalLoad_ProjectsOffsetShadowsAndPreservesBinaryExactly() {
            using PowerPointDocument presentation = PowerPointDocument.Load(ShadowFixturePath);
            PowerPointSlide slide = Assert.Single(presentation.Slides);

            A.OuterShadow first = GetOuterShadow(slide, "Shadow 45");
            Assert.Equal(37675L, first.Distance!.Value);
            Assert.Equal(2700000, first.Direction!.Value);
            Assert.Equal(0L, first.BlurRadius!.Value);
            A.RgbColorModelHex firstColor = Assert.IsType<A.RgbColorModelHex>(first.FirstChild);
            Assert.Equal("445566", firstColor.Val!.Value);
            Assert.Equal(60022, firstColor.GetFirstChild<A.Alpha>()!.Val!.Value);

            A.OuterShadow second = GetOuterShadow(slide, "Shadow 135");
            Assert.Equal(25456L, second.Distance!.Value);
            Assert.Equal(8100000, second.Direction!.Value);
            Assert.Equal("000000", Assert.IsType<A.RgbColorModelHex>(second.FirstChild).Val!.Value);
            Assert.Empty(presentation.ValidateWithSchema());
            Assert.True(presentation.AnalyzeLegacyPptWrite().CanWrite);
            Assert.Equal(File.ReadAllBytes(ShadowFixturePath),
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Fact]
        public void ImportedRotatingShadowEdit_RemainsLossBlocked() {
            using PowerPointDocument presentation = PowerPointDocument.Load(ShadowFixturePath);
            PowerPointTextBox shape = presentation.Slides[0].TextBoxes.Single(item => item.Text == "Shadow 45");
            P.Shape markup = PowerPointPackageFixture.ReadShapeMarkup(shape);
            markup.ShapeProperties!.GetFirstChild<A.EffectList>()!.GetFirstChild<A.OuterShadow>()!.RotateWithShape = true;
            PowerPointPackageFixture.WriteShapeMarkup(shape, markup);

            PptWritePreflightReport preflight = presentation.AnalyzeLegacyPptWrite();
            Assert.False(preflight.CanWrite);
            Assert.Contains(preflight.Findings, finding => finding.Code == "ppt-write-import-loss");
        }

        [Fact]
        public void NormalLoad_ProjectsPresetAdjustments() {
            using PowerPointDocument presentation = PowerPointDocument.Load(
                AdjustedShapesFixturePath);
            PowerPointSlide slide = Assert.Single(presentation.Slides);

            Assert.Equal("val 30000", GetAdjustmentFormula(slide, "Round", "adj"));
            Assert.Equal("val 40000", GetAdjustmentFormula(slide, "Donut", "adj"));
            // The point starts at a quarter of the width, which DrawingML measures from the other side in shares of the height.
            Assert.Equal("val 125036", GetAdjustmentFormula(slide, "Chevron", "adj"));
            // A shaft whose first edge lies below the middle is the band between both edges.
            Assert.Equal("val 20000", GetAdjustmentFormula(slide, "Arrow", "adj1"));
            Assert.Null(GetAdjustmentFormula(slide, "Trapezoid", "adj"));
            Assert.Null(GetAdjustmentFormula(slide, "Arc", "adj1"));
            Assert.Empty(presentation.ValidateWithSchema());
            Assert.True(presentation.AnalyzeLegacyPptWrite().CanWrite);
            Assert.Equal(File.ReadAllBytes(AdjustedShapesFixturePath),
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Fact]
        public void ImportedExactPresetAdjustmentEdit_UsesIncrementalFoptRewrite() {
            byte[] originalBytes = File.ReadAllBytes(
                AdjustedShapesFixturePath);
            using PowerPointDocument presentation = PowerPointDocument.Load(
                AdjustedShapesFixturePath);
            PowerPointTextBox shape = presentation.Slides[0].TextBoxes.Single(item =>
                item.Text == "Round");
            P.Shape element = PowerPointPackageFixture.ReadShapeMarkup(shape);
            A.ShapeGuide adjustment = Assert.Single(element.ShapeProperties!
                .GetFirstChild<A.PresetGeometry>()!.AdjustValueList!
                .Elements<A.ShapeGuide>());

            adjustment.Formula = "val 25000";
            PowerPointPackageFixture.WriteShapeMarkup(shape, element);

            PptWritePreflightReport preflight = presentation.AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            LegacyPptDocument original = LegacyPptDocument.Load(
                originalBytes);
            LegacyPptDocument saved = LegacyPptDocument.Load(
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));

            LegacyPptShape originalRound = Assert.Single(original.Slides)
                .Shapes.Single(item => item.Text == "Round");
            LegacyPptShape savedRound = Assert.Single(saved.Slides).Shapes
                .Single(item => item.Text == "Round");
            Assert.Equal(5400,
                savedRound.Geometry.AdjustmentValues[0]);
            Assert.Equal(originalRound.Style.Properties
                    .Where(property => property.PropertyId != 0x0147)
                    .Select(property => (property.RawOperationId,
                        property.Value)),
                savedRound.Style.Properties
                    .Where(property => property.PropertyId != 0x0147)
                    .Select(property => (property.RawOperationId,
                        property.Value)));
            Assert.Equal(original.Package.UserEdits.Count + 1,
                saved.Package.UserEdits.Count);
            Assert.True(saved.Package.DocumentStream.AsSpan(0,
                    original.Package.DocumentStream.Length)
                .SequenceEqual(original.Package.DocumentStream));
        }

        private static string? GetAdjustmentFormula(PowerPointSlide slide, string text,
            string guideName) {
            PowerPointTextBox shape = slide.TextBoxes.Single(item => item.Text == text);
            P.Shape element = PowerPointPackageFixture.ReadShapeMarkup(shape);
            return element.ShapeProperties?.GetFirstChild<A.PresetGeometry>()?.AdjustValueList?
                .Elements<A.ShapeGuide>()
                .FirstOrDefault(guide => guide.Name?.Value == guideName)?.Formula?.Value;
        }

        private static A.OuterShadow GetOuterShadow(PowerPointSlide slide, string text) {
            PowerPointTextBox shape = slide.TextBoxes.Single(item => item.Text == text);
            P.Shape element = PowerPointPackageFixture.ReadShapeMarkup(shape);
            return Assert.IsType<A.OuterShadow>(element.ShapeProperties?
                .GetFirstChild<A.EffectList>()?.GetFirstChild<A.OuterShadow>());
        }
    }
}

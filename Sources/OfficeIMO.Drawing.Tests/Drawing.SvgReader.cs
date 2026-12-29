using System.Globalization;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.TestAssets;
using Xunit;

namespace OfficeIMO.Tests;

public class DrawingSvgReaderTests {
    [Fact]
    public void SvgReaderBuildsSharedSceneFromCommonPrimitivesAndInheritedPaint() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='10 20 100 50'>"
            + "<g fill='red' stroke='blue' stroke-width='2'>"
            + "<rect x='10' y='20' width='20' height='10'/><circle cx='50' cy='30' r='8'/><ellipse cx='75' cy='30' rx='10' ry='5'/>"
            + "<line x1='10' y1='60' x2='110' y2='60'/><polygon points='80,45 100,45 90,60'/></g></svg>";

        bool success = OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported);

        Assert.True(success);
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        Assert.Equal(100D, drawing!.Width);
        Assert.Equal(50D, drawing.Height);
        Assert.Equal(5, drawing.Shapes.Count);
        Assert.Equal(OfficeColor.Red, drawing.Shapes[0].Shape.FillColor);
        Assert.Equal(OfficeColor.Blue, drawing.Shapes[0].Shape.StrokeColor);
        Assert.Equal(2D, drawing.Shapes[0].Shape.StrokeWidth);
        Assert.Equal((0D, 0D), (drawing.Shapes[0].X, drawing.Shapes[0].Y));
        Assert.Equal(OfficeShapeKind.Line, drawing.Shapes[3].Shape.Kind);

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing);
        Assert.Equal(OfficeColor.Red, raster.GetPixel(10, 5));
    }

    [Fact]
    public void SvgReaderUsesRootViewportDimensionsAndFitsTheViewBoxCoordinates() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' width='200' height='100' viewBox='0 0 100 100'>"
            + "<rect width='100' height='100' fill='red'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));

        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        Assert.Equal(200D, drawing!.Width);
        Assert.Equal(100D, drawing.Height);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing);
        Assert.Equal(0, raster.GetPixel(10, 50).A);
        Assert.Equal(OfficeColor.Red, raster.GetPixel(100, 50));
        Assert.Equal(0, raster.GetPixel(190, 50).A);
    }

    [Fact]
    public void SvgReaderResolvesPercentageGeometryAgainstTheViewport() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='10 20 200 100'>"
            + "<rect x='10%' y='20%' width='50%' height='25%' fill='red'/>"
            + "<circle cx='75%' cy='50%' r='10%' fill='blue'/>"
            + "<ellipse cx='25%' cy='75%' rx='5%' ry='10%' fill='green'/>"
            + "<line x1='10%' y1='90%' x2='90%' y2='30%' stroke='black'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        Assert.Equal(4, drawing!.Shapes.Count);

        OfficeDrawingShape rectangle = drawing.Shapes[0];
        Assert.Equal(10D, rectangle.X, 6);
        Assert.Equal(0D, rectangle.Y, 6);
        Assert.Equal(100D, rectangle.Shape.Width, 6);
        Assert.Equal(25D, rectangle.Shape.Height, 6);

        double circleRadius = Math.Sqrt((200D * 200D) + (100D * 100D)) / Math.Sqrt(2D) * 0.1D;
        OfficeDrawingShape circle = drawing.Shapes[1];
        Assert.Equal(140D - circleRadius, circle.X, 6);
        Assert.Equal(30D - circleRadius, circle.Y, 6);
        Assert.Equal(circleRadius * 2D, circle.Shape.Width, 6);

        OfficeDrawingShape ellipse = drawing.Shapes[2];
        Assert.Equal(30D, ellipse.X, 6);
        Assert.Equal(45D, ellipse.Y, 6);
        Assert.Equal(20D, ellipse.Shape.Width, 6);
        Assert.Equal(20D, ellipse.Shape.Height, 6);
    }

    [Fact]
    public void SvgReaderRetainsSupportedPrimitivesAndClipsPartiallyVisibleText() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 20 20'>"
            + "<rect width='20' height='20' fill='#00ff00'/><text x='1' y='10'>Pending</text></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Single(SvgTestScene.Content(drawing!).Shapes);
        Assert.Equal(0, unsupported);
        OfficeDrawingGroup group = Assert.Single(SvgTestScene.Content(drawing!).Elements.OfType<OfficeDrawingGroup>());
        Assert.Equal("Pending", Assert.Single(group.InnerDrawing.Elements.OfType<OfficeDrawingText>()).Text);
    }

    [Fact]
    public void SvgReaderAllowsAnExplicitTrustedElementLimit() {
        var svg = new StringBuilder("<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 1 1'>");
        for (int i = 0; i < OfficeSvgDrawingReaderOptions.DefaultMaxElements + 1; i++) svg.Append("<metadata/>");
        svg.Append("</svg>");
        byte[] bytes = Encoding.UTF8.GetBytes(svg.ToString());

        Assert.False(OfficeSvgDrawingReader.TryRead(bytes, out _));

        var options = new OfficeSvgDrawingReaderOptions {
            MaxElements = OfficeSvgDrawingReaderOptions.DefaultMaxElements + 1
        };
        Assert.True(OfficeSvgDrawingReader.TryRead(bytes, options, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        Assert.Empty(drawing!.Elements);
    }

    [Fact]
    public void SvgReaderAllowsAnExplicitTrustedViewportLimit() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 22000 100'>"
            + "<rect width='22000' height='100' fill='black'/></svg>";
        byte[] bytes = Encoding.UTF8.GetBytes(svg);

        Assert.False(OfficeSvgDrawingReader.TryRead(bytes, out _));

        var options = new OfficeSvgDrawingReaderOptions { MaxViewportDimension = 22000D };
        Assert.True(OfficeSvgDrawingReader.TryRead(bytes, options, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        Assert.Equal(22000D, drawing!.Width);
    }

    [Fact]
    public void SvgReaderParsesAbsoluteRelativeAndSmoothPathCommands() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='10 20 40 20'>"
            + "<path fill='red' d='M10 20 h20 v20 h-20 z'/>"
            + "<path fill='none' stroke='blue' d='M32 30 C34 20 38 20 40 30 S46 40 48 30 Q46 24 44 30 T40 30'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        Assert.Equal(2, drawing!.Shapes.Count);
        Assert.All(drawing.Shapes, item => Assert.Equal(OfficeShapeKind.Path, item.Shape.Kind));
        Assert.Contains(drawing.Shapes[1].Shape.PathCommands, command => command.Kind == OfficePathCommandKind.CubicBezierTo);
        Assert.Contains(drawing.Shapes[1].Shape.PathCommands, command => command.Kind == OfficePathCommandKind.QuadraticBezierTo);
        Assert.Equal(OfficeColor.Red, OfficeDrawingRasterRenderer.Render(drawing).GetPixel(10, 10));
    }

    [Fact]
    public void SvgReaderPreservesThePathBudgetAfterMalformedPathData() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 20 20'>"
            + "<path d='M0 0 L nope' stroke='red'/>"
            + "<path d='M1 1 L10 10' stroke='blue'/>"
            + "<polyline points='1,10 5,15 10,10' stroke='green'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));

        Assert.NotNull(drawing);
        Assert.Equal(1, unsupported);
        Assert.Equal(2, drawing!.Shapes.Count);
        Assert.Contains(drawing.Shapes, item => item.Shape.StrokeColor == OfficeColor.Blue);
        Assert.Contains(drawing.Shapes, item => item.Shape.StrokeColor == OfficeColor.Green);
    }

    [Fact]
    public void SvgReaderChargesMalformedPathCommandsAgainstTheDocumentBudget() {
        var commands = new StringBuilder("M0 0 ");
        for (int index = 0; index < 125_000; index++) commands.Append("L1 1 ");
        commands.Append('X');
        string malformed = commands.ToString();
        string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 10 10'>"
            + "<path d='" + malformed + "'/><path d='" + malformed + "'/>"
            + "<path d='M0 0 L10 0 L10 10 Z'/></svg>";

        Assert.False(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg.ToString()), null,
            out OfficeDrawing? drawing, out _));
        Assert.Null(drawing);
    }

    [Fact]
    public void SvgSafetyPredicateAllowsExactPathBudgetAndRejectsAnOverrun() {
        var path = new StringBuilder("M0 0");
        for (int index = 1; index < 250_000; index++) path.Append(" L1 1");
        string withinBudget = "<svg xmlns='http://www.w3.org/2000/svg' width='16' height='8'><path d='"
            + path + "'/><foreignObject/></svg>";

        Assert.True(OfficeSvgDrawingReader.IsWithinSafetyLimits(Encoding.UTF8.GetBytes(withinBudget)));

        path.Append(" L1 1");
        string overBudget = "<svg xmlns='http://www.w3.org/2000/svg' width='16' height='8'><path d='"
            + path + "'/><foreignObject/></svg>";

        Assert.False(OfficeSvgDrawingReader.IsWithinSafetyLimits(Encoding.UTF8.GetBytes(overBudget)));
    }

    [Fact]
    public void SvgReaderRejectsValidDefinitionThatExceedsTheDocumentPathBudget() {
        var svg = new StringBuilder("<svg xmlns='http://www.w3.org/2000/svg' width='16' height='8'><defs><clipPath id='clip'><path d='M0 0");
        for (int index = 0; index < 250_000; index++) svg.Append(" L1 1");
        svg.Append("'/></clipPath></defs><rect width='16' height='8' clip-path='url(#clip)'/></svg>");

        Assert.False(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg.ToString()), out _));
    }

    [Fact]
    public void SvgSafetyPredicateCountsPathsInsideReferencedDefinitions() {
        var clipPath = new StringBuilder("M0 0");
        for (int index = 1; index < 250_000; index++) clipPath.Append(" L1 1");
        string withinBudget = "<svg xmlns='http://www.w3.org/2000/svg' width='16' height='8'>"
            + "<defs><clipPath id='clip'><path d='" + clipPath + "'/></clipPath></defs>"
            + "<rect width='16' height='8' clip-path='url(#clip)'/></svg>";

        Assert.True(OfficeSvgDrawingReader.IsWithinSafetyLimits(Encoding.UTF8.GetBytes(withinBudget)));

        clipPath.Append(" L1 1");
        string overBudget = "<svg xmlns='http://www.w3.org/2000/svg' width='16' height='8'>"
            + "<defs><clipPath id='clip'><path d='" + clipPath + "'/></clipPath></defs>"
            + "<rect width='16' height='8' clip-path='url(#clip)'/></svg>";

        Assert.False(OfficeSvgDrawingReader.IsWithinSafetyLimits(Encoding.UTF8.GetBytes(overBudget)));
    }

    [Fact]
    public void SvgSafetyPredicateAllowsBoundedGeometryThatCannotBeVectorProjected() {
        const string degeneratePolygon = "<svg xmlns='http://www.w3.org/2000/svg' width='16' height='8'><polygon points='1,1 2,1 3,1'/></svg>";

        Assert.True(OfficeSvgDrawingReader.IsWithinSafetyLimits(Encoding.UTF8.GetBytes(degeneratePolygon)));
    }

    [Fact]
    public void SvgSafetyPredicateChargesRepeatedUsePathsToOneRenderedCommandBudget() {
        var path = new StringBuilder("M0 0");
        for (int index = 0; index < 1000; index++) path.Append(" L1 1");
        var svg = new StringBuilder("<svg xmlns='http://www.w3.org/2000/svg' width='16' height='8'><defs><path id='p' d='")
            .Append(path).Append("'/></defs>");
        for (int index = 0; index < 251; index++) svg.Append("<use href='#p'/>");
        svg.Append("</svg>");

        Assert.False(OfficeSvgDrawingReader.IsWithinSafetyLimits(Encoding.UTF8.GetBytes(svg.ToString())));
    }

    [Fact]
    public void SvgSafetyPredicatePreservesExactUseDepthAndRejectsAnOverrun() {
        static string BuildUseChain(int referencedElements) {
            var svg = new StringBuilder("<svg xmlns='http://www.w3.org/2000/svg' width='16' height='8'><defs>");
            for (int index = 0; index < referencedElements; index++) {
                svg.Append("<g id='r").Append(index).Append("'>");
                if (index + 1 < referencedElements) {
                    svg.Append("<use href='#r").Append(index + 1).Append("'/>");
                } else {
                    svg.Append("<rect width='1' height='1'/>");
                }
                svg.Append("</g>");
            }
            return svg.Append("</defs><use href='#r0'/></svg>").ToString();
        }

        Assert.True(OfficeSvgDrawingReader.IsWithinSafetyLimits(Encoding.UTF8.GetBytes(BuildUseChain(16))));
        Assert.False(OfficeSvgDrawingReader.IsWithinSafetyLimits(Encoding.UTF8.GetBytes(BuildUseChain(17))));
    }

    [Fact]
    public void SvgSafetyPredicateCountsRepeatedUseElementsAgainstRenderedBudget() {
        const string oneUse = "<svg xmlns='http://www.w3.org/2000/svg' width='16' height='8'>"
            + "<defs><g id='tiles'><rect width='1' height='1'/><rect x='2' width='1' height='1'/></g></defs>"
            + "<use href='#tiles'/></svg>";
        const string twoUses = "<svg xmlns='http://www.w3.org/2000/svg' width='16' height='8'>"
            + "<defs><g id='tiles'><rect width='1' height='1'/><rect x='2' width='1' height='1'/></g></defs>"
            + "<use href='#tiles'/><use href='#tiles'/></svg>";
        var options = new OfficeSvgDrawingReaderOptions { MaxElements = 6 };

        Assert.True(OfficeSvgDrawingReader.IsWithinSafetyLimits(Encoding.UTF8.GetBytes(oneUse), options));
        Assert.False(OfficeSvgDrawingReader.IsWithinSafetyLimits(Encoding.UTF8.GetBytes(twoUses), options));
    }

    [Fact]
    public void SvgSafetyPredicateCountsRepeatedMaskElementsAgainstRenderedBudget() {
        const string oneMaskUse = "<svg xmlns='http://www.w3.org/2000/svg' width='16' height='8'>"
            + "<defs><mask id='m' maskUnits='userSpaceOnUse'><rect width='1' height='1'/><rect x='2' width='1' height='1'/></mask></defs>"
            + "<rect width='4' height='4' mask='url(#m)'/></svg>";
        const string twoMaskUses = "<svg xmlns='http://www.w3.org/2000/svg' width='16' height='8'>"
            + "<defs><mask id='m' maskUnits='userSpaceOnUse'><rect width='1' height='1'/><rect x='2' width='1' height='1'/></mask></defs>"
            + "<rect width='4' height='4' mask='url(#m)'/><rect x='5' width='4' height='4' mask='url(#m)'/></svg>";
        var options = new OfficeSvgDrawingReaderOptions { MaxElements = 6 };

        Assert.True(OfficeSvgDrawingReader.IsWithinSafetyLimits(Encoding.UTF8.GetBytes(oneMaskUse), options));
        Assert.False(OfficeSvgDrawingReader.IsWithinSafetyLimits(Encoding.UTF8.GetBytes(twoMaskUses), options));
    }

    [Fact]
    public void SvgSafetyPredicateCountsRepeatedClipPathElementsAgainstRenderedBudget() {
        const string oneClipUse = "<svg xmlns='http://www.w3.org/2000/svg' width='16' height='8'>"
            + "<defs><clipPath id='c'><rect width='1' height='1'/><rect x='2' width='1' height='1'/></clipPath></defs>"
            + "<rect width='4' height='4' clip-path='url(#c)'/></svg>";
        const string twoClipUses = "<svg xmlns='http://www.w3.org/2000/svg' width='16' height='8'>"
            + "<defs><clipPath id='c'><rect width='1' height='1'/><rect x='2' width='1' height='1'/></clipPath></defs>"
            + "<rect width='4' height='4' clip-path='url(#c)'/><rect x='5' width='4' height='4' clip-path='url(#c)'/></svg>";
        var options = new OfficeSvgDrawingReaderOptions { MaxElements = 6 };

        Assert.True(OfficeSvgDrawingReader.IsWithinSafetyLimits(Encoding.UTF8.GetBytes(oneClipUse), options));
        Assert.False(OfficeSvgDrawingReader.IsWithinSafetyLimits(Encoding.UTF8.GetBytes(twoClipUses), options));
    }

    [Fact]
    public void SvgSafetyPredicateCountsInlineStyleFilterAndMarkerReferences() {
        const string oneReferencedShape = "<svg xmlns='http://www.w3.org/2000/svg' width='16' height='8'>"
            + "<defs><filter id='f'><feGaussianBlur stdDeviation='1'/></filter><marker id='m'><rect width='1' height='1'/></marker></defs>"
            + "<path d='M0 0 L1 1' style='filter:url(#f);marker-end:url(#m)'/></svg>";
        const string twoReferencedShapes = "<svg xmlns='http://www.w3.org/2000/svg' width='16' height='8'>"
            + "<defs><filter id='f'><feGaussianBlur stdDeviation='1'/></filter><marker id='m'><rect width='1' height='1'/></marker></defs>"
            + "<path d='M0 0 L1 1' style='filter:url(#f);marker-end:url(#m)'/>"
            + "<path d='M1 0 L2 1' style='filter:url(#f);marker-end:url(#m)'/></svg>";
        var options = new OfficeSvgDrawingReaderOptions { MaxElements = 8 };

        Assert.True(OfficeSvgDrawingReader.IsWithinSafetyLimits(Encoding.UTF8.GetBytes(oneReferencedShape), options));
        Assert.False(OfficeSvgDrawingReader.IsWithinSafetyLimits(Encoding.UTF8.GetBytes(twoReferencedShapes), options));
    }

    [Fact]
    public void SvgReaderConvertsRotatedEllipticalArcsToBoundedCubicPaths() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 20 20'>"
            + "<path fill='none' stroke='blue' d='M2 10 A8 6 30 0 1 18 10 A8 6 30 1 1 2 10 Z'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeShape path = Assert.Single(drawing!.Shapes).Shape;
        Assert.Equal(OfficeShapeKind.Path, path.Kind);
        Assert.True(path.PathCommands.Count(command => command.Kind == OfficePathCommandKind.CubicBezierTo) >= 4);
        Assert.Equal(OfficeColor.Blue, path.StrokeColor);
        Assert.Contains("<path", OfficeDrawingSvgExporter.ToSvg(drawing), StringComparison.Ordinal);
        OfficeDrawingRasterRenderer.Render(drawing);
    }

    [Fact]
    public void SvgReaderComposesOrderedNestedTransformsInViewBoxCoordinates() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='10 20 100 50'>"
            + "<g transform='translate(10 0)'><g transform='scale(2)'><rect x='10' y='20' width='10' height='10' fill='red'/></g></g>"
            + "<rect x='40' y='20' width='10' height='10' fill='blue' transform='translate(10 0) scale(2)'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        Assert.Equal(2, drawing!.Shapes.Count);
        Assert.All(drawing.Shapes, item => Assert.True(item.Shape.Transform.HasValue));
        Assert.Equal(new OfficePoint(20D, 20D), drawing.Shapes[0].Shape.Transform!.Value.TransformPoint(new OfficePoint(0D, 0D)));
        Assert.Equal(new OfficePoint(50D, 20D), drawing.Shapes[1].Shape.Transform!.Value.TransformPoint(new OfficePoint(0D, 0D)));
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing);
        Assert.Equal(OfficeColor.Red, raster.GetPixel(25, 25));
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(85, 25));
        Assert.Contains("transform=\"matrix(", OfficeDrawingSvgExporter.ToSvg(drawing), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("4")]
    [InlineData("3pt")]
    public void SvgReaderMapsSimpleAnchoredTextToSharedSearchableText(string fontSize) {
        string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 40 20' fill='navy' font-family='Arial'>"
            + "<text x='20' y='12' font-size='" + fontSize + "' font-weight='700' font-style='italic' text-anchor='middle'>Label</text></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeDrawingText text = Assert.Single(SvgTestScene.Content(drawing!).Elements.OfType<OfficeDrawingText>());
        Assert.Equal("Label", text.Text);
        Assert.Equal("Arial", text.Font.FamilyName);
        Assert.Equal(4D, text.Font.Size);
        Assert.True(text.Font.IsBold);
        Assert.True(text.Font.IsItalic);
        Assert.Equal(OfficeColor.Navy, text.Color);
        Assert.True(text.X < 20D);
        Assert.Contains(">Label</text>", OfficeDrawingSvgExporter.ToSvg(drawing), StringComparison.Ordinal);
        OfficeDrawingRasterRenderer.Render(drawing);
    }

    [Fact]
    public void SvgReaderPaintsGradientPatternAndStrokeTextAsAccessibleVectorOutlines() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 160 70'>"
            + "<defs>"
            + "<linearGradient id='ink' x1='0%' y1='0%' x2='100%' y2='0%'><stop stop-color='red'/><stop offset='1' stop-color='blue'/></linearGradient>"
            + "<pattern id='checks' patternUnits='userSpaceOnUse' width='6' height='6'><rect width='3' height='6' fill='gold'/><rect x='3' width='3' height='6' fill='green'/></pattern>"
            + "</defs>"
            + "<text x='8' y='28' font-family='Painted' font-size='22' fill='url(#ink)' stroke='black' stroke-width='1'>AB</text>"
            + "<text x='8' y='60' font-family='Painted' font-size='22' fill='url(#checks)'>BA</text>"
            + "</svg>";
        var options = new OfficeSvgDrawingReaderOptions();
        options.Fonts.Add("Painted", ManagedTextShapingTestAssets.CreateFont('A', 'B'));

        Assert.True(OfficeSvgDrawingReader.TryRead(
            Encoding.UTF8.GetBytes(svg),
            options,
            out OfficeDrawing? drawing,
            out int unsupported));

        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeDrawingGroup[] logicalPaint = drawing!.Elements.OfType<OfficeDrawingGroup>().ToArray();
        Assert.Equal(new[] { "AB", "BA" }, logicalPaint.Select(group => group.ActualText));
        Assert.All(logicalPaint, group => Assert.NotEmpty(group.Drawing.Shapes));
        Assert.Contains(logicalPaint, group => group.Drawing.Elements.OfType<OfficeDrawingEffectGroup>().Any());
        string exported = OfficeDrawingSvgExporter.ToSvg(drawing);
        Assert.Contains("aria-label=\"AB\"", exported, StringComparison.Ordinal);
        Assert.Contains("aria-label=\"BA\"", exported, StringComparison.Ordinal);
        Assert.Contains("<linearGradient", exported, StringComparison.Ordinal);
        Assert.DoesNotContain("<text", exported, StringComparison.Ordinal);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing);
        Assert.Contains(Enumerable.Range(0, raster.Height), y =>
            Enumerable.Range(0, raster.Width).Any(x => raster.GetPixel(x, y).A > 0));
    }

    [Fact]
    public void SvgReaderPaintedRightToLeftContoursFollowVisualOrderButKeepLogicalText() {
        const string prefix = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 160 70'>"
            + "<defs><linearGradient id='ink'><stop stop-color='red'/><stop offset='1' stop-color='blue'/></linearGradient></defs>";
        var options = new OfficeSvgDrawingReaderOptions();
        options.Fonts.Add("Painted", ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs('A', 0x05D0));
        string rtl = prefix + "<text x='80' y='40' text-anchor='middle' direction='rtl' "
            + "font-family='Painted' font-size='22' fill='url(#ink)' stroke='black'>Aא</text></svg>";
        string visual = prefix + "<text x='80' y='40' text-anchor='middle' direction='ltr' "
            + "font-family='Painted' font-size='22' fill='url(#ink)' stroke='black'>אA</text></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(rtl), options,
            out OfficeDrawing? actual, out int unsupported));
        Assert.Equal(0, unsupported);
        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(visual), options,
            out OfficeDrawing? expected, out unsupported));
        Assert.Equal(0, unsupported);
        Assert.Equal("Aא", Assert.Single(actual!.Elements.OfType<OfficeDrawingGroup>()).ActualText);
        Assert.Contains("aria-label=\"Aא\"", OfficeDrawingSvgExporter.ToSvg(actual), StringComparison.Ordinal);
        OfficeRasterImage actualRaster = OfficeDrawingRasterRenderer.Render(actual);
        OfficeRasterImage expectedRaster = OfficeDrawingRasterRenderer.Render(expected!);
        for (int y = 0; y < actualRaster.Height; y++)
            for (int x = 0; x < actualRaster.Width; x++)
                Assert.Equal(expectedRaster.GetPixel(x, y), actualRaster.GetPixel(x, y));
    }

    [Fact]
    public void SvgReaderPlacesSearchableGraphemesAlongReferencedTextPath() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 120 40' fill='navy'>"
            + "<defs><path id='curve' d='M 10 30 C 35 5 80 5 110 25'/></defs>"
            + "<text font-size='8'><textPath href='#curve' startOffset='10%'>Path</textPath></text></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeDrawingEffectGroup[] glyphGroups = SvgTestScene.Content(drawing!).Elements.OfType<OfficeDrawingEffectGroup>().ToArray();
        Assert.Equal(4, glyphGroups.Length);
        OfficeDrawingText[] glyphs = glyphGroups
            .Select(group => Assert.Single(group.Drawing.Elements.OfType<OfficeDrawingText>()))
            .ToArray();
        Assert.Equal("Path", string.Concat(glyphs.Select(glyph => glyph.Text)));
        Assert.All(glyphGroups, group => Assert.NotEqual(OfficeTransform.Identity, group.Transform));
        OfficePoint firstCenter = glyphGroups[0].Transform.TransformPoint(
            new OfficePoint(glyphs[0].X + glyphs[0].Width / 2D, glyphs[0].Y + glyphs[0].Height / 2D));
        Assert.True(firstCenter.X >= 10D);
        string exported = OfficeDrawingSvgExporter.ToSvg(drawing);
        Assert.Contains(">P</text>", exported, StringComparison.Ordinal);
        Assert.Contains("transform=\"matrix(", exported, StringComparison.Ordinal);
        OfficeDrawingRasterRenderer.Render(drawing);
    }

    [Fact]
    public void SvgReaderKeepsCjkUprightAndRotatesLatinInVerticalMixedText() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 60 60' fill='navy' "
            + "writing-mode='vertical-rl' text-orientation='mixed'>"
            + "<text x='30' y='20' font-size='10' text-anchor='middle'>縦A字</text></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeDrawingText[] upright = SvgTestScene.Content(drawing!).Elements.OfType<OfficeDrawingText>().ToArray();
        Assert.Equal(new[] { "縦", "字" }, upright.Select(item => item.Text));
        OfficeDrawingEffectGroup latinGroup = Assert.Single(SvgTestScene.Content(drawing!).Elements.OfType<OfficeDrawingEffectGroup>());
        OfficeDrawingText latin = Assert.Single(latinGroup.Drawing.Elements.OfType<OfficeDrawingText>());
        Assert.Equal("A", latin.Text);
        Assert.True(latinGroup.Transform.M12 > 0.9D);
        Assert.All(upright, item => Assert.Equal(30D, item.X + (item.Width / 2D), 6));
        OfficePoint latinCenter = latinGroup.Transform.TransformPoint(new OfficePoint(latin.X + latin.Width / 2D, latin.Y + latin.Height / 2D));
        Assert.True(upright[0].Y + upright[0].Height / 2D < latinCenter.Y);
        Assert.True(latinCenter.Y < upright[1].Y + upright[1].Height / 2D);
        string exported = OfficeDrawingSvgExporter.ToSvg(drawing);
        Assert.Contains(">縦</text>", exported, StringComparison.Ordinal);
        Assert.Contains(">A</text>", exported, StringComparison.Ordinal);
        OfficeDrawingRasterRenderer.Render(drawing);
    }

    [Fact]
    public void SvgReaderMapsUserSpacePatternFillToBoundedVectorTiling() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 40 20'>"
            + "<defs><pattern id='checks' patternUnits='userSpaceOnUse' width='8' height='8'>"
            + "<rect width='4' height='4' fill='red'/><rect x='4' y='4' width='4' height='4' fill='blue'/>"
            + "</pattern></defs><rect x='4' y='2' width='28' height='16' rx='2' fill='url(#checks)'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeDrawingEffectGroup elementGroup = Assert.Single(drawing!.Elements.OfType<OfficeDrawingEffectGroup>());
        OfficeDrawingEffectGroup patternHost = Assert.Single(elementGroup.Drawing.Elements.OfType<OfficeDrawingEffectGroup>());
        OfficeDrawingEffectGroup transformedPattern = Assert.Single(patternHost.Drawing.Elements.OfType<OfficeDrawingEffectGroup>());
        OfficeDrawingGroup clippedPattern = Assert.Single(transformedPattern.Drawing.Elements.OfType<OfficeDrawingGroup>());
        OfficeDrawingTilingPattern tiling = Assert.Single(clippedPattern.Drawing.Elements.OfType<OfficeDrawingTilingPattern>());
        Assert.Equal(8D, tiling.HorizontalStep);
        Assert.Equal(8D, tiling.VerticalStep);
        Assert.Equal(2, tiling.Tile.Shapes.Count);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing);
        Assert.Equal(0, raster.GetPixel(1, 1).A);
        Assert.Equal(OfficeColor.Red, raster.GetPixel(8, 3));
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(13, 6));
        string exported = OfficeDrawingSvgExporter.ToSvg(drawing);
        Assert.Contains("<clipPath", exported, StringComparison.Ordinal);
    }

    [Fact]
    public void SvgReaderClipsVectorPatternsToStrokedGeometry() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 40 20'>"
            + "<defs><pattern id='stripe' patternUnits='userSpaceOnUse' width='4' height='4'>"
            + "<rect width='2' height='4' fill='red'/><rect x='2' width='2' height='4' fill='blue'/>"
            + "</pattern></defs><path d='M4 10 L20 4 L36 10' fill='none' stroke='url(#stripe)' "
            + "stroke-width='6' stroke-linejoin='miter' stroke-miterlimit='6'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeDrawingEffectGroup elementGroup = Assert.Single(drawing!.Elements.OfType<OfficeDrawingEffectGroup>());
        Assert.Equal(2, elementGroup.Drawing.Elements.Count);
        OfficeDrawingEffectGroup strokePattern = Assert.IsType<OfficeDrawingEffectGroup>(elementGroup.Drawing.Elements[1]);
        Assert.NotEmpty(strokePattern.Drawing.Elements);

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing);
        Assert.Equal(0, raster.GetPixel(20, 15).A);
        int paintedStrokePixels = Enumerable.Range(0, raster.Width * raster.Height)
            .Count(index => raster.GetPixel(index % raster.Width, index / raster.Width).A > 0);
        Assert.True(paintedStrokePixels > 40, $"Expected a visible patterned stroke, found {paintedStrokePixels} painted pixels.");
        Assert.Contains("<clipPath", OfficeDrawingSvgExporter.ToSvg(drawing), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("<ellipse cx='20' cy='10' rx='16' ry='8' fill='url(#stripe)'/>")]
    [InlineData("<path d='M4 10 L36 10' fill='none' stroke='url(#stripe)' stroke-width='6' stroke-linecap='round'/>")]
    public void SvgReaderClipsPatternsToCurvedEllipsesAndRoundCaps(string element) {
        string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 40 20'>"
            + "<defs><pattern id='stripe' patternUnits='userSpaceOnUse' width='4' height='4'>"
            + "<rect width='2' height='4' fill='red'/><rect x='2' width='2' height='4' fill='blue'/>"
            + "</pattern></defs>" + element + "</svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.Equal(0, unsupported);
        XNamespace ns = "http://www.w3.org/2000/svg";
        XElement exported = XElement.Parse(OfficeDrawingSvgExporter.ToSvg(drawing!));
        // The pattern clip follows the curve with cubic segments instead of a fixed polygon.
        Assert.Contains(exported.Descendants(ns + "clipPath").Descendants(ns + "path"),
            path => ((string?)path.Attribute("d"))?.Contains('C') == true);
    }

    [Fact]
    public void SvgReaderRendersReusableStartMidAndEndMarkerScenes() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 40 20'>"
            + "<defs><marker id='arrow' markerUnits='userSpaceOnUse' markerWidth='6' markerHeight='6' "
            + "viewBox='0 0 10 10' refX='5' refY='5' orient='auto'>"
            + "<path d='M0 0 L10 5 L0 10 Z' fill='context-stroke'/></marker></defs>"
            + "<polyline points='5,15 20,5 35,15' fill='none' stroke='green' stroke-width='1' "
            + "marker-start='url(#arrow)' marker-mid='url(#arrow)' marker-end='url(#arrow)'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeDrawingEffectGroup elementGroup = Assert.Single(drawing!.Elements.OfType<OfficeDrawingEffectGroup>());
        OfficeDrawingEffectGroup markerLayer = Assert.Single(elementGroup.Drawing.Elements.OfType<OfficeDrawingEffectGroup>());
        OfficeDrawingEffectGroup[] markers = markerLayer.Drawing.Elements.OfType<OfficeDrawingEffectGroup>().ToArray();
        Assert.Equal(3, markers.Length);
        Assert.All(markers, marker => Assert.Single(marker.Drawing.Shapes));
        Assert.All(markers, marker => Assert.Equal(OfficeColor.Green, marker.Drawing.Shapes[0].Shape.FillColor));
        Assert.NotEqual(markers[0].Transform, markers[1].Transform);
        Assert.NotEqual(markers[1].Transform, markers[2].Transform);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing);
        Assert.True(raster.GetPixel(20, 5).A > 0);
        Assert.Contains("#008000", OfficeDrawingSvgExporter.ToSvg(drawing), StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void SvgReader_DefaultMarkerUnitsScaleImplicitViewportWithStrokeWidth() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 40 20'>"
            + "<defs><marker id='square' markerWidth='3' markerHeight='3' refX='0' refY='0' orient='0'>"
            + "<rect width='3' height='3' fill='red'/></marker></defs>"
            + "<line x1='2' y1='5' x2='10' y2='5' stroke='black' stroke-width='4' marker-end='url(#square)'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));

        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeDrawingEffectGroup elementGroup = Assert.Single(drawing!.Elements.OfType<OfficeDrawingEffectGroup>());
        OfficeDrawingEffectGroup markerLayer = Assert.Single(elementGroup.Drawing.Elements.OfType<OfficeDrawingEffectGroup>());
        OfficeDrawingEffectGroup marker = Assert.Single(markerLayer.Drawing.Elements.OfType<OfficeDrawingEffectGroup>());
        OfficePoint origin = marker.Transform.TransformPoint(new OfficePoint(0D, 0D));
        OfficePoint corner = marker.Transform.TransformPoint(new OfficePoint(3D, 3D));
        Assert.Equal(12D, Math.Abs(corner.X - origin.X), 6);
        Assert.Equal(12D, Math.Abs(corner.Y - origin.Y), 6);
    }

    [Fact]
    public void SvgReader_SwitchRendersOnlyTheFirstSupportedChild() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 20 10'>"
            + "<switch><rect width='10' height='10' fill='red'/><rect x='10' width='10' height='10' fill='blue'/></switch></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));

        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing!);
        Assert.Equal(OfficeColor.Red, raster.GetPixel(5, 5));
        Assert.Equal(0, raster.GetPixel(15, 5).A);
    }

    [Fact]
    public void SvgReader_AppliesEmbeddedStylesheetCascadeSelectorsAndCustomProperties() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 20 10'>"
            + "<style>g.theme > rect.hot{fill:var(--accent)} #override{fill:blue}</style>"
            + "<g class='theme' style='--accent:red'><rect class='hot' width='10' height='10'/>"
            + "<rect id='override' class='hot' x='10' width='10' height='10' style='fill:green!important'/></g></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));

        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing!);
        Assert.Equal(OfficeColor.Red, raster.GetPixel(5, 5));
        Assert.Equal(OfficeColor.Green, raster.GetPixel(15, 5));
    }

    [Fact]
    public void SvgReader_ComposesMarkerPlacementWithTheOwningElementTransform() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 40 20'>"
            + "<defs><marker id='dot' markerUnits='userSpaceOnUse' markerWidth='1' markerHeight='1' "
            + "viewBox='0 0 1 1' refX='0' refY='0' orient='0'><rect width='1' height='1' fill='red'/></marker></defs>"
            + "<line x1='1' y1='2' x2='5' y2='2' transform='translate(10 3) scale(2 1)' stroke='blue' marker-end='url(#dot)'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeDrawingEffectGroup elementGroup = Assert.Single(drawing!.Elements.OfType<OfficeDrawingEffectGroup>());
        OfficeDrawingShape line = Assert.Single(elementGroup.Drawing.Shapes);
        OfficeDrawingEffectGroup markerLayer = Assert.Single(elementGroup.Drawing.Elements.OfType<OfficeDrawingEffectGroup>());
        OfficeDrawingEffectGroup marker = Assert.Single(markerLayer.Drawing.Elements.OfType<OfficeDrawingEffectGroup>());
        Assert.True(line.Shape.Transform.HasValue);
        OfficePoint endpoint = line.Shape.Points[line.Shape.Points.Count - 1];
        OfficePoint transformedEndpoint = line.Shape.Transform.Value.TransformPoint(endpoint);
        OfficePoint expected = new OfficePoint(line.X + transformedEndpoint.X, line.Y + transformedEndpoint.Y);
        OfficePoint actual = marker.Transform.TransformPoint(new OfficePoint(0D, 0D));

        Assert.Equal(expected.X, actual.X, 6);
        Assert.Equal(expected.Y, actual.Y, 6);
    }

    [Fact]
    public void SvgReaderResolvesPercentageTextPositionAndHangingBaseline() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='10 20 200 100' fill='navy'>"
            + "<text x='50%' y='25%' font-size='10' text-anchor='middle' dominant-baseline='hanging'>Label</text></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeDrawingText text = Assert.Single(SvgTestScene.Content(drawing!).Elements.OfType<OfficeDrawingText>());
        Assert.Equal("Label", text.Text);
        Assert.Equal(100D, text.X + (text.Width / 2D), 6);
        // The hanging baseline sits 0.72em above the alphabetic one, which paints one em below Y.
        Assert.Equal(25D, text.Y + 10D - 7.2D, 6);
        Assert.Contains(">Label</text>", OfficeDrawingSvgExporter.ToSvg(drawing), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("dominant-baseline='middle'", 2.6D)]
    [InlineData("alignment-baseline='middle'", 2.6D)]
    [InlineData("style='alignment-baseline:middle'", 2.6D)]
    [InlineData("dominant-baseline='central'", 3.5D)]
    [InlineData("style='dominant-baseline:hanging'", 7.2D)]
    [InlineData("dominant-baseline='text-before-edge'", 9.05D)]
    public void SvgReaderPlacesTheRequestedBaselineOfTheTextOnItsPosition(string attribute, double expectedOffset) {
        double Baseline(string value) {
            string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 100 60'><text x='5' y='30' font-size='10' " + value + ">Label</text></svg>";
            Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out _));
            return Assert.Single(SvgTestScene.Content(drawing!).Elements.OfType<OfficeDrawingText>()).Y;
        }

        Assert.Equal(expectedOffset, Baseline(attribute) - Baseline(string.Empty), 6);
    }

    [Theory]
    [InlineData("alignment-baseline='middle'", 0D)]
    [InlineData("dominant-baseline='middle'", 2.6D)]
    public void SvgReaderInheritsOnlyTheDominantBaseline(string attribute, double expectedOffset) {
        double Baseline(string value) {
            string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 100 60'><g " + value + "><text x='5' y='30' font-size='10'>Label</text></g></svg>";
            Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out _));
            return Assert.Single(SvgTestScene.Content(drawing!).Elements.OfType<OfficeDrawingText>()).Y;
        }

        Assert.Equal(expectedOffset, Baseline(attribute) - Baseline(string.Empty), 6);
    }

    [Fact]
    public void SvgReaderAppliesLengthKeywordAndPercentageBaselineShiftsToSearchableText() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 100 30' fill='navy'>"
            + "<text x='2' y='20' font-size='10'>Base"
            + "<tspan baseline-shift='super'>Sup</tspan>"
            + "<tspan style='baseline-shift:-3px'>Sub</tspan>"
            + "<tspan style='baseline-shift:50%;line-height:20px'>Half</tspan></text></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeDrawingText[] runs = SvgTestScene.Content(drawing!).Elements.OfType<OfficeDrawingText>().ToArray();
        Assert.Equal(new[] { "Base", "Sup", "Sub", "Half" }, runs.Select(run => run.Text));
        Assert.Equal(10D, runs[0].Y, 6);
        Assert.Equal(4D, runs[1].Y, 6);
        Assert.Equal(13D, runs[2].Y, 6);
        Assert.Equal(0D, runs[3].Y, 6);
        Assert.All(runs, run => Assert.Equal(OfficeColor.Navy, run.Color));
        Assert.Contains(">Sup</text>", OfficeDrawingSvgExporter.ToSvg(drawing), StringComparison.Ordinal);
    }

    [Fact]
    public void SvgReaderClipsPartiallyVisibleBaselineShiftedTextAtTheViewport() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 80 30' fill='navy'>"
            + "<text x='2' y='16' font-size='16' baseline-shift='8px'>Visible</text></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeDrawingGroup group = Assert.Single(SvgTestScene.Content(drawing!).Elements.OfType<OfficeDrawingGroup>());
        OfficeDrawingText text = Assert.Single(group.InnerDrawing.Elements.OfType<OfficeDrawingText>());
        Assert.Equal("Visible", text.Text);
        Assert.Equal(-8D, text.Y, 6);
        string exported = OfficeDrawingSvgExporter.ToSvg(drawing);
        Assert.Contains("<clipPath", exported, StringComparison.Ordinal);
        Assert.Contains(">Visible</text>", exported, StringComparison.Ordinal);
    }

    [Fact]
    public void SvgReaderAppliesFontRelativeBaselineShiftsToSearchableText() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 100 40'>"
            + "<text x='2' y='30' font-size='10'>"
            + "<tspan baseline-shift='0.5em'>Em</tspan>"
            + "<tspan baseline-shift='1ex'>Ex</tspan>"
            + "<tspan baseline-shift='1ch'>Ch</tspan>"
            + "</text></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeDrawingText[] runs = SvgTestScene.Content(drawing!).Elements.OfType<OfficeDrawingText>().ToArray();

        Assert.Equal(new[] { "Em", "Ex", "Ch" }, runs.Select(run => run.Text));
        Assert.Equal(new[] { 15D, 15D, 15D }, runs.Select(run => run.Y));
    }

    [Fact]
    public void SvgReaderAccumulatesNestedBaselineShiftsAndRestoresTheParentShift() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 120 40'>"
            + "<text x='2' y='25' font-size='10'><tspan baseline-shift='10px'>Outer"
            + "<tspan baseline-shift='5px'>Inner</tspan>After</tspan></text></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeDrawingText[] runs = SvgTestScene.Content(drawing!).Elements.OfType<OfficeDrawingText>().ToArray();

        Assert.Equal(new[] { "Outer", "Inner", "After" }, runs.Select(run => run.Text));
        Assert.Equal(5D, runs[0].Y, 6);
        Assert.Equal(0D, runs[1].Y, 6);
        Assert.Equal(5D, runs[2].Y, 6);
    }

    [Fact]
    public void SvgReaderAppliesInheritedAndResetBaselineShiftsFromAttributesAndStyles() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 120 40'>"
            + "<text x='2' y='30' font-size='10'>"
            + "<tspan baseline-shift='4px'>A<tspan baseline-shift='inherit'>B</tspan><tspan baseline-shift='initial'>E</tspan></tspan>"
            + "<tspan style='baseline-shift:50%;line-height:20px'>C"
            + "<tspan style='baseline-shift:inherit;line-height:30px'>D</tspan>"
            + "<tspan style='baseline-shift:unset'>F</tspan></tspan>"
            + "</text></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeDrawingText[] runs = SvgTestScene.Content(drawing!).Elements.OfType<OfficeDrawingText>().ToArray();

        Assert.Equal(new[] { "A", "B", "E", "C", "D", "F" }, runs.Select(run => run.Text));
        Assert.Equal(new[] { 16D, 12D, 16D, 10D, 0D, 10D }, runs.Select(run => run.Y));
    }

    [Fact]
    public void SvgReaderInvalidInlineBaselineShiftPreservesTheLastValidCascadeValue() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 80 30'>"
            + "<text x='2' y='20' font-size='10'>"
            + "<tspan baseline-shift='4px' style='baseline-shift:bogus'>Attribute</tspan>"
            + "<tspan baseline-shift='2px' style='baseline-shift:6px;baseline-shift:bogus'>Inline</tspan>"
            + "</text></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(2, unsupported);
        OfficeDrawingText[] runs = SvgTestScene.Content(drawing!).Elements.OfType<OfficeDrawingText>().ToArray();

        Assert.Equal(new[] { "Attribute", "Inline" }, runs.Select(run => run.Text));
        Assert.Equal(new[] { 6D, 4D }, runs.Select(run => run.Y));
    }

    [Theory]
    [InlineData("line-height='20px' style='line-height:bogus;baseline-shift:50%'", 20D)]
    [InlineData("style='line-height:30px;line-height:bogus;baseline-shift:50%'", 15D)]
    public void SvgReaderInvalidInlineLineHeightPreservesTheLastValidCascadeValue(string attributes, double expectedY) {
        string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 120 50'>"
            + "<text x='2' y='40' font-size='10'>"
            + "<tspan " + attributes + ">Text</tspan>"
            + "</text></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(1, unsupported);
        OfficeDrawingText run = Assert.Single(SvgTestScene.Content(drawing!).Elements.OfType<OfficeDrawingText>());
        Assert.Equal("Text", run.Text);
        Assert.Equal(expectedY, run.Y, 6);
    }

    [Fact]
    public void SvgReaderHonorsImportantInlineBaselineShiftAndLineHeight() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 120 50'>"
            + "<text x='2' y='40' font-size='10'><tspan baseline-shift='2px' line-height='12px' "
            + "style='baseline-shift:50% !important;baseline-shift:1px;line-height:20px !important;line-height:10px'>Text</tspan></text></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeDrawingText run = Assert.Single(SvgTestScene.Content(drawing!).Elements.OfType<OfficeDrawingText>());

        Assert.Equal("Text", run.Text);
        Assert.Equal(20D, run.Y, 6);
    }

    [Fact]
    public void SvgReaderPreservesRgbAndRgbaPaint() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 20 10'>"
            + "<rect width='10' height='10' fill='rgba(36,87,166,0.502)'/>"
            + "<rect x='10' width='10' height='10' fill='rgb(10%,20%,30%)'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        Assert.Equal(OfficeColor.FromRgba(36, 87, 166, 128), drawing!.Shapes[0].Shape.FillColor);
        Assert.Equal(OfficeColor.FromRgb(26, 51, 76), drawing.Shapes[1].Shape.FillColor);
    }

    [Fact]
    public void SvgReaderKeepsAffineTransformedTextAsNativeDrawingText() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 40 20' fill='navy'>"
            + "<text x='4' y='12' font-size='5' transform='translate(3 -1) skewX(8)'>AffineLabel</text></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeDrawingEffectGroup group = Assert.Single(SvgTestScene.Content(drawing!).Elements.OfType<OfficeDrawingEffectGroup>());
        OfficeDrawingText text = Assert.Single(group.Drawing.Elements.OfType<OfficeDrawingText>());
        Assert.Equal("AffineLabel", text.Text);
        Assert.NotEqual(OfficeTransform.Identity, group.Transform);
        string exported = OfficeDrawingSvgExporter.ToSvg(drawing);
        Assert.Contains("transform=\"matrix(", exported, StringComparison.Ordinal);
        Assert.Contains(">AffineLabel</text>", exported, StringComparison.Ordinal);
        OfficeDrawingRasterRenderer.Render(drawing);
    }

    [Fact]
    public void SvgReaderMapsNestedTspanRunsWithInheritedStyleAndPositioning() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 50 24' fill='navy' font-family='Arial'>"
            + "<text x='25' y='10' font-size='4' text-anchor='middle'>One<tspan fill='red' font-weight='bold'> Two</tspan>"
            + "<tspan x='5' y='20' dx='2' font-style='italic' text-anchor='start'>Three</tspan></text></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeDrawingText[] runs = SvgTestScene.Content(drawing!).Elements.OfType<OfficeDrawingText>().ToArray();
        Assert.Equal(new[] { "One", " Two", "Three" }, runs.Select(run => run.Text));
        Assert.Equal(OfficeColor.Navy, runs[0].Color);
        Assert.Equal(OfficeColor.Red, runs[1].Color);
        Assert.True(runs[1].Font.IsBold);
        Assert.True(runs[2].Font.IsItalic);
        Assert.True(runs[0].X < 25D);
        Assert.Equal(7D, runs[2].X, 3);
        Assert.Contains(">One</text>", OfficeDrawingSvgExporter.ToSvg(drawing), StringComparison.Ordinal);
        OfficeDrawingRasterRenderer.Render(drawing);
    }

    [Fact]
    public void SvgReaderScalesTextLengthThroughSearchableEffectGroups() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 40 20'>"
            + "<text x='2' y='14' font-size='8' textLength='24' lengthAdjust='spacingAndGlyphs'>Wide</text></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeDrawingEffectGroup group = Assert.Single(SvgTestScene.Content(drawing!).Elements.OfType<OfficeDrawingEffectGroup>());
        OfficeDrawingText text = Assert.Single(group.Drawing.Elements.OfType<OfficeDrawingText>());
        Assert.Equal("Wide", text.Text);
        Assert.True(group.Transform.M11 > 1D);
        string exported = OfficeDrawingSvgExporter.ToSvg(drawing);
        Assert.Contains("transform=\"matrix(", exported, StringComparison.Ordinal);
        Assert.Contains(">Wide</text>", exported, StringComparison.Ordinal);
    }

    [Fact]
    public void SvgReaderResolvesInheritedCurrentColorForShapePaint() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 30 10'>"
            + "<g color='purple'><rect width='10' height='10' fill='currentColor'/>"
            + "<line x1='10' y1='5' x2='20' y2='5' stroke='currentColor' stroke-width='2'/></g>"
            + "<rect x='20' width='10' height='10' style='fill:currentColor;color:lime'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        Assert.Equal(3, drawing!.Shapes.Count);
        Assert.Equal(OfficeColor.Purple, drawing.Shapes[0].Shape.FillColor);
        Assert.Equal(OfficeColor.Purple, drawing.Shapes[1].Shape.StrokeColor);
        Assert.Equal(OfficeColor.Lime, drawing.Shapes[2].Shape.FillColor);
    }

    [Fact]
    public void SvgReaderExpandsBoundedLocalUseReferencesWithInheritedPaintAndPlacement() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' xmlns:xlink='http://www.w3.org/1999/xlink' viewBox='0 0 40 20'>"
            + "<defs><g id='badge'><rect width='10' height='10'/><circle cx='5' cy='5' r='3' fill='white'/></g></defs>"
            + "<use href='#badge' x='2' y='2' fill='red'/><use xlink:href='#badge' x='22' y='5' fill='blue'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        Assert.Equal(4, drawing!.Shapes.Count);
        Assert.Equal(OfficeColor.Red, drawing.Shapes[0].Shape.FillColor);
        Assert.Equal(OfficeColor.Blue, drawing.Shapes[2].Shape.FillColor);
        Assert.All(drawing.Shapes, item => Assert.True(item.Shape.Transform.HasValue));
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing);
        Assert.Equal(OfficeColor.Red, raster.GetPixel(3, 3));
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(23, 6));
        string exported = OfficeDrawingSvgExporter.ToSvg(drawing);
        Assert.DoesNotContain("<use", exported, StringComparison.Ordinal);
        Assert.Contains("transform=\"matrix(", exported, StringComparison.Ordinal);
    }

    [Fact]
    public void SvgReaderMapsLocalSymbolViewportsThroughSharedEffectGroups() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 40 20'>"
            + "<defs><symbol id='badge' viewBox='0 0 10 10'><rect width='10' height='10'/></symbol></defs>"
            + "<use href='#badge' x='2' y='2' width='20' height='10' fill='red'/>"
            + "<use href='#badge' x='24' y='4' width='12' height='8' preserveAspectRatio='none' fill='blue'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        Assert.Equal(2, drawing!.Elements.OfType<OfficeDrawingEffectGroup>().Count());
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing);
        Assert.Equal(OfficeColor.Red, raster.GetPixel(8, 5));
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(26, 6));
        string exported = OfficeDrawingSvgExporter.ToSvg(drawing);
        Assert.DoesNotContain("<symbol", exported, StringComparison.Ordinal);
        Assert.DoesNotContain("<use", exported, StringComparison.Ordinal);
        Assert.True(exported.Split(new[] { "transform=\"matrix(" }, StringSplitOptions.None).Length >= 3);
    }

    [Fact]
    public void SvgReaderAlignsAndClipsMeetAndSliceSymbolViewports() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 40 12'>"
            + "<defs><symbol id='badge' viewBox='0 0 10 10'><rect x='0' width='5' height='10' fill='red'/><rect x='5' width='5' height='10' fill='blue'/></symbol></defs>"
            + "<use href='#badge' width='12' height='8' preserveAspectRatio='xMaxYMid meet'/>"
            + "<use href='#badge' x='16' width='12' height='8' preserveAspectRatio='xMinYMid slice'/>"
            + "<use href='#badge' x='32' width='8' height='8' preserveAspectRatio='defer xMidYMid meet'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing!);
        Assert.Equal(OfficeColor.Transparent, raster.GetPixel(1, 4));
        Assert.Equal(OfficeColor.Red, raster.GetPixel(5, 4));
        Assert.Equal(OfficeColor.Red, raster.GetPixel(16, 4));
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(27, 4));
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(39, 4));
        Assert.Equal(OfficeColor.Transparent, raster.GetPixel(28, 4));
        string exported = OfficeDrawingSvgExporter.ToSvg(drawing);
        Assert.Contains("clip-path=\"url(#officeimo-group-clip-", exported, StringComparison.Ordinal);
    }

    [Fact]
    public void SvgReaderDiagnosesCyclicAndExternalUseReferencesAndTakesTheFirstOfEqualIds() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 40 10'>"
            + "<defs><g id='loop'><use href='#loop'/></g><rect id='duplicate' width='5' height='5'/><circle id='duplicate' r='2'/></defs>"
            + "<use href='#loop'/><use href='https://example.test/shape'/><use href='#duplicate'/><rect x='30' width='10' height='10' fill='lime'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(2, unsupported);
        OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(drawing!);
        Assert.Equal(OfficeColor.Black, image.GetPixel(4, 4));
        Assert.Equal(OfficeColor.Lime, image.GetPixel(35, 5));
    }

    [Fact]
    public void SvgReaderRejectsOverNestedTextAndBoundsSymbolSurfaces() {
        var nested = new StringBuilder("<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 10 10'><text>");
        for (int index = 0; index < 160; index++) nested.Append("<tspan>");
        nested.Append("Text");
        for (int index = 0; index < 160; index++) nested.Append("</tspan>");
        nested.Append("</text><line x2='10' y2='10' stroke='black' stroke-dasharray='1 1' transform='scale(1000000000)'/></svg>");

        Assert.False(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(nested.ToString()), null,
            out OfficeDrawing? bounded, out _));
        Assert.Null(bounded);

        const string oversized = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 10 10'>"
            + "<defs><symbol id='large' viewBox='0 0 100000 100000'><rect width='1' height='1'/></symbol></defs>"
            + "<use href='#large' width='100000' height='100000'/></svg>";
        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(oversized), null,
            out OfficeDrawing? safe, out int surfaceUnsupported));
        Assert.NotNull(safe);
        Assert.Empty(safe!.Elements);
        Assert.Equal(1, surfaceUnsupported);
    }

    [Fact]
    public void SvgReaderChargesRepeatedUsePathsToOneCommandBudget() {
        var path = new StringBuilder("M0 0");
        for (int index = 0; index < 1000; index++) path.Append(" L1 1");
        var svg = new StringBuilder("<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 10 10'><defs><path id='p' d='")
            .Append(path).Append("' stroke='black'/></defs>");
        for (int index = 0; index < 251; index++) svg.Append("<use href='#p'/>");
        svg.Append("</svg>");

        Assert.False(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg.ToString()), null,
            out OfficeDrawing? drawing, out _));
        Assert.Null(drawing);
    }

    [Fact]
    public void SvgReaderChargesRepeatedUsePolylinesToOneCommandBudget() {
        var points = new StringBuilder("0,0");
        for (int index = 1; index < 1000; index++) points.Append(' ').Append(index % 10).Append(',').Append(index % 10);
        var svg = new StringBuilder("<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 10 10'><defs><polyline id='p' points='")
            .Append(points).Append("' stroke='black'/></defs>");
        for (int index = 0; index < 251; index++) svg.Append("<use href='#p'/>");
        svg.Append("</svg>");

        Assert.False(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg.ToString()), null,
            out OfficeDrawing? drawing, out _));
        Assert.Null(drawing);
    }

    [Fact]
    public void SvgReaderDoesNotExhaustPathBudgetForMalformedPointLists() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 20 10'>"
            + "<polygon points='0,0 nope'/><polyline points='0,0 1'/><path d='M10 0 L20 10' stroke='lime'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null,
            out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(1, unsupported);
        OfficeDrawingShape shape = Assert.Single(drawing!.Shapes);
        Assert.Equal(OfficeColor.Lime, shape.Shape.StrokeColor);
        Assert.Equal(2, shape.Shape.PathCommands.Count);
    }

    [Fact]
    public void SvgReaderDoesNotChargePolygonsWithoutALineToPathBudget() {
        var svg = new StringBuilder("<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 20 10'>");
        for (int index = 0; index < 6_667; index++) {
            svg.Append("<polygon points='0,0'/>");
        }
        svg.Append("<path d='M10 0 L20 10' stroke='lime'/></svg>");

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg.ToString()), null,
            out OfficeDrawing? drawing, out int unsupported));

        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeDrawingShape shape = Assert.Single(drawing!.Shapes);
        Assert.Equal(OfficeColor.Lime, shape.Shape.StrokeColor);
        Assert.Equal(2, shape.Shape.PathCommands.Count);
    }

    [Fact]
    public void SvgReaderChargesRepeatedMalformedUsePolylinesToOneCommandBudget() {
        var points = new StringBuilder("0");
        for (int index = 1; index < 99_999; index++) points.Append(' ').Append(index % 10);
        var svg = new StringBuilder("<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 20 10'><defs><polyline id='p' points='")
            .Append(points).Append("' stroke='black'/></defs>");
        for (int index = 0; index < 10; index++) svg.Append("<use href='#p'/>");
        svg.Append("<path d='M10 0 L20 10' stroke='lime'/></svg>");

        Assert.False(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg.ToString()), null,
            out OfficeDrawing? drawing, out _));
        Assert.Null(drawing);
    }

    [Fact]
    public void SvgReaderExhaustsPathBudgetAfterOverlongReferencedPointToken() {
        var svg = new StringBuilder("<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 20 10'><defs><polyline id='p' points='0 ")
            .Append('9', 512 * 1024)
            .Append("' stroke='black'/></defs>");
        for (int index = 0; index < 1_000; index++) svg.Append("<use href='#p'/>");
        svg.Append("<path d='M10 0 L20 10' stroke='lime'/></svg>");

        Assert.False(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg.ToString()), null,
            out OfficeDrawing? drawing, out _));
        Assert.Null(drawing);
    }

    [Fact]
    public void SvgReaderExhaustsPathBudgetAfterOverlongReferencedPointSeparator() {
        var svg = new StringBuilder("<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 20 10'><defs><polyline id='p' points='0")
            .Append(' ', 512 * 1024)
            .Append("x' stroke='black'/></defs>");
        for (int index = 0; index < 1_000; index++) svg.Append("<use href='#p'/>");
        svg.Append("<path d='M10 0 L20 10' stroke='lime'/></svg>");

        Assert.False(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg.ToString()), null,
            out OfficeDrawing? drawing, out _));
        Assert.Null(drawing);
    }

    [Fact]
    public void SvgReaderRejectsTransformArgumentsBeyondSupportedArity() {
        var arguments = new StringBuilder("0");
        for (int index = 1; index < 1000; index++) arguments.Append(" 0");
        string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 20 10'>"
            + "<rect width='10' height='10' fill='red' transform='matrix(" + arguments + ")'/>"
            + "<rect x='10' width='10' height='10' fill='lime'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null,
            out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(1, unsupported);
        Assert.Equal(2, drawing!.Shapes.Count);
        Assert.Equal(OfficeColor.Red, drawing.Shapes[0].Shape.FillColor);
        Assert.False(drawing.Shapes[0].Shape.Transform.HasValue);
        Assert.Equal(OfficeColor.Lime, drawing.Shapes[1].Shape.FillColor);
    }

    [Fact]
    public void SvgReaderResolvesInheritedLinearPaintServersWithoutRasterFallback() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 40 20'>"
            + "<defs><linearGradient id='base'><stop offset='20%' stop-color='red'/><stop offset='50%' stop-color='red'/><stop offset='50%' stop-color='blue'/><stop offset='80%' stop-color='blue'/></linearGradient>"
            + "<linearGradient id='fill' href='#base' x1='0' y1='0.5' x2='1' y2='0.5'/></defs>"
            + "<rect width='40' height='20' fill='url(#fill)'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeShape shape = Assert.Single(drawing!.Shapes).Shape;
        OfficeLinearGradient gradient = Assert.IsType<OfficeLinearGradient>(shape.FillGradient);
        Assert.Null(shape.FillColor);
        Assert.Equal(6, gradient.Stops.Count);
        Assert.Equal(0D, gradient.Stops[0].Offset);
        Assert.Equal(0.5D, gradient.Stops[2].Offset);
        Assert.Equal(0.5D, gradient.Stops[3].Offset);
        Assert.Equal(1D, gradient.Stops[5].Offset);

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing);
        OfficeColor left = raster.GetPixel(2, 10);
        OfficeColor right = raster.GetPixel(37, 10);
        Assert.True(left.R > left.B);
        Assert.True(right.B > right.R);
        string exported = OfficeDrawingSvgExporter.ToSvg(drawing);
        Assert.Contains("<linearGradient", exported, StringComparison.Ordinal);
        Assert.Contains("fill=\"url(#", exported, StringComparison.Ordinal);
    }

    [Fact]
    public void SvgReaderResolvesRadialFillAndLinearStrokePaintServers() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 40 20'>"
            + "<defs><radialGradient id='spot' cx='50%' cy='50%' r='50%' fx='25%' fy='50%'>"
            + "<stop offset='0' style='stop-color:white;stop-opacity:0.5'/><stop offset='1' stop-color='navy'/></radialGradient>"
            + "<linearGradient id='edge'><stop offset='0' stop-color='red'/><stop offset='1' stop-color='blue'/></linearGradient></defs>"
            + "<rect x='1' y='1' width='38' height='18' fill='url(#spot)' stroke='url(#edge)' stroke-width='2'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeShape shape = Assert.Single(drawing!.Shapes).Shape;
        OfficeRadialGradient radial = Assert.IsType<OfficeRadialGradient>(shape.FillRadialGradient);
        Assert.IsType<OfficeLinearGradient>(shape.StrokeGradient);
        Assert.InRange(radial.Stops[0].Color.A, (byte)127, (byte)128);
        Assert.Equal(0.25D, radial.StartX);
        Assert.Equal(0.5D, radial.EndRadius);
        string exported = OfficeDrawingSvgExporter.ToSvg(drawing);
        Assert.Contains("<radialGradient", exported, StringComparison.Ordinal);
        Assert.Contains("stroke=\"url(#", exported, StringComparison.Ordinal);
        OfficeDrawingRasterRenderer.Render(drawing);
    }

    [Fact]
    public void SvgReaderResolvesUserSpacePaintServersPerTargetShape() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 40 20'><defs>"
            + "<linearGradient id='shared' gradientUnits='userSpaceOnUse' x1='0' y1='0' x2='50%' y2='0'>"
            + "<stop offset='0' stop-color='red'/><stop offset='1' stop-color='blue'/></linearGradient>"
            + "<radialGradient id='spot' gradientUnits='userSpaceOnUse' cx='30' cy='10' r='8' fx='28' fy='10'>"
            + "<stop offset='0' stop-color='white'/><stop offset='1' stop-color='navy'/></radialGradient>"
            + "</defs><rect width='10' height='20' fill='url(#shared)'/><rect x='10' width='10' height='20' fill='url(#shared)'/>"
            + "<rect x='20' width='20' height='20' fill='url(#spot)'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        Assert.Equal(3, drawing!.Shapes.Count);
        OfficeLinearGradient first = Assert.IsType<OfficeLinearGradient>(drawing.Shapes[0].Shape.FillGradient);
        OfficeLinearGradient second = Assert.IsType<OfficeLinearGradient>(drawing.Shapes[1].Shape.FillGradient);
        Assert.Equal(0D, first.StartX);
        Assert.Equal(2D, first.EndX);
        Assert.Equal(-1D, second.StartX);
        Assert.Equal(1D, second.EndX);
        OfficeRadialGradient radial = Assert.IsType<OfficeRadialGradient>(drawing.Shapes[2].Shape.FillRadialGradient);
        Assert.Equal(0.5D, radial.EndX);
        Assert.Equal(0.5D, radial.EndY);
        Assert.Equal(0.4D, radial.EndRadiusX);
        Assert.Equal(0.4D, radial.EndRadiusY);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing);
        Assert.True(raster.GetPixel(2, 10).R > raster.GetPixel(2, 10).B);
        Assert.True(raster.GetPixel(18, 10).B > raster.GetPixel(18, 10).R);
        string exported = OfficeDrawingSvgExporter.ToSvg(drawing);
        Assert.Contains("x2=\"200%\"", exported, StringComparison.Ordinal);
        Assert.Contains("x1=\"-100%\"", exported, StringComparison.Ordinal);
    }

    [Fact]
    public void SvgReaderPreservesLinearAndAffineRadialGradientTransforms() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 80 20'><defs>"
            + "<linearGradient id='turn-base' gradientTransform='rotate(90 .5 .5)' x1='0' y1='.5' x2='1' y2='.5'><stop stop-color='red'/><stop offset='1' stop-color='blue'/></linearGradient>"
            + "<linearGradient id='turn' href='#turn-base'/>"
            + "<radialGradient id='spot' gradientTransform='matrix(.5 0 0 1 .5 0)'><stop stop-color='white'/><stop offset='1' stop-color='navy'/></radialGradient>"
            + "<linearGradient id='move' gradientUnits='userSpaceOnUse' gradientTransform='translate(-10 0)' x1='40' y1='0' x2='60' y2='0'><stop stop-color='red'/><stop offset='1' stop-color='blue'/></linearGradient>"
            + "<radialGradient id='skewed' gradientTransform='skewX(20)'><stop stop-color='white'/><stop offset='1' stop-color='black'/></radialGradient>"
            + "</defs><rect width='20' height='20' fill='url(#turn)'/><rect x='20' width='20' height='20' fill='url(#spot)'/>"
            + "<rect x='40' width='20' height='20' fill='url(#move)'/><rect x='60' width='20' height='20' fill='url(#skewed)'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        Assert.Equal(4, drawing!.Shapes.Count);
        OfficeLinearGradient turned = Assert.IsType<OfficeLinearGradient>(drawing.Shapes[0].Shape.FillGradient);
        Assert.Equal(0.5D, turned.StartX, 8);
        Assert.Equal(0D, turned.StartY, 8);
        Assert.Equal(0.5D, turned.EndX, 8);
        Assert.Equal(1D, turned.EndY, 8);
        OfficeRadialGradient spot = Assert.IsType<OfficeRadialGradient>(drawing.Shapes[1].Shape.FillRadialGradient);
        Assert.Equal(0.75D, spot.EndX, 8);
        Assert.Equal(0.25D, spot.EndRadiusX, 8);
        Assert.Equal(0.5D, spot.EndRadiusY, 8);
        OfficeLinearGradient moved = Assert.IsType<OfficeLinearGradient>(drawing.Shapes[2].Shape.FillGradient);
        Assert.Equal(-0.5D, moved.StartX, 8);
        Assert.Equal(0.5D, moved.EndX, 8);
        Assert.NotEqual(OfficeTransform.Identity, Assert.IsType<OfficeRadialGradient>(drawing.Shapes[3].Shape.FillRadialGradient).CoordinateTransform);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing);
        Assert.True(raster.GetPixel(10, 2).R > raster.GetPixel(10, 2).B);
        Assert.True(raster.GetPixel(10, 18).B > raster.GetPixel(10, 18).R);
    }

    [Fact]
    public void SvgReaderMaterializesBoundedLinearAndRadialSpreadPaintServers() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 60 20'><defs>"
            + "<linearGradient id='repeat' spreadMethod='repeat' x2='.25'><stop stop-color='red'/><stop offset='1' stop-color='blue'/></linearGradient>"
            + "<linearGradient id='reflect' href='#repeat' spreadMethod='reflect'/>"
            + "<radialGradient id='radial-repeat' spreadMethod='repeat'><stop stop-color='white'/><stop offset='1' stop-color='black'/></radialGradient>"
            + "</defs><rect width='20' height='20' fill='url(#repeat)'/><rect x='20' width='20' height='20' fill='url(#reflect)'/>"
            + "<rect x='40' width='20' height='20' fill='url(#radial-repeat)'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        Assert.Equal(3, drawing!.Shapes.Count);
        OfficeLinearGradient repeat = Assert.IsType<OfficeLinearGradient>(drawing.Shapes[0].Shape.FillGradient);
        OfficeLinearGradient reflect = Assert.IsType<OfficeLinearGradient>(drawing.Shapes[1].Shape.FillGradient);
        Assert.True(repeat.Stops.Count > 4);
        Assert.True(reflect.Stops.Count > 4);
        Assert.NotNull(drawing.Shapes[2].Shape.FillRadialGradient);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing);
        Assert.True(raster.GetPixel(1, 10).R > raster.GetPixel(1, 10).B);
        Assert.True(raster.GetPixel(4, 10).B > raster.GetPixel(4, 10).R);
        Assert.True(raster.GetPixel(6, 10).R > raster.GetPixel(6, 10).B);
        Assert.True(raster.GetPixel(21, 10).R > raster.GetPixel(21, 10).B);
        Assert.True(raster.GetPixel(26, 10).B > raster.GetPixel(26, 10).R);
        Assert.True(raster.GetPixel(31, 10).R > raster.GetPixel(31, 10).B);
        string exported = OfficeDrawingSvgExporter.ToSvg(drawing);
        Assert.DoesNotContain("spreadMethod", exported, StringComparison.Ordinal);
        Assert.True(exported.Split(new[] { "<stop " }, StringSplitOptions.None).Length > 10);
    }

    [Fact]
    public void SvgReaderResolvesCurrentColorInGradientDefinitionTree() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 20 10' color='purple'><defs style='color:orange'>"
            + "<linearGradient id='paint' style='color:lime'><stop stop-color='currentColor'/><stop offset='1' color='red' style='color:blue;stop-color:currentColor'/></linearGradient>"
            + "</defs><rect width='20' height='10' fill='url(#paint)'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeLinearGradient gradient = Assert.IsType<OfficeLinearGradient>(Assert.Single(drawing!.Shapes).Shape.FillGradient);
        Assert.Equal(OfficeColor.Lime, gradient.Stops[0].Color);
        Assert.Equal(OfficeColor.Blue, gradient.Stops[gradient.Stops.Count - 1].Color);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing);
        Assert.True(raster.GetPixel(2, 5).G > raster.GetPixel(2, 5).B);
        Assert.True(raster.GetPixel(18, 5).B > raster.GetPixel(18, 5).G);
        string exported = OfficeDrawingSvgExporter.ToSvg(drawing);
        Assert.Contains("stop-color=\"#00FF00\"", exported, StringComparison.Ordinal);
        Assert.Contains("stop-color=\"#0000FF\"", exported, StringComparison.Ordinal);
    }

    [Fact]
    public void SvgReaderResolvesRgbaCurrentColorInGradientStops() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 10 10'>"
            + "<defs><linearGradient id='paint'>"
            + "<stop style='color:rgba(36,87,166,0.502);stop-color:currentColor'/>"
            + "<stop offset='1' color='rgb(10%,20%,30%)' stop-color='currentColor'/></linearGradient></defs>"
            + "<rect width='10' height='10' fill='url(#paint)'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeLinearGradient gradient = Assert.IsType<OfficeLinearGradient>(Assert.Single(drawing!.Shapes).Shape.FillGradient);
        Assert.Equal(OfficeColor.FromRgba(36, 87, 166, 128), gradient.Stops[0].Color);
        Assert.Equal(OfficeColor.FromRgb(26, 51, 76), gradient.Stops[gradient.Stops.Count - 1].Color);
    }

    [Fact]
    public void SvgReaderParsesModernSpaceSeparatedRgbColors() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 10 10'>"
            + "<rect width='10' height='10' fill='rgb(36 87 166)' stroke='rgb(10% 20% 30% / 50%)' stroke-width='1'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeShape shape = Assert.Single(drawing!.Shapes).Shape;
        Assert.Equal(OfficeColor.FromRgb(36, 87, 166), shape.FillColor);
        Assert.Equal(OfficeColor.FromRgba(26, 51, 76, 128), shape.StrokeColor);
    }

    [Fact]
    public void SvgReaderPreservesRgbaAlphaWhenExportingShapes() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 10 10'>"
            + "<rect width='10' height='10' fill='rgba(36,87,166,0.502)' stroke='rgba(10,20,30,0.25)' stroke-width='1'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);

        string exported = OfficeDrawingSvgExporter.ToSvg(drawing!);

        Assert.Contains("fill-opacity=\"0.502\"", exported, StringComparison.Ordinal);
        Assert.Contains("stroke-opacity=\"0.251\"", exported, StringComparison.Ordinal);
    }

    [Fact]
    public void SvgReaderDiagnosesUnsafeOrCyclicPaintServersAndKeepsSupportedSiblings() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 40 10'>"
            + "<defs><linearGradient id='a' href='#b'/><linearGradient id='b' href='#a'/>"
            + "<linearGradient id='duplicate'><stop stop-color='red'/></linearGradient><linearGradient id='duplicate'><stop stop-color='blue'/></linearGradient></defs>"
            + "<rect width='10' height='10' fill='url(#a)'/><rect x='10' width='10' height='10' fill='url(https://example.test/g)'/>"
            + "<rect x='20' width='10' height='10' fill='url(#duplicate)'/><rect x='30' width='10' height='10' fill='lime'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(1, unsupported);
        OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(drawing!);
        Assert.Equal(0, image.GetPixel(5, 5).A);
        Assert.Equal(0, image.GetPixel(15, 5).A);
        Assert.Equal(OfficeColor.Red, image.GetPixel(25, 5));
        Assert.Equal(OfficeColor.Lime, image.GetPixel(35, 5));
    }

    [Fact]
    public void SvgReaderReadsStopsAgainAfterTheirVariablesAreResolved() {
        const string svg = """
            <svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 20 10'><style>rect{stroke:none}</style>
            <rect width='10' height='10' style='fill:url(#a)'/>
            <defs><linearGradient id='base'><stop style='--ink:red;stop-color:var(--ink)'/><stop offset='1' stop-color='blue'/></linearGradient>
            <linearGradient id='a' href='#base'/><linearGradient id='b' href='#base'/></defs>
            <rect x='10' width='10' height='10' style='fill:url(#b)'/></svg>
            """;

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out _));

        OfficeLinearGradient gradient = Assert.IsType<OfficeLinearGradient>(drawing!.Shapes[1].Shape.FillGradient);
        Assert.Equal(OfficeColor.Red, gradient.Stops[0].Color);
    }

    [Theory]
    [Trait("Category", "Performance")]
    [InlineData(false)]
    [InlineData(true)]
    public void SvgReaderReadsASharedGradientTransformOnce(bool inherited) {
        // The transform has more functions than the reader accepts, and each reading of it allocates. Reading it for every shape would multiply that.
        const int shapeCount = 512;
        long plain = Read(functions: 1), extended = Read(functions: 512);
#if NET
        long once = Read(functions: 512, shapes: 1) - Read(functions: 1, shapes: 1);
        Assert.True(extended - plain < once * 8, $"The transform took {extended - plain:N0} bytes for {shapeCount} shapes and {once:N0} for one.");
#endif

        long Read(int functions, int shapes = shapeCount) {
            var svg = new StringBuilder("<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 512 1'><defs><linearGradient id='shared' gradientTransform='")
                .Append(string.Join(" ", Enumerable.Repeat("translate(0 0)", functions)))
                .Append("'><stop stop-color='red'/><stop offset='1' stop-color='blue'/></linearGradient>");
            for (int index = 0; inherited && index < shapes; index++) svg.Append("<linearGradient id='child-").Append(index).Append("' href='#shared'/>");
            svg.Append("</defs>");
            for (int index = 0; index < shapes; index++) {
                svg.Append("<rect x='").Append(index).Append("' width='1' height='1' fill='url(#").Append(inherited ? "child-" + index : "shared").Append(")'/>");
            }
            byte[] bytes = Encoding.UTF8.GetBytes(svg.Append("</svg>").ToString());
            long before = Allocated();
            Assert.True(OfficeSvgDrawingReader.TryRead(bytes, null, out OfficeDrawing? drawing, out int unsupported));
            long allocated = Allocated() - before;
            Assert.Equal(0, unsupported);
            Assert.Equal(shapes, drawing!.Shapes.Count);
            Assert.All(drawing.Shapes, shape => Assert.NotNull(shape.Shape.FillGradient));
            return allocated;
        }

        static long Allocated() =>
#if NET
            GC.GetAllocatedBytesForCurrentThread();
#else
            0;
#endif
    }

    [Fact]
    public void SvgReaderRejectsDocumentsWithDoctypeOrExternalEntities() {
        const string svg = "<!DOCTYPE svg [<!ENTITY xxe SYSTEM 'file:///secret.txt'>]><svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 10 10'><text>&xxe;</text></svg>";

        Assert.False(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), out OfficeDrawing? drawing));
        Assert.Null(drawing);
    }

    [Fact]
    public void SvgReaderPreservesInteractiveLinksAsNonPaintingDrawingRegions() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 40 20'>"
            + "<a href='https://example.test/details' aria-label='Details'><rect x='5' y='4' width='20' height='8' fill='red'/></a></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeDrawingLink link = Assert.Single(drawing!.Elements.OfType<OfficeDrawingLink>());
        Assert.Equal("https://example.test/details", link.Uri);
        Assert.Equal("Details", link.AltText);
        Assert.Equal(5D, link.X, 3);
        Assert.Equal(4D, link.Y, 3);
        Assert.Equal(20D, link.Width, 3);
        Assert.Equal(8D, link.Height, 3);

        string exported = OfficeDrawingSvgExporter.ToSvg(drawing);
        Assert.Contains("href=\"https://example.test/details\"", exported, StringComparison.Ordinal);
        Assert.Contains("pointer-events=\"all\"", exported, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("JaVaScRiPt:alert(1)")]
    [InlineData("java&#x9;script:alert(1)")]
    [InlineData("vbscript:alert(1)")]
    [InlineData("data:text/html,hello")]
    [InlineData("file:///private/document.txt")]
    public void SvgReaderDropsUnsafeInteractiveTargetsButKeepsPaintedContent(string href) {
        string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 40 20'>"
            + "<a href='" + href + "'><rect x='5' y='4' width='20' height='8' fill='red'/></a></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(1, unsupported);
        Assert.Empty(drawing!.Elements.OfType<OfficeDrawingLink>());
        Assert.Equal(OfficeColor.Red, OfficeDrawingRasterRenderer.Render(drawing).GetPixel(10, 7));
        Assert.DoesNotContain("<a", OfficeDrawingSvgExporter.ToSvg(drawing), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("#details")]
    [InlineData("guide.html")]
    [InlineData("mailto:help@example.test")]
    [InlineData("tel:+15551234567")]
    public void SvgReaderRetainsSafeLocalMailAndTelephoneTargets(string href) {
        string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 40 20'>"
            + "<a href='" + href + "'><rect x='5' y='4' width='20' height='8'/></a></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.Equal(0, unsupported);
        Assert.Equal(href, Assert.Single(drawing!.Elements.OfType<OfficeDrawingLink>()).Uri);
        Assert.Contains("href=\"" + href + "\"", OfficeDrawingSvgExporter.ToSvg(drawing), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("javascript:alert(1)")]
    [InlineData("data:text/html,hello")]
    [InlineData("file:///private/document.txt")]
    public void DrawingRejectsUnsafeLinksAddedDirectly(string href) {
        var drawing = new OfficeDrawing(40, 20);
        Assert.Throws<ArgumentException>(() => drawing.AddHyperlink(href, 0, 0, 10, 10));
    }

    [Fact]
    public void SvgReaderPreservesBoundedEmbeddedRasterImages() {
        byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(2, 1, OfficeColor.Red));
        string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 40 20'>"
            + "<image x='5' y='4' width='20' height='14' preserveAspectRatio='xMidYMid meet' href='data:image/png;base64,"
            + Convert.ToBase64String(png) + "'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing!);
        Assert.Equal(OfficeColor.Red, raster.GetPixel(10, 9));
        Assert.Equal(OfficeColor.Transparent, raster.GetPixel(10, 4));
        Assert.Contains("data:image/png;base64,", OfficeDrawingSvgExporter.ToSvg(drawing), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("<line id='guide' x1='2' y1='10' x2='38' y2='10'/>")]
    [InlineData("<polyline id='guide' points='2,10 20,2 38,10'/>")]
    [InlineData("<rect id='guide' x='4' y='4' width='32' height='12'/>")]
    [InlineData("<circle id='guide' cx='20' cy='10' r='8'/>")]
    public void SvgReaderPlacesTextPathsOnBasicShapeReferences(string guide) {
        string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 40 20'><defs>"
            + guide + "</defs><text font-size='5'><textPath href='#guide'>AB</textPath></text></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        string exported = OfficeDrawingSvgExporter.ToSvg(drawing!);
        Assert.Contains(">A</text>", exported, StringComparison.Ordinal);
        Assert.Contains(">B</text>", exported, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("dy='0.5em'", 10D, 30D)]
    [InlineData("dy='1ex'", 10D, 30D)]
    [InlineData("dx='1.5em' dy='-.5em'", 40D, 10D)]
    [InlineData("dx='3pt'", 14D, 20D)]
    public void SvgReaderResolvesTextOffsetsAgainstTheFontSize(string offsets, double expectedX, double expectedY) {
        string svg = "<svg xmlns='http://www.w3.org/2000/svg' width='200' height='100' viewBox='0 0 200 100'>"
            + "<g font-size='20'><text x='10' y='20' " + offsets + ">Axis</text></g></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.Equal(0, unsupported);
        XElement text = Assert.Single(XDocument.Parse(OfficeDrawingSvgExporter.ToSvg(drawing!)).Descendants(), element => element.Name.LocalName == "text");
        Assert.Equal(expectedX, double.Parse(text.Attribute("x")!.Value, CultureInfo.InvariantCulture), 3);
        Assert.Equal(expectedY, double.Parse(text.Attribute("y")!.Value, CultureInfo.InvariantCulture), 3);
    }

    [Fact]
    public void SvgReaderAppliesPerCharacterTextCoordinatesOffsetsAndRotations() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 80 40'>"
            + "<text x='5 20 40' y='15 20 25' dx='1 2 3' dy='0 1 2' rotate='0 30 60' font-size='10'>ABC</text></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.NotNull(drawing);
        Assert.Equal(0, unsupported);
        string exported = OfficeDrawingSvgExporter.ToSvg(drawing!);
        Assert.Contains("x=\"6\"", exported, StringComparison.Ordinal);
        Assert.Contains("y=\"15\"", exported, StringComparison.Ordinal);
        Assert.Contains(">A</text>", exported, StringComparison.Ordinal);
        Assert.Contains(">B</text>", exported, StringComparison.Ordinal);
        Assert.Contains(">C</text>", exported, StringComparison.Ordinal);
        OfficeDrawingEffectGroup[] rotated = SvgTestScene.Content(drawing!).Elements.OfType<OfficeDrawingEffectGroup>().ToArray();
        Assert.Equal(2, rotated.Length);
        Assert.Equal(Math.Cos(Math.PI / 6D), rotated[0].Transform.M11, 6);
        Assert.Equal(Math.Cos(Math.PI / 3D), rotated[1].Transform.M11, 6);
    }

    [Fact]
    public void SvgReaderConsumesAncestorPositionListsAcrossNestedTspans() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 100 30'>"
            + "<text x='5 25 45' y='15' font-size='10'><tspan>A</tspan><tspan x='70'>B</tspan>C</text></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.Equal(0, unsupported);
        string exported = OfficeDrawingSvgExporter.ToSvg(drawing!);
        Assert.Contains("x=\"5\"", exported, StringComparison.Ordinal);
        Assert.Contains("x=\"70\"", exported, StringComparison.Ordinal);
        Assert.Contains("x=\"45\"", exported, StringComparison.Ordinal);
    }

    [Fact]
    public void SvgReaderResolvesLegacyTrefTextThroughTheBoundedReferenceRegistry() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 80 24'>"
            + "<defs><text id='label'>Referenced label</text></defs>"
            + "<text x='4' y='16' font-size='10'><tref href='#label'/></text></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.Equal(0, unsupported);
        OfficeDrawingText text = Assert.Single(SvgTestScene.Content(drawing!).Elements.OfType<OfficeDrawingText>());
        Assert.Equal("Referenced label", text.Text);
    }

    [Fact]
    public void SvgReaderPreservesExactStrokeDashPhaseAndMiterLimit() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 100 30'>"
            + "<path d='M5 20 L45 5 L95 20' fill='none' stroke='black' stroke-width='2' "
            + "stroke-dasharray='9 3 1' stroke-dashoffset='-2.5' stroke-linejoin='miter' stroke-miterlimit='7.5'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.Equal(0, unsupported);
        OfficeShape shape = Assert.Single(drawing!.Shapes).Shape;
        Assert.Equal(new[] { 9D, 3D, 1D }, shape.StrokeDashArray);
        Assert.Equal(-2.5D, shape.StrokeDashOffset);
        Assert.Equal(7.5D, shape.StrokeMiterLimit);

        string exported = OfficeDrawingSvgExporter.ToSvg(drawing);
        Assert.Contains("stroke-dasharray=\"9 3 1\"", exported, StringComparison.Ordinal);
        Assert.Contains("stroke-dashoffset=\"-2.5\"", exported, StringComparison.Ordinal);
        Assert.Contains("stroke-miterlimit=\"7.5\"", exported, StringComparison.Ordinal);
    }

    [Fact]
    public void SvgReaderResolvesPercentageStrokeDashesAgainstTheNormalizedViewportDiagonal() {
        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 100 100'>"
            + "<line x1='10' y1='50' x2='90' y2='50' stroke='black' stroke-dasharray='10% 5%' stroke-dashoffset='2.5%'/></svg>";

        Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg), null, out OfficeDrawing? drawing, out int unsupported));
        Assert.Equal(0, unsupported);
        OfficeShape shape = Assert.Single(drawing!.Shapes).Shape;
        Assert.Equal(new[] { 10D, 5D }, shape.StrokeDashArray);
        Assert.Equal(2.5D, shape.StrokeDashOffset, 6);
    }
}

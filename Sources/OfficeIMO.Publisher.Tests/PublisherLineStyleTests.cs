using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Publisher.Pdf;

namespace OfficeIMO.Publisher.Tests;

public sealed class PublisherLineStyleTests {
    private static readonly OfficeColor Ink = OfficeColor.FromRgb(204, 32, 64);

    [Theory]
    [InlineData(0x00080000U, 0x10000U)]
    [InlineData(0x00080008U, 0U)]
    [InlineData(0x00080008U, 0x10000U)]
    public void Native_line_markers_report_the_omitted_shadow_silhouette(uint lineFlags, uint opacity) {
        PublisherDocument publication = Load(new Dictionary<ushort, uint> {
            [0x01FF] = lineFlags, [0x01C1] = opacity, [0x01D1] = 1,
            [0x023F] = 0x00020002, [0x0201] = 0x0000FF00, [0x0205] = 127000
        });
        Assert.NotNull(Artwork(publication).Shadow);
        Assert.NotNull(Artwork(publication).StrokeEndMarker);
        Assert.Contains(publication.ReadReport.Diagnostics, item => item.Code == "PUB_LINE_MARKER_SHADOW_OMITTED"
            && item.LossKind == OfficeConversionLossKind.Omission && item.Location == "Contents/object/293");
        OfficeConversionReport pdfReport = null!;
        publication.ToPdf(new() { OnReport = r => pdfReport = r }).Dispose();
        Assert.All(publication.ReadReport.Diagnostics, source => Assert.Contains(pdfReport.Diagnostics, item => item.Code == source.Code));
    }

    [Fact]
    public void Shadow_only_native_line_keeps_its_caps_joins_miter_and_fidelity_reports() {
        PublisherDocument publication = Load(new Dictionary<ushort, uint> {
            [0x01FF] = 0x00080000, [0x023F] = 0x00020002, [0x0201] = 0x0000FF00,
            [0x0205] = 127000, [0x01D7] = 1, [0x01D6] = 1, [0x01CC] = 0x00044000,
            [0x01CE] = 6
        });
        OfficeShape shape = Artwork(publication);
        Assert.Null(shape.StrokeColor); Assert.NotNull(shape.Shadow);
        Assert.Equal(OfficeStrokeLineCap.Square, shape.StrokeLineCap);
        Assert.Equal(OfficeStrokeLineJoin.Miter, shape.StrokeLineJoin);
        Assert.Equal(4.25, shape.StrokeMiterLimit);
        Assert.Contains(publication.ReadReport.Diagnostics, d => d.Code == "PUB_LINE_DASH_APPROXIMATED");
        Assert.Contains("stroke-miterlimit=\"4.25\"", publication.ToSvg(0));
    }

    [Theory]
    [InlineData(0U, 0U, OfficeStrokeLineCap.Round, OfficeStrokeLineJoin.Bevel)]
    [InlineData(1U, 1U, OfficeStrokeLineCap.Square, OfficeStrokeLineJoin.Miter)]
    [InlineData(2U, 2U, OfficeStrokeLineCap.Butt, OfficeStrokeLineJoin.Round)]
    public void Native_caps_joins_and_miter_limits_survive_scene_and_svg_projection(uint cap, uint join,
        OfficeStrokeLineCap expectedCap, OfficeStrokeLineJoin expectedJoin) {
        PublisherDocument publication = Load(new Dictionary<ushort, uint> {
            [0x01D7] = cap, [0x01D6] = join, [0x01CC] = 0x00044000
        }, shapeType: 5);
        OfficeShape shape = Artwork(publication);
        Assert.Equal(expectedCap, shape.StrokeLineCap);
        Assert.Equal(expectedJoin, shape.StrokeLineJoin);
        Assert.Equal(4.25, shape.StrokeMiterLimit);
        Assert.Contains("stroke-miterlimit=\"4.25\"", publication.ToSvg(0));
        Assert.Equal(publication.ToSvg(0), publication.Pages[0].CreateDrawing().Clone().ToSvg());
    }

    [Fact]
    public void Missing_native_line_details_use_flat_caps_round_joins_and_no_markers() {
        OfficeShape shape = Artwork(Load(new Dictionary<ushort, uint>()));
        Assert.Equal(OfficeStrokeLineCap.Butt, shape.StrokeLineCap);
        Assert.Equal(OfficeStrokeLineJoin.Round, shape.StrokeLineJoin);
        Assert.Equal(8, shape.StrokeMiterLimit);
        Assert.Null(shape.StrokeStartMarker); Assert.Null(shape.StrokeEndMarker);
    }

    [Theory]
    [InlineData(5U, OfficeStrokeDashStyle.Dot, new double[] { 10, 30 })]
    [InlineData(6U, OfficeStrokeDashStyle.Dash, new double[] { 40, 30 })]
    [InlineData(8U, OfficeStrokeDashStyle.DashDot, new double[] { 40, 30, 10, 30 })]
    [InlineData(10U, OfficeStrokeDashStyle.DashDotDot, new double[] { 80, 30, 10, 30, 10, 30 })]
    public void Native_dash_vocabulary_preserves_dot_dash_order_and_relative_spacing(uint value, OfficeStrokeDashStyle expected, double[] pattern) {
        PublisherDocument publication = Load(new Dictionary<ushort, uint> { [0x01CE] = value });
        Assert.Equal(expected, Artwork(publication).StrokeDashStyle);
        Assert.Equal(pattern, Artwork(publication).StrokeDashArray);
    }

    [Theory]
    [InlineData(1U, OfficeLineMarkerKind.Triangle)]
    [InlineData(2U, OfficeLineMarkerKind.Stealth)]
    [InlineData(3U, OfficeLineMarkerKind.Diamond)]
    [InlineData(4U, OfficeLineMarkerKind.Oval)]
    [InlineData(5U, OfficeLineMarkerKind.Arrow)]
    public void Native_marker_kinds_and_relative_sizes_reach_svg_and_pdf_with_fidelity_evidence(uint nativeKind, OfficeLineMarkerKind kind) {
        PublisherDocument publication = Load(new Dictionary<ushort, uint> {
            [0x01D0] = nativeKind, [0x01D1] = nativeKind,
            [0x01D2] = 0, [0x01D3] = 0, [0x01D4] = 2, [0x01D5] = 2
        });
        OfficeShape shape = Artwork(publication);
        Assert.Equal(kind, shape.StrokeStartMarker!.Kind); Assert.Equal(kind, shape.StrokeEndMarker!.Kind);
        Assert.Equal(30, shape.StrokeStartMarker.Width); Assert.Equal(40, shape.StrokeStartMarker.Length);
        Assert.Equal(60, shape.StrokeEndMarker.Width); Assert.Equal(80, shape.StrokeEndMarker.Length);
        string svg = publication.ToSvg(0);
        Assert.Equal(svg, publication.Pages[0].CreateDrawing().Clone().ToSvg());
        Assert.Contains(publication.ReadReport.Diagnostics, item => item.Code == "PUB_LINE_MARKER_APPROXIMATED"
            && item.LossKind == OfficeConversionLossKind.Approximation && item.Location == "Contents/object/293");
        OfficeConversionReport resultReport = null!;
        var result = publication.ToPdf(new() { OnReport = r => resultReport = r });
        OfficeShape[] painted = PublisherNativeTests.Elements(PdfDocument.Load(new System.IO.MemoryStream(result.ToBytes())).Pages[0].ToDrawing())
            .OfType<OfficeDrawingShape>().Select(item => item.Shape).ToArray();
        if (kind == OfficeLineMarkerKind.Arrow) {
            Assert.Equal(3, painted.Count(item => item.StrokeColor == Ink));
            Assert.DoesNotContain(painted, item => item.FillColor == Ink);
            Assert.Contains("<polyline", svg);
        } else {
            Assert.Equal(2, painted.Count(item => item.FillColor == Ink));
        }
        Assert.All(publication.ReadReport.Diagnostics, source => Assert.Contains(resultReport.Diagnostics, item => item.Code == source.Code));
    }

    [Fact]
    public void Unsupported_line_details_are_reported_and_invisible_strokes_do_not_create_marker_losses() {
        var values = new Dictionary<ushort, uint> {
            [0x01D0] = 99, [0x01D1] = 1, [0x01D4] = 99,
            [0x01D6] = 99, [0x01D7] = 99, [0x01CC] = 0,
            [0x01CD] = 2
        };
        PublisherDocument publication = Load(values);
        Assert.Null(Artwork(publication).StrokeStartMarker);
        Assert.Equal(45, Artwork(publication).StrokeEndMarker!.Width);
        Assert.Contains(publication.ReadReport.Diagnostics, item => item.Code == "PUB_LINE_MARKER_UNSUPPORTED");
        Assert.Contains(publication.ReadReport.Diagnostics, item => item.Code == "PUB_LINE_STYLE_APPROXIMATED");
        Assert.Contains(publication.ReadReport.Diagnostics, item => item.Code == "PUB_LINE_DETAIL_UNASSESSED");
        values[0x01FF] = 0x00080000;
        PublisherDocument hiddenStroke = Load(values);
        Assert.DoesNotContain(hiddenStroke.ReadReport.Diagnostics, item => item.Code.StartsWith("PUB_LINE_"));
        values[0x01FF] = 0x00080008;
        values[0x01C1] = 0;
        PublisherDocument transparentStroke = Load(values);
        Assert.DoesNotContain(transparentStroke.ReadReport.Diagnostics, item => item.Code.StartsWith("PUB_LINE_"));
        Assert.NotNull(Artwork(transparentStroke).StrokeEndMarker);
        values[0x023F] = 0x00020002; values[0x0204] = 0;
        PublisherDocument transparentShadow = Load(values);
        Assert.DoesNotContain(transparentShadow.ReadReport.Diagnostics, item => item.Code.StartsWith("PUB_LINE_"));
    }

    [Fact]
    public void Reserved_markers_are_ignored_and_closed_geometries_report_unsupported_decorations() {
        PublisherDocument reserved = Load(new Dictionary<ushort, uint> { [0x01D0] = 6, [0x01D1] = 7 });
        Assert.Null(Artwork(reserved).StrokeStartMarker); Assert.Null(Artwork(reserved).StrokeEndMarker);
        Assert.DoesNotContain(reserved.ReadReport.Diagnostics, item => item.Code == "PUB_LINE_MARKER_APPROXIMATED");
        PublisherDocument rectangle = Load(new Dictionary<ushort, uint> { [0x01D0] = 1 }, shapeType: 1);
        Assert.Null(Artwork(rectangle).StrokeStartMarker);
        Assert.Contains(rectangle.ReadReport.Diagnostics, item => item.Code == "PUB_LINE_MARKER_GEOMETRY_UNSUPPORTED"
            && item.LossKind == OfficeConversionLossKind.Omission);
    }

    private static PublisherDocument Load(Dictionary<ushort, uint> values, int shapeType = 20) => PublisherDocument.Load(Mutate(values, shapeType));
    private static OfficeShape Artwork(PublisherDocument publication) => PublisherNativeTests.Elements(publication.Pages[0].CreateDrawing())
        .OfType<OfficeDrawingShape>().Single(item => item.SourceElementIds?.Contains("publisher-object-293") == true).Shape;

    internal static byte[] Mutate(Dictionary<ushort, uint> values, int shapeType = 20) {
        var properties = new Dictionary<ushort, uint>(values) {
            [0x0181] = 0, [0x01BF] = 0x00100000, [0x01C0] = 0x004020CC,
            [0x01CB] = 127000
        };
        if (!properties.ContainsKey(0x01FF)) properties[0x01FF] = 0x00080008;
        return PublisherDrawingFixture.Mutate(properties, shapeType);
    }
}

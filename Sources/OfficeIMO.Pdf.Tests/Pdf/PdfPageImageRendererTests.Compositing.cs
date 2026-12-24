using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfPageImageRendererTests {
    [Theory]
    [InlineData("false")]
    [InlineData("true")]
    public void RenderPages_CompositesTransparencyGroupThroughInvocationBlendAndOpacity(string isolated) {
        // The group's own Normal state resets blending only inside the group; the completed group
        // still multiplies onto the red backdrop at 80% opacity: 0.2 * 1 at 0.8 over 1 gives 0.36.
        string form = BuildStreamObject(5,
            "<< /Type /XObject /Subtype /Form /BBox [0 0 240 200] /Group << /S /Transparency /I " + isolated +
            " /K false /CS /DeviceRGB >> /Resources << /ExtGState << /GS0 7 0 R >> >>",
            "/GS0 gs 0.2 g 0 0 120 200 re f");
        byte[] pdf = BuildSingleStreamPdf("1 0 0 rg 0 0 240 200 re f /GS1 gs /Fm0 Do",
            "<< /ExtGState << /GS1 6 0 R >> /XObject << /Fm0 5 0 R >> >>", form,
            "6 0 obj\n<< /Type /ExtGState /BM /Multiply /ca 0.8 /CA 0.8 >>\nendobj",
            "7 0 obj\n<< /Type /ExtGState /BM /Normal /ca 1 /CA 1 >>\nendobj");

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeRasterImage raster = OfficeRasterImageDecoder.Decode(result.Bytes!);

        OfficeColor grouped = raster.GetPixel(60, 100);
        Assert.InRange(grouped.R, 90, 94);
        Assert.Equal(0, grouped.G);
        Assert.Equal(0, grouped.B);
        Assert.Equal(OfficeColor.FromRgb(255, 0, 0), raster.GetPixel(180, 100));
    }

    [Theory]
    [InlineData("/K true")]
    [InlineData("/I true /CS /DeviceCMYK")]
    [InlineData("/I false")]
    public void RenderPages_AppliesOpacityOnceToAGroupWhoseMembersOverlap(string group) {
        // Red, then blue over part of it, both opaque: at half opacity the group shows no red under the blue.
        // The Multiply state that the resources declare is never selected.
        string form = BuildStreamObject(5,
            "<< /Type /XObject /Subtype /Form /BBox [0 0 240 200] /Group << /S /Transparency " + group +
            " >> /Resources << /ExtGState << /Unused << /BM /Multiply >> >> >>",
            "1 0 0 rg 0 0 160 200 re f 0 0 1 rg 80 0 160 200 re f");
        byte[] pdf = BuildSingleStreamPdf("/GS1 gs /Fm0 Do",
            "<< /ExtGState << /GS1 << /ca 0.5 >> >> /XObject << /Fm0 5 0 R >> >>", form);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeRasterImage raster = OfficeRasterImageDecoder.Decode(result.Bytes!);

        OfficeColor overlap = raster.GetPixel(120, 100);
        Assert.InRange(overlap.R, 126, 129);
        Assert.InRange(overlap.G, 126, 129);
        Assert.Equal(255, overlap.B);
    }

    [Theory]
    [InlineData("page-state")]
    [InlineData("type3-glyph-state")]
    [InlineData("type3-font-in-state")]
    public void RenderPages_MultipliesNonIsolatedGroupMemberOntoPageBackdrop(string memberState) {
        // A member of a non-isolated group multiplies blue onto the red page backdrop, giving black;
        // the group then covers the backdrop at 80% opacity: 0.2 * red. The Multiply state comes from
        // the page resources the Form inherits, or from a Type3 glyph's own resources.
        string formResources, formContent;
        var objects = new List<string> {
            "6 0 obj\n<< /Type /ExtGState /ca 0.8 /CA 0.8 >>\nendobj",
            "7 0 obj\n<< /Type /ExtGState /BM /Multiply >>\nendobj"
        };
        if (memberState == "page-state") {
            formResources = string.Empty;
            formContent = "/GS2 gs 0 0 1 rg 0 0 120 200 re f";
        } else {
            bool fontInState = memberState == "type3-font-in-state";
            formResources = fontInState ? " /Resources << /ExtGState << /GF << /Font [8 0 R 200] >> >> >>" : " /Resources << /Font << /T3 8 0 R >> >>";
            formContent = "BT " + (fontInState ? "/GF gs" : "/T3 200 Tf") + " 0 0 Td (A) Tj ET";
            objects.Add("8 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 600 1000] /FontMatrix [0.001 0 0 0.001 0 0]" +
                " /CharProcs << /A 9 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [600]" +
                " /Resources << /ExtGState << /GM 7 0 R >> >> >>\nendobj");
            objects.Add(BuildStreamObject(9, "<<", "600 0 d0 /GM gs 0 0 1 rg 0 0 600 1000 re f"));
        }
        objects.Insert(0, BuildStreamObject(5,
            "<< /Type /XObject /Subtype /Form /BBox [0 0 240 200] /Group << /S /Transparency /I false /K false >>" + formResources,
            formContent));
        byte[] pdf = BuildSingleStreamPdf("1 0 0 rg 0 0 240 200 re f /GS1 gs /Fm0 Do",
            "<< /ExtGState << /GS1 6 0 R /GS2 7 0 R >> /XObject << /Fm0 5 0 R >> >>", objects.ToArray());

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeRasterImage raster = OfficeRasterImageDecoder.Decode(result.Bytes!);

        OfficeColor member = raster.GetPixel(60, 100);
        Assert.InRange(member.R, 49, 53);
        Assert.Equal(0, member.G);
        Assert.Equal(0, member.B);
        Assert.Equal(OfficeColor.FromRgb(255, 0, 0), raster.GetPixel(180, 100));
    }

    [Theory]
    // Multiply then Screen, and the group itself multiplies onto the backdrop.
    [InlineData("/I false", "/MM", "/M", "/S", 51, 56, 77, 255, 113, 77)]
    // Only the upper of two translucent elements remains where they overlap.
    [InlineData("/I true /K true", "/N", "/H", "/H", 128, 140, 191, 255, 166, 64)]
    // Each element multiplies the group's initial backdrop, never the element below it.
    [InlineData("/I false /K true", "/O8", "/HM", "/HM", 153, 107, 128, 255, 117, 77)]
    public void RenderPages_CompositesGroupElementsWithTheBackdropTheGroupDefines(string group, string groupState,
        string lowerState, string upperState, int lowerR, int lowerG, int lowerB, int overlapR, int overlapG, int overlapB) {
        // The expected values follow ISO 32000-2, 11.4.4 to 11.4.6, for (0 .6 1) under (1 .8 0) on (1 .5 .5).
        const string states = "/ExtGState << /N << /ca 1 >> /M << /BM /Multiply >> /S << /BM /Screen >> /H << /ca .5 >>" +
            " /HM << /ca .5 /BM /Multiply >> /O8 << /ca .8 >> /MM << /ca .8 /BM /Multiply >> >>";
        byte[] pdf = BuildSingleStreamPdf("1 .5 .5 rg 0 0 240 200 re f " + groupState + " gs /Fm0 Do",
            "<< " + states + " /XObject << /Fm0 5 0 R >> >>",
            BuildStreamObject(5, "<< /Type /XObject /Subtype /Form /BBox [0 0 240 200] /Group << /S /Transparency " + group +
                " >> /Resources << " + states + " >>",
                lowerState + " gs 0 .6 1 rg 0 0 120 200 re f " + upperState + " gs 1 .8 0 rg 60 0 120 200 re f"));

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeRasterImage raster = OfficeRasterImageDecoder.Decode(result.Bytes!);

        AssertNear(raster.GetPixel(raster.Width / 8, raster.Height / 2), lowerR, lowerG, lowerB);
        AssertNear(raster.GetPixel(raster.Width * 3 / 8, raster.Height / 2), overlapR, overlapG, overlapB);
        Assert.Empty(result.CapabilityDiagnostics);
        // SVG has neither kind of group.
        Assert.Contains(PdfDocument.Load(pdf).ToImages(new PdfImageExportOptions { Format = OfficeImageExportFormat.Svg })
            .Single().Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Approximation);

        static void AssertNear(OfficeColor actual, int r, int g, int b) => Assert.True(
            Math.Abs(actual.R - r) <= 2 && Math.Abs(actual.G - g) <= 2 && Math.Abs(actual.B - b) <= 2,
            $"({actual.R},{actual.G},{actual.B}) is not ({r},{g},{b}).");
    }

    [Theory]
    // A mask or an opacity of zero hides the member, and what it covers is still knocked out.
    [InlineData("/Im0 Do", "80", 255, 166, 64)]
    [InlineData("/Im0 Do", "00", 255, 128, 128)]
    [InlineData("/Z gs /Fm1 Do", "80", 255, 128, 128)]
    // The translucency is in the graphics state of the pattern's cell.
    [InlineData("/Pattern cs /P0 scn 120 0 120 200 re f", "80", 255, 166, 64)]
    public void RenderPages_KnocksOutTheWholeAreaOfAMaskedOrTransparentMember(string member, string mask, int r, int g, int b) {
        byte[] pdf = BuildSingleStreamPdf("1 .5 .5 rg 0 0 240 200 re f /Fm0 Do", "<< /XObject << /Fm0 5 0 R >> >>",
            BuildStreamObject(5, "<< /Type /XObject /Subtype /Form /BBox [0 0 240 200] /Group << /S /Transparency /I true /K true >>" +
                " /Resources << /ExtGState << /Z << /ca 0 >> >> /XObject << /Im0 6 0 R /Fm1 8 0 R >> /Pattern << /P0 9 0 R >> >>",
                "0 .6 1 rg 0 0 240 200 re f q 120 0 0 200 120 0 cm " + (member[1] == 'I' ? member : "") + " Q " + (member[1] == 'I' ? "" : member)),
            BuildStreamObject(6, "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /ASCIIHexDecode /SMask 7 0 R", "FFCC00>"),
            BuildStreamObject(7, "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /ASCIIHexDecode", mask + ">"),
            BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 240 200] /Group << /S /Transparency /I true >>", "1 .8 0 rg 120 0 120 200 re f"),
            BuildStreamObject(9, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 40 40] /XStep 40 /YStep 40" +
                " /Resources << /ExtGState << /H << /ca .5 >> >> >>", "/H gs 1 .8 0 rg 0 0 40 40 re f"));

        OfficeRasterImage raster = OfficeRasterImageDecoder.Decode(Assert.Single(PdfPageImageRenderer.RenderPages(pdf)).Bytes!);

        OfficeColor left = raster.GetPixel(raster.Width / 4, raster.Height / 2), right = raster.GetPixel(raster.Width * 3 / 4, raster.Height / 2);
        Assert.Equal((0, 153, 255), (left.R, left.G, left.B));
        Assert.True(Math.Abs(right.R - r) <= 2 && Math.Abs(right.G - g) <= 2 && Math.Abs(right.B - b) <= 2, $"({right.R},{right.G},{right.B})");
    }

    [Fact]
    public void RenderPages_PaintsDeeplyNestedKnockoutGroupsInsteadOfExceedingTheWorkLimit() {
        const int depth = 60;
        const string state = "/ExtGState << /H << /ca .5 /BM /Multiply >> >>";
        string[] forms = Enumerable.Range(5, depth).Select(number => {
            bool last = number == depth + 4;
            return BuildStreamObject(number, "<< /Type /XObject /Subtype /Form /BBox [0 0 240 200] /Group << /S /Transparency /K true >> /Resources << " +
                state + (last ? "" : " /XObject << /Fm0 " + (number + 1) + " 0 R >>") + " >>",
                "/H gs 0 .6 1 rg 0 0 120 200 re f " + (last ? "1 .8 0 rg 60 0 120 200 re f" : "/Fm0 Do"));
        }).ToArray();
        byte[] pdf = BuildSingleStreamPdf("1 .5 .5 rg 0 0 240 200 re f /H gs /Fm0 Do", "<< " + state + " /XObject << /Fm0 5 0 R >> >>", forms);

        Assert.NotNull(Assert.Single(PdfPageImageRenderer.RenderPages(pdf, options: new PdfImageExportOptions { Scale = 0.1D })).Bytes);
    }

    [Fact]
    public void RenderPage_KeepsTheRotationOfAnImageMatrixWrittenWithFewDigits() {
        // A 30 by 40 point image rotated by 10 degrees with coefficients written to three decimals:
        // its axes are orthogonal only relative to its size, not within an absolute 0.001.
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(new byte[] { 255, 0, 0, 0, 0, 255 }),
            colorSpace: "/DeviceRGB",
            imageWidth: 2,
            contentStream: "q 29.544 5.209 -6.946 39.392 100 80 cm /Im1 Do Q");

        OfficeDrawingImage image = Assert.Single(PdfPageImageRenderer.RenderPage(pdf).Images);

        Assert.InRange(image.Projection.RotationDegrees, -10.1D, -9.9D);
    }
}

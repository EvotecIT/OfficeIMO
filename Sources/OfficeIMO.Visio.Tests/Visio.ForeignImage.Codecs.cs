using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Tests;

public partial class VisioForeignImageRenderingTests {
    // Independent two-frame 16x16 WebP from the shared Drawing codec fixture.
    private const string AnimatedWebp = "UklGRogAAABXRUJQVlA4WAoAAAACAAAADwAADwAAQU5JTQYAAAAAAAAAAABBTk1GKgAAAAAAAAAAAA8AAA8AAGQAAAJWUDhMEQAAAC8PwAMAB1CoohSv/4GI6H8AAEFOTUYqAAAAAAAAAAAADwAADwAAZAAAAFZQOEwRAAAALw/AAwAHUKjiFaX/gYjofwAA";

    // Valid 16x16 TIFF with LZMA compression, which needs a caller codec; also shared with the Drawing codec fixture.
    private const string CallerCodecTiff = "SUkqAFAAAAD9N3pYWgAAAP8S2UECAQMBACEBFnkgxO7gAv8ADV0Af4A8Fz4mR/wBtzwgAAAAAAAAASGABgAAAADtKJuoAAr8AgAAAAAAWVoKAAABAwABAAAAEAAAAAEBAwABAAAAEAAAAAIBAwADAAAAzgAAAAMBAwABAAAAbYgAAAYBAwABAAAAAgAAABEBBAABAAAACAAAABUBAwABAAAAAwAAABYBAwABAAAAEAAAABcBBAABAAAASAAAABwBAwABAAAAAQAAAAAAAAAIAAgACAA=";

    [Fact]
    public void AnimationReportsLossAndRejectsStrictExport() {
        var document = WithImage(Convert.FromBase64String(AnimatedWebp));
        var codec = new SuccessfulCodec(16);
        var options = new VisioImageExportOptions { ImageCodec = codec, Content = VisioImageContent.All & ~VisioImageContent.ShapeText };
        var result = document.ToImage(options.WithFormat(OfficeImageExportFormat.Svg));
        Assert.Equal(0, codec.Calls);
        Assert.Contains(result.Diagnostics, d => d.Code == OfficeImageExportDiagnosticCodes.SourceImageStaticFrameSelected && d.LossKind == OfficeConversionLossKind.Omission);
        options.LossPolicy = OfficeLossPolicy.Fail;
        Assert.Throws<OfficeConversionException>(() => document.ToImage(options.WithFormat(OfficeImageExportFormat.Png)));
    }

    [Fact]
    public void CallerCannotReplaceInspectedRasterDimensions() {
        var document = WithImage(Convert.FromBase64String(CallerCodecTiff));
        var codec = new SuccessfulCodec(1);
        var result = document.ToImage(new VisioImageExportOptions { Format = OfficeImageExportFormat.Svg, ImageCodec = codec, Content = VisioImageContent.All & ~VisioImageContent.ShapeText });
        Assert.Equal(1, codec.Calls);
        Assert.Contains(result.Diagnostics, d => d.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodeFallback && d.LossKind == OfficeConversionLossKind.Omission);
    }

    [Fact]
    public void SourceRasterLimitIsEnforcedBeforeCallerCodec() {
        byte[] gif = Convert.FromBase64String("R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7");
        gif[6] = gif[8] = 0x70; gif[7] = gif[9] = 0x17; // 6000 x 6000 canvas.
        Assert.True(OfficeImageReader.TryIdentifyByContent(gif, null, out var info));
        Assert.Equal(6000, info.Width);
        var codec = new SuccessfulCodec(16);
        var result = WithImage(gif).ToImage(new VisioImageExportOptions { Format = OfficeImageExportFormat.Svg, ImageCodec = codec, Content = VisioImageContent.All & ~VisioImageContent.ShapeText });
        Assert.Equal(0, codec.Calls);
        Assert.Contains(result.Diagnostics, d => d.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodeFallback);
    }

    [Fact]
    public void IdentifiedMetafileUsesExplicitCallerCodecBoundary() {
        // Standard WMF header, one SetBkColor record and an EOF record.
        byte[] wmf = { 1,0,9,0,0,3,17,0,0,0,0,0,5,0,0,0,0,0,5,0,0,0,1,2,0,0,0,0,3,0,0,0,0,0 };
        var document = WithImage(wmf, "Metafile");
        var codec = new SuccessfulCodec(16);
        var result = document.ToImage(new VisioImageExportOptions { Format = OfficeImageExportFormat.Svg, ImageCodec = codec, Content = VisioImageContent.All & ~VisioImageContent.ShapeText });
        Assert.Equal(1, codec.Calls);
        Assert.Contains(result.Diagnostics, d => d.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodedByCallerCodec);
        Assert.DoesNotContain(result.Diagnostics, d => d.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodeFallback);
    }

    [Fact]
    public void MetafilePreviewOfAnEmbeddedObjectIsDrawnAsVectors() {
        // A red rectangle on a 100 by 50 canvas.
        short[] records = {
            1, 9, 0x0300, 35, 0, 1, 7, 0, 0,
            5, 0, 0x020C, 50, 100,
            7, 0, 0x02FC, 0, 0x00FF, 0, 0,
            4, 0, 0x012D, 0,
            7, 0, 0x041B, 40, 90, 10, 10,
            3, 0, 0
        };
        byte[] wmf = records.SelectMany(BitConverter.GetBytes).ToArray();
        var document = WithImage(wmf, "Metafile");
        var shape = document.Pages[0].AllShapes().Single(candidate => candidate.ForeignResources.Count == 1);
        var picture = shape.ForeignResources[0];
        shape.PreservedShapeChildren.Select(entry => entry.RawElement).Single(element => element?.Name.LocalName == "ForeignData")!.SetAttributeValue("ForeignType", "Object");
        shape.ForeignResources[0] = new VisioForeignResource {
            RelationshipId = picture.RelationshipId, Bytes = new byte[] { 0x50, 0x4B, 5, 6 }, Extension = ".xlsx", Preview = picture,
            RelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package"
        };

        var result = document.ToImage(new VisioImageExportOptions { Format = OfficeImageExportFormat.Svg, Content = VisioImageContent.All & ~VisioImageContent.ShapeText });

        Assert.DoesNotContain(result.Diagnostics, d => d.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodeFallback);
        Assert.Contains("data:image/svg+xml", System.Text.Encoding.UTF8.GetString(result.Bytes));
    }

    private static OfficeIMO.Visio.VisioDocument WithImage(byte[] bytes, string type = "Bitmap") {
        using var input = Fixture(); var xml = XDocument.Load(input);
        var foreign = xml.Descendants(Ns + "ForeignData").Single();
        foreign.SetAttributeValue("ForeignType", type); foreign.SetAttributeValue("CompressionType", null);
        foreign.Value = Convert.ToBase64String(bytes);
        return Load(xml);
    }
    private sealed class SuccessfulCodec(int size) : IOfficeRasterImageCodec {
        public int Calls { get; private set; }
        public bool TryDecode(byte[] bytes, string? contentType, out OfficeRasterImage? image) {
            Calls++; image = new OfficeRasterImage(size, size, OfficeColor.Red); return true;
        }
    }
}

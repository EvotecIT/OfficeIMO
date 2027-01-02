using System.Data;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    private static byte[] EmbeddedBitmap() =>
        OfficeRasterImageEncoder.Encode(new OfficeRasterImage(80, 20, new OfficeColor(204, 40, 17)), OfficeImageExportFormat.Bmp);

    [Theory]
    [InlineData(true, 500, 800, 600, 240)]
    [InlineData(false, 1000, 1000, 1200, 300)]
    public void CrystalEmbeddedBitmapRetainsItsAuthoredRectangle(bool alternateReference, int scaleX, int scaleY,
        int width, int height) {
        byte[] bitmap = EmbeddedBitmap();
        using var compound = OpenPictureContainer(bitmap);
        var resources = new CrystalPrintResources(compound, new LegacyImportLimits(), 0, default);
        var (definition, fields) = ReadPageHeaderObject(Picture(scaleX, scaleY, width, height, alternateReference),
            resources: resources);
        using var rows = new DataTable();
        foreach (var field in fields) rows.Columns.Add(field.Name, field.ClrType);
        rows.Rows.Add(1, "First row");
        var options = new ReportData { Tables = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var output = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();
        var image = Assert.Single(Assert.Single(output.Pages).Items.OfType<PlacedReportImage>());
        Assert.Equal(new ReportRectangle(310, 32, width / 20d, height / 20d), image.Rectangle);
        Assert.Equal(bitmap, image.Bytes);

        using var export = new MemoryStream();
        ReportResultExports.SaveRdl(definition, export, OfficeLossPolicy.Report);
        var rdl = XDocument.Load(export);
        var ns = rdl.Root!.Name.Namespace;
        var placement = Assert.Single(rdl.Descendants(ns + "Image"));
        Assert.Equal("Fit", placement.Element(ns + "Sizing")?.Value);
        Assert.Equal(FormattableString.Invariant($"{width / 20d}pt"), placement.Element(ns + "Width")?.Value);
        Assert.Equal(FormattableString.Invariant($"{height / 20d}pt"), placement.Element(ns + "Height")?.Value);
    }

    [Theory]
    [InlineData(600, 1, "scaling or crop")]
    [InlineData(650, 0, "size and scaling")]
    public void CrystalEmbeddedBitmapDiagnosesUnqualifiedCropOrMismatchedScale(int width, int crop, string diagnostic) {
        using var compound = OpenPictureContainer(EmbeddedBitmap());
        var resources = new CrystalPrintResources(compound, new LegacyImportLimits(), 0, default);
        var error = Assert.Throws<ReportException>(() =>
            ReadPageHeaderObject(Picture(500, 800, width, 240, alternateReference: true, crop), resources: resources));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", error.Code);
        Assert.Contains(diagnostic, error.Message);
    }

    [Fact]
    public void DefinitionCountsOneBitmapResourceAcrossPlacementsAndPreservesEachScale() {
        var bitmap = EmbeddedBitmap();
        using var native = BlankSectionReport([.. DeclarativeDefinition(), .. RecordScopedPageLayout(
            includeReportFooter: false, conditionalPageHeader: false,
            pageHeaderObject: Picture(500, 800, 600, 240, alternateReference: true),
            secondHeaderBackground: Picture(1000, 1000, 1200, 300, alternateReference: false))],
            new OfficeCompoundStream("Embedding 1/CONTENTS", bitmap));
        var limits = new LegacyImportLimits { MaxImagePixels = 80 * 20 };
        var options = new CrystalReportLoadOptions { Limits = limits };
        var definition = CrystalReport.ReadDefinition(native, options);
        Assert.True(definition.IsComplete);
        var pictures = definition.Sections.SelectMany(section => section.Objects)
            .Where(item => item.Kind == CrystalObjectKind.Picture).Select(item => item.EmbeddedPicture).ToArray();
        Assert.Equal(2, pictures.Length);
        Assert.Equal(("Bmp", 80, 20, .5, .8, CrystalReport.GetSha256(bitmap)), pictures[0]);
        Assert.Equal(("Bmp", 80, 20, 1d, 1d, CrystalReport.GetSha256(bitmap)), pictures[1]);

        limits.MaxImagePixels--;
        native.Position = 0;
        var error = Assert.Throws<OfficeLimitExceededException>(() => CrystalReport.ReadDefinition(native, options));
        Assert.Equal(nameof(LegacyImportLimits.MaxImagePixels), error.LimitName);
    }

    [Fact]
    public void CrystalEmbeddedBitmapChargesItsPixelsAndRasterBytesBeforeDecoding() {
        byte[] bitmap = EmbeddedBitmap();
        const int pixels = 80 * 20;
        using var compound = OpenPictureContainer(bitmap);

        var narrow = new CrystalPrintResources(compound, new LegacyImportLimits { MaxImagePixels = pixels - 1 }, 0, default);
        Assert.Equal(nameof(LegacyImportLimits.MaxImagePixels),
            Assert.Throws<OfficeLimitExceededException>(() => narrow.ReadPicture(1)).LimitName);

        var exact = new LegacyImportLimits { MaxImagePixels = pixels, MaxResourceBytes = bitmap.Length + pixels * 4 };
        var parent = new CrystalPrintResources(compound, exact, 0, default);
        parent.ReadPicture(1);
        parent.ReadPicture(1);
        Assert.Equal(bitmap.Length + pixels * 4, parent.BytesRead);
        var child = new CrystalPrintResources(compound, new LegacyImportLimits { MaxImagePixels = pixels }, 0, default,
            pixels: parent.Pixels);
        Assert.Equal(nameof(LegacyImportLimits.MaxImagePixels),
            Assert.Throws<OfficeLimitExceededException>(() => child.ReadPicture(1)).LimitName);

        var raster = new CrystalPrintResources(compound,
            new LegacyImportLimits { MaxResourceBytes = bitmap.Length + pixels * 4 - 1 }, 0, default);
        Assert.Equal(nameof(LegacyImportLimits.MaxResourceBytes),
            Assert.Throws<OfficeLimitExceededException>(() => raster.ReadPicture(1)).LimitName);
    }

    private static OfficeCompoundFileReader.ReadSession OpenPictureContainer(byte[] bitmap) {
        byte[] compound = OfficeCompoundFileWriter.Write([new OfficeCompoundStream("Embedding 1/CONTENTS", bitmap)]);
        return new OfficeCompoundFileReader.ReadSession(new MemoryStream(compound), OfficeCompoundReadOptions.Default,
            leaveOpen: false, default);
    }

    private static byte[] Picture(int scaleX, int scaleY, int width, int height, bool alternateReference, int crop = 0,
        int left = 6000, int top = 40) {
        byte[] Unset(int count) => Enumerable.Range(0, count).SelectMany(_ => Reference(string.Empty, 0, 0xffff)).ToArray();
        byte[] embeddingTail = alternateReference ? [0, 0] : [];
        return [
            .. Record(0x00af, Record(0x00ae, Record(0x009e, Dword(width), Dword(height), new byte[8], Name(string.Empty),
                Dword(-1), Record(0x0151), Record(0x0165), Name(string.Empty)), Dword(0)), Dword(0)),
            .. Record(0x00be, Word(left), Word(top)),
            .. Record(0x00fd, Record(0x00fc, Word(1), [0, 6], Word(1), new byte[4], Name(string.Empty), Name(string.Empty),
                Word(0), Name(string.Empty)), Unset(14)),
            .. Record(0x00ed, Record(0x00ec, new byte[14], Dword(-1), Dword(20), [1], new byte[11]), Unset(11)),
            .. Record(0x0009, new byte[8], Dword(scaleX), Dword(scaleY), Dword(crop), new byte[12]),
            .. Record(0x00bd, Dword(1), [0, 0, 0, 0, 0, 1], embeddingTail),
            .. Record(0x00b0)
        ];
    }
}

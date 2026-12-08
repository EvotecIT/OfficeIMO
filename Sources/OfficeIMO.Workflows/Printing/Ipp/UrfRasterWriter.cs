namespace OfficeIMO.Workflows;

/// <summary>
/// Writes Apple raster (image/urf): an 8-byte <c>UNIRAST</c> identifier and the page count, then a 32-byte header and compressed rows
/// for each page. Rows use the same line-repeat and pixel-run packets as PWG raster.
/// </summary>
internal sealed class UrfRasterWriter : RasterDocumentWriter {
    internal const int HeaderSize = 32;
    private const byte ColorSpaceSGray = 0, ColorSpaceSrgb = 1;
    private const byte OneSided = 1, TwoSidedShortEdge = 2, TwoSidedLongEdge = 3;

    private bool _headerWritten;

    /// <param name="output">Destination stream; it is not disposed.</param>
    /// <param name="totalPageCount">Number of pages that will be written; the file header states it.</param>
    public UrfRasterWriter(Stream output, int totalPageCount) : base(output, totalPageCount) { }

    public override byte[] EncodePage(RasterPage page) {
        ArgumentNullException.ThrowIfNull(page);
        if (page.ResolutionX != page.ResolutionY) throw new ArgumentException("Apple raster pages have one resolution for both directions.", nameof(page));
        using var encoded = new MemoryStream();
        var header = new byte[HeaderSize];
        header[0] = (byte)(8 * page.BytesPerPixel);
        header[1] = page.ColorSpace == RasterColorSpace.Rgb8 ? ColorSpaceSrgb : ColorSpaceSGray;
        header[2] = !page.Duplex ? OneSided : page.Tumble ? TwoSidedShortEdge : TwoSidedLongEdge;
        header[3] = (byte)page.PrintQuality;
        UInt(header, 12, (uint)page.Width);
        UInt(header, 16, (uint)page.Height);
        UInt(header, 20, (uint)page.ResolutionX);
        encoded.Write(header, 0, HeaderSize);
        WriteRows(page, encoded);
        return encoded.ToArray();
    }

    public override void WriteEncodedPage(byte[] encoded) {
        ArgumentNullException.ThrowIfNull(encoded);
        if (!_headerWritten) {
            var file = new byte[12];
            "UNIRAST"u8.ToArray().CopyTo(file, 0);
            UInt(file, 8, (uint)TotalPages);
            Output.Write(file, 0, file.Length);
            _headerWritten = true;
        }
        Output.Write(encoded, 0, encoded.Length);
    }
}

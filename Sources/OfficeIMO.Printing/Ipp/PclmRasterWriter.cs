using System.Globalization;
using System.Text;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Printing;

/// <summary>
/// Writes PCLm (application/PCLm): a PDF 1.7 file marked <c>%PCLm 1.0</c> whose pages each draw a column of Flate-compressed
/// image strips at the raster resolution. Objects are written page by page, and the page tree, cross-reference table and trailer follow
/// the last page, so the document streams.
/// </summary>
internal sealed class PclmRasterWriter : RasterDocumentWriter {
    private readonly int _stripHeight;
    private readonly List<long> _offsets = new() { 0 };
    private readonly List<int> _pages = new();
    private long _position;
    private bool _headerWritten;

    /// <param name="output">Destination stream; it is not disposed.</param>
    /// <param name="stripHeight">Rows per image strip, from pclm-strip-height-preferred.</param>
    public PclmRasterWriter(Stream output, int stripHeight) : base(output, 0) {
        if (stripHeight is < 1 or > 4096) throw new ArgumentOutOfRangeException(nameof(stripHeight));
        _stripHeight = Math.Min(128, stripHeight);
    }

    /// <summary>Compresses the page into strips: a small header of six big-endian integers, then each strip's length and zlib data.</summary>
    public override byte[] EncodePage(RasterPage page) {
        ArgumentNullException.ThrowIfNull(page);
        if (page.ResolutionX != page.ResolutionY) throw new ArgumentException("PCLm pages have one resolution for both directions.", nameof(page));
        int stride = page.Width * page.BytesPerPixel;
        int strips = (page.Height + _stripHeight - 1) / _stripHeight;
        using var encoded = new MemoryStream();
        var number = new byte[4];
        void Write(int value) {
            UInt(number, 0, (uint)value);
            encoded.Write(number, 0, 4);
        }
        Write(page.Width); Write(page.Height); Write(page.ResolutionX); Write(page.BytesPerPixel); Write(_stripHeight); Write(strips);
        for (int strip = 0; strip < strips; strip++) {
            int rows = Math.Min(_stripHeight, page.Height - strip * _stripHeight);
            var raw = new byte[rows * stride];
            for (int row = 0; row < rows; row++) page.AddRowFromTemplate(strip * _stripHeight + row, raw, row * stride);
            byte[] compressed = OfficeZlibCodec.Compress(raw);
            Write(compressed.Length);
            encoded.Write(compressed, 0, compressed.Length);
        }
        return encoded.ToArray();
    }

    public override void WriteEncodedPage(byte[] encoded) {
        ArgumentNullException.ThrowIfNull(encoded);
        if (!_headerWritten) {
            // The binary comment marks the file as binary; object 1 is the catalog and object 2 the page tree, written last.
            Text("%PDF-1.7\n%âãÏÓ\n%PCLm 1.0\n");
            BeginObject(1);
            Text("<</Type/Catalog/Pages 2 0 R>>\nendobj\n");
            _offsets.Add(0);
            _headerWritten = true;
        }
        int at = 0;
        int Read() {
            int value = (encoded[at] << 24) | (encoded[at + 1] << 16) | (encoded[at + 2] << 8) | encoded[at + 3];
            at += 4;
            return value;
        }
        int width = Read(), height = Read(), dpi = Read(), bytesPerPixel = Read(), stripHeight = Read(), strips = Read();
        int pageObject = _offsets.Count, contentObject = pageObject + 1, firstImage = pageObject + 2;
        double scale = 72D / dpi;
        string F(double value) => value.ToString("0.####", CultureInfo.InvariantCulture);

        var resources = new StringBuilder();
        for (int strip = 0; strip < strips; strip++) resources.Append("/Image").Append(strip).Append(' ').Append(firstImage + strip).Append(" 0 R");
        BeginObject(pageObject);
        Text("<</Type/Page/Parent 2 0 R/MediaBox[0 0 " + F(width * scale) + " " + F(height * scale) + "]/Resources<</XObject<<" + resources
            + ">>>>/Contents " + contentObject + " 0 R>>\nendobj\n");

        var content = new StringBuilder("/P <</MCID 0>> BDC q\n").Append(F(scale)).Append(" 0 0 ").Append(F(scale)).Append(" 0 0 cm\n");
        for (int strip = 0; strip < strips; strip++) {
            int rows = Math.Min(stripHeight, height - strip * stripHeight);
            content.Append("q ").Append(width).Append(" 0 0 ").Append(rows).Append(" 0 ").Append(height - strip * stripHeight - rows)
                .Append(" cm /Image").Append(strip).Append(" Do Q\n");
        }
        content.Append("Q EMC\n");
        byte[] contentBytes = Encoding.ASCII.GetBytes(content.ToString());
        BeginObject(contentObject);
        Text("<</Length " + contentBytes.Length + ">>\nstream\n");
        Bytes(contentBytes, 0, contentBytes.Length);
        Text("\nendstream\nendobj\n");

        string colorSpace = bytesPerPixel == 3 ? "/DeviceRGB" : "/DeviceGray";
        for (int strip = 0; strip < strips; strip++) {
            int rows = Math.Min(stripHeight, height - strip * stripHeight);
            int length = Read();
            BeginObject(firstImage + strip);
            Text("<</Type/XObject/Subtype/Image/Width " + width + "/Height " + rows + "/ColorSpace " + colorSpace
                + "/BitsPerComponent 8/Filter/FlateDecode/Length " + length + ">>\nstream\n");
            Bytes(encoded, at, length);
            at += length;
            Text("\nendstream\nendobj\n");
        }
        _pages.Add(pageObject);
    }

    public override void Finish() {
        if (!_headerWritten) throw new InvalidOperationException("A PCLm document needs at least one page.");
        _offsets[2] = _position;
        Text("2 0 obj\n<</Type/Pages/Kids[" + string.Join(" ", _pages.Select(page => page + " 0 R")) + "]/Count " + _pages.Count + ">>\nendobj\n");
        long xref = _position;
        var table = new StringBuilder("xref\n0 ").Append(_offsets.Count).Append("\n0000000000 65535 f \n");
        for (int index = 1; index < _offsets.Count; index++) table.Append(_offsets[index].ToString("D10", CultureInfo.InvariantCulture)).Append(" 00000 n \n");
        table.Append("trailer\n<</Size ").Append(_offsets.Count).Append("/Root 1 0 R>>\nstartxref\n").Append(xref).Append("\n%%EOF\n");
        Text(table.ToString());
    }

    private void BeginObject(int number) {
        while (_offsets.Count <= number) _offsets.Add(0);
        _offsets[number] = _position;
        Text(number + " 0 obj\n");
    }

    private void Text(string value) {
        byte[] bytes = Encoding.GetEncoding(28591).GetBytes(value);
        Bytes(bytes, 0, bytes.Length);
    }

    private void Bytes(byte[] data, int offset, int count) {
        Output.Write(data, offset, count);
        _position += count;
    }
}

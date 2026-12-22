using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeIMO.TestSupport;

/// <summary>The syntax of a PDF as text, with the objects packed into its object streams written out as ordinary objects.</summary>
internal static class PdfSyntaxText {
    private static readonly Encoding Latin1 = Encoding.GetEncoding(28591);
    private static readonly Regex ObjectStream = new(
        @"<< /Type /ObjStm /N (\d+) /First (\d+) /Filter /FlateDecode /Length (\d+) >>\nstream\n", RegexOptions.CultureInvariant);

    internal static string Read(byte[] pdf) {
        string file = Latin1.GetString(pdf);
        var text = new StringBuilder(file);
        foreach (Match match in ObjectStream.Matches(file)) {
            int start = match.Index + match.Length;
            string content = Inflate(pdf, start, ParseNumber(match.Groups[3].Value));
            int first = ParseNumber(match.Groups[2].Value);
            int[] header = content.Substring(0, first).Split(new[] { ' ', '\n' }, StringSplitOptions.RemoveEmptyEntries).Select(ParseNumber).ToArray();
            for (int member = 0; member < ParseNumber(match.Groups[1].Value); member++) {
                int bodyStart = first + header[member * 2 + 1];
                int bodyEnd = member * 2 + 3 < header.Length ? first + header[member * 2 + 3] : content.Length;
                text.Append(header[member * 2]).Append(" 0 obj\n").Append(content, bodyStart, bodyEnd - bodyStart).Append("endobj\n");
            }
        }
        return text.ToString();
    }

    private static string Inflate(byte[] pdf, int start, int length) {
        // Skip the two-byte zlib header; DeflateStream stops before the checksum.
        using var source = new DeflateStream(new MemoryStream(pdf, start + 2, length - 2), CompressionMode.Decompress);
        using var target = new MemoryStream();
        source.CopyTo(target);
        return Latin1.GetString(target.ToArray());
    }

    private static int ParseNumber(string value) => int.Parse(value, CultureInfo.InvariantCulture);
}

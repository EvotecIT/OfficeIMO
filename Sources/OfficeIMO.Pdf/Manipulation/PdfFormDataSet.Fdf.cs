using OfficeIMO.Pdf.Filters;

namespace OfficeIMO.Pdf;

public sealed partial class PdfFormDataSet {
    // Deeper than any form a person fills in, and shallow enough to read recursively.
    private const int MaxFdfFieldDepth = 100;

    /// <summary>Writes the data set as an FDF file.</summary>
    /// <remarks>Check box and radio button states read from a form or an FDF file are written as PDF names, as readers of FDF expect; every other value is text.</remarks>
    public byte[] ToFdf() {
        var body = new StringBuilder("<</FDF<</Fields[");
        foreach (FieldNode node in BuildFieldTree()) AppendFdfField(body, node);
        body.Append("]>>>>");

        // The second line holds four bytes above 127, so transfer tools treat the file as binary.
        return PdfEncoding.Latin1GetBytes("%FDF-1.2\n%\u00E2\u00E3\u00CF\u00D3\n1 0 obj\n" + body + "\nendobj\ntrailer\n<</Root 1 0 R>>\n%%EOF\n");
    }

    /// <summary>Reads the field values of an FDF file within the supplied limits.</summary>
    /// <remarks>Annotations, scripts, page templates and field attributes other than the value are ignored, and a field without a value is left out.</remarks>
    /// <param name="fdf">The complete FDF file.</param>
    /// <param name="maxFields">Maximum number of fields, including the parents of nested fields.</param>
    /// <param name="maxValueCharacters">Maximum total length of the values.</param>
    /// <param name="maxDocumentBytes">Maximum size of the file.</param>
    /// <exception cref="OfficeInvalidFileException">The bytes are not a readable FDF file.</exception>
    /// <exception cref="NotSupportedException">The file is encrypted, or its text uses an encoding other than PDFDocEncoding, UTF-8 or UTF-16.</exception>
    public static PdfFormDataSet ParseFdf(
        byte[] fdf,
        int maxFields = DefaultMaxXfdfFields,
        int maxValueCharacters = DefaultMaxXfdfValueCharacters,
        int maxDocumentBytes = DefaultMaxXfdfDocumentBytes) =>
        ParseFdf(fdf, new DataLimits(maxFields, maxValueCharacters, maxDocumentBytes, documentName: nameof(maxDocumentBytes)), default);

    /// <summary>Reads FDF under the limits of a form filler, which names its own options when one is exceeded.</summary>
    internal static PdfFormDataSet ParseFdf(byte[] fdf, PdfFormFillerOptions options) => ParseFdf(fdf, FillerLimits(options), options.CancellationToken);

    private static PdfFormDataSet ParseFdf(byte[] fdf, DataLimits limits, CancellationToken cancellationToken) {
        Guard.NotNull(fdf, nameof(fdf));
        ValidateLimits(limits);
        if (fdf.Length > limits.Document) throw limits.DocumentExceeded("FDF document size limit exceeded.");
        if (!HasFdfHeader(fdf)) throw InvalidFdf("The file is not an FDF file: its %FDF header is missing.");

        // Each field level takes a dictionary and its array of kids.
        (Dictionary<int, PdfIndirectObject> objects, string trailer) = PdfSyntax.ParseObjects(fdf, new PdfLoadOptions { Limits = new PdfReadLimits { MaxObjectNestingDepth = MaxFdfFieldDepth * 2 + 16 } }, out _, out _, cancellationToken);
        if (PdfSyntax.ContainsAnyPdfName(trailer, "Encrypt")) throw new NotSupportedException("Encrypted FDF files are not supported.");
        // Older revisions can leave other catalogs behind, so they are only searched when the trailer does not lead to one.
        IEnumerable<PdfDictionary> catalogs = PdfSyntax.TryGetTrailerRootReference(trailer, out PdfReference root, cancellationToken)
            && PdfObjectLookup.Resolve(objects, root) is PdfDictionary current
                ? new[] { current }
                : objects.Values.Select(static item => item.Value).OfType<PdfDictionary>();
        PdfDictionary? data = catalogs
            .Select(catalog => catalog.Items.TryGetValue("FDF", out PdfObject? value) ? PdfObjectLookup.Resolve(objects, value) as PdfDictionary : null)
            .FirstOrDefault(static item => item is not null);
        if (data is null) throw InvalidFdf("The file has no readable FDF dictionary.");

        var reader = new FdfReader(objects, limits, ReadFdfEncoding(objects, data), cancellationToken);
        if (data.Items.TryGetValue("Fields", out PdfObject? fields)) reader.ReadFields(fields, null, 1);
        return new PdfFormDataSet(reader.Fields);
    }

    private static bool HasFdfHeader(byte[] fdf) {
        // As for PDF files, readers accept other bytes before the header within the first kilobyte.
        int last = Math.Min(fdf.Length, 1024) - 5;
        for (int index = 0; index <= last; index++) {
            if (fdf[index] == '%' && fdf[index + 1] == 'F' && fdf[index + 2] == 'D' && fdf[index + 3] == 'F' && fdf[index + 4] == '-') return true;
        }
        return false;
    }

    private static string? ReadFdfEncoding(Dictionary<int, PdfIndirectObject> objects, PdfDictionary data) =>
        data.Items.TryGetValue("Encoding", out PdfObject? value) && PdfObjectLookup.Resolve(objects, value) is PdfName name ? name.Name : null;

    private static OfficeInvalidFileException InvalidFdf(string message) => new(OfficeLimitOwners.Pdf, message);

    private static void AppendFdfField(StringBuilder body, FieldNode node) {
        body.Append("<</T").Append(PdfSyntaxEscaper.LiteralTextString(node.Name));
        if (node.Field is { } field) {
            body.Append("/V");
            if (field.Values.Count > 1) {
                body.Append('[');
                foreach (string value in field.Values) body.Append(PdfSyntaxEscaper.LiteralTextString(value));
                body.Append(']');
            } else if (field.IsButtonState && field.Values[0].Length > 0) {
                body.Append('/').Append(PdfSyntaxEscaper.Name(field.Values[0]));
            } else {
                body.Append(PdfSyntaxEscaper.LiteralTextString(field.Values[0]));
            }
        }
        if (node.Children.Count > 0) {
            body.Append("/Kids[");
            foreach (FieldNode child in node.Children) AppendFdfField(body, child);
            body.Append(']');
        }
        body.Append(">>");
    }

    private sealed class FdfReader {
        private readonly Dictionary<int, PdfIndirectObject> _objects;
        private readonly DataLimits _limits;
        private readonly string? _encoding;
        private readonly CancellationToken _cancellationToken;
        private int _read;
        private long _characters;
        private long _nameCharacters;

        internal FdfReader(Dictionary<int, PdfIndirectObject> objects, DataLimits limits, string? encoding, CancellationToken cancellationToken) {
            _objects = objects; _limits = limits; _encoding = encoding; _cancellationToken = cancellationToken;
        }

        internal List<PdfFormDataField> Fields { get; } = new();

        internal void ReadFields(PdfObject value, string? parentName, int depth) {
            if (PdfObjectLookup.Resolve(_objects, value) is not PdfArray items) return;
            if (depth > MaxFdfFieldDepth) throw InvalidFdf("The FDF fields are nested too deeply or refer to themselves.");
            foreach (PdfObject item in items.Items) {
                _cancellationToken.ThrowIfCancellationRequested();
                if (PdfObjectLookup.Resolve(_objects, item) is not PdfDictionary field) continue;
                if (++_read > _limits.Fields) throw _limits.FieldsExceeded("FDF field count limit exceeded.");
                string? partialName = field.Items.TryGetValue("T", out PdfObject? title) ? ReadText(title) : null;
                string? name = string.IsNullOrEmpty(partialName) ? parentName : parentName is null ? partialName : parentName + "." + partialName;
                CountName(ref _nameCharacters, name?.Length ?? 0, _limits, "FDF");
                if (field.Items.TryGetValue("V", out PdfObject? stored) && PdfObjectLookup.Resolve(_objects, stored) is { } resolved && resolved is not PdfNull) {
                    if (string.IsNullOrWhiteSpace(name)) throw InvalidFdf("An FDF field with a value has no name.");
                    string[] values = resolved is PdfArray array ? array.Items.Select(ReadValue).ToArray() : new[] { ReadValue(resolved) };
                    // An empty array is a list box with nothing selected.
                    Fields.Add(new PdfFormDataField(name!, values.Length == 0 ? new[] { string.Empty } : values, resolved is PdfName));
                }
                if (field.Items.TryGetValue("Kids", out PdfObject? kids)) ReadFields(kids, name, depth + 1);
            }
        }

        private string ReadValue(PdfObject value) {
            string text = ReadText(value);
            _characters += text.Length;
            if (_characters > _limits.ValueCharacters) throw _limits.ValuesExceeded("FDF value character limit exceeded.");
            return text;
        }

        private string ReadText(PdfObject value) => PdfObjectLookup.Resolve(_objects, value) switch {
            PdfStringObj item => Decode(item.RawBytes),
            PdfName name => name.Name,
            PdfNumber number => PdfSyntaxEscaper.Number(number.Value),
            PdfBoolean boolean => boolean.Value ? "true" : "false",
            PdfStream stream => Decode(StreamDecoder.Decode(stream, _objects, Math.Max(1, _limits.Document), _cancellationToken)),
            _ => throw InvalidFdf("An FDF field has a value that is not text, a name or a number.")
        };

        private string Decode(byte[] bytes) {
            bool hasByteOrderMark = bytes.Length >= 2 && (bytes[0] == 0xFE && bytes[1] == 0xFF || bytes[0] == 0xFF && bytes[1] == 0xFE) ||
                bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF;
            // Every encoding FDF allows agrees with PDFDocEncoding on printable ASCII, apart from UTF-16.
            bool isUtf16 = string.Equals(_encoding, "utf-16", StringComparison.OrdinalIgnoreCase) || string.Equals(_encoding, "utf_16", StringComparison.OrdinalIgnoreCase);
            if (hasByteOrderMark || _encoding is null || _encoding == "PDFDocEncoding" || !isUtf16 && bytes.All(static item => item < 0x80))
                return PdfTextString.Decode(bytes, _cancellationToken);
            if (isUtf16) return Encoding.BigEndianUnicode.GetString(bytes);
            if (string.Equals(_encoding, "utf-8", StringComparison.OrdinalIgnoreCase) || string.Equals(_encoding, "utf_8", StringComparison.OrdinalIgnoreCase))
                return Encoding.UTF8.GetString(bytes);
            throw new NotSupportedException("FDF text in the " + _encoding + " encoding is not supported.");
        }
    }
}

using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    internal sealed class StylesCacheProvider {
        private readonly ExcelPartRef _workbook;
        private readonly Func<Stream>? _openPartStream;
        private readonly object _gate = new();
        private StylesCache? _value;

        internal StylesCacheProvider(ExcelPartRef workbook) {
            _workbook = workbook;
            _openPartStream = null;
        }

        internal StylesCacheProvider(Func<Stream> openPartStream) {
            _openPartStream = openPartStream ?? throw new ArgumentNullException(nameof(openPartStream));
        }

        internal StylesCacheProvider(StylesCache value) {
            _value = value ?? throw new ArgumentNullException(nameof(value));
        }

        internal StylesCache GetValue(CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            var value = _value;
            if (value != null) {
                return value;
            }

            lock (_gate) {
                cancellationToken.ThrowIfCancellationRequested();
                if (_value != null) {
                    return _value;
                }

                if (_openPartStream != null) {
                    using Stream stream = _openPartStream();
                    return _value = StylesCache.Build(stream, cancellationToken);
                }

                return _value = StylesCache.Build(_workbook, cancellationToken);
            }
        }

    }

    internal sealed class StylesCache {
        private static readonly bool[] EmptyDateStyleIndexes = Array.Empty<bool>();
        private bool[] _dateStyleIndexes = EmptyDateStyleIndexes;
        private bool[] _dateSystemShiftStyleIndexes = EmptyDateStyleIndexes;

        private StylesCache() { }

        public bool HasDateStyles { get; private set; }

        public int CellFormatCount => _dateStyleIndexes.Length;

        internal static StylesCache Build(ExcelPartRef workbook, CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            return Build(ExcelDocument.ReadWorkbookStyles(workbook, cancellationToken), cancellationToken);
        }

        internal static StylesCache Build(OfficeXmlNode stylesheet, CancellationToken cancellationToken = default) =>
            Build(stylesheet, new StylesCache(), cancellationToken);

        private static StylesCache Build(OfficeXmlNode stylesheet, StylesCache cache, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            if (stylesheet.IsNone) return cache;

            Dictionary<uint, string>? nf = null;
            var numbering = ExcelStylesheet.StyleCollection(stylesheet, "numFmts");
            if (numbering.Exists) {
                foreach (var n in ExcelStylesheet.StyleChildren(numbering, "numFmt")) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (n.UInt32Attribute("numFmtId") is uint id && n.Attribute("formatCode") is string code) {
                        nf ??= new Dictionary<uint, string>();
                        nf[id] = code;
                    }
                }
            }

            var xfs = ExcelStylesheet.StyleCollection(stylesheet, "cellXfs");
            if (xfs.Exists) {
                int idx = 0;
                foreach (var cf in ExcelStylesheet.StyleChildren(xfs, "xf")) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (idx >= cache._dateStyleIndexes.Length) {
                        Array.Resize(ref cache._dateStyleIndexes, Math.Max(4, (idx + 1) * 2));
                    }

                    var nId = cf.UInt32Attribute("numFmtId") ?? 0U;
                    bool dateLike = IsDateNumberFormat(nId, nf);
                    if (dateLike) {
                        cache._dateStyleIndexes[idx] = true;
                        cache.HasDateStyles = true;
                    }

                    if (IsDateSystemShiftNumberFormat(nId, nf)) {
                        if (idx >= cache._dateSystemShiftStyleIndexes.Length) {
                            Array.Resize(ref cache._dateSystemShiftStyleIndexes, Math.Max(4, (idx + 1) * 2));
                        }

                        cache._dateSystemShiftStyleIndexes[idx] = true;
                    }

                    idx++;
                }

                if (idx == 0) {
                    cache._dateStyleIndexes = EmptyDateStyleIndexes;
                    cache._dateSystemShiftStyleIndexes = EmptyDateStyleIndexes;
                } else if (idx < cache._dateStyleIndexes.Length) {
                    Array.Resize(ref cache._dateStyleIndexes, idx);
                    if (idx < cache._dateSystemShiftStyleIndexes.Length) {
                        Array.Resize(ref cache._dateSystemShiftStyleIndexes, idx);
                    }
                }
            }

            cancellationToken.ThrowIfCancellationRequested();
            return cache;
        }

        internal static StylesCache Build(Stream stream, CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            try {
                byte[] bytes = System.Buffers.ArrayPool<byte>.Shared.Rent(stream.CanSeek ? (int)Math.Min(Math.Max(stream.Length - stream.Position, 0L) + 1L, int.MaxValue) : 16384);
                try {
                    int length = 0;
                    int read;
                    while ((read = stream.Read(bytes, length, bytes.Length - length)) > 0) {
                        cancellationToken.ThrowIfCancellationRequested();
                        length += read;
                        if (length == bytes.Length) {
                            byte[] larger = System.Buffers.ArrayPool<byte>.Shared.Rent(checked(bytes.Length * 2));
                            Buffer.BlockCopy(bytes, 0, larger, 0, length);
                            System.Buffers.ArrayPool<byte>.Shared.Return(bytes);
                            bytes = larger;
                        }
                    }

                    if (length == 0) return new StylesCache();
                    ExcelStylesheet.ValidateXml(new MemoryStream(bytes, 0, length, writable: false), cancellationToken, 0);
                    // The cache keeps only per-format flags, so the parsed stylesheet and its bytes go back to the pool once they are read.
                    OfficeXmlTree tree = OfficeXmlTree.ParsePooled(bytes, length, new OfficeXmlNamespaces.Table());
                    try {
                        return Build(new OfficeXmlNode(tree, tree.Root), cancellationToken);
                    } finally {
                        tree.ReleasePooledStorage();
                    }
                } finally {
                    System.Buffers.ArrayPool<byte>.Shared.Return(bytes);
                }
            } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException or ObjectDisposedException) {
                throw new XlsxTabularFastPathNotSupportedException("The styles part requires the general workbook reader.");
            }
        }

        internal static StylesCache Empty() => new();

        public bool IsDateLike(uint styleIndex) => styleIndex < (uint)_dateStyleIndexes.Length && _dateStyleIndexes[styleIndex];

        public bool IsDateSystemShiftStyle(uint styleIndex) => styleIndex < (uint)_dateSystemShiftStyleIndexes.Length && _dateSystemShiftStyleIndexes[styleIndex];

        private static bool IsDateNumberFormat(uint id, Dictionary<uint, string>? numberingFormats) {
            return IsBuiltInDate(id)
                || (numberingFormats != null
                    && numberingFormats.TryGetValue(id, out string? code)
                    && ExcelNumberFormatClassifier.LooksLikeDateFormat(code));
        }

        private static bool IsDateSystemShiftNumberFormat(uint id, Dictionary<uint, string>? numberingFormats) {
            return IsBuiltInDateSystemShiftFormat(id)
                || (numberingFormats != null
                    && numberingFormats.TryGetValue(id, out string? code)
                    && ExcelNumberFormatClassifier.LooksLikeDateSystemFormat(code));
        }

        private static bool IsBuiltInDate(uint id)
            => ExcelBuiltInNumberFormats.IsDate(id);

        private static bool IsBuiltInDateSystemShiftFormat(uint id)
            => ExcelBuiltInNumberFormats.IsDateSystemShift(id);

    }
}

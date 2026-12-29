using System.Globalization;
using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    internal sealed class StylesCacheProvider {
        private readonly ExcelPartRef _workbook;
        private readonly Func<Stream>? _openPartStream;
        private const int MinimumAsideBytes = 64 * 1024;
        private readonly OpenXmlPackagePartBufferReader? _parts;
        private readonly string? _partName;
        private readonly int _maximumPartBytes;
        private readonly object _gate = new();
        private StylesCache? _value;

        internal StylesCacheProvider(ExcelPartRef workbook) {
            _workbook = workbook;
            _openPartStream = null;
        }

        internal StylesCacheProvider(Func<Stream> openPartStream, OpenXmlPackagePartBufferReader? parts = null, string? partName = null,
            int maximumPartBytes = int.MaxValue) {
            _openPartStream = openPartStream ?? throw new ArgumentNullException(nameof(openPartStream));
            _parts = parts;
            _partName = partName;
            _maximumPartBytes = maximumPartBytes;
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

        /// <summary>
        /// Runs other loading work while a pool thread builds a large style table through its own archive cursor.
        /// A table that fails here is built again by <see cref="GetValue"/>, which then reports the error.
        /// </summary>
        internal void BuildBeside(Action work, CancellationToken cancellationToken) {
            if (_value != null || _parts == null || !_parts.TryGetLength(_partName!, out long length) || length < MinimumAsideBytes || length > _maximumPartBytes
                || ExcelParallelReadBudget.Reserve(1) == 0) return;
            var build = new ExcelBackgroundWork<StylesCache?>(() => {
                try {
                    using OpenXmlPackagePartBufferReader? parts = _parts.TryOpenSibling();
                    if (parts == null) return null;
                    using Stream stream = parts.OpenPart(_partName!, _maximumPartBytes, cancellationToken);
                    return StylesCache.Build(stream, cancellationToken);
                } finally {
                    ExcelParallelReadBudget.Release(1);
                }
            });
            try {
                work();
            } finally {
                if (build.TryWithdraw()) {
                    ExcelParallelReadBudget.Release(1);
                } else if (build.Join() is { } built) {
                    lock (_gate) _value ??= built;
                }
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

            var formats = new List<uint>();
            var xfs = ExcelStylesheet.StyleCollection(stylesheet, "cellXfs");
            if (xfs.Exists) {
                foreach (var cf in ExcelStylesheet.StyleChildren(xfs, "xf")) {
                    cancellationToken.ThrowIfCancellationRequested();
                    formats.Add(cf.UInt32Attribute("numFmtId") ?? 0U);
                }
            }

            return cache.Classify(formats, nf);
        }

        /// <summary>Marks the cell formats, given by their number format ids, that show dates.</summary>
        private StylesCache Classify(List<uint> cellFormats, Dictionary<uint, string>? numberingFormats) {
            if (cellFormats.Count == 0) return this;
            _dateStyleIndexes = new bool[cellFormats.Count];
            for (int index = 0; index < cellFormats.Count; index++) {
                if (IsDateNumberFormat(cellFormats[index], numberingFormats)) {
                    _dateStyleIndexes[index] = true;
                    HasDateStyles = true;
                }

                if (IsDateSystemShiftNumberFormat(cellFormats[index], numberingFormats)) {
                    if (_dateSystemShiftStyleIndexes.Length == 0) _dateSystemShiftStyleIndexes = new bool[cellFormats.Count];
                    _dateSystemShiftStyleIndexes[index] = true;
                }
            }

            return this;
        }

        /// <summary>
        /// Reads the number formats and cell formats without an XmlReader, whose buffers are larger than most small
        /// workbooks need for everything else. Returns null for anything but the markup spreadsheet programs write, so
        /// the readers below decide about it and report what is wrong with it.
        /// </summary>
        private static StylesCache? TryBuildUsual(byte[] bytes, int length, CancellationToken cancellationToken) {
            if (!StylesheetMarkup.IsUsual(bytes.AsSpan(0, length))) return null;
            Dictionary<uint, string>? numberingFormats = null;
            var cellFormats = new List<uint>();
            int main = OfficeXmlNamespaces.TransitionalUriId(OfficeXmlNamespaces.SpreadsheetML);
            bool numberingRead = false, cellFormatsRead = false;
            string? collection = null;
            try {
                var reader = new OfficeXmlPullReader(bytes, length, processMarkupCompatibility: false);
                while (reader.Read()) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (reader.NodeKind != OfficeXmlNodeKind.StartElement || reader.Depth > 3) continue;
                    // The root is at depth 1.
                    if (reader.NamespaceId != OfficeXmlNamespaces.SpreadsheetML || reader.ElementUriId != main) {
                        if (reader.Depth != 3 || collection != null) return null;
                    } else if (reader.Depth == 1) {
                        if (!reader.LocalNameEquals("styleSheet")) return null;
                    } else if (reader.Depth == 2) {
                        // Only the first collection of a kind counts.
                        collection = null;
                        if (!numberingRead && reader.LocalNameEquals("numFmts")) {
                            numberingRead = true;
                            collection = "numFmt";
                        } else if (!cellFormatsRead && reader.LocalNameEquals("cellXfs")) {
                            cellFormatsRead = true;
                            collection = "xf";
                        }
                    } else if (collection != null && reader.LocalNameEquals(collection)) {
                        bool hasId = TryFindAttribute(reader, "numFmtId", out int attribute);
                        uint id = 0U;
                        if (hasId && !uint.TryParse(reader.GetAttributeValue(attribute), NumberStyles.None, CultureInfo.InvariantCulture, out id)) return null;
                        if (collection == "xf") cellFormats.Add(id);
                        else if (hasId && TryFindAttribute(reader, "formatCode", out attribute)) (numberingFormats ??= new Dictionary<uint, string>())[id] = reader.GetAttributeValue(attribute);
                    }
                }
            } catch (Exception exception) when (IsXmlException(exception)) {
                return null;
            }

            return new StylesCache().Classify(cellFormats, numberingFormats);
        }

        private static bool TryFindAttribute(OfficeXmlPullReader reader, string name, out int index) {
            for (index = 0; index < reader.AttributeCount; index++) {
                if (ExcelReaderPackage.IsUnqualifiedAttribute(reader, index, name)) return true;
            }
            return false;
        }

        // Naming the type in a catch clause would load System.Xml for every workbook, well-formed or not.
        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
        private static bool IsXmlException(Exception exception) => exception is XmlException;

        /// <summary>
        /// Reads the number formats and cell formats while checking that the whole part is well formed. Returns null when
        /// the stylesheet has markup beside them that a compatibility rule may replace, which the tree resolves.
        /// </summary>
        private static StylesCache? TryBuild(Stream stream, CancellationToken cancellationToken) {
            const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            using var cancellable = cancellationToken.CanBeCanceled ? new OfficeCancellationReadStream(stream, cancellationToken) : null;
            using XmlReader reader = XmlReader.Create(cancellable ?? stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit });
            Dictionary<uint, string>? numberingFormats = null;
            var cellFormats = new List<uint>();
            bool simple = true, numberingRead = false, cellFormatsRead = false;
            string? collection = null;
            while (reader.Read()) {
                cancellationToken.ThrowIfCancellationRequested();
                if (!simple || reader.NodeType != XmlNodeType.Element || reader.Depth > 2) continue;
                if (reader.NamespaceURI != Main) {
                    simple = reader.Depth == 2 && collection == null;
                } else if (reader.Depth == 0) {
                    simple = reader.LocalName == "styleSheet";
                } else if (reader.Depth == 1) {
                    // Only the first collection of a kind counts.
                    collection = null;
                    if (reader.LocalName == "numFmts" && !numberingRead) {
                        numberingRead = true;
                        collection = "numFmt";
                    } else if (reader.LocalName == "cellXfs" && !cellFormatsRead) {
                        cellFormatsRead = true;
                        collection = "xf";
                    }
                } else if (collection != null && reader.LocalName == collection) {
                    string? idText = reader.GetAttribute("numFmtId");
                    uint id = 0U;
                    if (idText != null && !uint.TryParse(idText, NumberStyles.None, CultureInfo.InvariantCulture, out id)) {
                        simple = false;
                    } else if (collection == "xf") {
                        cellFormats.Add(id);
                    } else if (idText != null && reader.GetAttribute("formatCode") is string code) {
                        (numberingFormats ??= new Dictionary<uint, string>())[id] = code;
                    }
                }
            }

            return simple ? new StylesCache().Classify(cellFormats, numberingFormats) : null;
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
                    if (TryBuildUsual(bytes, length, cancellationToken) is { } usual) return usual;
                    if (TryBuild(new MemoryStream(bytes, 0, length, writable: false), cancellationToken) is { } simple) return simple;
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

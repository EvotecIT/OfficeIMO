using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private static uint? ReadLayoutUInt32(OfficeXmlNode node, string name) =>
            node.Attribute(name) is string text ? XmlConvert.ToUInt32(text) : null;

        private static byte? ReadLayoutByte(OfficeXmlNode node, string name) =>
            node.Attribute(name) is string text ? XmlConvert.ToByte(text) : null;

        private static bool ReadLayoutBoolean(OfficeXmlNode node, string name) =>
            node.Attribute(name) is string text && XmlConvert.ToBoolean(text);

        private static double? ReadLayoutDouble(OfficeXmlNode node, string name) =>
            node.Attribute(name) is string text ? XmlConvert.ToDouble(text) : null;
    }

    public partial class ExcelDocument {
        private WorksheetGridMarkupSnapshot? _worksheetGridMarkupSnapshot;

        internal void AssignDefaultColumnWidth(OfficeXmlNode column, double width) =>
            DefaultWidthColumns.Add(column.SdkElement!, new AssignedColumnWidth(width));

        internal bool TryGetDefaultColumnWidth(OfficeXmlNode column, out AssignedColumnWidth? assigned) {
            if (column.SdkElement is { } backing) return DefaultWidthColumns.TryGetValue(backing, out assigned);
            assigned = null;
            return false;
        }

        internal T ReadWorksheetGridStream<T>(ExcelSheet sheet, Func<Stream, T> read) {
            ThrowIfDisposed();
            if (_deferredPackageBytes is { } bytes && sheet.DeferredEntry is { } entry) {
                using var package = OpenXmlPackagePartBufferReader.TryOpen(bytes)
                    ?? throw new InvalidDataException("Cannot read the worksheet package.");
                using Stream stream = package.OpenPart(entry.PartName, int.MaxValue);
                return read(stream);
            }

            using Stream source = ExcelPartRef.WorksheetForMetadata(sheet).OpenRead();
            return read(source);
        }

        // A buffered cell write does not change row layout or merge definitions. Read the grid markup that owns those
        // records without materializing the buffered cells, including when the worksheet has never been bound.
        internal T ReadWorksheetGridMarkup<T>(ExcelSheet sheet, Func<OfficeXmlNode, T> read) {
            ThrowIfDisposed();
            if (_deferredPackageBytes is { } bytes && sheet.DeferredEntry is { } entry) {
                WorksheetGridMarkupSnapshot? snapshot = Volatile.Read(ref _worksheetGridMarkupSnapshot);
                if (snapshot == null || !snapshot.Matches(bytes, entry.PartName)) {
                    using var stream = new MemoryStream(bytes, writable: false);
                    using var package = OfficeOpcPackage.Open(stream);
                    using OfficePooledBytes content = package.ReadPart(entry.PartName);
                    byte[] markup = content.Array.AsSpan(0, content.Length).ToArray();
                    var tree = OfficeXmlTree.Parse(markup, markup.Length, package.Namespaces);
                    snapshot = new WorksheetGridMarkupSnapshot(bytes, entry.PartName, new OfficeXmlNode(tree, tree.Root));
                    Volatile.Write(ref _worksheetGridMarkupSnapshot, snapshot);
                }
                return read(snapshot.Root);
            }

            if (_worksheetGridMarkupSnapshot != null) Volatile.Write(ref _worksheetGridMarkupSnapshot, null);
            return read(sheet.WorksheetGridRoot);
        }

        private sealed class WorksheetGridMarkupSnapshot {
            private readonly WeakReference<byte[]> _package;
            private readonly string _partName;

            internal WorksheetGridMarkupSnapshot(byte[] package, string partName, OfficeXmlNode root) {
                _package = new WeakReference<byte[]>(package);
                _partName = partName;
                Root = root;
            }

            internal OfficeXmlNode Root { get; }

            internal bool Matches(byte[] package, string partName) =>
                _partName == partName && _package.TryGetTarget(out byte[]? source) && ReferenceEquals(source, package);
        }
    }
}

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

        private static bool? ReadLayoutOptionalBoolean(OfficeXmlNode node, string name) =>
            node.Attribute(name) is string text ? XmlConvert.ToBoolean(text) : null;

        private static double? ReadLayoutDouble(OfficeXmlNode node, string name) =>
            node.Attribute(name) is string text ? XmlConvert.ToDouble(text) : null;
    }

    public partial class ExcelDocument {
        private WorksheetGridMarkupSnapshot? _worksheetGridMarkupSnapshot;
        private DeferredAutoFilterSnapshot? _deferredAutoFilterSnapshot;

        internal void AssignDefaultColumnWidth(OfficeXmlNode column, double width) =>
            DefaultWidthColumns.Set(column, new AssignedColumnWidth(width));

        internal bool TryGetDefaultColumnWidth(OfficeXmlNode column, out AssignedColumnWidth? assigned) {
            return DefaultWidthColumns.TryGetValue(column, out assigned);
        }

        internal bool TryReadDeferredAutoFilters(ExcelSheet sheet, out IReadOnlyList<ExcelAutoFilterInfo> filters) {
            if (_deferredPackageBytes is not { } bytes || sheet.DeferredEntry is not { } entry) {
                Volatile.Write(ref _deferredAutoFilterSnapshot, null);
                filters = Array.Empty<ExcelAutoFilterInfo>();
                return false;
            }

            DeferredAutoFilterSnapshot? cached = Volatile.Read(ref _deferredAutoFilterSnapshot);
            if (cached != null && cached.Matches(bytes, entry.PartName)) {
                filters = cached.Filters;
                return true;
            }

            using var stream = new MemoryStream(bytes, writable: false);
            using var package = OfficeOpcPackage.Open(stream);
            var result = new List<ExcelAutoFilterInfo>();
            ExcelSheet.AddAutoFilter(GetDeferredWorksheetGridMarkup(package, bytes, entry.PartName), null, result);
            foreach (OfficeOpcRelationship relationship in package.GetRelationships(entry.PartName)) {
                if (relationship.Type != ExcelTablePart.TableRelationshipType || relationship.IsExternal
                    || relationship.TargetPartName is not string partName || !package.PartExists(partName)) continue;

                using OfficePooledBytes content = package.ReadPart(partName);
                OfficeXmlNode table = ExcelWorksheetLayoutProjection.ReadTableFilter(content.Array, content.Length, package.Namespaces);
                ExcelSheet.AddAutoFilter(table, table.Attribute("displayName") ?? table.Attribute("name"), result);
            }
            filters = result.AsReadOnly();
            Volatile.Write(ref _deferredAutoFilterSnapshot, new DeferredAutoFilterSnapshot(bytes, entry.PartName, filters));
            return true;
        }

        private sealed class DeferredAutoFilterSnapshot {
            private readonly WeakReference<byte[]> _package;
            private readonly string _worksheetPart;

            internal DeferredAutoFilterSnapshot(byte[] package, string worksheetPart, IReadOnlyList<ExcelAutoFilterInfo> filters) {
                _package = new WeakReference<byte[]>(package);
                _worksheetPart = worksheetPart;
                Filters = filters;
            }

            internal IReadOnlyList<ExcelAutoFilterInfo> Filters { get; }

            internal bool Matches(byte[] package, string worksheetPart) =>
                _worksheetPart == worksheetPart && _package.TryGetTarget(out byte[]? source) && ReferenceEquals(source, package);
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
                if (snapshot != null && snapshot.Matches(bytes, entry.PartName)) return read(snapshot.Root);
                using var stream = new MemoryStream(bytes, writable: false);
                using var package = OfficeOpcPackage.Open(stream);
                return read(GetDeferredWorksheetGridMarkup(package, bytes, entry.PartName));
            }

            if (_worksheetGridMarkupSnapshot != null) Volatile.Write(ref _worksheetGridMarkupSnapshot, null);
            // Loading the root may write to the package, so it comes first; the read of the live markup then shuts out writers.
            OfficeXmlNode root = sheet.WorksheetMetadataRoot;
            using Locking.ReadScope readLock = Locking.EnterRead(EnsureLock());
            return read(root);
        }

        private OfficeXmlNode GetDeferredWorksheetGridMarkup(OfficeOpcPackage package, byte[] bytes, string partName) {
            WorksheetGridMarkupSnapshot? snapshot = Volatile.Read(ref _worksheetGridMarkupSnapshot);
            if (snapshot != null && snapshot.Matches(bytes, partName)) return snapshot.Root;

            using OfficePooledBytes content = package.ReadPart(partName);
            OfficeXmlNode root = ExcelWorksheetLayoutProjection.Read(content.Array, content.Length, package.Namespaces);
            Volatile.Write(ref _worksheetGridMarkupSnapshot, new WorksheetGridMarkupSnapshot(bytes, partName, root));
            return root;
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
